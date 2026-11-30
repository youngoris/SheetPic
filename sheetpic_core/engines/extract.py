"""Pure headless Extract engine (no Tkinter dependency)."""
import concurrent.futures
from dataclasses import dataclass, field
import os
import time
from typing import Any, Callable, Optional
from urllib.parse import urlsplit

from ..downloader import ImageDownloader, remove_file_quietly, write_file_atomic
from ..image_ops import _extract_options_require_processing, detect_image_extension
from ..table_loader import _extract_http_url, _normalize_lookup_code


@dataclass
class ExtractConfig:
    df: Any
    file_path: str
    dest_dir: str
    idx_code: int
    target_cols: list
    header_row: int = 0
    ws: Any = None
    cell_hyperlinks: dict = field(default_factory=dict)
    extract_options: Optional[dict] = None
    translations: dict = field(default_factory=dict)
    max_workers: int = 10


@dataclass
class ExtractFailure:
    row_num: int
    filename_base: str
    url: str
    reason: str
    task: dict = field(default_factory=dict)


@dataclass
class ExtractResult:
    success: int = 0
    fail: int = 0
    skipped: int = 0
    out_dir: str = ""
    duration: float = 0.0
    stopped: bool = False
    failed_tasks: list = field(default_factory=list)
    failures: list = field(default_factory=list)


def sanitize_filename_base(raw_value, row_index_1based):
    """Normalize SKU/barcode value (fixing float '.0' and NaN) into a safe filename stem."""
    normalized = _normalize_lookup_code(raw_value)
    base_name = "".join(c for c in normalized if c.isalnum() or c in '-_')
    return base_name or f"Row_{row_index_1based}"


def scan_existing_stems(out_dir):
    """Scan `out_dir` once to collect non-empty filename stems and remove 0-byte leftovers."""
    stems = set()
    if not out_dir or not os.path.isdir(out_dir):
        return stems
    try:
        with os.scandir(out_dir) as it:
            for entry in it:
                name = entry.name
                stem, ext = os.path.splitext(name)
                if not stem or not ext or ext == ".part":
                    continue
                try:
                    if entry.is_file() and entry.stat().st_size == 0:
                        remove_file_quietly(entry.path)
                        continue
                except OSError:
                    pass
                stems.add(stem)
    except OSError:
        pass
    return stems


def extract_output_exists(out_dir, filename_base):
    """Check whether a non-empty file with stem `filename_base` exists in `out_dir`."""
    try:
        for name in os.listdir(out_dir):
            stem, ext = os.path.splitext(name)
            if stem == filename_base and ext and ext != ".part":
                path = os.path.join(out_dir, name)
                try:
                    if os.path.isfile(path) and os.path.getsize(path) == 0:
                        remove_file_quietly(path)
                        continue
                except OSError:
                    pass
                return True
    except OSError:
        return False
    return False


class ExtractEngine:
    """Batch image extraction from spreadsheet URLs & embedded cells."""

    def __init__(
        self,
        translations,
        downloader=None,
        is_running_fn=None,
        cancel_event=None,
        log_cb: Optional[Callable[[str], None]] = None,
        progress_cb: Optional[Callable[[int, int, int, int, int, str], None]] = None,
        download_fn=None,
        save_processed_fn=None,
    ):
        self.T = translations
        self._is_running_fn = is_running_fn
        self._cancel_event = cancel_event
        self._log_cb = log_cb
        self._progress_cb = progress_cb
        self._owns_downloader = downloader is None
        self.downloader = downloader or ImageDownloader(
            translations=translations,
            is_running_fn=is_running_fn,
            cancel_event=cancel_event,
            log_cb=log_cb,
        )
        self._download_fn = download_fn
        self._save_processed_fn = save_processed_fn

    def is_running(self):
        if self._cancel_event is not None and self._cancel_event.is_set():
            return False
        if self._is_running_fn is not None:
            return bool(self._is_running_fn())
        return True

    def _log(self, msg):
        if self._log_cb:
            self._log_cb(msg)

    def _report_progress(self, current, total, success, fail, skipped, msg):
        if self._progress_cb:
            self._progress_cb(current, total, success, fail, skipped, msg)

    def _call_download(self, task):
        fn = self._download_fn or self.downloader.download_extract_file
        extract_options = task.get('extract_options')
        if extract_options:
            return fn(task['url'], task['filename_base'], task['out_dir'], extract_options)
        return fn(task['url'], task['filename_base'], task['out_dir'])

    def _call_save_processed(self, raw_data, filename_base, out_dir, extract_options):
        fn = self._save_processed_fn or self.downloader.save_processed_extract_image
        return fn(raw_data, filename_base, out_dir, extract_options)

    def run(self, config: ExtractConfig) -> ExtractResult:
        t_start = time.time()
        fname = (
            "Clipboard"
            if config.file_path == "Clipboard"
            else os.path.splitext(os.path.basename(config.file_path))[0]
        )
        out_dir = os.path.join(config.dest_dir, f"{fname}_Img")
        os.makedirs(out_dir, exist_ok=True)

        img_map_row_col = {}
        if config.ws is not None:
            for img in getattr(config.ws, '_images', []):
                try:
                    r = img.anchor._from.row
                    c = img.anchor._from.col
                    img_map_row_col.setdefault(r, {})[c] = img
                except (AttributeError, IndexError):
                    pass

        existing_stems = scan_existing_stems(out_dir)
        planned_names = set(existing_stems)
        extract_options = config.extract_options
        cell_hyperlinks = config.cell_hyperlinks or {}

        success = 0
        fail = 0
        skipped = 0
        failed_tasks = []
        failures = []
        url_tasks = []
        inline_done = 0

        total_rows = len(config.df)
        try:
            # Phase 1: plan tasks and handle embedded images / skips
            for i in range(total_rows):
                if not self.is_running():
                    break

                excel_row_1based = config.header_row + 2 + i
                base_name = sanitize_filename_base(config.df.iloc[i, config.idx_code], i + 1)

                row_images = []
                for col_info in config.target_cols:
                    c_idx = col_info['idx']
                    if col_info['type'] == 'embed':
                        excel_row_0based = config.header_row + 1 + i
                        if excel_row_0based in img_map_row_col and c_idx in img_map_row_col[excel_row_0based]:
                            row_images.append(('embed', img_map_row_col[excel_row_0based][c_idx]))
                    elif col_info['type'] == 'url':
                        raw_cell = config.df.iloc[i, c_idx]
                        url = _extract_http_url(raw_cell)
                        if not url:
                            url = cell_hyperlinks.get((i, c_idx))
                        if not url:
                            raw_text = str(raw_cell).strip() if raw_cell is not None else ''
                            if raw_text and raw_text.lower() not in ('nan', 'none'):
                                self._log(self.T['msg_invalid_url'].format(base_name, raw_text[:60]))
                            continue
                        try:
                            urlsplit(url)
                        except ValueError:
                            self._log(self.T['msg_invalid_url'].format(base_name, url[:60]))
                            continue
                        row_images.append(('url', url))

                if not row_images:
                    skipped += 1
                    inline_done += 1
                    self._report_progress(
                        inline_done,
                        max(total_rows, inline_done),
                        success,
                        fail,
                        skipped,
                        self.T['msg_skip'].format(base_name),
                    )
                    continue

                for img_idx, (src_type, src_data) in enumerate(row_images):
                    suffix = f"-{img_idx}" if img_idx > 0 else ""
                    final_name = f"{base_name}{suffix}"
                    if final_name in planned_names:
                        skipped += 1
                        inline_done += 1
                        self._report_progress(
                            inline_done,
                            max(total_rows, inline_done),
                            success,
                            fail,
                            skipped,
                            self.T['msg_same_name_skip'].format(final_name),
                        )
                        continue
                    planned_names.add(final_name)

                    if src_type == 'embed':
                        inline_done += 1
                        try:
                            raw_data = src_data._data()
                            if _extract_options_require_processing(extract_options):
                                is_ok, msg = self._call_save_processed(
                                    raw_data, final_name, out_dir, extract_options
                                )
                                if is_ok:
                                    success += 1
                                else:
                                    fail += 1
                                    self._log(msg)
                                    failures.append(ExtractFailure(
                                        row_num=excel_row_1based,
                                        filename_base=final_name,
                                        url="[Embedded]",
                                        reason=msg,
                                    ))
                            else:
                                ext = detect_image_extension(
                                    raw_data,
                                    format_hint=getattr(src_data, 'format', None),
                                    default=".jpg",
                                )
                                path = os.path.join(out_dir, final_name + ext)
                                if write_file_atomic(path, raw_data):
                                    success += 1
                                else:
                                    err_msg = self.T['msg_err'].format(final_name, "Could not write file")
                                    fail += 1
                                    self._log(err_msg)
                                    failures.append(ExtractFailure(
                                        row_num=excel_row_1based,
                                        filename_base=final_name,
                                        url="[Embedded]",
                                        reason=err_msg,
                                    ))
                        except Exception as e:
                            err_msg = self.T['msg_err'].format(
                                final_name, f"{type(e).__name__}: {str(e)[:60]}"
                            )
                            fail += 1
                            self._log(err_msg)
                            failures.append(ExtractFailure(
                                row_num=excel_row_1based,
                                filename_base=final_name,
                                url="[Embedded]",
                                reason=err_msg,
                            ))
                        self._report_progress(
                            inline_done,
                            max(total_rows, inline_done),
                            success,
                            fail,
                            skipped,
                            "Process",
                        )
                    else:
                        task = {
                            'url': src_data,
                            'filename_base': final_name,
                            'out_dir': out_dir,
                            'row_num': excel_row_1based,
                        }
                        if extract_options:
                            task['extract_options'] = extract_options
                        url_tasks.append(task)

            # Phase 2: concurrent URL downloads with accurate completion progress
            total_work = inline_done + len(url_tasks)
            completed = inline_done
            if url_tasks and self.is_running():
                executor = concurrent.futures.ThreadPoolExecutor(max_workers=config.max_workers)
                cancelled = False
                try:
                    futures = {
                        executor.submit(self._call_download, task): task
                        for task in url_tasks
                    }
                    for future in concurrent.futures.as_completed(futures):
                        task = futures[future]
                        if not self.is_running():
                            cancelled = True
                            break
                        try:
                            is_ok, msg = future.result()
                        except Exception as e:
                            is_ok = False
                            msg = self.T['msg_err'].format(
                                task['filename_base'],
                                f"{type(e).__name__}: {str(e)[:60]}",
                            )
                        completed += 1
                        if is_ok:
                            success += 1
                        else:
                            fail += 1
                            failed_tasks.append(task)
                            failures.append(ExtractFailure(
                                row_num=task.get('row_num', 0),
                                filename_base=task['filename_base'],
                                url=task['url'],
                                reason=msg,
                                task=task,
                            ))
                        self._report_progress(completed, total_work, success, fail, skipped, msg)
                finally:
                    executor.shutdown(wait=not cancelled, cancel_futures=True)

            return ExtractResult(
                success=success,
                fail=fail,
                skipped=skipped,
                out_dir=out_dir,
                duration=time.time() - t_start,
                stopped=not self.is_running(),
                failed_tasks=failed_tasks,
                failures=failures,
            )
        finally:
            if self._owns_downloader:
                self.downloader.close()

    def run_retry(self, retry_tasks, default_out_dir="", max_workers=10) -> ExtractResult:
        t_start = time.time()
        total = len(retry_tasks)
        out_dir = retry_tasks[0].get('out_dir', default_out_dir) if retry_tasks else default_out_dir
        if total == 0:
            return ExtractResult(out_dir=out_dir, duration=0.0)

        success = 0
        fail = 0
        skipped = 0
        failed_tasks = []
        failures = []

        # Cache existing stems per output directory once (O(1) lookup).
        dir_stems = {}
        planned_per_dir = {}
        to_submit = []
        skipped_before_submit = 0

        try:
            for task in retry_tasks:
                if not self.is_running():
                    failed_tasks.append(task)
                    continue
                task_dir = task['out_dir']
                if task_dir not in dir_stems:
                    dir_stems[task_dir] = scan_existing_stems(task_dir)
                    planned_per_dir[task_dir] = set(dir_stems[task_dir])
                filename_base = task['filename_base']
                if filename_base in planned_per_dir[task_dir]:
                    skipped += 1
                    skipped_before_submit += 1
                    self._report_progress(
                        skipped_before_submit,
                        total,
                        success,
                        fail,
                        skipped,
                        self.T['msg_same_name_skip'].format(filename_base),
                    )
                    continue
                planned_per_dir[task_dir].add(filename_base)
                to_submit.append(task)

            completed = skipped_before_submit
            if to_submit and self.is_running():
                executor = concurrent.futures.ThreadPoolExecutor(max_workers=max_workers)
                cancelled = False
                try:
                    futures = {
                        executor.submit(self._call_download, task): task
                        for task in to_submit
                    }
                    for future in concurrent.futures.as_completed(futures):
                        task = futures[future]
                        if not self.is_running():
                            cancelled = True
                            failed_tasks.append(task)
                            continue
                        try:
                            is_ok, msg = future.result()
                        except Exception as e:
                            is_ok = False
                            msg = self.T['msg_err'].format(
                                task['filename_base'],
                                f"{type(e).__name__}: {str(e)[:60]}",
                            )
                        completed += 1
                        if is_ok:
                            success += 1
                        else:
                            fail += 1
                            failed_tasks.append(task)
                            failures.append(ExtractFailure(
                                row_num=task.get('row_num', 0),
                                filename_base=task['filename_base'],
                                url=task['url'],
                                reason=msg,
                                task=task,
                            ))
                        self._report_progress(completed, total, success, fail, skipped, msg)
                finally:
                    executor.shutdown(wait=not cancelled, cancel_futures=True)

            return ExtractResult(
                success=success,
                fail=fail,
                skipped=skipped,
                out_dir=out_dir,
                duration=time.time() - t_start,
                stopped=not self.is_running(),
                failed_tasks=failed_tasks,
                failures=failures,
            )
        finally:
            if self._owns_downloader:
                self.downloader.close()
