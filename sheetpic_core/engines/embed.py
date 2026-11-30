"""Pure headless Embed engine with disk-backed URL dedup cache, multi-sheet fix, and retry support."""
import concurrent.futures
from dataclasses import dataclass, field
import os
import time
from typing import Any, Callable, Optional

from ..downloader import DiskImageCache, ImageDownloader
from ..image_ops import EMBED_BG_WHITE
from ..lazy import XlImage, get_column_letter, openpyxl
from ..table_loader import _extract_http_url, _json_safe_value, _normalize_lookup_code

DEFAULT_ROW_HEIGHT_PT = 40.0
MIN_ROW_HEIGHT_PT = 15.0
MAX_ROW_HEIGHT_PT = 300.0


def clamp_row_height(value, default=DEFAULT_ROW_HEIGHT_PT):
    try:
        val = float(value)
        if val <= 0:
            return default
        return max(MIN_ROW_HEIGHT_PT, min(MAX_ROW_HEIGHT_PT, val))
    except (TypeError, ValueError):
        return default


@dataclass
class EmbedConfig:
    df: Any
    file_path: str
    dest_dir: str
    header_row: int = 0
    sheet_name: Optional[str] = None
    sku_col_idx: Optional[int] = 0
    url_col_idx: Optional[int] = 0
    use_url_library: bool = False
    url_library: dict = field(default_factory=dict)
    url_library_records: dict = field(default_factory=dict)
    extra_field_names: list = field(default_factory=list)
    cell_hyperlinks: dict = field(default_factory=dict)
    max_dim: Optional[int] = 500
    row_height_pt: float = DEFAULT_ROW_HEIGHT_PT
    bg_mode: str = EMBED_BG_WHITE
    write_original: bool = False
    translations: dict = field(default_factory=dict)
    max_workers: int = 10


@dataclass
class EmbedFailure:
    excel_row: int
    df_row_idx: int
    code: str
    url: str
    reason: str


@dataclass
class EmbedResult:
    success: int = 0
    fail: int = 0
    out_file: str = ""
    sheet_name: Optional[str] = None
    img_header_col: int = 1
    duration: float = 0.0
    stopped: bool = False
    error: Optional[str] = None
    failures: list = field(default_factory=list)
    retry_context: Optional[dict] = None


def setup_new_workbook(df, dest_dir, fname, source_col_idx, header_row_excel=1, extra_field_names=None):
    """Create a new workbook for embedding. Returns (out_file, ws, wb, img_header_col, header_row_excel)."""
    extra_field_names = extra_field_names or []
    os.makedirs(dest_dir, exist_ok=True)
    out_file = os.path.join(dest_dir, f"{fname}_Embedded.xlsx")
    wb_out = openpyxl.Workbook()
    ws = wb_out.active

    orig_cols = list(df.columns)
    out_col = 1
    img_header_col = 1
    for i, col_name in enumerate(orig_cols):
        ws.cell(row=header_row_excel, column=out_col, value=col_name)
        out_col += 1
        if i == source_col_idx:
            ws.cell(row=header_row_excel, column=out_col, value="图片")
            img_header_col = out_col
            out_col += 1
            for field_name in extra_field_names:
                ws.cell(row=header_row_excel, column=out_col, value=field_name)
                out_col += 1

    return out_file, ws, wb_out, img_header_col, header_row_excel


def setup_original_workbook(
    df,
    file_path,
    dest_dir,
    fname,
    source_col_idx,
    header_row=0,
    sheet_name=None,
    extra_field_names=None,
    translations=None,
    log_cb=None,
):
    """Load original `.xlsx` workbook (respecting selected `sheet_name`) and insert image column.

    Returns (out_file, ws, wb, img_header_col, header_row_excel, used_original).
    """
    extra_field_names = extra_field_names or []
    translations = translations or {}
    os.makedirs(dest_dir, exist_ok=True)
    out_file = os.path.join(dest_dir, f"{fname}_WithImages.xlsx")
    header_row_excel = header_row + 1

    if file_path == "Clipboard" or not os.path.exists(file_path):
        out_f, ws, wb, img_col, hr = setup_new_workbook(
            df, dest_dir, fname, source_col_idx, header_row_excel, extra_field_names
        )
        return out_f, ws, wb, img_col, hr, False

    ext = os.path.splitext(file_path)[1].lower()
    if ext != '.xlsx':
        display_ext = ext or "current file"
        if log_cb and 'log_embed_format_fallback' in translations:
            log_cb(translations['log_embed_format_fallback'].format(display_ext))
        out_f, ws, wb, img_col, hr = setup_new_workbook(
            df, dest_dir, fname, source_col_idx, header_row_excel, extra_field_names
        )
        return out_f, ws, wb, img_col, hr, False

    wb_out = openpyxl.load_workbook(file_path)
    if sheet_name and sheet_name in wb_out.sheetnames:
        ws = wb_out[sheet_name]
    else:
        ws = wb_out.active

    source_col_name = str(df.columns[source_col_idx])

    source_excel_col = None
    for col_idx in range(1, ws.max_column + 1):
        cell_val = ws.cell(row=header_row_excel, column=col_idx).value
        if cell_val is not None and str(cell_val).strip() == source_col_name:
            source_excel_col = col_idx
            break

    if source_excel_col is None:
        for r in range(1, min(ws.max_row + 1, 20)):
            for c in range(1, ws.max_column + 1):
                cell_val = ws.cell(row=r, column=c).value
                if cell_val is not None and str(cell_val).strip() == source_col_name:
                    source_excel_col = c
                    header_row_excel = r
                    break
            if source_excel_col:
                break

    if source_excel_col is None:
        source_excel_col = source_col_idx + 1

    img_header_col = source_excel_col + 1
    ws.insert_cols(img_header_col, amount=1 + len(extra_field_names))
    ws.cell(row=header_row_excel, column=img_header_col, value="图片")
    for offset, field_name in enumerate(extra_field_names, start=1):
        ws.cell(row=header_row_excel, column=img_header_col + offset, value=field_name)

    return out_file, ws, wb_out, img_header_col, header_row_excel, True


def _embed_image_in_cell(ws, excel_row, img_col_letter, img_source, row_height_pt, current_max_width):
    """Add image into `img_col_letter + excel_row`, keeping aspect ratio & monotonic col width."""
    xl_img = XlImage(img_source)
    ws.row_dimensions[excel_row].height = row_height_pt
    img_ratio = xl_img.width / xl_img.height if xl_img.height > 0 else 1.0
    col_width = row_height_pt * 1.33 * img_ratio / 7.0 + 1.0
    new_max_width = max(current_max_width, col_width, 12.0)
    ws.column_dimensions[img_col_letter].width = new_max_width
    scaled_h = int(row_height_pt * 1.33)
    scaled_w = max(1, int(scaled_h * img_ratio))
    xl_img.width = scaled_w
    xl_img.height = scaled_h
    ws.add_image(xl_img, f"{img_col_letter}{excel_row}")
    return new_max_width


class EmbedEngine:
    """Batch image embedding engine (supports disk dedup cache & failed-row retry)."""

    def __init__(
        self,
        translations,
        downloader=None,
        is_running_fn=None,
        cancel_event=None,
        log_cb: Optional[Callable[[str], None]] = None,
        progress_cb: Optional[Callable[[int, int, int, int, str], None]] = None,
        download_fn=None,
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

    def is_running(self):
        if self._cancel_event is not None and self._cancel_event.is_set():
            return False
        if self._is_running_fn is not None:
            return bool(self._is_running_fn())
        return True

    def _log(self, msg):
        if self._log_cb:
            self._log_cb(msg)

    def _report_progress(self, current, total, success, fail, stage="embed"):
        if self._progress_cb:
            self._progress_cb(current, total, success, fail, stage)

    def _call_download(self, url, max_dim, bg_mode):
        fn = self._download_fn or self.downloader.download_embed_bytes
        return fn(url, max_dim, bg_mode)

    def run(self, config: EmbedConfig) -> EmbedResult:
        t_start = time.time()
        fname = (
            "Clipboard"
            if config.file_path == "Clipboard"
            else os.path.splitext(os.path.basename(config.file_path))[0]
        )
        self._log(self.T['log_embed_start'])

        sku_col_idx = config.sku_col_idx
        use_url_library = bool(config.use_url_library)
        url_col_idx = config.url_col_idx
        image_anchor_col_idx = sku_col_idx if sku_col_idx is not None else url_col_idx
        if (use_url_library and sku_col_idx is None) or (not use_url_library and url_col_idx is None):
            return EmbedResult(error=self.T['msg_no_url'], duration=time.time() - t_start)
        if image_anchor_col_idx is None:
            image_anchor_col_idx = sku_col_idx if use_url_library else url_col_idx

        extra_field_names = list(config.extra_field_names) if use_url_library else []
        row_height_pt = clamp_row_height(config.row_height_pt)
        header_row_excel = config.header_row + 1

        try:
            if config.write_original:
                out_file, ws, wb_out, img_header_col, header_row_excel, write_original = (
                    setup_original_workbook(
                        config.df,
                        config.file_path,
                        config.dest_dir,
                        fname,
                        image_anchor_col_idx,
                        header_row=config.header_row,
                        sheet_name=config.sheet_name,
                        extra_field_names=extra_field_names,
                        translations=self.T,
                        log_cb=self._log,
                    )
                )
            else:
                out_file, ws, wb_out, img_header_col, header_row_excel = setup_new_workbook(
                    config.df,
                    config.dest_dir,
                    fname,
                    image_anchor_col_idx,
                    header_row_excel=header_row_excel,
                    extra_field_names=extra_field_names,
                )
                write_original = False
        except Exception as e:
            return EmbedResult(error=f"{type(e).__name__}: {e}", duration=time.time() - t_start)

        active_sheet_name = getattr(ws, 'title', None)
        orig_cols = list(config.df.columns)
        total = len(config.df)
        cell_hyperlinks = config.cell_hyperlinks or {}

        rows_data = []
        row_invalid_raw = {}
        row_library_records = []
        library_matches = 0
        for i in range(total):
            record = {}
            if use_url_library:
                code = _normalize_lookup_code(config.df.iloc[i, sku_col_idx])
                url = config.url_library.get(code)
                record = config.url_library_records.get(code, {})
                if url:
                    library_matches += 1
            else:
                url_raw_value = config.df.iloc[i, url_col_idx]
                url_raw = str(url_raw_value).strip() if url_raw_value is not None else ""
                url = _extract_http_url(url_raw_value)
                if not url:
                    url = cell_hyperlinks.get((i, url_col_idx))
                if not url and url_raw and url_raw.lower() not in ('nan', 'none'):
                    row_invalid_raw[i] = url_raw
            rows_data.append(url)
            row_library_records.append(record)

        if use_url_library:
            self._log(self.T['msg_url_lib_matches'].format(library_matches, total))

        cache = DiskImageCache()
        row_results = [None] * total
        dl_ok = 0
        dl_fail = 0
        success = 0
        fail = 0
        failures = []
        retryable_rows = []

        try:
            # Stage 1: concurrent download with URL deduplication + disk staging
            executor = concurrent.futures.ThreadPoolExecutor(max_workers=config.max_workers)
            cancelled = False
            try:
                futures = {}
                for i, url in enumerate(rows_data):
                    if not self.is_running():
                        cancelled = True
                        break
                    if url:
                        cache_key = (url, config.max_dim, config.bg_mode)
                        futures[
                            executor.submit(
                                cache.get_or_fetch,
                                cache_key,
                                lambda u=url: self._call_download(u, config.max_dim, config.bg_mode),
                            )
                        ] = i
                    else:
                        if i in row_invalid_raw:
                            invalid_marker = self.T.get('msg_dl_invalid', '[Invalid URL]')
                            row_results[i] = (False, f"{invalid_marker} {row_invalid_raw[i][:60]}")
                        else:
                            row_results[i] = (False, self.T['msg_dl_skip'])
                        dl_fail += 1

                completed = dl_fail
                if completed > 0:
                    self._report_progress(completed, total * 2, dl_ok, dl_fail, "download")

                for future in concurrent.futures.as_completed(futures):
                    row_idx = futures[future]
                    if not self.is_running():
                        cancelled = True
                        break
                    try:
                        is_ok, result = future.result()
                    except Exception as e:
                        is_ok, result = False, str(e)
                    row_results[row_idx] = (is_ok, result)
                    completed += 1
                    if is_ok:
                        dl_ok += 1
                    else:
                        dl_fail += 1
                    self._report_progress(completed, total * 2, dl_ok, dl_fail, "download")
            finally:
                executor.shutdown(wait=not cancelled, cancel_futures=True)

            # Stage 2: write rows and embed images into worksheet
            img_col_letter = get_column_letter(img_header_col)
            existing_width = ws.column_dimensions[img_col_letter].width
            max_img_col_width = float(existing_width) if existing_width else 12.0

            for i, result in enumerate(row_results):
                if not self.is_running():
                    break
                if result is None:
                    result = (False, "Stopped")

                is_ok, data = result
                excel_row = header_row_excel + 1 + i
                code = (
                    _normalize_lookup_code(config.df.iloc[i, sku_col_idx])
                    if sku_col_idx is not None
                    else ''
                ) or '-'

                if not write_original:
                    out_col = 1
                    for j in range(len(orig_cols)):
                        raw_val = config.df.iloc[i, j]
                        cell_val = str(raw_val) if raw_val is not None else ""
                        if cell_val.lower() == 'nan':
                            cell_val = ""
                        ws.cell(row=excel_row, column=out_col, value=cell_val)
                        out_col += 1
                        if j == image_anchor_col_idx:
                            out_col += 1 + len(extra_field_names)

                if extra_field_names:
                    record = row_library_records[i] if i < len(row_library_records) else {}
                    for offset, field_name in enumerate(extra_field_names, start=1):
                        ws.cell(
                            row=excel_row,
                            column=img_header_col + offset,
                            value=_json_safe_value(record.get(field_name, '')),
                        )

                if is_ok:
                    try:
                        max_img_col_width = _embed_image_in_cell(
                            ws, excel_row, img_col_letter, data, row_height_pt, max_img_col_width
                        )
                        success += 1
                    except Exception as e:
                        reason = self.T['msg_image_embed_fail'].format(f"{type(e).__name__}: {e}")
                        ws.cell(row=excel_row, column=img_header_col, value=reason)
                        self._log(self.T['msg_embed_row_fail'].format(excel_row, code, reason))
                        fail += 1
                        failures.append(EmbedFailure(
                            excel_row=excel_row,
                            df_row_idx=i,
                            code=code,
                            url=rows_data[i] or "",
                            reason=reason,
                        ))
                        if rows_data[i]:
                            retryable_rows.append((excel_row, i, code, rows_data[i]))
                else:
                    if i in row_invalid_raw:
                        marker = self.T.get('msg_dl_invalid', '[Invalid URL]')
                    elif rows_data[i]:
                        marker = self.T['msg_dl_fail']
                    else:
                        marker = self.T['msg_dl_skip']
                    clean_reason = str(data).lstrip('❌⚠️ ').strip()
                    ws.cell(row=excel_row, column=img_header_col, value=marker)
                    self._log(self.T['msg_embed_row_fail'].format(excel_row, code, clean_reason))
                    fail += 1
                    failures.append(EmbedFailure(
                        excel_row=excel_row,
                        df_row_idx=i,
                        code=code,
                        url=rows_data[i] or row_invalid_raw.get(i, ""),
                        reason=clean_reason,
                    ))
                    if rows_data[i]:
                        retryable_rows.append((excel_row, i, code, rows_data[i]))
                self._report_progress(total + i + 1, total * 2, success, fail, "embed")

            # Handle stopped rows
            if not self.is_running():
                for i in range(total):
                    if row_results[i] is None:
                        excel_row = header_row_excel + 1 + i
                        if not write_original:
                            out_col = 1
                            for j in range(len(orig_cols)):
                                raw_val = config.df.iloc[i, j]
                                cell_val = str(raw_val) if raw_val is not None else ""
                                if cell_val.lower() == 'nan':
                                    cell_val = ""
                                ws.cell(row=excel_row, column=out_col, value=cell_val)
                                out_col += 1
                                if j == image_anchor_col_idx:
                                    out_col += 1 + len(extra_field_names)
                        ws.cell(row=excel_row, column=img_header_col, value=self.T['msg_dl_skip'])

            self._log(self.T['log_embed_save'])
            try:
                wb_out.save(out_file)
                wb_out.close()
            except Exception as e:
                try:
                    wb_out.close()
                except Exception:
                    pass
                return EmbedResult(error=f"{type(e).__name__}: {e}", duration=time.time() - t_start)

            retry_context = None
            if retryable_rows:
                retry_context = {
                    'out_file': out_file,
                    'sheet_name': active_sheet_name,
                    'img_header_col': img_header_col,
                    'max_dim': config.max_dim,
                    'row_height_pt': row_height_pt,
                    'bg_mode': config.bg_mode,
                    'failed_rows': retryable_rows,
                }

            return EmbedResult(
                success=success,
                fail=fail,
                out_file=out_file,
                sheet_name=active_sheet_name,
                img_header_col=img_header_col,
                duration=time.time() - t_start,
                stopped=not self.is_running(),
                failures=failures,
                retry_context=retry_context,
            )
        finally:
            cache.cleanup()
            if self._owns_downloader:
                self.downloader.close()

    def run_retry(self, retry_context, max_workers=10) -> EmbedResult:
        """Retry only failed embed rows and patch the generated `.xlsx` in place."""
        t_start = time.time()
        if not retry_context:
            return EmbedResult(duration=0.0)

        out_file = retry_context.get('out_file', '')
        failed_rows = list(retry_context.get('failed_rows', []) or [])
        if not failed_rows:
            return EmbedResult(out_file=out_file, duration=0.0)
        if not out_file or not os.path.exists(out_file):
            return EmbedResult(
                error=self.T.get('msg_embed_retry_no_file', 'Output file not found'),
                duration=time.time() - t_start,
            )

        sheet_name = retry_context.get('sheet_name')
        img_header_col = retry_context['img_header_col']
        max_dim = retry_context.get('max_dim')
        row_height_pt = clamp_row_height(retry_context.get('row_height_pt', DEFAULT_ROW_HEIGHT_PT))
        bg_mode = retry_context.get('bg_mode', EMBED_BG_WHITE)

        self._log(self.T.get('log_embed_retry_start', 'Retrying {} failed rows...').format(len(failed_rows)))

        cache = DiskImageCache()
        total = len(failed_rows)
        results = {}
        dl_ok = 0
        dl_fail = 0
        success = 0
        fail = 0
        remaining_failures = []
        remaining_retryable = []

        try:
            executor = concurrent.futures.ThreadPoolExecutor(max_workers=max_workers)
            cancelled = False
            try:
                futures = {}
                for idx, (excel_row, df_row_idx, code, url) in enumerate(failed_rows):
                    if not self.is_running():
                        cancelled = True
                        break
                    cache_key = (url, max_dim, bg_mode)
                    futures[
                        executor.submit(
                            cache.get_or_fetch,
                            cache_key,
                            lambda u=url: self._call_download(u, max_dim, bg_mode),
                        )
                    ] = idx

                completed = 0
                for future in concurrent.futures.as_completed(futures):
                    idx = futures[future]
                    if not self.is_running():
                        cancelled = True
                        break
                    try:
                        is_ok, payload = future.result()
                    except Exception as e:
                        is_ok, payload = False, str(e)
                    results[idx] = (is_ok, payload)
                    completed += 1
                    if is_ok:
                        dl_ok += 1
                    else:
                        dl_fail += 1
                    self._report_progress(completed, total * 2, dl_ok, dl_fail, "download")
            finally:
                executor.shutdown(wait=not cancelled, cancel_futures=True)

            try:
                wb_out = openpyxl.load_workbook(out_file)
            except Exception as e:
                return EmbedResult(error=f"{type(e).__name__}: {e}", duration=time.time() - t_start)

            ws = wb_out[sheet_name] if sheet_name and sheet_name in wb_out.sheetnames else wb_out.active
            img_col_letter = get_column_letter(img_header_col)
            existing_width = ws.column_dimensions[img_col_letter].width
            max_img_col_width = float(existing_width) if existing_width else 12.0

            for idx, (excel_row, df_row_idx, code, url) in enumerate(failed_rows):
                if idx not in results:
                    remaining_retryable.append((excel_row, df_row_idx, code, url))
                    continue
                is_ok, payload = results[idx]
                if is_ok:
                    try:
                        ws.cell(row=excel_row, column=img_header_col).value = None
                        max_img_col_width = _embed_image_in_cell(
                            ws, excel_row, img_col_letter, payload, row_height_pt, max_img_col_width
                        )
                        success += 1
                    except Exception as e:
                        reason = self.T['msg_image_embed_fail'].format(f"{type(e).__name__}: {e}")
                        ws.cell(row=excel_row, column=img_header_col, value=reason)
                        self._log(self.T['msg_embed_row_fail'].format(excel_row, code, reason))
                        fail += 1
                        remaining_failures.append(EmbedFailure(excel_row, df_row_idx, code, url, reason))
                        remaining_retryable.append((excel_row, df_row_idx, code, url))
                else:
                    clean_reason = str(payload).lstrip('❌⚠️ ').strip()
                    ws.cell(row=excel_row, column=img_header_col, value=self.T['msg_dl_fail'])
                    self._log(self.T['msg_embed_row_fail'].format(excel_row, code, clean_reason))
                    fail += 1
                    remaining_failures.append(EmbedFailure(excel_row, df_row_idx, code, url, clean_reason))
                    remaining_retryable.append((excel_row, df_row_idx, code, url))
                self._report_progress(total + idx + 1, total * 2, success, fail, "embed")

            self._log(self.T['log_embed_save'])
            try:
                wb_out.save(out_file)
                wb_out.close()
            except Exception as e:
                try:
                    wb_out.close()
                except Exception:
                    pass
                return EmbedResult(error=f"{type(e).__name__}: {e}", duration=time.time() - t_start)

            next_ctx = None
            if remaining_retryable:
                next_ctx = dict(retry_context)
                next_ctx['failed_rows'] = remaining_retryable

            return EmbedResult(
                success=success,
                fail=fail,
                out_file=out_file,
                sheet_name=ws.title,
                img_header_col=img_header_col,
                duration=time.time() - t_start,
                stopped=not self.is_running(),
                failures=remaining_failures,
                retry_context=next_ctx,
            )
        finally:
            cache.cleanup()
            if self._owns_downloader:
                self.downloader.close()
