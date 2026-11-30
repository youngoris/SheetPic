"""Headless CLI entrypoint for automated / scripted batch Extract & Embed."""
import argparse
import os
import sys

from .engines.embed import DEFAULT_ROW_HEIGHT_PT, EmbedConfig, EmbedEngine
from .engines.extract import ExtractConfig, ExtractEngine
from .export import export_failures_csv
from .i18n import LANG_MAP, detect_system_lang
from .image_ops import (
    EMBED_BG_TRANSPARENT,
    EMBED_BG_WHITE,
    EXTRACT_BG_ORIGINAL,
    EXTRACT_BG_WHITE,
    EXTRACT_SHAPE_ORIGINAL,
    EXTRACT_SHAPE_SQUARE,
)
from .storage import UrlLibraryStore
from .table_loader import (
    _extract_http_url,
    _json_safe_value,
    _normalize_library_field_name,
    _normalize_lookup_code,
    count_http_values,
    deduplicate_columns,
    load_table_file,
    score_sku_column_name,
)
from .version import APP_VERSION


def _resolve_col_index(df, spec, default_idx=0):
    if spec is None:
        return default_idx
    if isinstance(spec, int):
        return spec
    text = str(spec).strip()
    if text.isdigit():
        return int(text)
    for idx, col in enumerate(df.columns):
        if str(col).strip().lower() == text.lower():
            return idx
    raise ValueError(f"Column not found: {spec} (available: {list(df.columns)})")


def build_parser():
    parser = argparse.ArgumentParser(
        prog="sheetpic",
        description=f"SheetPic v{APP_VERSION} - Spreadsheet Image Extract & Embed CLI",
    )
    parser.add_argument("--version", action="version", version=f"SheetPic {APP_VERSION}")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--extract", metavar="FILE", help="Extract images from spreadsheet FILE")
    mode.add_argument("--embed", metavar="FILE", help="Embed URL images into spreadsheet FILE")

    parser.add_argument("-o", "--output", default=".", help="Output directory (default: current dir)")
    parser.add_argument("--sheet", default=None, help="Worksheet name (for multi-sheet Excel)")
    parser.add_argument("--lang", choices=["zh", "en"], default=None, help="Output language")
    parser.add_argument("--workers", type=int, default=10, help="Concurrent download workers (default: 10)")
    parser.add_argument("--export-failed", metavar="CSV", default=None, help="Write failed rows to CSV")

    # Extract options
    parser.add_argument("--code-col", default=None, help="Filename/SKU column name or 0-based index")
    parser.add_argument("--img-col", default=None, help="Image/URL column name or 0-based index (auto if omitted)")
    parser.add_argument(
        "--extract-bg",
        choices=[EXTRACT_BG_ORIGINAL, EXTRACT_BG_WHITE],
        default=EXTRACT_BG_ORIGINAL,
        help="Extract background mode",
    )
    parser.add_argument(
        "--extract-shape",
        choices=[EXTRACT_SHAPE_ORIGINAL, EXTRACT_SHAPE_SQUARE],
        default=EXTRACT_SHAPE_ORIGINAL,
        help="Extract shape mode",
    )

    # Embed options
    parser.add_argument("--url-col", default=None, help="Image URL column name or 0-based index")
    parser.add_argument("--sku-col", default=None, help="SKU/ID column name or 0-based index")
    parser.add_argument("--max-dim", type=int, default=500, help="Max image side in px (0 = original)")
    parser.add_argument("--row-height", type=float, default=DEFAULT_ROW_HEIGHT_PT, help="Excel row height in pt")
    parser.add_argument(
        "--embed-bg",
        choices=[EMBED_BG_WHITE, EMBED_BG_TRANSPARENT],
        default=EMBED_BG_WHITE,
        help="Embed background mode",
    )
    parser.add_argument("--write-original", action="store_true", help="Preserve original .xlsx formatting")
    parser.add_argument("--use-url-library", action="store_true", help="Match URLs from saved URL library")
    return parser


def run_cli(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)
    if not args.extract and not args.embed:
        return None  # Signal caller to launch GUI

    lang = args.lang or detect_system_lang()
    T = LANG_MAP.get(lang, LANG_MAP['en'])
    target_file = args.extract or args.embed

    loaded = load_table_file(target_file, sheet_name=args.sheet)
    try:
        df = loaded.df
        if df is None or df.empty:
            print("Error: spreadsheet is empty", file=sys.stderr)
            return 1
        df.columns = deduplicate_columns(df.columns, unnamed_label=T['unnamed'])

        hyperlinks_by_col = {}
        for (r, c), url in (loaded.cell_hyperlinks or {}).items():
            hyperlinks_by_col.setdefault(c, {})[r] = url

        if args.extract:
            embed_counts = {}
            if loaded.ws is not None:
                for img in getattr(loaded.ws, '_images', []):
                    try:
                        c = img.anchor._from.col
                        embed_counts[c] = embed_counts.get(c, 0) + 1
                    except (AttributeError, IndexError):
                        pass
            url_counts = {}
            for i in range(len(df.columns)):
                cnt = count_http_values(df.iloc[:, i], extra_hyperlinks=hyperlinks_by_col.get(i))
                if cnt > 0:
                    url_counts[i] = cnt

            target_cols = []
            if args.img_col is not None:
                idx = _resolve_col_index(df, args.img_col)
                col_type = 'embed' if idx in embed_counts else 'url'
                target_cols = [{'idx': idx, 'count': max(embed_counts.get(idx, 0), url_counts.get(idx, 0)), 'type': col_type}]
            else:
                for idx in set(embed_counts) | set(url_counts):
                    if idx < len(df.columns):
                        target_cols.append({
                            'idx': idx,
                            'count': max(embed_counts.get(idx, 0), url_counts.get(idx, 0)),
                            'type': 'embed' if idx in embed_counts else 'url',
                        })
                target_cols.sort(key=lambda x: x['count'], reverse=True)

            if not target_cols:
                print("Error: no image or URL column detected", file=sys.stderr)
                return 1

            default_code_idx = 0
            best_score = -1
            for i, col in enumerate(df.columns):
                sc = score_sku_column_name(col)
                if sc > best_score:
                    best_score = sc
                    default_code_idx = i
            idx_code = _resolve_col_index(df, args.code_col, default_idx=default_code_idx)

            opts = None
            if args.extract_bg == EXTRACT_BG_WHITE or args.extract_shape == EXTRACT_SHAPE_SQUARE:
                opts = {
                    'bg_mode': args.extract_bg,
                    'shape': args.extract_shape,
                    'add_border': args.extract_bg == EXTRACT_BG_WHITE,
                }

            engine = ExtractEngine(translations=T, log_cb=print)
            res = engine.run(ExtractConfig(
                df=df,
                file_path=os.path.abspath(target_file),
                dest_dir=os.path.abspath(args.output),
                idx_code=idx_code,
                target_cols=target_cols,
                header_row=loaded.header_row,
                ws=loaded.ws,
                cell_hyperlinks=loaded.cell_hyperlinks,
                extract_options=opts,
                translations=T,
                max_workers=max(1, args.workers),
            ))
            print(T['done_msg'].format(res.duration, res.success, res.fail, res.skipped, res.out_dir))
            if args.export_failed and res.failures:
                export_failures_csv(args.export_failed, res.failures, T)
            return 0 if (res.success > 0 or res.fail == 0) else 2

        # Embed mode
        url_library, url_records, _fields, selected_fields = {}, {}, [], []
        if args.use_url_library:
            store = UrlLibraryStore()
            store.migrate_from_legacy_if_needed(
                _normalize_lookup_code, _extract_http_url, _normalize_library_field_name, _json_safe_value
            )
            url_library, url_records, _fields, selected_fields = store.load_all()

        url_col_idx = None
        if not args.use_url_library:
            if args.url_col is not None:
                url_col_idx = _resolve_col_index(df, args.url_col)
            else:
                best_cnt = 0
                for i in range(len(df.columns)):
                    cnt = count_http_values(df.iloc[:, i], extra_hyperlinks=hyperlinks_by_col.get(i))
                    if cnt > best_cnt:
                        best_cnt = cnt
                        url_col_idx = i

        default_sku_idx = 0
        best_score = -1
        for i, col in enumerate(df.columns):
            sc = score_sku_column_name(col)
            if sc > best_score:
                best_score = sc
                default_sku_idx = i
        sku_col_idx = _resolve_col_index(df, args.sku_col, default_idx=default_sku_idx)

        engine = EmbedEngine(translations=T, log_cb=print)
        res = engine.run(EmbedConfig(
            df=df,
            file_path=os.path.abspath(target_file),
            dest_dir=os.path.abspath(args.output),
            header_row=loaded.header_row,
            sheet_name=loaded.selected_sheet if isinstance(loaded.selected_sheet, str) else None,
            sku_col_idx=sku_col_idx,
            url_col_idx=url_col_idx,
            use_url_library=args.use_url_library,
            url_library=url_library,
            url_library_records=url_records,
            extra_field_names=selected_fields if args.use_url_library else [],
            cell_hyperlinks=loaded.cell_hyperlinks,
            max_dim=None if args.max_dim <= 0 else args.max_dim,
            row_height_pt=args.row_height,
            bg_mode=args.embed_bg,
            write_original=args.write_original,
            translations=T,
            max_workers=max(1, args.workers),
        ))
        if res.error:
            print(T['msg_embed_error'].format(res.error), file=sys.stderr)
            return 1
        print(T['msg_embed_done'].format(res.duration, res.success, res.fail, res.out_file))
        if args.export_failed and res.failures:
            export_failures_csv(args.export_failed, res.failures, T)
        return 0 if (res.success > 0 or res.fail == 0) else 2
    finally:
        if loaded.wb is not None:
            try:
                loaded.wb.close()
            except Exception:
                pass
