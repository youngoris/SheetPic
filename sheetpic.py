"""
SheetPic - 批量图片提取 & 嵌入 工具
支持两种模式:
  - 提取图片: 从Excel下载/导出嵌入图片
  - 嵌入图片: 将URL图片下载后嵌入Excel单元格

GUI 启动: python sheetpic.py
CLI 模式: python sheetpic.py --extract input.xlsx -o ./out
          python sheetpic.py --embed input.xlsx -o ./out
"""
import sys
from tkinter import messagebox

# Keep APP_VERSION literal here for auto_bump.py, build.py, release.yml, and legacy clients' update check.
APP_VERSION = "1.0.46"

from sheetpic_core.downloader import (  # noqa: E402
    EXTRACT_TIMEOUT_RETRIES,
    MAX_FILE_SIZE,
    clean_url,
)
from sheetpic_core.i18n import LANG_MAP  # noqa: E402
from sheetpic_core.image_ops import (  # noqa: E402
    EMBED_BG_TRANSPARENT,
    EMBED_BG_WHITE,
    EMBED_IMAGE_BORDER_RATIO,
    EMBED_IMAGE_JPEG_QUALITY,
    EXTRACT_BG_ORIGINAL,
    EXTRACT_BG_WHITE,
    EXTRACT_IMAGE_BORDER_RATIO,
    EXTRACT_SHAPE_ORIGINAL,
    EXTRACT_SHAPE_SQUARE,
    _extract_options_require_processing,
    _image_has_transparency,
    _prepare_embed_image_bytes,
    _prepare_extract_image_bytes,
)
from sheetpic_core.lazy import (  # noqa: E402
    PILImage,
    XlImage,
    _LazyImport,
    column_index_from_string,
    get_column_letter,
    openpyxl,
    pd,
    requests,
)
from sheetpic_core.storage import (  # noqa: E402
    URL_LIBRARY_CONFIG_KEY,
    URL_LIBRARY_FIELDS_CONFIG_KEY,
    URL_LIBRARY_RECORDS_CONFIG_KEY,
    URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY,
)
from sheetpic_core.table_loader import (  # noqa: E402
    HEADER_KEYWORDS,
    SKU_COLUMN_EXCLUDE_KEYWORDS,
    SKU_COLUMN_HIGH_PRIORITY_KEYWORDS,
    SKU_COLUMN_MEDIUM_PRIORITY_KEYWORDS,
    URL_LIBRARY_CODE_KEYWORDS,
    _cell_type,
    _extract_http_url,
    _is_blank,
    _json_safe_value,
    _looks_like_url,
    _normalize_library_field_name,
    _normalize_lookup_code,
    _row_signature,
    _score_header_row,
)
from sheetpic_core.ui.app import (  # noqa: E402
    SheetPicApp,
    create_root,
    resource_path as _resource_path,
    set_window_icon as _set_window_icon,
)
from sheetpic_core.ui.theme import COLORS  # noqa: E402
from sheetpic_core.version import GITHUB_URL  # noqa: E402

__all__ = [
    "APP_VERSION",
    "COLORS",
    "EMBED_BG_TRANSPARENT",
    "EMBED_BG_WHITE",
    "EMBED_IMAGE_BORDER_RATIO",
    "EMBED_IMAGE_JPEG_QUALITY",
    "EXTRACT_BG_ORIGINAL",
    "EXTRACT_BG_WHITE",
    "EXTRACT_IMAGE_BORDER_RATIO",
    "EXTRACT_SHAPE_ORIGINAL",
    "EXTRACT_SHAPE_SQUARE",
    "EXTRACT_TIMEOUT_RETRIES",
    "GITHUB_URL",
    "HEADER_KEYWORDS",
    "LANG_MAP",
    "MAX_FILE_SIZE",
    "PILImage",
    "SKU_COLUMN_EXCLUDE_KEYWORDS",
    "SKU_COLUMN_HIGH_PRIORITY_KEYWORDS",
    "SKU_COLUMN_MEDIUM_PRIORITY_KEYWORDS",
    "SheetPicApp",
    "URL_LIBRARY_CODE_KEYWORDS",
    "URL_LIBRARY_CONFIG_KEY",
    "URL_LIBRARY_FIELDS_CONFIG_KEY",
    "URL_LIBRARY_RECORDS_CONFIG_KEY",
    "URL_LIBRARY_SELECTED_FIELDS_CONFIG_KEY",
    "XlImage",
    "_LazyImport",
    "_cell_type",
    "_extract_http_url",
    "_extract_options_require_processing",
    "_image_has_transparency",
    "_is_blank",
    "_json_safe_value",
    "_looks_like_url",
    "_normalize_library_field_name",
    "_normalize_lookup_code",
    "_prepare_embed_image_bytes",
    "_prepare_extract_image_bytes",
    "_resource_path",
    "_row_signature",
    "_score_header_row",
    "_set_window_icon",
    "clean_url",
    "column_index_from_string",
    "create_root",
    "get_column_letter",
    "messagebox",
    "openpyxl",
    "pd",
    "requests",
]


def main(argv=None):
    args = sys.argv[1:] if argv is None else argv
    if args:
        from sheetpic_core.cli import run_cli
        code = run_cli(args)
        if code is not None:
            return code

    root = create_root()
    _set_window_icon(root)
    SheetPicApp(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
