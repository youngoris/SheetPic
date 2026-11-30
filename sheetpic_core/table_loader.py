"""Spreadsheet loading, single-pass XLSX parsing, hyperlink extraction, and header detection."""
from collections import Counter
from dataclasses import dataclass, field
import datetime
import math
import os
import re
from typing import Any

from .lazy import openpyxl, pd

URL_LIBRARY_CODE_KEYWORDS = (
    "条形码", "条码", "商品条码", "sku", "barcode", "bar code",
    "ean", "upc", "gtin", "货号", "商品编码", "编码", "编号",
    "code", "id",
)
SKU_COLUMN_EXCLUDE_KEYWORDS = ("货位", "库位", "货架", "层板", "位置")
SKU_COLUMN_HIGH_PRIORITY_KEYWORDS = (
    "条形码", "商品条码", "条码", "sku", "barcode", "bar code",
    "ean", "upc", "gtin",
)
SKU_COLUMN_MEDIUM_PRIORITY_KEYWORDS = (
    "货号", "商品编码", "产品编码", "商品编号", "产品编号",
    "code", "id", "编码", "编号",
)

HEADER_KEYWORDS = {
    # Chinese
    '图片', '图', '图像', '主图', '链接', '网址', '地址', '编号', '编码', '货号',
    '型号', '商品', '产品', '名称', '品名', '规格', '颜色', '尺寸', '尺码',
    '价格', '单价', '售价', '成本', '数量', '库存', '单位', '重量', '材质',
    '描述', '备注', '分类', '类目', '品牌', '日期', '时间', '订单', '客户',
    'sku', '条码', '条形码', '序号',
    # English
    'image', 'img', 'photo', 'picture', 'thumbnail', 'url', 'link', 'href',
    'id', 'code', 'sku', 'name', 'title', 'product', 'item', 'brand',
    'price', 'cost', 'qty', 'quantity', 'stock', 'size', 'color', 'colour',
    'weight', 'desc', 'description', 'note', 'remark', 'category', 'date',
    'time', 'order', 'customer', 'no', 'no.', 'number',
}


@dataclass
class LoadedTable:
    df: Any = None
    wb: Any = None
    ws: Any = None
    sheet_names: list = field(default_factory=list)
    selected_sheet: Any = 0
    header_row: int = 0
    cell_hyperlinks: dict = field(default_factory=dict)


def _is_blank(v):
    if v is None:
        return True
    if isinstance(v, float):
        try:
            return math.isnan(v)
        except Exception:
            return False
    if isinstance(v, str):
        return v.strip() == ''
    return False


def _looks_like_url(s):
    if not isinstance(s, str):
        return False
    s = s.strip().lower()
    return s.startswith('http://') or s.startswith('https://') or s.startswith('//')


def _normalize_lookup_code(value):
    if _is_blank(value):
        return ''
    if isinstance(value, float):
        if math.isnan(value):
            return ''
        if value.is_integer():
            return str(int(value))
    text = str(value).strip()
    if text.lower() in ('nan', 'none'):
        return ''
    if re.fullmatch(r'\d+\.0+', text):
        return text.split('.')[0]
    return text


def _extract_http_url(value):
    if _is_blank(value):
        return None
    text = str(value).strip()
    if text.lower() in ('nan', 'none'):
        return None
    if text.startswith('//'):
        return 'https:' + text
    match = re.search(r'https?://[^\s;]+', text, flags=re.IGNORECASE)
    if match:
        return match.group(0)
    return None


def _normalize_library_field_name(value):
    text = str(value).strip()
    if not text or text.startswith("Unnamed"):
        return ''
    return text


def _json_safe_value(value):
    if _is_blank(value):
        return ''
    if hasattr(value, 'item'):
        try:
            value = value.item()
        except Exception:
            pass
    if isinstance(value, float) and math.isnan(value):
        return ''
    if isinstance(value, (datetime.datetime, datetime.date)):
        return value.isoformat()
    if isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _cell_type(v):
    """Classify a cell into one of: blank/str/num/date/url."""
    if _is_blank(v):
        return 'blank'
    if isinstance(v, bool):
        return 'num'
    if isinstance(v, (int, float)):
        return 'num'
    if isinstance(v, (datetime.datetime, datetime.date)):
        return 'date'
    if isinstance(v, str):
        if _looks_like_url(v):
            return 'url'
        s = v.strip()
        try:
            float(s.replace(',', ''))
            return 'num'
        except Exception:
            pass
        return 'str'
    return 'str'


def _row_signature(row):
    """Return (n_filled, type_counts dict, values list)."""
    vals = [v for v in row if not _is_blank(v)]
    types = {'str': 0, 'num': 0, 'date': 0, 'url': 0}
    for v in row:
        t = _cell_type(v)
        if t == 'blank':
            continue
        types[t] = types.get(t, 0) + 1
    return len(vals), types, vals


def _score_header_row(df_raw, scan_rows=15):
    """Score the first `scan_rows` rows of `df_raw` and return the best index.

    `df_raw` is a pandas DataFrame loaded with header=None.
    """
    if df_raw is None or df_raw.empty:
        return 0
    n_total_rows = len(df_raw)
    n_cols = df_raw.shape[1]
    if n_cols == 0:
        return 0

    scan_rows = min(scan_rows, n_total_rows)
    row_widths = [_row_signature(df_raw.iloc[i].tolist())[0] for i in range(n_total_rows)]
    max_width = max(row_widths) if row_widths else 0
    if max_width == 0:
        return 0

    tail_widths = [w for w in row_widths[3:] if w > 0]
    if tail_widths:
        mode_width = Counter(tail_widths).most_common(1)[0][0]
    else:
        mode_width = max_width

    expected_width = max(mode_width, int(max_width * 0.6))

    best_idx = 0
    best_score = -math.inf

    for idx in range(scan_rows):
        row_vals = df_raw.iloc[idx].tolist()
        n_filled, types, vals = _row_signature(row_vals)
        if n_filled == 0:
            continue

        fill_ratio = min(1.0, n_filled / expected_width) if expected_width else 0
        str_ratio = types['str'] / n_filled
        url_penalty = -0.5 if types['url'] > 0 else 0
        num_ratio = (types['num'] + types['date']) / n_filled

        normalized = [str(v).strip().lower() for v in vals]
        uniq_ratio = len(set(normalized)) / len(normalized) if normalized else 0

        avg_len = sum(len(str(v)) for v in vals) / len(vals)
        len_score = 1.0 if avg_len <= 12 else max(0.0, 1.0 - (avg_len - 12) / 30.0)

        kw_hits = 0
        for v in vals:
            if not isinstance(v, str):
                continue
            low = v.strip().lower()
            if low in HEADER_KEYWORDS:
                kw_hits += 1
                continue
            for kw in HEADER_KEYWORDS:
                if len(kw) >= 2 and kw in low:
                    kw_hits += 1
                    break
        kw_score = min(1.0, kw_hits / max(1, n_filled))

        followed_score = 0.0
        look = min(3, n_total_rows - idx - 1)
        if look > 0:
            wider_or_equal = 0
            more_mixed = 0
            for j in range(1, look + 1):
                nf, tt, _ = _row_signature(df_raw.iloc[idx + j].tolist())
                if nf >= max(1, n_filled - 1):
                    wider_or_equal += 1
                if (tt['num'] + tt['date'] + tt['url']) > types['num'] + types['date'] + types['url']:
                    more_mixed += 1
            followed_score = (wider_or_equal / look) * 0.5 + (more_mixed / look) * 0.5
        else:
            followed_score = -1.0

        sparse_penalty = -0.6 if n_filled < max(2, expected_width * 0.5) else 0.0

        score = (
            fill_ratio * 2.0 +
            str_ratio * 1.5 +
            uniq_ratio * 1.5 +
            len_score * 1.0 +
            kw_score * 1.5 +
            followed_score * 2.0 +
            url_penalty +
            sparse_penalty -
            num_ratio * 1.2
        )

        if score > best_score + 1e-9 or (abs(score - best_score) <= 1e-9 and idx > best_idx):
            best_score = score
            best_idx = idx

    return best_idx


def is_code_like_column_name(col_name):
    name = str(col_name).strip().lower()
    if not name or name.startswith("unnamed"):
        return False
    compact = re.sub(r"\s+", "", name)
    for keyword in URL_LIBRARY_CODE_KEYWORDS:
        key = keyword.lower().replace(" ", "")
        if key not in compact:
            continue
        if key == "id" and compact not in ("id", "商品id", "产品id") and not compact.endswith("id"):
            continue
        return True
    return False


def combo_option_column_name(option):
    return re.sub(r"\s+\([A-Z]+\)$", "", str(option)).strip()


def score_sku_column_name(col_name):
    name = str(col_name).strip().lower()
    if not name or name.startswith("unnamed"):
        return -1
    compact = re.sub(r"\s+", "", name)
    if any(keyword in compact for keyword in SKU_COLUMN_EXCLUDE_KEYWORDS):
        return -1
    for keyword in SKU_COLUMN_HIGH_PRIORITY_KEYWORDS:
        key = keyword.lower().replace(" ", "")
        if key in compact:
            return 200
    for keyword in SKU_COLUMN_MEDIUM_PRIORITY_KEYWORDS:
        key = keyword.lower().replace(" ", "")
        if key not in compact:
            continue
        if key == "id" and compact not in ("id", "商品id", "产品id") and not compact.endswith("id"):
            continue
        return 100
    return -1


def count_http_values(series, extra_hyperlinks=None):
    """Count cells in a column containing an HTTP/HTTPS URL (text or hyperlink)."""
    text_hits = 0
    sample = series.dropna().head(50)
    if not sample.empty:
        sample_text = sample.astype(str)
        if sample_text.str.contains("http", case=False, na=False, regex=False).any() or sample_text.str.strip().str.startswith("//").any():
            full_text = series.dropna().astype(str)
            text_hits = int(
                (
                    full_text.str.contains("http", case=False, na=False, regex=False)
                    | full_text.str.strip().str.startswith("//")
                ).sum()
            )
    if not extra_hyperlinks:
        return text_hits
    # Avoid double-counting rows that already contain URL text.
    extra_only = 0
    for row_idx, url in extra_hyperlinks.items():
        if not url:
            continue
        if 0 <= row_idx < len(series):
            if not _extract_http_url(series.iloc[row_idx]):
                extra_only += 1
    return text_hits + extra_only


def deduplicate_columns(columns, unnamed_label="Unnamed"):
    """Rename 'Unnamed: N' placeholders and make all column labels unique."""
    new_cols = []
    seen = {}
    for c in columns:
        text = str(c)
        base = unnamed_label if text.startswith("Unnamed") else text
        n = seen.get(base, 0)
        seen[base] = n + 1
        new_cols.append(base if n == 0 else f"{base}.{n}")
    return new_cols


def build_df_from_worksheet(ws, header_row=None):
    """Build (df, header_row, cell_hyperlinks) directly from an openpyxl worksheet in one pass."""
    raw_rows = []
    raw_hyperlinks = []
    for row_cells in ws.iter_rows(values_only=False):
        vals = [cell.value for cell in row_cells]
        links = {}
        for col_idx, cell in enumerate(row_cells):
            hl = getattr(cell, "hyperlink", None)
            target = getattr(hl, "target", None) if hl else None
            if target:
                extracted = _extract_http_url(target)
                if extracted:
                    links[col_idx] = extracted
        raw_rows.append(vals)
        raw_hyperlinks.append(links)

    # Strip completely empty trailing rows (keeps row indices aligned with Excel rows).
    while raw_rows and all(_is_blank(v) for v in raw_rows[-1]) and not raw_hyperlinks[-1]:
        raw_rows.pop()
        raw_hyperlinks.pop()

    if not raw_rows:
        return pd.DataFrame(), 0, {}

    max_cols = max((len(r) for r in raw_rows), default=0)
    if max_cols == 0:
        return pd.DataFrame(), 0, {}

    if header_row is None:
        sample_rows = [
            r + [None] * (max_cols - len(r))
            for r in raw_rows[:40]
        ]
        df_sample = pd.DataFrame(sample_rows)
        header_row = _score_header_row(df_sample)

    if header_row >= len(raw_rows):
        header_row = 0

    header_cells = raw_rows[header_row]
    col_names = []
    for idx in range(max_cols):
        val = header_cells[idx] if idx < len(header_cells) else None
        if _is_blank(val):
            col_names.append(f"Unnamed: {idx}")
        else:
            col_names.append(str(val).strip())

    data_rows = []
    cell_hyperlinks = {}
    for df_row_idx, raw_idx in enumerate(range(header_row + 1, len(raw_rows))):
        row = raw_rows[raw_idx]
        if len(row) < max_cols:
            row = row + [None] * (max_cols - len(row))
        data_rows.append(row)
        for col_idx, url in raw_hyperlinks[raw_idx].items():
            cell_hyperlinks[(df_row_idx, col_idx)] = url

    df = pd.DataFrame(data_rows, columns=col_names)
    return df, header_row, cell_hyperlinks


def find_robust_header(file_path, sheet_name=0, ws=None):
    """Locate the header row in an Excel sheet (reuses `ws` if provided)."""
    try:
        if ws is not None:
            sample_rows = list(ws.iter_rows(max_row=40, values_only=True))
            if not sample_rows:
                return 0
            return _score_header_row(pd.DataFrame(sample_rows))
        if os.path.splitext(file_path)[1].lower() == '.csv':
            return 0
        df_raw = pd.read_excel(file_path, header=None, nrows=40, sheet_name=sheet_name)
        return _score_header_row(df_raw)
    except Exception:
        return 0


def read_csv_with_fallback(path):
    last_err = None
    for encoding in ('utf-8-sig', 'utf-8', 'gb18030', 'gbk'):
        try:
            return pd.read_csv(path, encoding=encoding, on_bad_lines='skip')
        except Exception as exc:
            last_err = exc
    raise last_err


def load_table_file(file_path, sheet_name=None):
    """Load an Excel/CSV/HTML file into a LoadedTable (single-pass for .xlsx)."""
    ext = os.path.splitext(file_path)[1].lower()
    result = LoadedTable()

    if ext == '.xlsx':
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            result.wb = wb
            result.sheet_names = list(wb.sheetnames)
            if sheet_name and sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
            else:
                ws = wb.active
            result.ws = ws
            result.selected_sheet = ws.title
            df, header_row, cell_hyperlinks = build_df_from_worksheet(ws)
            result.df = df
            result.header_row = header_row
            result.cell_hyperlinks = cell_hyperlinks
            return result
        except Exception:
            # Fall back to pandas read_excel if openpyxl direct path fails
            if result.wb is not None:
                try:
                    result.wb.close()
                except Exception:
                    pass
                result.wb = None
                result.ws = None

    if ext == '.csv':
        result.df = read_csv_with_fallback(file_path)
        return result

    if ext == '.html':
        result.df = pd.read_html(file_path)[0]
        return result

    # .xls or openpyxl-fallback .xlsx
    selected = sheet_name if sheet_name is not None else 0
    if ext == '.xls':
        try:
            xl = pd.ExcelFile(file_path)
            result.sheet_names = list(xl.sheet_names)
            if sheet_name and sheet_name in result.sheet_names:
                selected = sheet_name
            elif result.sheet_names:
                selected = result.sheet_names[0]
            result.selected_sheet = selected
        except Exception:
            pass

    header_row = find_robust_header(file_path, sheet_name=selected)
    result.header_row = header_row
    result.df = pd.read_excel(file_path, header=header_row, sheet_name=selected)
    return result


def load_sheet_from_workbook(wb, file_path, sheet_name):
    """Switch sheets without re-opening `.xlsx` from disk when `wb` is loaded."""
    result = LoadedTable(wb=wb, selected_sheet=sheet_name)
    if wb is not None and sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        result.ws = ws
        result.sheet_names = list(wb.sheetnames)
        df, header_row, cell_hyperlinks = build_df_from_worksheet(ws)
        result.df = df
        result.header_row = header_row
        result.cell_hyperlinks = cell_hyperlinks
        return result

    # Fallback for .xls or non-openpyxl workbook
    header_row = find_robust_header(file_path, sheet_name=sheet_name)
    result.header_row = header_row
    result.df = pd.read_excel(file_path, header=header_row, sheet_name=sheet_name)
    return result


def detect_url_library_mapping_columns(df):
    """Return (code_col_indices, url_col_idx) for importing a URL library table."""
    if df is None or df.empty:
        return [], None

    url_counts = {}
    for i in range(len(df.columns)):
        count = count_http_values(df.iloc[:, i])
        if count > 0:
            url_counts[i] = count
    if not url_counts:
        return [], None
    url_col_idx = max(url_counts, key=url_counts.get)

    code_col_indices = []
    fallback_code_idx = None
    best_score = -1
    for i, col_name in enumerate(df.columns):
        if i == url_col_idx:
            continue
        series = df.iloc[:, i]
        nonblank_count = int(series.dropna().astype(str).str.strip().ne('').sum())
        if nonblank_count == 0:
            continue
        score = nonblank_count
        if is_code_like_column_name(col_name):
            score += 100000
            code_col_indices.append(i)
        if count_http_values(series) > 0:
            score -= 100000
        if score > best_score:
            best_score = score
            fallback_code_idx = i

    if not code_col_indices and fallback_code_idx is not None:
        code_col_indices = [fallback_code_idx]

    return code_col_indices, url_col_idx
