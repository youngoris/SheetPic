"""CSV failure report exporter (UTF-8-SIG for seamless Excel Chinese display)."""
import csv


def export_failures_csv(path, failures, translations):
    """Export ExtractFailure / EmbedFailure records to a UTF-8-SIG CSV file."""
    headers = [
        translations.get('csv_col_row', 'Excel Row'),
        translations.get('csv_col_sku', 'SKU/Filename'),
        translations.get('csv_col_url', 'Image URL'),
        translations.get('csv_col_reason', 'Error Reason'),
    ]
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        for item in failures:
            row_num = getattr(item, 'excel_row', None)
            if row_num is None:
                row_num = getattr(item, 'row_num', '')
            code = getattr(item, 'code', None)
            if code is None:
                code = getattr(item, 'filename_base', '')
            url = getattr(item, 'url', '') or ''
            reason = getattr(item, 'reason', '') or ''
            writer.writerow([row_num, code, url, reason])
    return len(failures)
