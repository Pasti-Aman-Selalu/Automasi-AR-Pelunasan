import configparser
import glob
import os
import re
import xlwings as xw


def load_config(config_path="config.conf"):
    config = configparser.ConfigParser(interpolation=None)
    if not os.path.exists(config_path):
        raise FileNotFoundError(f"--> File '{config_path}' tidak ditemukan!")
    config.read(config_path, encoding="utf-8")
    if not config.has_section("WINGS"):
        raise KeyError("--> Section [WINGS] tidak ditemukan di config.conf!")
    return config["WINGS"]


def normalize_text(value):
    if value is None:
        return ""
    return " ".join(str(value).split()).lower()


def parse_header_list(raw_value):
    if not raw_value:
        return []
    parts = re.split(r"[,;\r\n|]+", str(raw_value))
    seen = set()
    result = []
    for part in parts:
        cleaned = " ".join(part.split())
        key = cleaned.lower()
        if cleaned and key not in seen:
            seen.add(key)
            result.append(cleaned)
    return result


def is_cell_empty(value):
    if value is None:
        return True
    if isinstance(value, str):
        return value.strip() == ""
    return False


def get_last_header_column(ws):
    last_possible_col = ws.cells.last_cell.column
    last_col = ws.cells(1, last_possible_col).end("left").column
    if last_col == 1 and is_cell_empty(ws.cells(1, 1).value):
        return 1
    return last_col


def find_header_columns(ws, target_headers, max_col):
    header_row = ws.range((1, 1), (1, max_col)).value
    if max_col == 1:
        header_row = [header_row]
    elif header_row is None:
        header_row = []
    header_map = {}
    for idx, cell_value in enumerate(header_row, start=1):
        key = normalize_text(cell_value)
        if key and key not in header_map:
            header_map[key] = idx
    found_cols = []
    missing_headers = []
    for target in target_headers:
        key = normalize_text(target)
        if key in header_map:
            col_idx = header_map[key]
            if col_idx not in found_cols:
                found_cols.append(col_idx)
        else:
            missing_headers.append(target)
    return found_cols, missing_headers


def find_data_last_row(ws, stop_markers=("noted", "note:", "catatan")):
    last_possible_row = ws.cells.last_cell.row
    end_a = ws.range((last_possible_row, 1)).end("up").row
    if end_a <= 1:
        return 1
    col_a_values = ws.range((2, 1), (end_a, 1)).value
    if end_a == 2:
        col_a_values = [col_a_values]
    elif col_a_values is None:
        col_a_values = []
    effective_end = 1
    for offset, val in enumerate(col_a_values):
        row_num = offset + 2
        val_norm = normalize_text(val)
        if val_norm and any(val_norm.startswith(marker) for marker in stop_markers):
            break
        if not is_cell_empty(val):
            effective_end = row_num
    return effective_end


def read_rows_2d(ws, start_row, end_row, max_col):
    if end_row < start_row:
        return []
    values = ws.range((start_row, 1), (end_row, max_col)).value
    if start_row == end_row:
        if max_col == 1:
            return [[values]]
        return [list(values)] if isinstance(values, (list, tuple)) else [[values]]
    if max_col == 1:
        return [[v] for v in values]
    return [list(row) for row in values]


def group_consecutive_rows(row_numbers):
    if not row_numbers:
        return []
    sorted_rows = sorted(set(row_numbers))
    groups = []
    start = sorted_rows[0]
    end = sorted_rows[0]
    for r in sorted_rows[1:]:
        if r == end + 1:
            end = r
        else:
            groups.append((start, end))
            start = r
            end = r
    groups.append((start, end))
    return groups


def delete_non_matching_rows(ws, last_row, max_col, filter_cols):
    rows_data = read_rows_2d(ws, 2, last_row, max_col)
    rows_to_delete = []
    for offset, row_vals in enumerate(rows_data):
        row_num = offset + 2
        row_is_blank = all(is_cell_empty(v) for v in row_vals)
        all_targets_empty = all(
            is_cell_empty(row_vals[col_idx - 1]) if col_idx - 1 < len(row_vals) else True
            for col_idx in filter_cols
        )
        if row_is_blank or not all_targets_empty:
            rows_to_delete.append(row_num)
    for start_row, end_row in reversed(group_consecutive_rows(rows_to_delete)):
        ws.range(f"{start_row}:{end_row}").api.Delete()
    kept_count = len(rows_data) - len(rows_to_delete)
    return kept_count, len(rows_to_delete)


def apply_and_autofilter(ws, last_row, max_col, filter_cols):
    data_range = ws.range((1, 1), (last_row, max_col))
    for col_idx in filter_cols:
        data_range.api.AutoFilter(Field=col_idx, Criteria1="=")


def process_data():
    wings_config = load_config()
    del_range = wings_config.get("del", "").strip()
    hid_range = wings_config.get("hid", "").strip()
    file_pattern = wings_config.get("pattern", "ORDER Pending*.xlsx").strip()
    filter_mode = wings_config.get("filter-mode", "autofilter").strip().lower()
    raw_filter_headers = wings_config.get("auto-filter", "")
    filter_headers = parse_header_list(raw_filter_headers)
    if filter_mode not in ("autofilter", "delete"):
        raise ValueError(f"--> filter-mode tidak valid: '{filter_mode}'. Gunakan 'autofilter' atau 'delete'.")
    file_paths = glob.glob(file_pattern)
    if not file_paths:
        print(f"--> Tidak ada file yang cocok dengan pola: {file_pattern}")
        return
    app = xw.App(visible=True, add_book=False)
    app.display_alerts = False
    try:
        for file_path in file_paths:
            print(f"--> Memproses {file_path}")
            abs_path = os.path.abspath(file_path)
            wb = app.books.open(abs_path)
            try:
                ws = wb.sheets[0]
                ws.api.AutoFilterMode = False
                if del_range:
                    ws.range(del_range).api.Delete()
                if hid_range:
                    ws.range(hid_range).api.EntireColumn.Hidden = True
                ws.range("C:C").column_width = 30
                max_col = get_last_header_column(ws)
                last_row = find_data_last_row(ws)
                if not filter_headers:
                    print("--> Peringatan: 'auto-filter' kosong di config.conf. Filter dilewati.")
                else:
                    filter_cols, missing_headers = find_header_columns(ws, filter_headers, max_col)
                    if missing_headers:
                        print(f"--> Error: Header tidak ditemukan di {file_path}: {', '.join(missing_headers)}")
                        print("--> Filter dilewati untuk file ini agar tidak salah kolom.")
                    elif last_row >= 2:
                        if filter_mode == "delete":
                            kept, removed = delete_non_matching_rows(ws, last_row, max_col, filter_cols)
                            print(f"--> Mode delete: {kept} baris dipertahankan, {removed} baris dihapus.")
                        else:
                            apply_and_autofilter(ws, last_row, max_col, filter_cols)
                            print(f"--> Mode autofilter AND aktif pada kolom: {', '.join(filter_headers)} (baris 1:{last_row})")
                    else:
                        print("--> Tidak ada baris data untuk difilter.")
                wb.save()
            finally:
                wb.close()
    finally:
        app.quit()


if __name__ == "__main__":
    process_data()
    print("--> Selesai")