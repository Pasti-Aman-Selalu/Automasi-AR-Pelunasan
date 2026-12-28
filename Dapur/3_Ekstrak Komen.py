import configparser
import glob
import os
import re
from datetime import date, datetime
import openpyxl
import pandas as pd

CONFIG_FILE = "config.conf"
FILE_PATTERN = "ORDER Pending*_temp.xlsx"

MARKER_RINCIAN = re.compile(r"DAFTAR\s+RINCIAN\s+FAKTUR\s+AKTIF", re.IGNORECASE)
PATTERN_FAKTUR = re.compile(
    r"^\s*(?P<no_faktur>[A-Za-z0-9][A-Za-z0-9/._-]*)\s+"
    r"(?P<tgl_faktur>\d{1,2}(?:[\s/-]+[A-Za-z]+\.?[\s/-]+|[\s/-]+\d{1,2}[\s/-]+)\d{2,4})\s+"
    r"(?P<nilai_faktur>\d[\d.,]*)",
    re.IGNORECASE,
)
PATTERN_TANGGAL = re.compile(
    r"^\s*(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{4}[/-]\d{1,2}[/-]\d{1,2}|\d{1,2}\s+[A-Za-z]{3,9}\.?\s+\d{2,4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?(?:\s|$)",
    re.IGNORECASE,
)


def normalize_header(text):
    if text is None:
        return ""
    return " ".join(str(text).split()).lower()


def parse_nominal(val):
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().lstrip("'")
    if not s:
        return 0.0
    s = s.splitlines()[0].strip()
    match = re.search(r"\d[\d.,]*", s)
    if not match:
        return 0.0
    num = match.group(0)
    if "." in num and "," in num:
        if num.rfind(",") > num.rfind("."):
            num = num.replace(".", "").replace(",", ".")
        else:
            num = num.replace(",", "")
    elif "," in num:
        if len(num) - num.rfind(",") <= 3:
            num = num.replace(",", ".")
        else:
            num = num.replace(",", "")
    elif "." in num:
        if num.count(".") > 1 or (len(num) - num.rfind(".") == 4):
            num = num.replace(".", "")
    try:
        return float(num)
    except ValueError:
        return 0.0


def is_valid_timestamp(val):
    if val is None or isinstance(val, bool):
        return False
    if isinstance(val, (datetime, date)):
        return True
    raw = str(val).strip()
    if not raw or raw.lower() in ("none", "nan"):
        return False
    return bool(PATTERN_TANGGAL.match(raw))


def get_header_map(sheet):
    header_map = {}
    for col_idx, cell in enumerate(sheet[1]):
        key = normalize_header(cell.value)
        if key and key not in header_map:
            header_map[key] = col_idx
    return header_map


def find_column_index(header_map, candidates, default_idx, label):
    for candidate in candidates:
        key = normalize_header(candidate)
        if key in header_map:
            return header_map[key]
    print(f"--> Peringatan: Header '{label}' tidak ditemukan di baris 1. Menggunakan indeks default ({default_idx}).")
    return default_idx


def get_cell(row, col_idx):
    if col_idx is None or col_idx < 0 or col_idx >= len(row):
        return None
    return row[col_idx]


def get_cell_text(row, col_idx):
    cell = get_cell(row, col_idx)
    if cell is None or cell.value is None:
        return ""
    return str(cell.value).strip()


def extract_section_rincian(text):
    if not text:
        return ""
    match = MARKER_RINCIAN.search(text)
    if not match:
        return ""
    after_marker = text[match.end():]
    started = False
    section_lines = []
    for line in after_marker.splitlines():
        stripped = line.strip()
        if not started:
            if not stripped or re.fullmatch(r"[=\-_*]+", stripped):
                continue
            started = True
        elif re.fullmatch(r"[=\-_*]{5,}", stripped):
            break
        section_lines.append(line)
    return "\n".join(section_lines)


def parse_rincian_faktur(text):
    section = extract_section_rincian(text)
    if not section:
        return []
    results = []
    for line in section.splitlines():
        match = PATTERN_FAKTUR.match(line)
        if match:
            nilai = parse_nominal(match.group("nilai_faktur"))
            results.append((
                match.group("no_faktur").strip(),
                " ".join(match.group("tgl_faktur").split()),
                nilai,
            ))
    return results


def select_sheet(wb, sheet_name):
    if not sheet_name:
        return wb.active
    if sheet_name in wb.sheetnames:
        return wb[sheet_name]
    target_lower = sheet_name.strip().lower()
    for name in wb.sheetnames:
        if name.strip().lower() == target_lower:
            return wb[name]
    print(f"--> Peringatan: Sheet '{sheet_name}' tidak ditemukan, menggunakan sheet aktif '{wb.active.title}'.")
    return wb.active


def build_output_filename(sheet_name):
    if not sheet_name:
        return "Hasil_Ekstrak_Rincian_temp.xlsx"
    safe_name = re.sub(r'[\\/*?:"<>|]+', "_", sheet_name).strip()
    return f"Hasil_Ekstrak_Rincian_{safe_name}_temp.xlsx"


def ekstrak_data_order(file_pattern, sheet_name, target_header_name, output_file):
    label = sheet_name or "ORDER Pending"
    print(f"--> Memproses ekstraksi data: {label}")
    files = glob.glob(file_pattern)
    if not files:
        print(f"--> Lewati: file Excel dengan pola '{file_pattern}' tidak ditemukan.")
        return

    file_path = max(files, key=os.path.getmtime)
    print(f"--> Membuka file: {file_path}")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    try:
        sheet = select_sheet(wb, sheet_name)
        header_map = get_header_map(sheet)

        col_tgl = find_column_index(header_map, ["Timestamp"], 0, "Timestamp")
        col_nama = find_column_index(header_map, ["Nama Sales"], 1, "Nama Sales")
        col_toko = find_column_index(header_map, ["Nama dan Kota Customer"], 2, "Nama dan Kota Customer")
        col_target = find_column_index(header_map, [target_header_name], 8, target_header_name)
        col_ket = find_column_index(header_map, ["Keterangan dari SPV", "Keterangan"], 10, "Keterangan dari SPV")

        total_col_label = target_header_name or "Nominal Nota Belum Lunas"
        extracted_data = []
        tgl_formats = []
        skipped_count = 0

        for row in sheet.iter_rows(min_row=2):
            row_idx = row[0].row
            if sheet.row_dimensions[row_idx].hidden:
                continue

            cell_tgl = get_cell(row, col_tgl)
            tgl_raw = cell_tgl.value if cell_tgl is not None else None
            tgl_text = str(tgl_raw).strip() if tgl_raw is not None else ""
            nama = get_cell_text(row, col_nama)
            toko = get_cell_text(row, col_toko)
            keterangan = get_cell_text(row, col_ket)

            if not is_valid_timestamp(tgl_raw) or not nama or not toko:
                if tgl_text or nama or toko:
                    skipped_count += 1
                continue

            tgl_format = (
                cell_tgl.number_format
                if cell_tgl is not None and cell_tgl.number_format and cell_tgl.number_format != "General"
                else None
            )
            cell_target = get_cell(row, col_target)
            total_nominal = parse_nominal(cell_target.value) if cell_target is not None else 0.0

            rincian_text = ""
            if cell_target is not None:
                if cell_target.comment is not None and cell_target.comment.text:
                    rincian_text += str(cell_target.comment.text) + "\n"
                if isinstance(cell_target.value, str):
                    rincian_text += cell_target.value

            matches = parse_rincian_faktur(rincian_text)
            if matches:
                for no_faktur, tgl_faktur, nilai_faktur in matches:
                    extracted_data.append({
                        "Tgl Input": tgl_raw,
                        "Nama": nama,
                        "Toko": toko,
                        total_col_label: total_nominal,
                        "No. Faktur": no_faktur,
                        "Tgl Faktur": tgl_faktur,
                        "Nilai Faktur": nilai_faktur,
                        "Status": "OK" if nilai_faktur > 0 else "Check Format Angka",
                        "Keterangan": keterangan,
                    })
                    tgl_formats.append(tgl_format)
            else:
                extracted_data.append({
                    "Tgl Input": tgl_raw,
                    "Nama": nama,
                    "Toko": toko,
                    total_col_label: total_nominal,
                    "No. Faktur": "",
                    "Tgl Faktur": "",
                    "Nilai Faktur": 0.0,
                    "Status": "Tidak Ada Rincian",
                    "Keterangan": keterangan,
                })
                tgl_formats.append(tgl_format)
    finally:
        wb.close()

    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        pd.DataFrame(extracted_data).to_excel(writer, index=False)
        if writer.sheets:
            ws_out = next(iter(writer.sheets.values()))
            for out_row_idx, fmt in enumerate(tgl_formats, start=2):
                if fmt:
                    ws_out.cell(row=out_row_idx, column=1).number_format = fmt

    if skipped_count:
        print(f"--> {skipped_count} baris non-data atau tidak sesuai dilewati.")
    print(f"--> Berhasil! {len(extracted_data)} baris data {label} disimpan ke: {output_file}")


def main():
    if not os.path.exists(CONFIG_FILE):
        print(f"--> Error: file '{CONFIG_FILE}' tidak ditemukan!")
        return

    config = configparser.ConfigParser(interpolation=None)
    config.read(CONFIG_FILE, encoding="utf-8")

    if not config.has_section("SS"):
        print("--> Peringatan: section [SS] tidak ditemukan di config.conf!")
        return

    url = config.get("SS", "url", fallback="").strip()
    if not url:
        print("--> Lewati: 'url' di config.conf kosong. Proses ekstraksi dilewati.")
        return

    sheet_name = config.get("SS", "url-sn", fallback="").strip()
    target_col = config.get("SS", "wback-col", fallback="Nominal Nota Belum Lunas").strip()
    if not target_col:
        target_col = "Nominal Nota Belum Lunas"

    output_file = build_output_filename(sheet_name)
    ekstrak_data_order(
        file_pattern=FILE_PATTERN,
        sheet_name=sheet_name,
        target_header_name=target_col,
        output_file=output_file,
    )
    print("--> Seluruh proses ekstraksi selesai.")


if __name__ == "__main__":
    main()
