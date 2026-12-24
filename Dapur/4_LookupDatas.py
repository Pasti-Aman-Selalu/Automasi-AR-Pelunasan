import configparser
import glob
import os
import re
import warnings
from datetime import date, datetime
import numpy as np
import openpyxl
import pandas as pd

CONFIG_FILE = "config.conf"
REF_FILE = "Piutang_clean_temp.xlsx"
REF_SHEET = "Data Bersih"
OUTPUT_COL_INDEX = 10
OUTPUT_COL_HEADER = "Cek"

BULAN_MAP = {
    "jan": 1,
    "januari": 1,
    "january": 1,
    "feb": 2,
    "peb": 2,
    "februari": 2,
    "pebruari": 2,
    "february": 2,
    "mar": 3,
    "maret": 3,
    "march": 3,
    "apr": 4,
    "april": 4,
    "mei": 5,
    "may": 5,
    "jun": 6,
    "juni": 6,
    "june": 6,
    "jul": 7,
    "juli": 7,
    "july": 7,
    "agu": 8,
    "ags": 8,
    "agt": 8,
    "aug": 8,
    "agustus": 8,
    "august": 8,
    "sep": 9,
    "sept": 9,
    "september": 9,
    "okt": 10,
    "oct": 10,
    "oktober": 10,
    "october": 10,
    "nop": 11,
    "nov": 11,
    "nopember": 11,
    "november": 11,
    "des": 12,
    "dec": 12,
    "desember": 12,
    "december": 12,
}

BULAN_ENG = {
    1: "Jan",
    2: "Feb",
    3: "Mar",
    4: "Apr",
    5: "May",
    6: "Jun",
    7: "Jul",
    8: "Aug",
    9: "Sep",
    10: "Oct",
    11: "Nov",
    12: "Dec",
}


def baca_excel_aman(file_path, sheet_name=0):
    try:
        return pd.read_excel(file_path, sheet_name=sheet_name, engine="calamine")
    except Exception:
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore")
            return pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")


def baca_referensi_piutang(ref_path):
    try:
        return baca_excel_aman(ref_path, sheet_name=REF_SHEET)
    except Exception:
        return baca_excel_aman(ref_path, sheet_name=0)


def normalize_header(text):
    if text is None:
        return ""
    return " ".join(str(text).split()).lower()


def normalize_no_faktur(val):
    if val is None or (isinstance(val, (float, np.floating)) and pd.isna(val)):
        return ""
    s = re.sub(r"\s+", "", str(val).strip().lstrip("'")).upper()
    if s in ("", "NAN", "NONE", "NAT"):
        return ""
    return s


def strip_faktur_prefix(no_faktur_norm):
    if not no_faktur_norm:
        return ""
    return re.sub(r"^(?:INV/)?FPAS/", "", no_faktur_norm)


def parse_tanggal_key(val):
    if val is None or (isinstance(val, (float, np.floating)) and pd.isna(val)):
        return None
    if isinstance(val, (pd.Timestamp, datetime, date)):
        return (val.year, val.month, val.day)
    if isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
        if 1 <= float(val) <= 100000:
            try:
                dt = pd.to_datetime(float(val), unit="D", origin="1899-12-30")
                return (dt.year, dt.month, dt.day)
            except Exception:
                return None
    val_str = str(val).strip()
    if val_str.lower() in ("", "nan", "none", "nat", "-"):
        return None
    normalized = re.sub(
        r"[A-Za-z]+",
        lambda m: BULAN_ENG.get(BULAN_MAP.get(m.group(0).lower(), 0), m.group(0)),
        val_str,
    )
    normalized = re.sub(r"([A-Za-z])\.", r"\1", normalized)
    normalized = re.sub(r"\s+", " ", normalized).strip()
    iso_match = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s.*)?$", normalized)
    try:
        if iso_match:
            dt = pd.to_datetime(
                f"{iso_match.group(1)}-{iso_match.group(2)}-{iso_match.group(3)}",
                format="%Y-%m-%d",
            )
        else:
            dt = pd.to_datetime(normalized, dayfirst=True)
        if pd.isna(dt):
            return None
        return (dt.year, dt.month, dt.day)
    except Exception:
        return ("RAW", val_str.lower())


def parse_nominal(val):
    if val is None or isinstance(val, bool):
        return 0.0
    if isinstance(val, (int, float, np.integer, np.floating)):
        if pd.isna(val):
            return 0.0
        return float(val)
    s = str(val).strip().lstrip("'")
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return 0.0
    match = re.search(r"-?\d[\d.,]*", s)
    if not match:
        return 0.0
    num = match.group(0)
    neg = num.startswith("-")
    if neg:
        num = num[1:]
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
        result = float(num)
        return -result if neg else result
    except ValueError:
        return 0.0


def format_numeric_output(val):
    rounded = round(float(val), 2)
    if rounded.is_integer():
        return int(rounded)
    return rounded


def find_df_column(df, target_name):
    target_norm = normalize_header(target_name)
    for col in df.columns:
        if normalize_header(col) == target_norm:
            return col
    return None


def find_sheet_col_index(sheet, target_name):
    target_norm = normalize_header(target_name)
    for col_idx, cell in enumerate(sheet[1], start=1):
        if normalize_header(cell.value) == target_norm:
            return col_idx
    return None


def build_piutang_lookup(ref_path):
    df_ref = baca_referensi_piutang(ref_path)
    required = ["No. Faktur", "Tgl Faktur", "Nilai Faktur", "Sisa Piutang"]
    col_map = {}
    missing = []
    for name in required:
        found = find_df_column(df_ref, name)
        if found is None:
            missing.append(name)
        else:
            col_map[name] = found
    if missing:
        raise KeyError(f"--> Kolom tidak ditemukan di {ref_path}: {', '.join(missing)}")

    exact_lookup = {}
    stripped_lookup = {}

    for _, row in df_ref.iterrows():
        no_norm = normalize_no_faktur(row[col_map["No. Faktur"]])
        if not no_norm:
            continue
        tgl_key = parse_tanggal_key(row[col_map["Tgl Faktur"]])
        nilai_key = round(parse_nominal(row[col_map["Nilai Faktur"]]), 2)
        sisa_val = parse_nominal(row[col_map["Sisa Piutang"]])

        exact_lookup[(no_norm, tgl_key, nilai_key)] = sisa_val
        no_stripped = strip_faktur_prefix(no_norm)
        stripped_lookup[(no_stripped, tgl_key, nilai_key)] = sisa_val

    return exact_lookup, stripped_lookup, len(df_ref)


def get_target_files(config):
    sheet_name = ""
    if config.has_section("SS"):
        raw_sn = config.get("SS", "url-sn", fallback="")
        sheet_name = str(raw_sn).strip().strip('"').strip("'")
    if sheet_name:
        safe_name = re.sub(r'[\\/*?:"<>|]+', "_", sheet_name).strip()
        return [f"Hasil_Ekstrak_Rincian_{safe_name}_temp.xlsx"]
    if os.path.exists("Hasil_Ekstrak_Rincian_temp.xlsx"):
        return ["Hasil_Ekstrak_Rincian_temp.xlsx"]
    return sorted(glob.glob("Hasil_Ekstrak_Rincian_*_temp.xlsx"))


def proses_file_rincian(file_utama, exact_lookup, stripped_lookup):
    if not os.path.exists(file_utama):
        print(f"--> Lewati, file utama '{file_utama}' tidak ditemukan!")
        return

    print(f"--> Memproses file: {file_utama}")
    wb = openpyxl.load_workbook(file_utama)
    try:
        ws = wb.active
        col_no = find_sheet_col_index(ws, "No. Faktur")
        col_tgl = find_sheet_col_index(ws, "Tgl Faktur")
        col_nilai = find_sheet_col_index(ws, "Nilai Faktur")

        missing = []
        if col_no is None:
            missing.append("No. Faktur")
        if col_tgl is None:
            missing.append("Tgl Faktur")
        if col_nilai is None:
            missing.append("Nilai Faktur")
        if missing:
            print(f"--> Error: Kolom tidak ditemukan di {file_utama}: {', '.join(missing)}")
            return

        ws.cell(row=1, column=OUTPUT_COL_INDEX, value=OUTPUT_COL_HEADER)

        count_lunas = 0
        count_aktif = 0
        count_lewati = 0

        for row_idx in range(2, ws.max_row + 1):
            raw_no = ws.cell(row=row_idx, column=col_no).value
            raw_tgl = ws.cell(row=row_idx, column=col_tgl).value
            raw_nilai = ws.cell(row=row_idx, column=col_nilai).value

            no_norm = normalize_no_faktur(raw_no)
            tgl_key = parse_tanggal_key(raw_tgl)
            nilai_key = round(parse_nominal(raw_nilai), 2)

            target_cell = ws.cell(row=row_idx, column=OUTPUT_COL_INDEX)

            if not no_norm and tgl_key is None and nilai_key == 0.0:
                target_cell.value = None
                count_lewati += 1
                continue

            key_exact = (no_norm, tgl_key, nilai_key)
            key_stripped = (strip_faktur_prefix(no_norm), tgl_key, nilai_key)

            if key_exact in exact_lookup:
                sisa_val = format_numeric_output(exact_lookup[key_exact])
                target_cell.value = sisa_val
                target_cell.number_format = "#,##0" if isinstance(sisa_val, int) else "#,##0.00"
                count_aktif += 1
            elif key_stripped in stripped_lookup:
                sisa_val = format_numeric_output(stripped_lookup[key_stripped])
                target_cell.value = sisa_val
                target_cell.number_format = "#,##0" if isinstance(sisa_val, int) else "#,##0.00"
                count_aktif += 1
            else:
                target_cell.value = "Lunas"
                target_cell.number_format = "@"
                count_lunas += 1

        ws.column_dimensions["J"].width = max(ws.column_dimensions["J"].width or 0, 16)
        wb.save(file_utama)
        print(f"--> Berhasil! {file_utama} diperbarui | Sisa Piutang: {count_aktif} | Lunas: {count_lunas} | Kosong: {count_lewati}")
    finally:
        wb.close()


def main():
    if not os.path.exists(REF_FILE):
        print(f"--> Error: file referensi '{REF_FILE}' tidak ditemukan!")
        return

    config = configparser.ConfigParser(interpolation=None)
    if os.path.exists(CONFIG_FILE):
        config.read(CONFIG_FILE, encoding="utf-8")
    else:
        print(f"--> Peringatan: '{CONFIG_FILE}' tidak ditemukan, mencari file Hasil_Ekstrak_Rincian_*_temp.xlsx")

    target_files = get_target_files(config)
    if not target_files:
        print("--> Lewati, tidak ada file Hasil_Ekstrak_Rincian_*_temp.xlsx yang ditemukan.")
        return

    print(f"--> Membaca file referensi: {REF_FILE}")
    try:
        exact_lookup, stripped_lookup, total_rows = build_piutang_lookup(REF_FILE)
    except Exception as e:
        print(f"--> Error membaca referensi: {e}")
        return

    print(f"--> Referensi dimuat: {total_rows} baris data aktif.")

    for file_utama in target_files:
        proses_file_rincian(file_utama, exact_lookup, stripped_lookup)

    print("--> Semua proses pengolahan selesai.")


if __name__ == "__main__":
    main()