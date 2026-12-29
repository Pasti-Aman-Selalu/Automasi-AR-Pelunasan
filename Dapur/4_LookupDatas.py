import configparser
import glob
import math
import os
import re
import sys
import warnings
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from numbers import Integral, Real
import numpy as np
import openpyxl
import pandas as pd
from openpyxl.utils import get_column_letter

CONFIG_FILE = "config.conf"
REF_FILE = "Piutang_clean_temp.xlsx"
REF_SHEET = "Data Bersih"
OUTPUT_COL_INDEX = 10
OUTPUT_COL_HEADER = "Cek"
ORIGIN_FAKTUR_COL_INDEX = 11
ORIGIN_FAKTUR_COL_HEADER = "Origin Faktur"
ORIGIN_SISA_COL_INDEX = 12
ORIGIN_SISA_COL_HEADER = "Origin Sisa"
ORIGIN_UMUR_JT_COL_HEADER = "Origin Umur JT"
TOLERANSI_RUPIAH = Decimal("0.01")
ANGGAP_TIDAK_DITEMUKAN_LUNAS = True
EXCEL_EPOCH = datetime(1899, 12, 30)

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

PATTERN_ISO_DATE = re.compile(
    r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.(\d+))?)?$"
)
PATTERN_SLASH_DATE = re.compile(
    r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.(\d+))?)?$"
)
PATTERN_TEXT_DATE = re.compile(r"^(\d{1,2})[\s/-]+([A-Za-z]+)\.?[\s/-]+(\d{2,4})(?:\s.*)?$")


def clean_invisible(text):
    return re.sub(r"[\u200b-\u200d\ufeff]", "", str(text).replace("\xa0", " "))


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
    return " ".join(clean_invisible(text).split()).lower()


def normalize_no_faktur(val):
    if val is None or isinstance(val, bool):
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = re.sub(r"\s+", "", clean_invisible(val).strip().lstrip("'")).upper()
    if s in ("", "NAN", "NONE", "NAT"):
        return ""
    return s


def strip_faktur_prefix(no_faktur_norm):
    if not no_faktur_norm:
        return ""
    return re.sub(r"^(?:INV/)?FPAS/", "", no_faktur_norm)


def round_datetime_to_second(dt):
    base = datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)
    ns = dt.microsecond * 1000 + getattr(dt, "nanosecond", 0)
    if ns >= 500_000_000:
        base += timedelta(seconds=1)
    return base


def parse_tanggal_key(val):
    if val is None or isinstance(val, bool):
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(val, datetime):
        dt = round_datetime_to_second(val)
        return (dt.year, dt.month, dt.day)
    if isinstance(val, date):
        return (val.year, val.month, val.day)
    if isinstance(val, Real):
        fval = float(val)
        if not math.isnan(fval) and not math.isinf(fval) and 1 <= fval <= 100000:
            dt = EXCEL_EPOCH + timedelta(seconds=round(fval * 86400))
            return (dt.year, dt.month, dt.day)
        return None

    val_str = clean_invisible(val).strip()
    if val_str.lower() in ("", "nan", "none", "nat", "-"):
        return None

    m_iso = PATTERN_ISO_DATE.fullmatch(val_str)
    if m_iso:
        try:
            dt = datetime(
                int(m_iso.group(1)),
                int(m_iso.group(2)),
                int(m_iso.group(3)),
                int(m_iso.group(4) or 0),
                int(m_iso.group(5) or 0),
                int(m_iso.group(6) or 0),
            )
            frac = float("0." + m_iso.group(7)) if m_iso.group(7) else 0.0
            if frac >= 0.5:
                dt += timedelta(seconds=1)
            return (dt.year, dt.month, dt.day)
        except ValueError:
            return ("RAW", val_str.lower())

    m_text = PATTERN_TEXT_DATE.match(val_str)
    if m_text:
        dy = int(m_text.group(1))
        mo = BULAN_MAP.get(m_text.group(2).lower())
        yr = int(m_text.group(3))
        if yr < 100:
            yr += 2000
        if mo is not None:
            try:
                dt = date(yr, mo, dy)
                return (dt.year, dt.month, dt.day)
            except ValueError:
                return ("RAW", val_str.lower())

    m_slash = PATTERN_SLASH_DATE.fullmatch(val_str)
    if m_slash:
        p1 = int(m_slash.group(1))
        p2 = int(m_slash.group(2))
        yr = int(m_slash.group(3))
        if yr < 100:
            yr += 2000
        if p1 > 12:
            dy, mo = p1, p2
        elif p2 > 12:
            mo, dy = p1, p2
        else:
            dy, mo = p1, p2
        try:
            dt = datetime(
                yr,
                mo,
                dy,
                int(m_slash.group(4) or 0),
                int(m_slash.group(5) or 0),
                int(m_slash.group(6) or 0),
            )
            frac = float("0." + m_slash.group(7)) if m_slash.group(7) else 0.0
            if frac >= 0.5:
                dt += timedelta(seconds=1)
            return (dt.year, dt.month, dt.day)
        except ValueError:
            return ("RAW", val_str.lower())

    return ("RAW", val_str.lower())


def quantize_money(dec_val):
    return dec_val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def parse_nominal(val):
    if val is None or isinstance(val, bool):
        return Decimal("0.00")
    if isinstance(val, Decimal):
        return Decimal("0.00") if val.is_nan() else quantize_money(val)
    if isinstance(val, Integral):
        return quantize_money(Decimal(int(val)))
    if isinstance(val, Real):
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval):
            return Decimal("0.00")
        return quantize_money(Decimal(str(fval)))
    s = clean_invisible(val).strip().lstrip("'")
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return Decimal("0.00")
    match = re.search(r"-?\d[\d.,]*", s)
    if not match:
        return Decimal("0.00")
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
        if num.count(",") > 1 or len(num) - num.rfind(",") == 4:
            num = num.replace(",", "")
        else:
            num = num.replace(",", ".")
    elif "." in num:
        if num.count(".") > 1 or len(num) - num.rfind(".") == 4:
            num = num.replace(".", "")
    if neg:
        num = "-" + num
    try:
        return quantize_money(Decimal(num))
    except InvalidOperation:
        return Decimal("0.00")


def format_numeric_value(dec_val):
    q = quantize_money(dec_val)
    if q == q.to_integral_value():
        return int(q)
    return float(q)


def parse_umur_jt(val):
    if val is None or isinstance(val, bool):
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(val, Integral):
        return int(val)
    if isinstance(val, Real):
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval):
            return None
        if fval.is_integer():
            return int(fval)
        return fval
    if isinstance(val, Decimal):
        if val.is_nan() or val.is_infinite():
            return None
        if val == val.to_integral_value():
            return int(val)
        return float(val)
    s = clean_invisible(val).strip().lstrip("'")
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return None
    if re.fullmatch(r"-?\d[\d.,]*", s):
        return format_numeric_value(parse_nominal(s))
    return s


def merge_umur_jt(prev_val, new_val):
    if prev_val is None:
        return new_val
    if new_val is None:
        return prev_val
    if isinstance(prev_val, (int, float)) and isinstance(new_val, (int, float)):
        return max(prev_val, new_val)
    return prev_val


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


def row_has_other_data(ws, row_idx, max_col, skip_cols):
    for c_idx in range(1, max_col + 1):
        if c_idx in skip_cols:
            continue
        val = ws.cell(row=row_idx, column=c_idx).value
        if val is not None and clean_invisible(val).strip() != "":
            return True
    return False


def build_piutang_lookup(ref_path):
    df_ref = baca_referensi_piutang(ref_path)
    if df_ref.empty:
        raise ValueError(f"File referensi {ref_path} kosong.")

    required = ["No. Faktur", "Tgl Faktur", "Nilai Faktur", "Sisa Piutang", "Umur JT"]
    col_map = {}
    missing = []
    for name in required:
        found = find_df_column(df_ref, name)
        if found is None:
            missing.append(name)
        else:
            col_map[name] = found
    if missing:
        raise KeyError(f"Kolom tidak ditemukan di {ref_path}: {', '.join(missing)}")

    agg_exact = {}
    dup_counts = {}

    for _, row in df_ref.iterrows():
        no_norm = normalize_no_faktur(row[col_map["No. Faktur"]])
        if not no_norm:
            continue
        tgl_key = parse_tanggal_key(row[col_map["Tgl Faktur"]])
        nilai_ref = parse_nominal(row[col_map["Nilai Faktur"]])
        sisa_ref = parse_nominal(row[col_map["Sisa Piutang"]])
        umur_jt_ref = parse_umur_jt(row[col_map["Umur JT"]])

        key = (no_norm, tgl_key)
        if key in agg_exact:
            prev_n, prev_s, prev_u = agg_exact[key]
            agg_exact[key] = (
                quantize_money(prev_n + nilai_ref),
                quantize_money(prev_s + sisa_ref),
                merge_umur_jt(prev_u, umur_jt_ref),
            )
            dup_counts[key] += 1
        else:
            agg_exact[key] = (nilai_ref, sisa_ref, umur_jt_ref)
            dup_counts[key] = 1

    if not agg_exact:
        raise ValueError(f"Tidak ada baris faktur valid di {ref_path}.")

    exact_no_tgl = {}
    stripped_no_tgl = {}
    exact_no_only = {}
    stripped_no_only = {}
    dup_groups = 0

    for (no_norm, tgl_key), (nilai_ref, sisa_ref, umur_jt_ref) in agg_exact.items():
        if dup_counts[(no_norm, tgl_key)] > 1:
            dup_groups += 1
            print(
                f"--> Peringatan referensi: '{no_norm}' muncul "
                f"{dup_counts[(no_norm, tgl_key)]} kali (tgl {tgl_key}). "
                "Nilai Faktur dan Sisa Piutang digabung, Umur JT diambil terbesar."
            )

        record = (nilai_ref, sisa_ref, tgl_key, umur_jt_ref)
        no_stripped = strip_faktur_prefix(no_norm)

        exact_no_tgl[(no_norm, tgl_key)] = record
        sk = (no_stripped, tgl_key)
        if sk in stripped_no_tgl:
            prev_n, prev_s, _, prev_u = stripped_no_tgl[sk]
            stripped_no_tgl[sk] = (
                quantize_money(prev_n + nilai_ref),
                quantize_money(prev_s + sisa_ref),
                tgl_key,
                merge_umur_jt(prev_u, umur_jt_ref),
            )
            print(
                f"--> Peringatan referensi: konflik prefix '{no_stripped}' "
                f"(tgl {tgl_key}), nilai digabung pada pencocokan tanpa prefix."
            )
        else:
            stripped_no_tgl[sk] = record

        exact_no_only.setdefault(no_norm, []).append(record)
        stripped_no_only.setdefault(no_stripped, []).append(record)

    if dup_groups:
        print(f"--> Total faktur ganda di referensi yang digabung: {dup_groups}")

    return exact_no_tgl, stripped_no_tgl, exact_no_only, stripped_no_only, len(agg_exact)


def cari_faktur_di_referensi(no_norm, tgl_key, nilai_ekstrak, lookups):
    exact_no_tgl, stripped_no_tgl, exact_no_only, stripped_no_only = lookups
    no_stripped = strip_faktur_prefix(no_norm)

    if (no_norm, tgl_key) in exact_no_tgl:
        return exact_no_tgl[(no_norm, tgl_key)], "exact_no_tgl"
    if (no_stripped, tgl_key) in stripped_no_tgl:
        return stripped_no_tgl[(no_stripped, tgl_key)], "stripped_no_tgl"

    kandidat = exact_no_only.get(no_norm) or stripped_no_only.get(no_stripped)
    if kandidat:
        if len(kandidat) == 1:
            return kandidat[0], "no_only_tgl_beda"
        for rec in kandidat:
            if (
                abs(rec[0] - nilai_ekstrak) <= TOLERANSI_RUPIAH
                or abs(rec[1] - nilai_ekstrak) <= TOLERANSI_RUPIAH
            ):
                return rec, "no_only_nilai_sama"
        return kandidat[0], "no_only_tgl_beda"

    return None, "not_found"


def get_target_files(config):
    sheet_name = ""
    if config.has_section("SS"):
        raw_sn = config.get("SS", "url-sn", fallback="")
        sheet_name = str(raw_sn).strip().strip('"').strip("'")
    if sheet_name:
        safe_name = re.sub(r'[\\/*?:"<>|]+', "_", sheet_name).strip()
        exact_path = f"Hasil_Ekstrak_Rincian_{safe_name}_temp.xlsx"
        if os.path.exists(exact_path):
            return [exact_path]
        candidates = glob.glob("Hasil_Ekstrak_Rincian*_temp.xlsx")
        if candidates:
            safe_low = safe_name.lower()
            preferred = [p for p in candidates if safe_low in os.path.basename(p).lower()]
            if preferred:
                return [max(preferred, key=os.path.getmtime)]
        print(
            f"--> Peringatan: file hasil ekstrak untuk sheet '{sheet_name}' "
            f"('{exact_path}') tidak ditemukan."
        )
        return []
    if os.path.exists("Hasil_Ekstrak_Rincian_temp.xlsx"):
        return ["Hasil_Ekstrak_Rincian_temp.xlsx"]
    return sorted(glob.glob("Hasil_Ekstrak_Rincian*_temp.xlsx"))


def proses_file_rincian(file_utama, lookups):
    if not os.path.exists(file_utama):
        print(f"--> Lewati, file utama '{file_utama}' tidak ditemukan!")
        return False

    print(f"--> Memproses file: {file_utama}")
    wb = openpyxl.load_workbook(file_utama)
    try:
        ws = wb.active
        orig_max_col = ws.max_column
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
            return False

        col_cek = find_sheet_col_index(ws, OUTPUT_COL_HEADER) or OUTPUT_COL_INDEX
        col_origin_faktur = (
            find_sheet_col_index(ws, ORIGIN_FAKTUR_COL_HEADER) or ORIGIN_FAKTUR_COL_INDEX
        )
        col_origin_sisa = (
            find_sheet_col_index(ws, ORIGIN_SISA_COL_HEADER) or ORIGIN_SISA_COL_INDEX
        )
        col_origin_umur_jt = find_sheet_col_index(ws, ORIGIN_UMUR_JT_COL_HEADER)
        if col_origin_umur_jt is None:
            desired_col = col_origin_sisa + 1
            if desired_col <= ws.max_column:
                header_kanan = ws.cell(row=1, column=desired_col).value
                if header_kanan is not None and clean_invisible(header_kanan).strip() != "":
                    ws.insert_cols(desired_col)
                    orig_max_col += 1
                    if col_no >= desired_col:
                        col_no += 1
                    if col_tgl >= desired_col:
                        col_tgl += 1
                    if col_nilai >= desired_col:
                        col_nilai += 1
                    if col_cek >= desired_col:
                        col_cek += 1
                    if col_origin_faktur >= desired_col:
                        col_origin_faktur += 1
            col_origin_umur_jt = desired_col

        skip_cols = {col_cek, col_origin_faktur, col_origin_sisa, col_origin_umur_jt}

        ws.cell(row=1, column=col_cek, value=OUTPUT_COL_HEADER)
        ws.cell(row=1, column=col_origin_faktur, value=ORIGIN_FAKTUR_COL_HEADER)
        ws.cell(row=1, column=col_origin_sisa, value=ORIGIN_SISA_COL_HEADER)
        ws.cell(row=1, column=col_origin_umur_jt, value=ORIGIN_UMUR_JT_COL_HEADER)

        count_lunas = 0
        count_belum_lunas = 0
        count_sebagian = 0
        count_cek_nilai = 0
        count_tidak_ditemukan = 0
        count_origin_found = 0
        count_umur_jt = 0
        count_lewati = 0

        for row_idx in range(2, ws.max_row + 1):
            raw_no = ws.cell(row=row_idx, column=col_no).value
            raw_tgl = ws.cell(row=row_idx, column=col_tgl).value
            raw_nilai = ws.cell(row=row_idx, column=col_nilai).value

            no_norm = normalize_no_faktur(raw_no)
            tgl_key = parse_tanggal_key(raw_tgl)
            nilai_ekstrak = parse_nominal(raw_nilai)

            target_cell = ws.cell(row=row_idx, column=col_cek)
            origin_faktur_cell = ws.cell(row=row_idx, column=col_origin_faktur)
            origin_sisa_cell = ws.cell(row=row_idx, column=col_origin_sisa)
            origin_umur_jt_cell = ws.cell(row=row_idx, column=col_origin_umur_jt)

            if not no_norm and tgl_key is None and nilai_ekstrak == Decimal("0.00"):
                target_cell.value = None
                target_cell.number_format = "General"
                if row_has_other_data(ws, row_idx, orig_max_col, skip_cols):
                    origin_faktur_cell.value = 0
                    origin_sisa_cell.value = 0
                else:
                    origin_faktur_cell.value = None
                    origin_sisa_cell.value = None
                origin_umur_jt_cell.value = None
                origin_faktur_cell.number_format = "General"
                origin_sisa_cell.number_format = "General"
                origin_umur_jt_cell.number_format = "General"
                count_lewati += 1
                continue

            if not no_norm:
                target_cell.value = None
                target_cell.number_format = "General"
                origin_faktur_cell.value = 0
                origin_sisa_cell.value = 0
                origin_umur_jt_cell.value = None
                origin_faktur_cell.number_format = "General"
                origin_sisa_cell.number_format = "General"
                origin_umur_jt_cell.number_format = "General"
                count_lewati += 1
                continue

            matched, match_mode = cari_faktur_di_referensi(no_norm, tgl_key, nilai_ekstrak, lookups)

            if matched is None:
                if ANGGAP_TIDAK_DITEMUKAN_LUNAS:
                    target_cell.value = "Lunas"
                    target_cell.number_format = "@"
                    origin_faktur_cell.value = format_numeric_value(nilai_ekstrak)
                    origin_sisa_cell.value = 0
                    origin_umur_jt_cell.value = None
                    origin_faktur_cell.number_format = "General"
                    origin_sisa_cell.number_format = "General"
                    origin_umur_jt_cell.number_format = "General"
                    count_lunas += 1
                else:
                    target_cell.value = "Tidak Ditemukan"
                    target_cell.number_format = "@"
                    origin_faktur_cell.value = None
                    origin_sisa_cell.value = None
                    origin_umur_jt_cell.value = None
                    origin_faktur_cell.number_format = "General"
                    origin_sisa_cell.number_format = "General"
                    origin_umur_jt_cell.number_format = "General"
                    count_tidak_ditemukan += 1
                    print(
                        f"--> Peringatan baris {row_idx}: '{no_norm}' "
                        f"tidak ditemukan di {REF_FILE}."
                    )
                continue

            nilai_ref, sisa_ref, _, umur_jt_ref = matched
            origin_faktur_cell.value = format_numeric_value(nilai_ref)
            origin_sisa_cell.value = format_numeric_value(sisa_ref)
            origin_umur_jt_cell.value = umur_jt_ref
            origin_faktur_cell.number_format = "General"
            origin_sisa_cell.number_format = "General"
            origin_umur_jt_cell.number_format = "General"
            count_origin_found += 1
            if umur_jt_ref is not None:
                count_umur_jt += 1

            if match_mode == "no_only_tgl_beda":
                print(
                    f"--> Info baris {row_idx}: '{no_norm}' cocok berdasarkan "
                    "No. Faktur saja (Tgl Faktur berbeda)."
                )
            elif match_mode == "no_only_nilai_sama":
                print(
                    f"--> Info baris {row_idx}: '{no_norm}' cocok berdasarkan "
                    "No. Faktur dan nominal (Tgl Faktur berbeda)."
                )
            if (
                abs(nilai_ref - nilai_ekstrak) > TOLERANSI_RUPIAH
                and abs(sisa_ref - nilai_ekstrak) > TOLERANSI_RUPIAH
            ):
                print(
                    f"--> Info baris {row_idx}: '{no_norm}' Nilai Ekstrak {nilai_ekstrak:,.2f} "
                    f"!= Nilai Faktur Piutang {nilai_ref:,.2f} | Sisa Piutang {sisa_ref:,.2f}"
                )

            if abs(sisa_ref) <= TOLERANSI_RUPIAH:
                target_cell.value = "Lunas"
                target_cell.number_format = "@"
                count_lunas += 1
            elif sisa_ref < -TOLERANSI_RUPIAH or sisa_ref > nilai_ref + TOLERANSI_RUPIAH:
                target_cell.value = "Cek Nilai"
                target_cell.number_format = "@"
                count_cek_nilai += 1
            elif abs(sisa_ref - nilai_ref) <= TOLERANSI_RUPIAH:
                target_cell.value = "Belum Lunas"
                target_cell.number_format = "@"
                count_belum_lunas += 1
            else:
                terbayar = quantize_money(nilai_ref - sisa_ref)
                target_cell.value = float(terbayar)
                target_cell.number_format = "#,##0.00"
                count_sebagian += 1

        for c_idx in (col_cek, col_origin_faktur, col_origin_sisa, col_origin_umur_jt):
            letter = get_column_letter(c_idx)
            ws.column_dimensions[letter].width = max(ws.column_dimensions[letter].width or 0, 18)

        wb.save(file_utama)
        print(
            f"--> Berhasil! {file_utama} diperbarui | Belum Lunas: {count_belum_lunas} | "
            f"Titip Bayar/Sebagian: {count_sebagian} | Lunas: {count_lunas} | "
            f"Tidak Ditemukan: {count_tidak_ditemukan} | Cek Nilai: {count_cek_nilai} | "
            f"Origin Ditemukan: {count_origin_found} | Umur JT Terisi: {count_umur_jt} | "
            f"Kosong: {count_lewati}"
        )
        return True
    finally:
        wb.close()


def main():
    if not os.path.exists(REF_FILE):
        print(f"--> Error: file referensi '{REF_FILE}' tidak ditemukan!")
        sys.exit(1)

    config = configparser.ConfigParser(interpolation=None)
    if os.path.exists(CONFIG_FILE):
        config.read(CONFIG_FILE, encoding="utf-8")
    else:
        print(
            f"--> Peringatan: '{CONFIG_FILE}' tidak ditemukan, "
            "mencari file Hasil_Ekstrak_Rincian*_temp.xlsx"
        )

    target_files = get_target_files(config)
    if not target_files:
        print("--> Lewati, tidak ada file Hasil_Ekstrak_Rincian*_temp.xlsx yang ditemukan.")
        return

    print(f"--> Membaca file referensi: {REF_FILE}")
    try:
        exact_no_tgl, stripped_no_tgl, exact_no_only, stripped_no_only, total_rows = (
            build_piutang_lookup(REF_FILE)
        )
    except Exception as e:
        print(f"--> Error membaca referensi: {e}")
        sys.exit(1)

    print(f"--> Referensi dimuat: {total_rows} faktur unik aktif.")
    lookups = (exact_no_tgl, stripped_no_tgl, exact_no_only, stripped_no_only)

    has_error = False
    for file_utama in target_files:
        if not proses_file_rincian(file_utama, lookups):
            has_error = True

    if has_error:
        sys.exit(1)

    print("--> Semua proses pengolahan selesai.")


if __name__ == "__main__":
    main()
