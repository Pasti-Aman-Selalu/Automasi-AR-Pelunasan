import configparser
import glob
import math
import os
import re
import warnings
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from numbers import Integral, Real
import gspread
import pandas as pd
from gspread.utils import rowcol_to_a1

CONFIG_FILE = "config.conf"
CREDENTIALS_FILE = "credentials.json"
EXCEL_EPOCH = datetime(1899, 12, 30)
MAX_TS_TOLERANCE_SEC = 2

DOT_THOUSAND_LOCALES = {
    "id",
    "in",
    "de",
    "nl",
    "it",
    "tr",
    "vi",
    "da",
    "el",
    "ro",
    "hr",
    "sl",
    "sr",
    "is",
    "id_id",
    "in_id",
    "de_de",
    "de_at",
    "de_li",
    "nl_nl",
    "nl_be",
    "pt_br",
    "es_es",
    "es_ar",
    "es_cl",
    "es_co",
    "es_uy",
    "es_ve",
    "es_ec",
    "es_pe",
    "it_it",
    "tr_tr",
    "vi_vn",
    "da_dk",
    "el_gr",
    "ro_ro",
    "hr_hr",
    "sl_si",
    "sr_rs",
    "is_is",
}

MONTH_MAP = {
    "jan": "jan",
    "januari": "jan",
    "january": "jan",
    "feb": "feb",
    "februari": "feb",
    "february": "feb",
    "mar": "mar",
    "maret": "mar",
    "march": "mar",
    "apr": "apr",
    "april": "apr",
    "mei": "mei",
    "may": "mei",
    "jun": "jun",
    "juni": "jun",
    "june": "jun",
    "jul": "jul",
    "juli": "jul",
    "july": "jul",
    "agu": "agu",
    "ags": "agu",
    "aug": "agu",
    "agustus": "agu",
    "august": "agu",
    "sep": "sep",
    "sept": "sep",
    "september": "sep",
    "okt": "okt",
    "oct": "okt",
    "oktober": "okt",
    "october": "okt",
    "nov": "nov",
    "nop": "nov",
    "november": "nov",
    "des": "des",
    "dec": "des",
    "desember": "des",
    "december": "des",
}

MARKER_RINCIAN = re.compile(r"DAFTAR\s+RINCIAN\s+FAKTUR\s+AKTIF", re.IGNORECASE)
PATTERN_PIUTANG = re.compile(r"^(\s*Piutang\s*:\s*)(-?\d[\d.,]*)(.*)$", re.IGNORECASE)
PATTERN_FAKTUR_NOTE = re.compile(
    r"^(?P<indent>\s*)"
    r"(?P<no_faktur>[A-Za-z0-9][A-Za-z0-9/._-]*)"
    r"(?P<sep1>\t+|\s+)"
    r"(?P<tgl_faktur>\d{1,2}\s+[A-Za-z]+\.?\s+\d{2,4})"
    r"(?P<sep2>\t+|\s+)"
    r"(?P<nilai>-?\d[\d.,]*)"
    r"(?P<rest>.*)$",
    re.IGNORECASE,
)
PATTERN_TTP_BYR = re.compile(r"(Ttp\s+Byr\s*:\s*)(-?\d[\d.,]*)", re.IGNORECASE)
PATTERN_UMUR_HARI = re.compile(r"(\t+|\s+)(-?\d[\d.,]*(?:\t+|\s+)HR\b.*)$", re.IGNORECASE)
PATTERN_UMUR_HARI_NUM = re.compile(
    r"(?P<lead>\t+|\s+)(?P<umur>-?\d[\d.,]*)(?P<mid>\t+|\s+)(?P<unit>HR\b)",
    re.IGNORECASE,
)
PATTERN_LUNAS_END = re.compile(r"(?:^|[\t\s])lunas\s*$", re.IGNORECASE)
PATTERN_LUNAS_END_CAPTURE = re.compile(r"(?:^|(?P<sep>[\t\s]+))lunas\s*$", re.IGNORECASE)
PATTERN_ISO_DT = re.compile(
    r"^(\d{4})[/-](\d{1,2})[/-](\d{1,2})(?:[T\s]+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.(\d+))?)?$"
)
PATTERN_SLASH_DT = re.compile(
    r"^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.(\d+))?(?:\s*(AM|PM))?)?$",
    re.IGNORECASE,
)
PATTERN_SERIAL_STR = re.compile(r"^\d{5}(?:\.\d+)?$")
PATTERN_DOT_THOUSANDS = re.compile(r"^-?\d{1,3}(?:\.\d{3})+(?:,\d+)?$")


def is_true_flag(val):
    return str(val).strip().lower() in ("ya", "yes", "true", "1")


def parse_umur_lunas_mode(raw_val):
    val = str(raw_val).strip().lower()
    if val in ("", "keep", "biarkan", "tetap"):
        return "keep", True
    if val in ("zero", "0", "nol"):
        return "zero", True
    if val in ("remove", "hapus", "delete", "kosong"):
        return "remove", True
    return "keep", False


def normalize_header(text):
    if text is None:
        return ""
    cleaned = re.sub(r"[\u200b-\u200d\ufeff]", "", str(text).replace("\xa0", " "))
    return " ".join(cleaned.split()).lower()


def normalize_text(val):
    if val is None or isinstance(val, bool):
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = re.sub(r"[\u200b-\u200d\ufeff]", "", str(val).replace("\xa0", " ")).strip()
    if s.lower() in ("nan", "none"):
        return ""
    return " ".join(s.split()).lower()


def parse_mapping(raw_val, default_excel, default_ss):
    if not raw_val or "|" not in raw_val:
        return default_excel, default_ss
    left, right = raw_val.split("|", 1)
    return left.strip() or default_excel, right.strip() or default_ss


def parse_angka_desimal(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return None if val.is_nan() else val
    if isinstance(val, Integral):
        return Decimal(int(val))
    if isinstance(val, Real):
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval):
            return None
        return Decimal(str(fval))
    s = str(val).replace("\xa0", " ").strip().lstrip("'")
    if not s or s.lower() in ("nan", "none"):
        return None
    if not re.fullmatch(r"-?\d[\d.,]*", s):
        return None
    neg = s.startswith("-")
    num = s[1:] if neg else s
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
        return Decimal(num)
    except InvalidOperation:
        return None


def parse_umur_jt(val):
    if val is None or isinstance(val, bool):
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    dec_val = parse_angka_desimal(val)
    if dec_val is not None:
        return dec_val
    s = re.sub(r"[\u200b-\u200d\ufeff]", "", str(val).replace("\xa0", " ")).strip().lstrip("'")
    if not s or s.lower() in ("nan", "none", "nat", "-"):
        return None
    m = re.fullmatch(r"(-?\d[\d.,]*)\s*HR\.?", s, re.IGNORECASE)
    if m:
        return parse_angka_desimal(m.group(1))
    return None


def format_umur_jt_str(dec_val):
    if dec_val == dec_val.to_integral_value():
        return str(int(dec_val))
    norm = dec_val.normalize()
    return format(norm, "f").replace(".", ",")


def terapkan_umur_jt(rest, target_umur, remove_umur, sep_default):
    m_umur_num = PATTERN_UMUR_HARI_NUM.search(rest)
    if remove_umur:
        if m_umur_num:
            new_rest = rest[: m_umur_num.start()] + rest[m_umur_num.end() :]
            if not new_rest.strip():
                new_rest = ""
            return new_rest, True
        return rest, False
    if target_umur is None:
        return rest, False
    umur_baru_str = format_umur_jt_str(target_umur)
    if m_umur_num:
        existing_raw = m_umur_num.group("umur")
        existing_umur = parse_angka_desimal(existing_raw)
        if (
            existing_umur is None
            or abs(existing_umur - target_umur) >= Decimal("0.001")
            or existing_raw != umur_baru_str
        ):
            new_rest = (
                rest[: m_umur_num.start("umur")]
                + umur_baru_str
                + rest[m_umur_num.end("umur") :]
            )
            return new_rest, True
        return rest, False
    umur_fragment = f"{sep_default}{umur_baru_str}{sep_default}HR"
    m_lunas = PATTERN_LUNAS_END_CAPTURE.search(rest)
    if m_lunas and not rest[: m_lunas.start()].rstrip().lower().endswith("belum"):
        lunas_sep = m_lunas.group("sep") or sep_default
        prefix = rest[: m_lunas.start()].rstrip()
        return f"{prefix}{umur_fragment}{lunas_sep}Lunas", True
    return f"{rest.rstrip()}{umur_fragment}", True


def format_angka_indo(dec_val):
    is_neg = dec_val < 0
    abs_val = abs(dec_val)
    if abs_val == abs_val.to_integral_value():
        int_str = f"{int(abs_val):,}".replace(",", ".")
        return f"-{int_str}" if is_neg else int_str
    plain = format(abs_val, "f")
    int_part, dec_part = plain.split(".")
    int_str = f"{int(int_part):,}".replace(",", ".")
    result = f"{int_str},{dec_part}"
    return f"-{result}" if is_neg else result


def to_sheet_number(dec_val):
    if dec_val == dec_val.to_integral_value():
        return int(dec_val)
    return float(dec_val)


def get_number_format_pattern(dec_val):
    if dec_val == dec_val.to_integral_value():
        return "#,##0"
    norm = dec_val.normalize()
    plain = format(abs(norm), "f")
    frac_len = len(plain.split(".", 1)[1]) if "." in plain else 0
    if frac_len <= 0:
        return "#,##0"
    return f"#,##0.{'0' * max(2, frac_len)}"


def needs_dot_format(current_raw, dec_val):
    raw_clean = str(current_raw).replace("\xa0", " ").strip()
    if abs(dec_val) >= 1000:
        return not bool(PATTERN_DOT_THOUSANDS.fullmatch(raw_clean))
    if dec_val != dec_val.to_integral_value():
        return "," not in raw_clean
    return False


def ambil_locale_spreadsheet(sh):
    try:
        meta = sh.fetch_sheet_metadata({"fields": "properties.locale"})
        return str(meta.get("properties", {}).get("locale", "")).strip()
    except Exception as e:
        print(f"--> Peringatan gagal membaca locale Google Sheets: {e}")
        return ""


def is_dot_thousand_locale(locale_str):
    if not locale_str:
        return True
    norm = locale_str.strip().lower().replace("-", "_")
    return norm in DOT_THOUSAND_LOCALES


def buat_request_format_angka(sheet_id, row_idx, col_idx, pattern):
    return {
        "repeatCell": {
            "range": {
                "sheetId": sheet_id,
                "startRowIndex": row_idx,
                "endRowIndex": row_idx + 1,
                "startColumnIndex": col_idx,
                "endColumnIndex": col_idx + 1,
            },
            "cell": {
                "userEnteredFormat": {
                    "numberFormat": {
                        "type": "NUMBER",
                        "pattern": pattern,
                    }
                }
            },
            "fields": "userEnteredFormat.numberFormat",
        }
    }


def round_datetime_to_second(dt):
    base = datetime(dt.year, dt.month, dt.day, dt.hour, dt.minute, dt.second)
    ns = dt.microsecond * 1000 + getattr(dt, "nanosecond", 0)
    if ns >= 500_000_000:
        base += timedelta(seconds=1)
    return base


def format_dt_key(dt):
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def parse_timestamp_dt(val):
    if val is None or isinstance(val, bool):
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(val, datetime):
        return round_datetime_to_second(val)
    if isinstance(val, date):
        return datetime(val.year, val.month, val.day)
    if isinstance(val, Real):
        fval = float(val)
        if math.isnan(fval) or math.isinf(fval) or not (1 <= fval <= 100000):
            return None
        return EXCEL_EPOCH + timedelta(seconds=round(fval * 86400))
    s = re.sub(r"[\u200b-\u200d\ufeff]", "", str(val).replace("\xa0", " ")).strip()
    if not s or s.lower() in ("none", "nan", "nat"):
        return None
    if PATTERN_SERIAL_STR.fullmatch(s):
        fval = float(s)
        if 1 <= fval <= 100000:
            return EXCEL_EPOCH + timedelta(seconds=round(fval * 86400))
    m_iso = PATTERN_ISO_DT.fullmatch(s)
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
        except ValueError:
            return None
        frac = float("0." + m_iso.group(7)) if m_iso.group(7) else 0.0
        if frac >= 0.5:
            dt += timedelta(seconds=1)
        return dt
    m_slash = PATTERN_SLASH_DT.fullmatch(s)
    if m_slash:
        p1 = int(m_slash.group(1))
        p2 = int(m_slash.group(2))
        yr = int(m_slash.group(3))
        if yr < 100:
            yr += 2000
        if p1 > 12:
            dy, mo = p1, p2
        else:
            mo, dy = p1, p2
        hh = int(m_slash.group(4) or 0)
        ampm = (m_slash.group(8) or "").upper()
        if ampm == "PM" and hh < 12:
            hh += 12
        elif ampm == "AM" and hh == 12:
            hh = 0
        try:
            dt = datetime(
                yr,
                mo,
                dy,
                hh,
                int(m_slash.group(5) or 0),
                int(m_slash.group(6) or 0),
            )
        except ValueError:
            return None
        frac = float("0." + m_slash.group(7)) if m_slash.group(7) else 0.0
        if frac >= 0.5:
            dt += timedelta(seconds=1)
        return dt
    return None


def get_swapped_slash_dt(val):
    if not isinstance(val, str):
        return None
    s = re.sub(r"[\u200b-\u200d\ufeff]", "", val.replace("\xa0", " ")).strip()
    m_slash = PATTERN_SLASH_DT.fullmatch(s)
    if not m_slash:
        return None
    p1 = int(m_slash.group(1))
    p2 = int(m_slash.group(2))
    if not (1 <= p1 <= 12 and 1 <= p2 <= 12 and p1 != p2):
        return None
    yr = int(m_slash.group(3))
    if yr < 100:
        yr += 2000
    hh = int(m_slash.group(4) or 0)
    ampm = (m_slash.group(8) or "").upper()
    if ampm == "PM" and hh < 12:
        hh += 12
    elif ampm == "AM" and hh == 12:
        hh = 0
    try:
        dt = datetime(
            yr,
            p2,
            p1,
            hh,
            int(m_slash.group(5) or 0),
            int(m_slash.group(6) or 0),
        )
    except ValueError:
        return None
    frac = float("0." + m_slash.group(7)) if m_slash.group(7) else 0.0
    if frac >= 0.5:
        dt += timedelta(seconds=1)
    return dt


def normalisasi_tgl_pendek(val):
    if val is None or isinstance(val, bool):
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(val, (datetime, date)):
        bulan_idx = {
            1: "jan",
            2: "feb",
            3: "mar",
            4: "apr",
            5: "mei",
            6: "jun",
            7: "jul",
            8: "agu",
            9: "sep",
            10: "okt",
            11: "nov",
            12: "des",
        }
        return f"{val.day} {bulan_idx[val.month]} {val.year}"
    s = " ".join(str(val).replace("\xa0", " ").strip().split()).lower()
    if not s or s in ("nan", "none"):
        return ""
    m = re.fullmatch(r"(\d{1,2})\s+([a-z]+)\.?\s+(\d{2,4})", s)
    if m:
        dy = int(m.group(1))
        bln = MONTH_MAP.get(m.group(2), m.group(2))
        yr = int(m.group(3))
        if yr < 100:
            yr += 2000
        return f"{dy} {bln} {yr}"
    return s


def baca_excel_aman(file_path, **kwargs):
    try:
        return pd.read_excel(file_path, engine="calamine", **kwargs)
    except Exception:
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore")
            return pd.read_excel(file_path, engine="openpyxl", **kwargs)


def cari_file_excel_dinamis(sheet_name):
    safe_name = re.sub(r'[\\/*?:"<>|]+', "_", sheet_name).strip()
    exact_path = f"Hasil_Ekstrak_Rincian_{safe_name}_temp.xlsx"
    if safe_name and os.path.exists(exact_path):
        return exact_path
    candidates = glob.glob("Hasil_Ekstrak_Rincian*_temp.xlsx")
    if not candidates:
        return ""
    if safe_name:
        safe_low = safe_name.lower()
        preferred = [p for p in candidates if safe_low in os.path.basename(p).lower()]
        if preferred:
            return max(preferred, key=os.path.getmtime)
    return max(candidates, key=os.path.getmtime)


def find_excel_col(header_map, candidates, fallback_idx, total_cols, label):
    for cand in candidates:
        key = normalize_header(cand)
        if key in header_map:
            return header_map[key]
    if fallback_idx is not None and 0 <= fallback_idx < total_cols:
        print(
            f"--> Peringatan: kolom Excel '{label}' tidak ditemukan. "
            f"Menggunakan indeks default ({fallback_idx})."
        )
        return fallback_idx
    return None


def find_ss_col(header_map, candidate, fallback_idx, label):
    key = normalize_header(candidate)
    if key in header_map:
        return header_map[key]
    if fallback_idx is not None:
        print(
            f"--> Peringatan: header SS '{label}' tidak ditemukan. "
            f"Menggunakan kolom ke-{fallback_idx + 1}."
        )
        return fallback_idx
    return -1


def ambil_serial_kolom_dt(ws, col_dt_idx, total_rows):
    if total_rows < 2:
        return []
    col_letter = re.sub(r"\d+", "", rowcol_to_a1(1, col_dt_idx + 1))
    safe_title = ws.title.replace("'", "''")
    rng = f"'{safe_title}'!{col_letter}2:{col_letter}{total_rows}"
    try:
        res = ws.spreadsheet.values_get(
            rng,
            params={
                "valueRenderOption": "UNFORMATTED_VALUE",
                "dateTimeRenderOption": "SERIAL_NUMBER",
            },
        )
        values = res.get("values", [])
        return [row[0] if row else None for row in values]
    except Exception as e:
        print(f"--> Peringatan gagal mengambil timestamp serial dari Google Sheets: {e}")
        return []


def ambil_semua_catatan(ws):
    try:
        res = ws.spreadsheet.fetch_sheet_metadata({
            "includeGridData": True,
            "ranges": [f"'{ws.title}'"],
            "fields": "sheets(data(rowData(values(note))))",
        })
        notes_matrix = []
        sheets = res.get("sheets", [])
        if sheets and "data" in sheets[0]:
            data = sheets[0]["data"][0]
            for r in data.get("rowData", []):
                notes_matrix.append([v.get("note", "") for v in r.get("values", [])])
        return notes_matrix
    except Exception as e:
        print(f"--> Peringatan gagal mengambil catatan sel via API metadata: {e}")
        return []


def muat_grup_excel(file_path, ex_dt_name, ex_sales_name, ex_cust_name):
    df = baca_excel_aman(file_path)
    if df.empty:
        return {}, {}, 0, False
    total_cols = len(df.columns)
    header_map = {normalize_header(c): i for i, c in enumerate(df.columns)}

    idx_dt = find_excel_col(header_map, [ex_dt_name], 0, total_cols, ex_dt_name)
    idx_sales = find_excel_col(header_map, [ex_sales_name], 1, total_cols, ex_sales_name)
    idx_cust = find_excel_col(header_map, [ex_cust_name], 2, total_cols, ex_cust_name)
    idx_nominal = find_excel_col(
        header_map, ["Nominal Nota Belum Lunas"], None, total_cols, "Nominal Nota Belum Lunas"
    )
    idx_no_faktur = find_excel_col(header_map, ["No. Faktur"], None, total_cols, "No. Faktur")
    idx_tgl_faktur = find_excel_col(header_map, ["Tgl Faktur"], None, total_cols, "Tgl Faktur")
    idx_nilai_faktur = find_excel_col(header_map, ["Nilai Faktur"], None, total_cols, "Nilai Faktur")
    idx_status = find_excel_col(header_map, ["Status"], None, total_cols, "Status")
    idx_cek = find_excel_col(header_map, ["Cek"], None, total_cols, "Cek")
    idx_origin_faktur = find_excel_col(
        header_map, ["Origin Faktur"], None, total_cols, "Origin Faktur"
    )
    idx_origin_sisa = find_excel_col(header_map, ["Origin Sisa"], None, total_cols, "Origin Sisa")
    idx_origin_umur_jt = find_excel_col(
        header_map, ["Origin Umur JT"], None, total_cols, "Origin Umur JT"
    )

    if idx_origin_sisa is None:
        print(
            "--> Peringatan: kolom 'Origin Sisa' tidak ditemukan di Excel. "
            "Menggunakan fallback dari 'Nilai Faktur'."
        )
    if idx_origin_umur_jt is None:
        print(
            "--> Peringatan: kolom 'Origin Umur JT' tidak ditemukan di Excel. "
            "Pembaruan keterangan 'XX HR' dilewati."
        )

    groups = {}
    group_meta = {}
    skipped_rows = 0

    for row_vals in df.itertuples(index=False, name=None):
        raw_dt = row_vals[idx_dt] if idx_dt is not None else None
        raw_sales = row_vals[idx_sales] if idx_sales is not None else None
        raw_cust = row_vals[idx_cust] if idx_cust is not None else None

        dt_obj = parse_timestamp_dt(raw_dt)
        dt_norm = format_dt_key(dt_obj) if dt_obj is not None else normalize_text(raw_dt)
        sales_norm = normalize_text(raw_sales)
        cust_norm = normalize_text(raw_cust)

        if not dt_norm and not sales_norm and not cust_norm:
            continue

        status_norm = normalize_text(row_vals[idx_status]) if idx_status is not None else ""
        nominal_nota = (
            parse_angka_desimal(row_vals[idx_nominal]) if idx_nominal is not None else None
        )
        nilai_faktur = (
            parse_angka_desimal(row_vals[idx_nilai_faktur]) if idx_nilai_faktur is not None else None
        )
        if nominal_nota is None:
            nominal_nota = Decimal("0")
        if nilai_faktur is None:
            nilai_faktur = Decimal("0")

        if status_norm == "tidak ada rincian" and nominal_nota == 0 and nilai_faktur == 0:
            skipped_rows += 1
            continue

        cek_raw = ""
        if idx_cek is not None and row_vals[idx_cek] is not None and not pd.isna(row_vals[idx_cek]):
            cek_raw = str(row_vals[idx_cek]).replace("\xa0", " ").strip()
            if cek_raw.lower() == "nan":
                cek_raw = ""

        origin_faktur = (
            parse_angka_desimal(row_vals[idx_origin_faktur])
            if idx_origin_faktur is not None
            else None
        )
        origin_sisa = (
            parse_angka_desimal(row_vals[idx_origin_sisa]) if idx_origin_sisa is not None else None
        )
        if origin_sisa is None:
            origin_sisa = Decimal("0") if cek_raw.lower() == "lunas" else nilai_faktur

        origin_umur_jt = (
            parse_umur_jt(row_vals[idx_origin_umur_jt])
            if idx_origin_umur_jt is not None
            else None
        )

        no_faktur = ""
        if idx_no_faktur is not None and row_vals[idx_no_faktur] is not None:
            if not pd.isna(row_vals[idx_no_faktur]):
                no_faktur = str(row_vals[idx_no_faktur]).replace("\xa0", " ").strip()
                if no_faktur.lower() == "nan":
                    no_faktur = ""

        tgl_faktur_raw = row_vals[idx_tgl_faktur] if idx_tgl_faktur is not None else None
        tgl_faktur_norm = normalisasi_tgl_pendek(tgl_faktur_raw)

        key = (dt_norm, sales_norm, cust_norm)
        if key not in group_meta:
            group_meta[key] = {
                "dt_obj": dt_obj,
                "dt_norm": dt_norm,
                "raw_dt": raw_dt,
                "raw_sales": "" if raw_sales is None else str(raw_sales).strip(),
                "raw_cust": "" if raw_cust is None else str(raw_cust).strip(),
                "sales_norm": sales_norm,
                "cust_norm": cust_norm,
            }
        groups.setdefault(key, []).append({
            "no_faktur": no_faktur,
            "no_faktur_norm": no_faktur.lower(),
            "tgl_faktur_norm": tgl_faktur_norm,
            "nilai_faktur": nilai_faktur,
            "origin_faktur": origin_faktur,
            "origin_sisa": origin_sisa,
            "origin_umur_jt": origin_umur_jt,
            "cek_raw": cek_raw,
            "cek_dec": parse_angka_desimal(cek_raw),
        })

    return groups, group_meta, skipped_rows, idx_origin_umur_jt is not None


def cocokkan_baris_ss_ke_excel(gs_rows, excel_groups, group_meta):
    matched_excel_keys = set()
    matched_gs_indices = set()

    for idx, gr in enumerate(gs_rows):
        key = (gr["dt_norm"], gr["sales_norm"], gr["cust_norm"])
        if key in excel_groups:
            gr["matched_key"] = key
            gr["match_mode"] = "exact"
            gr["match_diff"] = 0
            matched_excel_keys.add(key)
            matched_gs_indices.add(idx)

    unmatched_by_party = {}
    for key, meta in group_meta.items():
        if key in matched_excel_keys or meta["dt_obj"] is None:
            continue
        party = (meta["sales_norm"], meta["cust_norm"])
        unmatched_by_party.setdefault(party, []).append((key, meta["dt_obj"]))

    candidates = []
    for idx, gr in enumerate(gs_rows):
        if idx in matched_gs_indices or gr["dt_obj"] is None:
            continue
        party = (gr["sales_norm"], gr["cust_norm"])
        for key, dt_ex in unmatched_by_party.get(party, []):
            diff_sec = abs((gr["dt_obj"] - dt_ex).total_seconds())
            if diff_sec <= MAX_TS_TOLERANCE_SEC:
                candidates.append((diff_sec, idx, key, "toleransi"))

    candidates.sort(key=lambda item: item[0])
    for diff_sec, idx, key, mode in candidates:
        if idx in matched_gs_indices or key in matched_excel_keys:
            continue
        gs_rows[idx]["matched_key"] = key
        gs_rows[idx]["match_mode"] = mode
        gs_rows[idx]["match_diff"] = int(round(diff_sec))
        matched_gs_indices.add(idx)
        matched_excel_keys.add(key)

    swap_candidates = []
    for idx, gr in enumerate(gs_rows):
        if idx in matched_gs_indices:
            continue
        swapped_gs = get_swapped_slash_dt(gr["raw_dt"])
        party = (gr["sales_norm"], gr["cust_norm"])
        for key, dt_ex in unmatched_by_party.get(party, []):
            if key in matched_excel_keys:
                continue
            if swapped_gs is not None:
                diff_sec = abs((swapped_gs - dt_ex).total_seconds())
                if diff_sec <= MAX_TS_TOLERANCE_SEC:
                    swap_candidates.append((diff_sec, idx, key, "swap_dm"))
            swapped_ex = get_swapped_slash_dt(group_meta[key]["raw_dt"])
            if swapped_ex is not None and gr["dt_obj"] is not None:
                diff_sec = abs((gr["dt_obj"] - swapped_ex).total_seconds())
                if diff_sec <= MAX_TS_TOLERANCE_SEC:
                    swap_candidates.append((diff_sec, idx, key, "swap_dm"))

    swap_candidates.sort(key=lambda item: item[0])
    for diff_sec, idx, key, mode in swap_candidates:
        if idx in matched_gs_indices or key in matched_excel_keys:
            continue
        gs_rows[idx]["matched_key"] = key
        gs_rows[idx]["match_mode"] = mode
        gs_rows[idx]["match_diff"] = int(round(diff_sec))
        matched_gs_indices.add(idx)
        matched_excel_keys.add(key)

    return matched_excel_keys


def cocokkan_baris_faktur(no_faktur_note, tgl_faktur_note, nilai_note, rows_excel):
    no_norm = no_faktur_note.strip().lower()
    tgl_norm = normalisasi_tgl_pendek(tgl_faktur_note)

    fallback_match = None
    for r in rows_excel:
        if not r["no_faktur_norm"] or r["no_faktur_norm"] != no_norm:
            continue
        if r["tgl_faktur_norm"] != tgl_norm:
            continue
        if nilai_note is not None and abs(nilai_note - r["nilai_faktur"]) < Decimal("0.01"):
            return r
        if (
            fallback_match is None
            and nilai_note is not None
            and abs(nilai_note - r["origin_sisa"]) < Decimal("0.01")
        ):
            fallback_match = r
    return fallback_match


def proses_pembaharuan_teks_catatan(
    teks_lama,
    rows_excel,
    total_sisa,
    rewrite_note_val,
    cell_address,
    umur_lunas_mode="keep",
    has_umur_jt_col=False,
):
    if not teks_lama or not str(teks_lama).strip():
        return teks_lama, False, False, 0

    normal_text = str(teks_lama).replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ")
    if not PATTERN_PIUTANG.search(normal_text) and not MARKER_RINCIAN.search(normal_text):
        return teks_lama, False, False, 0

    baris_list = normal_text.split("\n")
    baris_baru = []
    ada_perubahan = False
    in_rincian_section = False
    data_started = False
    warnings_count = 0

    for baris in baris_list:
        stripped = baris.strip()

        if MARKER_RINCIAN.search(baris):
            in_rincian_section = True
            data_started = False
            baris_baru.append(baris)
            continue

        if rewrite_note_val:
            m_piutang = PATTERN_PIUTANG.match(baris)
            if m_piutang:
                nilai_piutang_lama = parse_angka_desimal(m_piutang.group(2))
                if (
                    nilai_piutang_lama is None
                    or abs(nilai_piutang_lama - total_sisa) >= Decimal("0.001")
                ):
                    baru_str = format_angka_indo(total_sisa)
                    baris = f"{m_piutang.group(1)}{baru_str}{m_piutang.group(3)}"
                    ada_perubahan = True
                baris_baru.append(baris)
                continue

        if in_rincian_section:
            if not data_started:
                if not stripped or re.fullmatch(r"[=\-_*]+", stripped):
                    baris_baru.append(baris)
                    continue
            elif re.fullmatch(r"[=\-_*]{5,}", stripped):
                in_rincian_section = False
                baris_baru.append(baris)
                continue

            m_faktur = PATTERN_FAKTUR_NOTE.match(baris)
            if m_faktur:
                data_started = True
                no_faktur_note = m_faktur.group("no_faktur")
                tgl_faktur_note = m_faktur.group("tgl_faktur")
                nilai_str_note = m_faktur.group("nilai")
                rest = m_faktur.group("rest")
                sep_default = (
                    "\t"
                    if ("\t" in rest or "\t" in m_faktur.group("sep1") or "\t" in m_faktur.group("sep2"))
                    else " "
                )
                nilai_note = parse_angka_desimal(nilai_str_note)

                r_match = cocokkan_baris_faktur(
                    no_faktur_note, tgl_faktur_note, nilai_note, rows_excel
                )
                if r_match is not None:
                    if (
                        rewrite_note_val
                        and nilai_note is not None
                        and abs(nilai_note - r_match["origin_sisa"]) >= Decimal("0.001")
                    ):
                        nilai_str_note = format_angka_indo(r_match["origin_sisa"])
                        ada_perubahan = True

                    cek_raw = r_match["cek_raw"]
                    cek_low = cek_raw.lower()
                    cek_dec = r_match["cek_dec"]

                    if not cek_raw or cek_low == "belum lunas":
                        if (
                            PATTERN_TTP_BYR.search(rest)
                            and r_match["origin_faktur"] is not None
                            and r_match["origin_faktur"] > 0
                            and abs(r_match["origin_faktur"] - r_match["origin_sisa"])
                            < Decimal("0.001")
                        ):
                            print(
                                f"--> Peringatan [{cell_address}] {no_faktur_note}: catatan memuat "
                                f"Ttp Byr, namun Cek='{cek_raw or 'kosong'}' dan "
                                f"Origin Faktur == Origin Sisa."
                            )
                            warnings_count += 1
                    elif cek_low == "lunas":
                        if not PATTERN_LUNAS_END.search(rest):
                            rest = f"{rest.rstrip()}{sep_default}Lunas"
                            ada_perubahan = True
                    elif cek_dec is not None:
                        ttp_str = format_angka_indo(cek_dec)
                        m_ttp = PATTERN_TTP_BYR.search(rest)
                        if m_ttp:
                            existing_ttp = parse_angka_desimal(m_ttp.group(2))
                            if (
                                existing_ttp is None
                                or abs(existing_ttp - cek_dec) >= Decimal("0.001")
                            ):
                                rest = (
                                    rest[: m_ttp.start()]
                                    + f"Ttp Byr: {ttp_str}"
                                    + rest[m_ttp.end() :]
                                )
                                ada_perubahan = True
                        else:
                            m_umur = PATTERN_UMUR_HARI.search(rest)
                            if m_umur:
                                rest = (
                                    rest[: m_umur.start()]
                                    + f"{m_umur.group(1)}Ttp Byr: {ttp_str}"
                                    + f"{m_umur.group(1)}{m_umur.group(2)}"
                                )
                            else:
                                rest = f"{rest.rstrip()}{sep_default}Ttp Byr: {ttp_str}"
                            ada_perubahan = True

                    if rewrite_note_val and has_umur_jt_col:
                        origin_umur_jt = r_match["origin_umur_jt"]
                        umur_changed = False
                        if origin_umur_jt is not None:
                            rest, umur_changed = terapkan_umur_jt(
                                rest, origin_umur_jt, False, sep_default
                            )
                        elif cek_low == "lunas":
                            if umur_lunas_mode == "zero":
                                rest, umur_changed = terapkan_umur_jt(
                                    rest, Decimal("0"), False, sep_default
                                )
                            elif umur_lunas_mode == "remove":
                                rest, umur_changed = terapkan_umur_jt(
                                    rest, None, True, sep_default
                                )
                        if umur_changed:
                            ada_perubahan = True

                    baris = (
                        f"{m_faktur.group('indent')}"
                        f"{no_faktur_note}"
                        f"{m_faktur.group('sep1')}"
                        f"{tgl_faktur_note}"
                        f"{m_faktur.group('sep2')}"
                        f"{nilai_str_note}"
                        f"{rest}"
                    )

        baris_baru.append(baris)

    return "\n".join(baris_baru), ada_perubahan, True, warnings_count


def jalankan_writeback(cfg, gc):
    label = cfg["sheet_name"] or "SS"
    print(f"--> Write back Spreadsheets: {label}")

    file_target = cari_file_excel_dinamis(cfg["sheet_name"])
    if not file_target:
        print("--> Lewati: file Excel dengan pola 'Hasil_Ekstrak_Rincian*_temp.xlsx' tidak ditemukan.")
        return

    print(f"--> Membaca data hasil analisis dari: {file_target}")
    excel_groups, group_meta, skipped_excel, has_umur_jt_col = muat_grup_excel(
        file_target,
        cfg["ex_dt_name"],
        cfg["ex_sales_name"],
        cfg["ex_cust_name"],
    )
    if skipped_excel:
        print(f"--> {skipped_excel} baris Excel ('Tidak Ada Rincian' dengan nilai 0) diabaikan.")
    if not excel_groups:
        print("--> Lewati: tidak ada data valid di file Excel.")
        return

    try:
        print(f"--> Menghubungkan ke Google Sheets {label}...")
        sh = gc.open_by_url(cfg["url"])
        ws = sh.worksheet(cfg["sheet_name"])
    except Exception as e:
        print(f"--> Error gagal membuka Google Sheets: {e}")
        return

    all_values = ws.get_all_values()
    if not all_values:
        print("--> Lewati Google Sheets kosong.")
        return

    header_map = {normalize_header(h): idx for idx, h in enumerate(all_values[0])}

    col_dt_idx = find_ss_col(header_map, cfg["ss_dt_name"], 0, cfg["ss_dt_name"])
    col_sales_idx = find_ss_col(header_map, cfg["ss_sales_name"], 1, cfg["ss_sales_name"])
    col_cust_idx = find_ss_col(header_map, cfg["ss_cust_name"], 2, cfg["ss_cust_name"])
    target_col_idx = find_ss_col(header_map, cfg["col_target"], None, cfg["col_target"])

    if target_col_idx == -1:
        print(f"--> Error: kolom target '{cfg['col_target']}' tidak ditemukan di Google Sheets.")
        return

    print(f"--> Kolom target '{cfg['col_target']}' ditemukan pada kolom ke-{target_col_idx + 1}.")

    use_number_format = True
    if cfg["rep_value"]:
        locale_ss = ambil_locale_spreadsheet(sh)
        use_number_format = is_dot_thousand_locale(locale_ss)
        mode_lbl = "numberFormat" if use_number_format else "teks"
        print(f"--> Locale SS: {locale_ss or 'default'} | Mode ribuan titik: {mode_lbl}")

    if cfg["rewrite_note_val"] and has_umur_jt_col:
        print(
            f"--> Mode umur JT untuk faktur Lunas tanpa Origin Umur JT: {cfg['umur_lunas_mode']}"
        )

    dt_serials = ambil_serial_kolom_dt(ws, col_dt_idx, len(all_values))

    print("--> Mengambil catatan (cell notes) dari Google Sheets...")
    cell_notes = ambil_semua_catatan(ws)

    gs_rows = []
    gs_by_party = {}
    for r_idx in range(1, len(all_values)):
        row_gs = all_values[r_idx]
        raw_dt_fmt = row_gs[col_dt_idx] if col_dt_idx < len(row_gs) else ""
        serial_idx = r_idx - 1
        raw_dt_serial = dt_serials[serial_idx] if serial_idx < len(dt_serials) else None

        dt_obj = parse_timestamp_dt(raw_dt_serial) if raw_dt_serial is not None else None
        if dt_obj is None:
            dt_obj = parse_timestamp_dt(raw_dt_fmt)
        dt_norm = format_dt_key(dt_obj) if dt_obj is not None else normalize_text(raw_dt_fmt)

        raw_sales = row_gs[col_sales_idx] if col_sales_idx < len(row_gs) else ""
        raw_cust = row_gs[col_cust_idx] if col_cust_idx < len(row_gs) else ""
        sales_norm = normalize_text(raw_sales)
        cust_norm = normalize_text(raw_cust)

        if not dt_norm and not sales_norm and not cust_norm:
            continue

        item = {
            "r_idx": r_idx,
            "row_gs": row_gs,
            "raw_dt": raw_dt_fmt,
            "dt_obj": dt_obj,
            "dt_norm": dt_norm,
            "raw_sales": raw_sales,
            "raw_cust": raw_cust,
            "sales_norm": sales_norm,
            "cust_norm": cust_norm,
            "matched_key": None,
            "match_mode": "",
            "match_diff": 0,
        }
        gs_rows.append(item)
        gs_by_party.setdefault((sales_norm, cust_norm), []).append(item)

    matched_excel_keys = cocokkan_baris_ss_ke_excel(gs_rows, excel_groups, group_meta)

    updates_values = {}
    format_requests = []
    updates_notes = {}
    matched_count = 0
    skipped_note_count = 0
    total_warnings = 0

    for item in gs_rows:
        key = item["matched_key"]
        if key is None:
            continue

        r_idx = item["r_idx"]
        row_gs = item["row_gs"]
        rows_excel = excel_groups[key]
        matched_count += 1
        cell_address = rowcol_to_a1(r_idx + 1, target_col_idx + 1)

        if item["match_mode"] != "exact":
            print(
                f"--> Info cocok {item['match_mode']} ({item['match_diff']} dtk) "
                f"[{cell_address}] {item['raw_dt']} | {item['raw_sales']} | {item['raw_cust']}"
            )

        total_sisa = sum((r["origin_sisa"] for r in rows_excel), Decimal("0"))

        if cfg["rep_value"]:
            current_cell_raw = row_gs[target_col_idx] if target_col_idx < len(row_gs) else ""
            current_val = parse_angka_desimal(current_cell_raw)
            val_changed = current_val is None or abs(current_val - total_sisa) >= Decimal("0.001")
            fmt_needed = needs_dot_format(current_cell_raw, total_sisa)
            if val_changed or fmt_needed:
                if use_number_format:
                    updates_values[cell_address] = to_sheet_number(total_sisa)
                    format_requests.append(
                        buat_request_format_angka(
                            ws.id,
                            r_idx,
                            target_col_idx,
                            get_number_format_pattern(total_sisa),
                        )
                    )
                else:
                    if abs(total_sisa) >= 1000 or total_sisa != total_sisa.to_integral_value():
                        updates_values[cell_address] = format_angka_indo(total_sisa)
                    else:
                        updates_values[cell_address] = to_sheet_number(total_sisa)

        note_lama = ""
        if r_idx < len(cell_notes) and target_col_idx < len(cell_notes[r_idx]):
            note_lama = cell_notes[r_idx][target_col_idx]

        note_baru, ada_ubah, format_valid, warn_cnt = proses_pembaharuan_teks_catatan(
            note_lama,
            rows_excel,
            total_sisa,
            cfg["rewrite_note_val"],
            cell_address,
            cfg["umur_lunas_mode"],
            has_umur_jt_col,
        )
        total_warnings += warn_cnt
        if not format_valid:
            skipped_note_count += 1
            print(
                f"--> Lewati catatan [{cell_address}] ({item['raw_cust']}): "
                "catatan kosong atau format tidak standar."
            )
        elif ada_ubah:
            updates_notes[cell_address] = note_baru

    unmatched_keys = [k for k in group_meta if k not in matched_excel_keys]
    print(f"--> Total grup Excel valid: {len(group_meta)} | Cocok di SS: {matched_count}")

    if unmatched_keys:
        print(f"--> Peringatan: {len(unmatched_keys)} grup Excel tidak ditemukan di SS:")
        for key in unmatched_keys:
            meta = group_meta[key]
            party_matches = gs_by_party.get((meta["sales_norm"], meta["cust_norm"]), [])
            hint = ""
            if party_matches and meta["dt_obj"] is not None:
                with_dt = [p for p in party_matches if p["dt_obj"] is not None]
                if with_dt:
                    closest = min(
                        with_dt,
                        key=lambda p: abs((p["dt_obj"] - meta["dt_obj"]).total_seconds()),
                    )
                    diff_s = int(round(abs((closest["dt_obj"] - meta["dt_obj"]).total_seconds())))
                    hint = f" | terdekat di SS baris {closest['r_idx'] + 1}: {closest['raw_dt']} (selisih {diff_s} dtk)"
            print(
                f"-->   - {meta['raw_dt']} (norm: {meta['dt_norm']}) | "
                f"{meta['raw_sales']} | {meta['raw_cust']}{hint}"
            )

    if updates_values:
        print(f"--> Mengirimkan {len(updates_values)} pembaruan nilai sel secara BATCH ke Google Sheets...")
        payload = [
            {"range": addr, "values": [[val]]}
            for addr, val in updates_values.items()
        ]
        ws.batch_update(payload, value_input_option="RAW")
        print(f"--> Berhasil memperbarui {len(updates_values)} nilai sel pada kolom '{cfg['col_target']}'!")
    else:
        print("--> Tidak ada perubahan nilai sel yang perlu diperbarui.")

    if format_requests:
        print(f"--> Menerapkan format titik ribuan ke {len(format_requests)} sel...")
        try:
            ws.spreadsheet.batch_update({"requests": format_requests})
            print(f"--> Berhasil menerapkan format titik ribuan pada {len(format_requests)} sel!")
        except Exception as e:
            print(f"--> Peringatan gagal menerapkan format titik ribuan: {e}")

    if updates_notes:
        print(f"--> Mengirimkan {len(updates_notes)} pembaruan catatan (notes) secara BATCH ke Google Sheets...")
        ws.update_notes(updates_notes)
        print(f"--> Berhasil memperbarui {len(updates_notes)} catatan pada Google Sheets {label}!")
    else:
        print("--> Tidak ada perubahan teks catatan baru yang perlu diperbarui.")

    if skipped_note_count:
        print(f"--> Catatan dilewati (kosong/tidak standar): {skipped_note_count}")
    if total_warnings:
        print(f"--> Total peringatan konsistensi Ttp Byr: {total_warnings}")


def main():
    if not os.path.exists(CONFIG_FILE):
        print(f"--> Error file konfigurasi '{CONFIG_FILE}' tidak ditemukan!")
        input("\nTekan Enter untuk keluar...")
        return

    if not os.path.exists(CREDENTIALS_FILE):
        print(f"--> Error file '{CREDENTIALS_FILE}' tidak ditemukan!")
        input("\nTekan Enter untuk keluar...")
        return

    config = configparser.ConfigParser(interpolation=None)
    config.read(CONFIG_FILE, encoding="utf-8")

    if not config.has_section("SS"):
        print("--> Lewati section [SS] tidak ditemukan di config.conf!")
        input("\nTekan Enter untuk keluar...")
        return

    if not is_true_flag(config.get("SS", "wback", fallback="No")):
        print("--> Lewati keterangan 'wback' pada config.conf diset 'No'. Writeback dilewati.")
        input("\nTekan Enter untuk keluar...")
        return

    url = config.get("SS", "url", fallback="").strip()
    if not url:
        print("--> Lewati 'url' di config.conf kosong. Writeback dilewati.")
        input("\nTekan Enter untuk keluar...")
        return

    ex_dt_name, ss_dt_name = parse_mapping(
        config.get("SS", "wback_ex_to_ss_dt", fallback="Tgl Input|Timestamp").strip(),
        "Tgl Input",
        "Timestamp",
    )
    ex_sales_name, ss_sales_name = parse_mapping(
        config.get("SS", "wback_ex_to_ss_sales", fallback="Nama|Nama Sales").strip(),
        "Nama",
        "Nama Sales",
    )
    ex_cust_name, ss_cust_name = parse_mapping(
        config.get("SS", "wback_ex_to_ss_cust", fallback="Toko|Nama dan Kota Customer").strip(),
        "Toko",
        "Nama dan Kota Customer",
    )

    raw_umur_lunas = config.get("SS", "wback-umur-lunas", fallback="keep").strip()
    umur_lunas_mode, umur_lunas_valid = parse_umur_lunas_mode(raw_umur_lunas)
    if not umur_lunas_valid:
        print(
            f"--> Peringatan: nilai 'wback-umur-lunas' ('{raw_umur_lunas}') "
            "tidak dikenali. Menggunakan fallback 'keep'."
        )

    cfg = {
        "url": url,
        "sheet_name": config.get("SS", "url-sn", fallback="Sheet1").strip() or "Sheet1",
        "col_target": (
            config.get("SS", "wback-col", fallback="Nominal Nota Belum Lunas").strip()
            or "Nominal Nota Belum Lunas"
        ),
        "rep_value": is_true_flag(config.get("SS", "wback-rep-value", fallback="No")),
        "rewrite_note_val": is_true_flag(config.get("SS", "wback-rewrite-val", fallback="No")),
        "umur_lunas_mode": umur_lunas_mode,
        "ex_dt_name": ex_dt_name,
        "ss_dt_name": ss_dt_name,
        "ex_sales_name": ex_sales_name,
        "ss_sales_name": ss_sales_name,
        "ex_cust_name": ex_cust_name,
        "ss_cust_name": ss_cust_name,
    }

    print("--> Melakukan autentikasi Google API via credentials.json...")
    try:
        gc = gspread.service_account(filename=CREDENTIALS_FILE)
    except Exception as e:
        print(f"--> Error gagal melakukan autentikasi Google API: {e}")
        input("\nTekan Enter untuk keluar...")
        return

    jalankan_writeback(cfg, gc)
    print("--> Seluruh proses writeback selesai.")
    input("\nTekan Enter untuk keluar...")


if __name__ == "__main__":
    main()
