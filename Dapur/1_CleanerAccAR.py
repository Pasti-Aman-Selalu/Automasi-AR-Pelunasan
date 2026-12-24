import datetime
import re
import numpy as np
import pandas as pd

indo_months_in = {
    'jan': 'Jan', 'januari': 'Jan', 'january': 'Jan',
    'feb': 'Feb', 'peb': 'Feb', 'februari': 'Feb', 'pebruari': 'Feb', 'february': 'Feb',
    'mar': 'Mar', 'maret': 'Mar', 'march': 'Mar',
    'apr': 'Apr', 'april': 'Apr',
    'mei': 'May', 'may': 'May',
    'jun': 'Jun', 'juni': 'Jun', 'june': 'Jun',
    'jul': 'Jul', 'juli': 'Jul', 'july': 'Jul',
    'agu': 'Aug', 'ags': 'Aug', 'agt': 'Aug', 'aug': 'Aug', 'agustus': 'Aug', 'august': 'Aug',
    'sep': 'Sep', 'sept': 'Sep', 'september': 'Sep',
    'okt': 'Oct', 'oct': 'Oct', 'oktober': 'Oct', 'october': 'Oct',
    'nop': 'Nov', 'nov': 'Nov', 'nopember': 'Nov', 'november': 'Nov',
    'des': 'Dec', 'dec': 'Dec', 'desember': 'Dec', 'december': 'Dec',
}

indo_months_out = {
    1: 'Jan', 2: 'Feb', 3: 'Mar', 4: 'Apr', 5: 'Mei', 6: 'Jun',
    7: 'Jul', 8: 'Agu', 9: 'Sep', 10: 'Okt', 11: 'Nov', 12: 'Des',
}


def format_tgl_indo(dt):
    return f"{dt.day:02d} {indo_months_out[dt.month]} {dt.year}"


def parse_tgl_faktur(val):
    if pd.isna(val):
        return np.nan
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        return format_tgl_indo(val)
    if isinstance(val, (int, float, np.integer, np.floating)) and not isinstance(val, bool):
        if 1 <= float(val) <= 100000:
            try:
                dt = pd.to_datetime(float(val), unit='D', origin='1899-12-30')
                return format_tgl_indo(dt)
            except Exception:
                return str(val).strip()
    val_str = str(val).strip()
    if val_str.lower() in ['', 'nan', 'none', 'nat', '-']:
        return np.nan
    normalized = re.sub(
        r'[A-Za-z]+',
        lambda m: indo_months_in.get(m.group(0).lower(), m.group(0)),
        val_str,
    )
    normalized = re.sub(r'([A-Za-z])\.', r'\1', normalized)
    normalized = re.sub(r'\s+', ' ', normalized).strip()
    iso_match = re.match(r'^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s.*)?$', normalized)
    try:
        if iso_match:
            dt = pd.to_datetime(
                f"{iso_match.group(1)}-{iso_match.group(2)}-{iso_match.group(3)}",
                format='%Y-%m-%d',
            )
        else:
            dt = pd.to_datetime(normalized, dayfirst=True)
        if pd.isna(dt):
            return val_str
        return format_tgl_indo(dt)
    except Exception:
        return val_str


def parse_to_float(val):
    if pd.isna(val) or str(val).strip() == "":
        return np.nan
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    s = str(val).strip()
    if '.' in s and ',' in s:
        if s.rfind(',') > s.rfind('.'):
            s = s.replace('.', '').replace(',', '.')
        else:
            s = s.replace(',', '')
    elif ',' in s:
        if len(s) - s.rfind(',') <= 3:
            s = s.replace(',', '.')
        else:
            s = s.replace(',', '')
    elif '.' in s:
        if s.count('.') > 1 or (len(s) - s.rfind('.') == 4):
            s = s.replace('.', '')
    try:
        return float(s)
    except Exception:
        return np.nan


def clean_data_autofit(input_file, output_file):
    print(f"--> Sedang memproses file: {input_file}...")
    try:
        try:
            df = pd.read_excel(input_file, header=None, engine='calamine')
        except (ImportError, ValueError):
            df = pd.read_excel(input_file, header=None)
    except Exception as e:
        print(f"--> Error membaca file: {e}")
        return

    header_fallbacks = {
        "No. Faktur": ["No. Faktur"],
        "Tgl Faktur": ["Tgl Faktur"],
        "Jatuh Tempo": ["Jatuh Tempo"],
        "Kode": ["No. Pelanggan", "NOPEL"],
        "Nama Pelanggan": ["Nama Pelanggan", "Nama"],
        "Nilai Faktur": ["Nilai Faktur"],
        "Sisa Piutang": ["Sisa Piutang", "Terutang"],
        "Umur JT": ["Umur JT", "Umur", "JT Hari"],
        "Sales": ["Sales", "Nama Penjual"],
        "Negara Pelanggan": ["Negara Pelanggan", "Alamat 1 Pelanggan", "Alamat 1"],
    }

    found_headers = {}
    for i in range(min(150, len(df))):
        for j in range(len(df.columns)):
            val = str(df.iat[i, j]).strip()
            if val and val not in found_headers:
                found_headers[val] = (i, j)

    if "No. Faktur" not in found_headers:
        print("--> Error: Kolom No. Faktur tidak ditemukan.")
        return

    start_row = found_headers["No. Faktur"][0]

    col_map = {}
    for key, fallbacks in header_fallbacks.items():
        for fb in fallbacks:
            if fb in found_headers:
                col_map[key] = found_headers[fb][1]
                break

    col_faktur_idx = col_map["No. Faktur"]
    df_data = df.iloc[start_row + 1:].copy()

    df_data[col_faktur_idx] = df_data[col_faktur_idx].astype(str).str.strip()
    kondisi_kosong_faktur = df_data[col_faktur_idx].str.lower().isin(['nan', 'none', ''])
    df_data.loc[kondisi_kosong_faktur, col_faktur_idx] = np.nan

    df_clean = df_data.dropna(subset=[col_faktur_idx]).copy()

    header_labels = ["No. Faktur", "Faktur", "No.", "Total", "Halaman", "Page", "Tanggal"]
    df_clean = df_clean[
        ~df_clean[col_faktur_idx].astype(str).str.contains('|'.join(header_labels), case=False, na=False)
    ]

    if "Kode" in col_map:
        col_kode_idx = col_map["Kode"]
        df_clean[col_kode_idx] = df_clean[col_kode_idx].astype(str).str.strip()
        kondisi_kosong_kode = df_clean[col_kode_idx].str.lower().isin(['nan', 'none', ''])
        df_clean.loc[kondisi_kosong_kode, col_kode_idx] = np.nan
        df_clean = df_clean.dropna(subset=[col_kode_idx]).copy()

    def get_col_data(key_name):
        if key_name in col_map:
            return df_clean[col_map[key_name]]
        return np.nan

    temp_df = pd.DataFrame({
        "Kode Pelanggan": get_col_data("Kode"),
        "No. Faktur": get_col_data("No. Faktur"),
        "Tgl Faktur": get_col_data("Tgl Faktur"),
        "_SS_1": np.nan,
        "Jatuh Tempo": get_col_data("Jatuh Tempo"),
        "_SS_2": np.nan,
        "Nilai Faktur": get_col_data("Nilai Faktur"),
        "Sisa Piutang": get_col_data("Sisa Piutang"),
        "Umur JT": get_col_data("Umur JT"),
        "Nama Pelanggan": get_col_data("Nama Pelanggan"),
        "Nama Penjual": get_col_data("Sales"),
        "Nama Kontak": get_col_data("Negara Pelanggan"),
    })
    
    # temp_df["No. Faktur"] = temp_df["No. Faktur"].astype(str).str.replace('INV/FPAS/', '', regex=False)
    temp_df["Tgl Faktur"] = temp_df["Tgl Faktur"].apply(parse_tgl_faktur)
    temp_df["Jatuh Tempo"] = temp_df["Jatuh Tempo"].apply(parse_tgl_faktur)

    cols_to_clean = ['Nilai Faktur', 'Sisa Piutang']
    for col in cols_to_clean:
        if col in temp_df.columns:
            temp_df[col] = temp_df[col].apply(parse_to_float)

    final_headers = [
        "Kode Pelanggan",
        "No. Faktur",
        "Tgl Faktur",
        "SS",
        "Jatuh Tempo",
        "SS",
        "Nilai Faktur",
        "Sisa Piutang",
        "Umur JT",
        "Nama Pelanggan",
        "Nama Penjual",
        "Nama Kontak",
    ]
    temp_df.columns = final_headers
    df_final = temp_df.reset_index(drop=True)

    try:
        with pd.ExcelWriter(output_file, engine='xlsxwriter') as writer:
            df_final.to_excel(writer, index=False, sheet_name='Data Bersih')
            workbook = writer.book
            worksheet = writer.sheets['Data Bersih']

            format_angka = workbook.add_format({'num_format': '#,##0.00'})

            for i in range(len(df_final.columns)):
                col_name = df_final.columns[i]
                col_data = df_final.iloc[:, i]

                panjang_maksimal = (
                    col_data.apply(lambda x: len(str(x)) if pd.notna(x) else 0).max()
                    if not df_final.empty
                    else 0
                )
                max_len = max(panjang_maksimal, len(col_name)) + 2

                if col_name in cols_to_clean:
                    worksheet.set_column(i, i, max_len, format_angka)
                else:
                    worksheet.set_column(i, i, max_len)

        print(f"--> SUKSES! File tersimpan di: {output_file}")
    except Exception as e:
        print(f"--> Error saat menyimpan file: {e}")

    return df_final


input_filename = 'Piutang.xls'
output_filename = 'Piutang_clean_temp.xlsx'

if __name__ == "__main__":
    clean_data_autofit(input_filename, output_filename)