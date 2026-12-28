import glob
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime

base_dir = os.path.dirname(os.path.abspath(__file__))
dapur_dir = os.path.join(base_dir, "Dapur")
piutang_name = "Piutang.xls"
piutang_src = os.path.join(base_dir, piutang_name)
piutang_dst = os.path.join(dapur_dir, piutang_name)
output_patterns = (
    "ORDER Pending*_temp.xlsx",
    "Hasil_Ekstrak_Rincian*_temp.xlsx",
)
required_dapur_files = [
    "0_DownloaderData.py",
    "1_CleanerAccAR.py",
    "2_Hapus dan Filter Data.py",
    "3_Ekstrak Komen.py",
    "4_LookupDatas.py",
    "5_AddPayToSS.py",
    "credentials.json",
    "config.conf",
    "__init__.py",
]

missing_items = []

if not os.path.exists(piutang_src):
    missing_items.append(piutang_src)

if not os.path.exists(dapur_dir):
    missing_items.append(dapur_dir)
else:
    for f in required_dapur_files:
        file_path = os.path.join(dapur_dir, f)
        if not os.path.exists(file_path):
            missing_items.append(file_path)

if missing_items:
    print("--> Proses digagalkan. File atau folder berikut tidak ditemukan:")
    for item in missing_items:
        print(f"--> {item}")
    input("--> Tekan Enter untuk keluar...")
    sys.exit(1)

for ext in ("*.xls", "*.xlsx"):
    for file_path in glob.glob(os.path.join(dapur_dir, ext)):
        try:
            os.remove(file_path)
        except OSError as e:
            print(f"--> Gagal menghapus file lama {os.path.basename(file_path)}: {e}")
            input("--> Tekan Enter untuk keluar...")
            sys.exit(1)

shutil.copy2(piutang_src, piutang_dst)
print(f"--> File {piutang_name} berhasil disalin ke folder Dapur.")

scripts_to_run = [
    "0_DownloaderData.py",
    "1_CleanerAccAR.py",
    "2_Hapus dan Filter Data.py",
    "3_Ekstrak Komen.py",
    "4_LookupDatas.py",
    "5_AddPayToSS.py",
]

current_dir = os.getcwd()
os.chdir(dapur_dir)

current_script = ""
try:
    for script in scripts_to_run:
        current_script = script
        print(f"--> Menjalankan {script}...")
        subprocess.run([sys.executable, script], check=True)
except subprocess.CalledProcessError:
    print(f"--> Terjadi kesalahan saat menjalankan {current_script}. Proses dihentikan.")
    os.chdir(current_dir)
    input("--> Tekan Enter untuk keluar...")
    sys.exit(1)
finally:
    if os.getcwd() != current_dir:
        os.chdir(current_dir)

tanggal_hari_ini = datetime.now().strftime("%d%m%y")
moved_files = set()
failed_files = set()

for pattern in output_patterns:
    matched_files = sorted(glob.glob(os.path.join(dapur_dir, pattern)))
    if not matched_files:
        print(f"--> Gagal: Tidak ditemukan file {pattern} setelah proses.")
        continue

    for file_path in matched_files:
        abs_path = os.path.abspath(file_path)
        if abs_path in moved_files:
            continue

        file_name = os.path.basename(file_path)
        new_file_name, count = re.subn(
            r"_temp(\.xlsx)$",
            lambda m: f"_{tanggal_hari_ini}{m.group(1)}",
            file_name,
            flags=re.IGNORECASE,
        )
        if count == 0:
            stem, ext = os.path.splitext(file_name)
            new_file_name = f"{stem}_{tanggal_hari_ini}{ext}"

        dest_path = os.path.join(base_dir, new_file_name)
        try:
            if os.path.exists(dest_path):
                os.remove(dest_path)
            shutil.move(file_path, dest_path)
            moved_files.add(abs_path)
            print(f"--> File {file_name} berhasil dipindahkan menjadi {new_file_name}.")
        except OSError as e:
            failed_files.add(abs_path)
            print(f"--> Gagal memindahkan {file_name}: {e}")

for ext in ("*.xls", "*.xlsx"):
    for file_path in glob.glob(os.path.join(dapur_dir, ext)):
        abs_path = os.path.abspath(file_path)
        if abs_path in failed_files:
            print(f"--> Melewati hapus {os.path.basename(file_path)} karena gagal dipindahkan.")
            continue
        try:
            os.remove(file_path)
        except OSError as e:
            print(f"--> Peringatan gagal menghapus {os.path.basename(file_path)}: {e}")

if failed_files:
    print("--> Semua proses selesai dengan peringatan. Beberapa file di Dapur dipertahankan.")
else:
    print("--> Semua proses selesai dan folder Dapur telah dibersihkan.")
