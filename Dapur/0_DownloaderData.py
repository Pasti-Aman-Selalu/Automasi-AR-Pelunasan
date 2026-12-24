import configparser
import io
import os
import re
from copy import copy
from datetime import datetime
from urllib.parse import parse_qs, urlparse
from xml.etree import ElementTree as ET
import openpyxl
import requests
from openpyxl.styles import Color, Font, PatternFill
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import range_boundaries

THEME_SLOTS = [
    ("lt1", 0),
    ("dk1", 1),
    ("lt2", 2),
    ("dk2", 3),
    ("accent1", 4),
    ("accent2", 5),
    ("accent3", 6),
    ("accent4", 7),
    ("accent5", 8),
    ("accent6", 9),
    ("hlink", 10),
    ("folHlink", 11),
]

DEFAULT_THEME_RGB = {
    0: "FFFFFF",
    1: "000000",
    2: "EEECE1",
    3: "1F497D",
    4: "4F81BD",
    5: "C0504D",
    6: "9BBB59",
    7: "8064A2",
    8: "4BACC6",
    9: "F79646",
    10: "0000FF",
    11: "800080",
}


def extract_spreadsheet_id(url):
    if not url or "/d/" not in url:
        return None
    return url.split("/d/")[1].split("/")[0].strip()


def extract_gid_from_url(url):
    parsed = urlparse(url)
    query_params = parse_qs(parsed.query)
    if "gid" in query_params and query_params["gid"]:
        val = query_params["gid"][0].strip()
        if val.isdigit():
            return val
    fragment_params = parse_qs(parsed.fragment)
    if "gid" in fragment_params and fragment_params["gid"]:
        val = fragment_params["gid"][0].strip()
        if val.isdigit():
            return val
    if parsed.fragment.startswith("gid="):
        val = parsed.fragment.split("gid=", 1)[1].split("&", 1)[0].strip()
        if val.isdigit():
            return val
    return None


def clean_config_value(value):
    if value is None:
        return ""
    return str(value).strip().strip('"').strip("'")


def build_export_url(url, sheet_name=None, use_gid=True):
    base_id = extract_spreadsheet_id(url)
    if not base_id:
        return None
    export_url = f"https://docs.google.com/spreadsheets/d/{base_id}/export?format=xlsx"
    if not use_gid:
        return export_url
    sn_clean = clean_config_value(sheet_name)
    if sn_clean.isdigit():
        return f"{export_url}&gid={sn_clean}"
    url_gid = extract_gid_from_url(url)
    if url_gid:
        return f"{export_url}&gid={url_gid}"
    return export_url


def xml_local_name(tag):
    return tag.split("}", 1)[1] if "}" in tag else tag


def parse_theme_colors(theme_bytes):
    colors = dict(DEFAULT_THEME_RGB)
    if not theme_bytes:
        return colors
    try:
        root = ET.fromstring(theme_bytes)
    except ET.ParseError:
        return colors
    slot_map = dict(THEME_SLOTS)
    for elem in root.iter():
        if xml_local_name(elem.tag) == "clrScheme":
            for child in elem:
                name = xml_local_name(child.tag)
                if name not in slot_map:
                    continue
                for sub in child:
                    sub_name = xml_local_name(sub.tag)
                    if sub_name == "srgbClr" and sub.attrib.get("val"):
                        val = sub.attrib["val"].strip().upper()
                        if re.fullmatch(r"[0-9A-F]{6}", val):
                            colors[slot_map[name]] = val
                            break
                    if sub_name == "sysClr":
                        val = (sub.attrib.get("lastClr") or "").strip().upper()
                        if re.fullmatch(r"[0-9A-F]{6}", val):
                            colors[slot_map[name]] = val
                            break
            break
    return colors


def fix_theme_dk1(theme_bytes):
    if not theme_bytes:
        return theme_bytes, False
    text = theme_bytes.decode("utf-8", errors="ignore")
    pattern = re.compile(
        r"(<(?:[A-Za-z_][\w.-]*:)?dk1\b[^>]*>)(.*?)(</(?:[A-Za-z_][\w.-]*:)?dk1>)",
        re.DOTALL,
    )
    match = pattern.search(text)
    if not match:
        return theme_bytes, False
    inner = match.group(2)
    fixed_inner = re.sub(
        r'(<(?:[A-Za-z_][\w.-]*:)?srgbClr\b[^>]*\bval=["\'])([0-9A-Fa-f]{6})(["\'])',
        r"\g<1>000000\g<3>",
        inner,
    )
    fixed_inner = re.sub(
        r'(<(?:[A-Za-z_][\w.-]*:)?sysClr\b[^>]*\blastClr=["\'])([0-9A-Fa-f]{6})(["\'])',
        r"\g<1>000000\g<3>",
        fixed_inner,
    )
    if fixed_inner == inner:
        return theme_bytes, False
    new_text = text[: match.start(2)] + fixed_inner + text[match.end(2) :]
    return new_text.encode("utf-8"), True


def apply_tint_to_rgb(hex_rgb, tint):
    if not tint:
        return hex_rgb
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    if tint < 0:
        factor = 1.0 + tint
        r, g, b = r * factor, g * factor, b * factor
    else:
        r = r + (255.0 - r) * tint
        g = g + (255.0 - g) * tint
        b = b + (255.0 - b) * tint
    r = max(0, min(255, round(r)))
    g = max(0, min(255, round(g)))
    b = max(0, min(255, round(b)))
    return f"{r:02X}{g:02X}{b:02X}"


def resolve_color_rgb(color, theme_colors, indexed_colors):
    if color is None:
        return None
    if color.type == "rgb" and color.rgb:
        val = color.rgb.upper()
        if len(val) == 8:
            if val == "00000000":
                return None
            hex6 = val[2:]
        elif len(val) == 6:
            hex6 = val
        else:
            return None
        return apply_tint_to_rgb(hex6, color.tint or 0.0)
    if color.type == "theme" and color.theme is not None:
        base = theme_colors.get(color.theme)
        if base:
            return apply_tint_to_rgb(base, color.tint or 0.0)
    if color.type == "indexed" and color.indexed is not None:
        idx = color.indexed
        if idx == 64:
            return None
        if 0 <= idx < len(indexed_colors):
            raw_idx = indexed_colors[idx].upper()
            hex6 = raw_idx[2:] if len(raw_idx) == 8 else raw_idx
            return apply_tint_to_rgb(hex6, color.tint or 0.0)
    return None


def rgb_luminance(hex_rgb):
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b


def get_cell_bg_rgb(cell, theme_colors, indexed_colors):
    fill = cell.fill
    if not fill or not fill.fill_type or fill.fill_type == "none":
        return "FFFFFF"
    if fill.fill_type == "solid":
        rgb = resolve_color_rgb(fill.fgColor, theme_colors, indexed_colors)
        if rgb:
            return rgb
        rgb = resolve_color_rgb(fill.bgColor, theme_colors, indexed_colors)
        if rgb:
            return rgb
        if fill.fgColor and fill.fgColor.type == "rgb" and fill.fgColor.rgb == "00000000":
            return "000000"
        return "FFFFFF"
    return resolve_color_rgb(fill.fgColor, theme_colors, indexed_colors) or "FFFFFF"


def normalize_theme_font_colors(wb, ws, theme_colors):
    indexed_colors = list(wb._colors) if wb._colors else list(COLOR_INDEX)
    font_cache = {}
    fixed_count = 0
    for row in ws.iter_rows():
        for cell in row:
            font = cell.font
            if not font:
                continue
            fc = font.color
            if fc is None or fc.type != "theme" or fc.theme != 1:
                continue
            bg_rgb = get_cell_bg_rgb(cell, theme_colors, indexed_colors)
            is_dark = rgb_luminance(bg_rgb) < 140
            tint_val = round(float(fc.tint or 0.0), 4)
            cache_key = (
                font.name,
                font.sz,
                font.b,
                font.i,
                font.u,
                font.strike,
                font.vertAlign,
                font.family,
                font.charset,
                font.scheme,
                is_dark,
                tint_val,
            )
            new_font = font_cache.get(cache_key)
            if new_font is None:
                new_font = copy(font)
                if is_dark:
                    new_font.color = Color(rgb="FFFFFFFF")
                else:
                    hex_dark = apply_tint_to_rgb("000000", tint_val)
                    new_font.color = Color(rgb=f"FF{hex_dark}")
                font_cache[cache_key] = new_font
            cell.font = new_font
            fixed_count += 1
    return fixed_count


def is_valid_color(color):
    if color is None:
        return False
    if color.type == "rgb":
        return bool(color.rgb) and color.rgb != "00000000"
    if color.type == "indexed":
        return color.indexed is not None and color.indexed != 64
    if color.type == "theme":
        return color.theme is not None
    return False


def colors_equal(c1, c2):
    if c1 is None or c2 is None:
        return c1 is c2
    return (
        c1.type == c2.type
        and c1.rgb == c2.rgb
        and c1.theme == c2.theme
        and c1.indexed == c2.indexed
        and c1.tint == c2.tint
    )


def extract_dxf_fill(dxf):
    if not dxf or not dxf.fill or not isinstance(dxf.fill, PatternFill):
        return None
    fill = dxf.fill
    ptype = fill.patternType or "solid"
    if ptype == "none":
        return None
    for candidate in (fill.bgColor, fill.fgColor):
        if is_valid_color(candidate):
            return PatternFill(fill_type=ptype, fgColor=copy(candidate))
    return None


def has_explicit_fill(cell):
    fill = cell.fill
    if not fill or not fill.fill_type or fill.fill_type == "none":
        return False
    if is_valid_color(fill.fgColor) or is_valid_color(fill.bgColor):
        return True
    return fill.fill_type == "solid"


def has_explicit_font_color(cell, default_font_color):
    fc = cell.font.color if cell.font else None
    if fc is None or fc.auto:
        return False
    if fc.type == "indexed" and fc.indexed == 64:
        return False
    if default_font_color is not None and colors_equal(fc, default_font_color):
        return False
    if fc.type == "rgb" and fc.rgb is not None:
        return True
    if fc.type in ("theme", "indexed"):
        return True
    return False


def get_table_style_map(wb, tbl):
    dxfs = wb._differential_styles.styles if wb._differential_styles else []
    mapping = {}
    if tbl.tableStyleInfo and wb._table_styles and wb._table_styles.tableStyle:
        target_name = tbl.tableStyleInfo.name
        for ts in wb._table_styles.tableStyle:
            if ts.name == target_name and ts.tableStyleElement:
                for el in ts.tableStyleElement:
                    if el.dxfId is not None and 0 <= el.dxfId < len(dxfs):
                        mapping[el.type] = dxfs[el.dxfId]
                break
    if tbl.dataDxfId is not None and 0 <= tbl.dataDxfId < len(dxfs):
        mapping["wholeTable"] = dxfs[tbl.dataDxfId]
    if tbl.headerRowDxfId is not None and 0 <= tbl.headerRowDxfId < len(dxfs):
        mapping["headerRow"] = dxfs[tbl.headerRowDxfId]
    if tbl.totalsRowDxfId is not None and 0 <= tbl.totalsRowDxfId < len(dxfs):
        mapping["totalRow"] = dxfs[tbl.totalsRowDxfId]
    return mapping


def apply_table_dxf_to_cell(cell, primary, fallback, default_font_color):
    had_fill = has_explicit_fill(cell)
    if not had_fill:
        fill = extract_dxf_fill(primary) or extract_dxf_fill(fallback)
        if fill:
            cell.fill = fill
    if had_fill:
        return
    had_font_color = has_explicit_font_color(cell, default_font_color)
    font_src = None
    if primary and primary.font and primary.font.color is not None:
        font_src = primary.font
    elif fallback and fallback.font and fallback.font.color is not None:
        font_src = fallback.font
    bold_src = bool(
        (primary and primary.font and primary.font.b)
        or (fallback and fallback.font and fallback.font.b)
    )
    italic_src = bool(
        (primary and primary.font and primary.font.i)
        or (fallback and fallback.font and fallback.font.i)
    )
    new_font = copy(cell.font) if cell.font else Font()
    changed = False
    if font_src and not had_font_color and is_valid_color(font_src.color):
        new_font.color = copy(font_src.color)
        changed = True
    if bold_src and not new_font.b:
        new_font.b = True
        changed = True
    if italic_src and not new_font.i:
        new_font.i = True
        changed = True
    if changed:
        cell.font = new_font


def bake_and_remove_tables(wb, ws):
    default_font_color = wb._fonts[0].color if wb._fonts else None
    removed_names = []
    for tbl_name in list(ws.tables.keys()):
        tbl = ws.tables[tbl_name]
        removed_names.append(tbl_name)
        style_map = get_table_style_map(wb, tbl)
        if style_map and tbl.ref:
            min_col, min_row, max_col, max_row = range_boundaries(tbl.ref)
            header_count = tbl.headerRowCount if tbl.headerRowCount is not None else 1
            totals_count = tbl.totalsRowCount if tbl.totalsRowCount is not None else 0
            show_stripes = bool(tbl.tableStyleInfo and tbl.tableStyleInfo.showRowStripes)
            header_end = min_row + header_count - 1
            totals_start = max_row - totals_count + 1
            whole_dxf = style_map.get("wholeTable")
            for row_idx in range(min_row, max_row + 1):
                if row_idx <= header_end:
                    primary_dxf = style_map.get("headerRow") or whole_dxf
                elif totals_count > 0 and row_idx >= totals_start:
                    primary_dxf = style_map.get("totalRow") or whole_dxf
                elif show_stripes:
                    data_idx = row_idx - header_end - 1
                    if data_idx % 2 == 0:
                        primary_dxf = style_map.get("firstRowStripe") or whole_dxf
                    else:
                        primary_dxf = style_map.get("secondRowStripe") or whole_dxf
                else:
                    primary_dxf = whole_dxf
                for col_idx in range(min_col, max_col + 1):
                    cell = ws.cell(row=row_idx, column=col_idx)
                    apply_table_dxf_to_cell(cell, primary_dxf, whole_dxf, default_font_color)
        del ws.tables[tbl_name]
    return removed_names


def replace_broken_formulas(raw_bytes, target_title, ws, removed_tables):
    table_prefixes = [f"{name.lower()}[" for name in removed_tables]
    target_cells = {}
    for row in ws.iter_rows():
        for cell in row:
            val = cell.value
            if isinstance(val, str) and val.startswith("=") and not cell.hyperlink:
                val_lower = val.lower()
                if (
                    "!" in val
                    or "_xlfn." in val_lower
                    or any(prefix in val_lower for prefix in table_prefixes)
                ):
                    target_cells[(cell.row, cell.column)] = cell
    if not target_cells:
        return
    wb_val = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
    try:
        if target_title not in wb_val.sheetnames:
            return
        ws_val = wb_val[target_title]
        remaining = len(target_cells)
        for r_idx, row_vals in enumerate(ws_val.iter_rows(values_only=True), start=1):
            for c_idx, cached_val in enumerate(row_vals, start=1):
                key = (r_idx, c_idx)
                if key in target_cells:
                    if cached_val is not None:
                        target_cells[key].value = cached_val
                    remaining -= 1
                    if remaining == 0:
                        return
    finally:
        wb_val.close()


def find_target_sheet(wb, sheet_name):
    sn_clean = clean_config_value(sheet_name)
    if not sn_clean:
        return wb.worksheets[0] if wb.worksheets else None
    if sn_clean in wb.sheetnames:
        return wb[sn_clean]
    sn_lower = sn_clean.lower()
    for ws in wb.worksheets:
        if ws.title.strip().lower() == sn_lower:
            return ws
    if sn_clean.isdigit() and len(wb.worksheets) == 1:
        return wb.worksheets[0]
    return None


def deduplicate_headers(ws):
    seen_headers = {}
    for col_idx in range(1, ws.max_column + 1):
        cell_value = ws.cell(row=1, column=col_idx).value
        if cell_value is not None:
            val_str = str(cell_value).strip()
            val_upper = val_str.upper()
            if val_upper in seen_headers:
                seen_headers[val_upper] += 1
                ws.cell(row=1, column=col_idx).value = f"{val_str} {seen_headers[val_upper]}"
            else:
                seen_headers[val_upper] = 1


def sanitize_and_save_single_sheet(raw_bytes, filename, sheet_name):
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes))
    try:
        target_ws = find_target_sheet(wb, sheet_name)
        if target_ws is None:
            return False
        target_title = target_ws.title
        for ws in list(wb.worksheets):
            if ws.title != target_title:
                wb.remove(ws)
        wb.active = 0
        if target_ws.views.sheetView:
            target_ws.views.sheetView[0].tabSelected = True
        theme_colors = parse_theme_colors(wb.loaded_theme)
        removed_tables = bake_and_remove_tables(wb, target_ws)
        if removed_tables:
            print(f"--> Tabel ditemukan dan dikonversi ke range: {', '.join(removed_tables)}")
        fixed_fonts = normalize_theme_font_colors(wb, target_ws, theme_colors)
        if fixed_fonts:
            print(f"--> Theme dk1 asli: #{theme_colors.get(1, '000000')} | Warna font dinormalisasi: {fixed_fonts} sel")
        new_theme, theme_changed = fix_theme_dk1(wb.loaded_theme)
        if theme_changed:
            wb.loaded_theme = new_theme
            print("--> Warna theme dk1 pada workbook direset ke #000000")
        replace_broken_formulas(raw_bytes, target_title, target_ws, removed_tables)
        deduplicate_headers(target_ws)
        wb.save(filename)
        print(f"--> Sheet '{target_title}' berhasil disimpan dan disanitasi ke {filename}.")
        return True
    finally:
        wb.close()


def fetch_xlsx_bytes(url):
    response = requests.get(url, timeout=60)
    response.raise_for_status()
    content_type = response.headers.get("Content-Type", "").lower()
    if "text/html" in content_type:
        raise ValueError("Respons berupa HTML, pastikan akses Google Sheets sudah terbuka.")
    return response.content


def download_file(raw_url, filename, sheet_name=None):
    try:
        sn_clean = clean_config_value(sheet_name)
        primary_url = build_export_url(raw_url, sn_clean, use_gid=True)
        if not primary_url:
            print(f"--> URL tidak valid: {raw_url}")
            return
        print(f"--> Sedang mengunduh file: {filename}...")
        raw_bytes = fetch_xlsx_bytes(primary_url)
        success = sanitize_and_save_single_sheet(raw_bytes, filename, sn_clean)
        if not success and sn_clean and not sn_clean.isdigit():
            fallback_url = build_export_url(raw_url, sn_clean, use_gid=False)
            if fallback_url and fallback_url != primary_url:
                print(f"--> Sheet '{sn_clean}' tidak cocok dengan gid URL, mengunduh workbook penuh...")
                raw_bytes = fetch_xlsx_bytes(fallback_url)
                success = sanitize_and_save_single_sheet(raw_bytes, filename, sn_clean)
        if not success:
            print(f"--> Peringatan: Sheet '{sn_clean}' tidak ditemukan di spreadsheet.")
    except Exception as e:
        print(f"--> Terjadi kesalahan saat mengunduh {filename}: {e}")


def main():
    config_file = "config.conf"
    if not os.path.exists(config_file):
        print(f"--> Peringatan: File '{config_file}' tidak ditemukan!")
        return
    config = configparser.ConfigParser(interpolation=None)
    config.read(config_file, encoding="utf-8")
    if not config.has_section("SS"):
        print("--> Section [SS] tidak ditemukan di config.conf!")
        return
    current_date = datetime.now().strftime("%d-%m-%Y")
    targets = [
        {
            "url_key": "url",
            "sn_key": "url-sn",
            "fallback_sn_key": "url-n",
            "filename": f"ORDER Pending {current_date}_temp.xlsx",
        }
    ]
    for target in targets:
        url_key = target["url_key"]
        raw_url = config.get("SS", url_key, fallback=None)
        sheet_name = config.get("SS", target["sn_key"], fallback=None)
        if not clean_config_value(sheet_name):
            sheet_name = config.get("SS", target["fallback_sn_key"], fallback=None)
        if not clean_config_value(raw_url):
            print(f"--> Peringatan: '{url_key}' kosong atau tidak ditemukan di config.conf. Dilewati.")
            continue
        download_file(raw_url, target["filename"], sheet_name)


if __name__ == "__main__":
    print("--> Memulai proses pengunduhan...")
    main()
    print("--> Semua proses selesai.")