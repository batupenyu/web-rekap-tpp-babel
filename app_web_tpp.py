import os, glob, re, json, tempfile
from datetime import datetime, date
import streamlit as st
import pandas as pd
import pdfplumber
import openpyxl
from google import genai
from ekstrak_core import parse_perhitungan, parse_lembar3, parse_gaji_pdfs, identify_pdf_type

LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "logo_babel.png")
st.set_page_config(
    page_title="Sistem AI Rekap TPP & Gaji Multi-Sekolah",
    page_icon=LOGO_PATH if os.path.exists(LOGO_PATH) else "🏛️",
    layout="wide"
)

BASE_DIR         = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TPL_PNS  = os.path.join(BASE_DIR, 'template', 'TPP PNS.xlsm')
DEFAULT_TPL_P3K  = os.path.join(BASE_DIR, 'template', 'TPP P3K.xlsm')
DEFAULT_INPUT    = os.path.join(BASE_DIR, 'input')
CONFIG_API_PATH  = os.path.join(BASE_DIR, "config_api.json")

if "session_dir" not in st.session_state:
    st.session_state["session_dir"] = tempfile.mkdtemp(prefix="tpp_session_")

WORK_DIR = st.session_state["session_dir"]

BULAN_MAP = {
    "januari": 1, "februari": 2, "maret": 3, "april": 4, "mei": 5, "juni": 6,
    "juli": 7, "agustus": 8, "september": 9, "oktober": 10, "november": 11, "desember": 12
}
BULAN_INDO = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]

def format_rp(val):
    return f"Rp {val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def clean_num(val):
    if val is None: return 0.0
    val = str(val).strip().replace('%', '')
    if val in ["", "-"]: return 0.0
    if ',' in val and '.' in val: val = val.replace('.', '').replace(',', '.')
    elif ',' in val: val = val.replace(',', '.')
    else: val = val.replace('.', '')
    try: return float(val)
    except ValueError: return 0.0

def load_saved_api_key():
    if os.path.exists(CONFIG_API_PATH):
        try:
            with open(CONFIG_API_PATH, "r", encoding="utf-8") as cf:
                return json.load(cf).get("gemini_api_key", "")
        except Exception:
            return ""
    return os.environ.get("GEMINI_API_KEY", "")

def save_api_key(key_val):
    try:
        with open(CONFIG_API_PATH, "w", encoding="utf-8") as cf:
            json.dump({"gemini_api_key": key_val.strip()}, cf)
    except Exception:
        pass

def load_nik_map(search_dirs):
    nik_map = {}
    for d in search_dirs:
        for xlsx_path in sorted(glob.glob(os.path.join(d, "*.xlsx"))):
            if os.path.basename(xlsx_path).startswith("~$"): continue
            wb = openpyxl.load_workbook(xlsx_path, data_only=True)
            for row in wb.active.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 2 or not row[0]: continue
                nip_c = re.sub(r'\D', '', str(row[0]).split('.')[0])
                nik_c = re.sub(r'\D', '', str(row[1]).split('.')[0]) if row[1] else ""
                if len(nip_c) == 18 and nik_c: nik_map[nip_c] = nik_c
        if nik_map: break
    return nik_map

def get_pdf_info(perhitungan_path):
    pattern_bln = re.compile(r'\b(JANUARI|FEBRUARI|MARET|APRIL|MEI|JUNI|JULI|AGUSTUS|SEPTEMBER|OKTOBER|NOVEMBER|DESEMBER)\s+(20\d{2})\b', re.IGNORECASE)
    pattern_skl = re.compile(r'\b((?:SMKN|SMAN|SLBN|SMPN|SDN)\s+\d+\s+[A-Za-z]+(?:\s+[A-Za-z]+)?)\b', re.IGNORECASE)
    periode_str, periode_date, nama_sekolah = None, None, "Sekolah"
    total_baris_jumlah, akumulasi = None, 0.0

    with pdfplumber.open(perhitungan_path) as pdf:
        for idx, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            if idx < 2 and not periode_str:
                m = pattern_bln.search(txt)
                if m:
                    b_str = m.group(1).capitalize()
                    t_num = int(m.group(2))
                    periode_str = f"{b_str}_{t_num}"
                    periode_date = date(t_num, BULAN_MAP[b_str.lower()], 1)
            if idx == 0:
                ms = pattern_skl.search(txt)
                if ms:
                    nama_sekolah = re.sub(r'\s+', '_', ms.group(1).strip().upper())
            for table in page.extract_tables():
                for row in table:
                    if not row or not any(row): continue
                    if len(row) < 16: row = list(row) + [None] * (16 - len(row))
                    f, s = str(row[0] or "").strip(), str(row[1] or "").strip()
                    if any(k in (f + " " + s).upper() for k in ["JUMLAH", "TOTAL"]) and not f.isdigit():
                        if clean_num(row[14]) > 0: total_baris_jumlah = clean_num(row[14])
                    elif f.isdigit() and re.search(r"[A-Za-z]", s) and clean_num(row[5]) >= 100_000:
                        akumulasi += clean_num(row[14])

    if not periode_str:
        now = datetime.now()
        periode_str = f"{BULAN_INDO[now.month - 1]}_{now.year}"
        periode_date = date(now.year, now.month, 1)

    return periode_str, periode_date, nama_sekolah, (total_baris_jumlah if total_baris_jumlah is not None else akumulasi)

def parse_kawin(status_raw, jmlh, jiwa):
    s = status_raw.upper()
    istri = 1 if s.startswith('K') else 0
    anak = max(0, (jiwa or jmlh or 1) - 1 - istri)
    m_num = re.search(r'(\d+)', s)
    if m_num:
        val = int(m_num.group(1))
        if val >= 10: istri, anak = val // 10, val % 10
        else: anak = val
    st_text = "Kawin" if istri > 0 else ("Janda/Duda" if s.startswith('JD') else "Tidak Kawin")
    ka_text = f"K/{anak}" if istri > 0 else (f"JD/{anak}" if s.startswith('JD') else f"TK/{anak}")
    return st_text, anak, ka_text, istri

def replace_pejabat_in_workbook(wb, pejabat_cfg=None, periode_date=None):
    from copy import copy
    pejabat_cfg = pejabat_cfg or {}
    ks_nama  = pejabat_cfg.get("ks_nama", "").strip() or "DR. H. Wahyudi Himawan, S.Si, MT"
    ks_nip   = pejabat_cfg.get("ks_nip", "").strip() or "19710723200312 1 001"
    bnd_nama = pejabat_cfg.get("bnd_nama", "").strip() or "Joko Santoso"
    bnd_nip  = pejabat_cfg.get("bnd_nip", "").strip() or "198004072005011007"
    wilayah_ttd = pejabat_cfg.get("wilayah", "").strip() or "Pangkalan Baru"

    BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    bln_thn_str = f"{BULAN_ID[periode_date.month - 1]} {periode_date.year}" if periode_date else ""

    target_sheets = ["rekap nominatif etukin", "daftar nominatif", "rekap per sekolah"]

    for sname in wb.sheetnames:
        sname_low = sname.strip().lower()
        if sname_low == 'rekap_tpp':
            continue
        ws = wb[sname]

        # Cari jangkar baris "Kuasa Pengguna Anggaran" atau nama KPA default
        kpa_row, kpa_col, bnd_col = None, None, None
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(row=r, column=c).value
                if isinstance(val, str):
                    v_low = val.lower()
                    if "kuasa pengguna anggaran" in v_low:
                        kpa_row, kpa_col = r, c
                    if "bendahara pengeluaran" in v_low:
                        bnd_col = c

        if kpa_row is not None and any(t in sname_low for t in target_sheets):
            # Hapus semua nilai 0 atau rumus yang menghasilkan 0 pada area 4 baris di atas hingga 3 baris di bawah KPA
            for r_chk in range(max(1, kpa_row - 4), min(ws.max_row + 1, kpa_row + 4)):
                for c_chk in range(1, ws.max_column + 1):
                    v_chk = ws.cell(row=r_chk, column=c_chk).value
                    if v_chk == 0 or (isinstance(v_chk, str) and v_chk.startswith('=')):
                        ws.cell(row=r_chk, column=c_chk).value = None

            # Jika bnd_col belum ketemu karena tadi tertimpa 0, cari kolom tanda tangan kanan (kolom H / I / J / K)
            if bnd_col is None:
                for r_chk in range(kpa_row, min(ws.max_row + 1, kpa_row + 9)):
                    for c_chk in range(max(4, kpa_col + 3), ws.max_column + 1):
                        v_chk = str(ws.cell(row=r_chk, column=c_chk).value or "").lower()
                        if "joko" in v_chk or "19800407" in v_chk or "bendahara" in v_chk:
                            bnd_col = c_chk
                            break
                    if bnd_col:
                        break
            if bnd_col is None:
                bnd_col = max(kpa_col + 5, 8)

            # Unmerge sel-sel di baris kpa_row s.d. kpa_row + 2 agar teks 3 baris jabatan tidak tersembunyi
            for rng in list(ws.merged_cells.ranges):
                if rng.min_row >= kpa_row - 2 and rng.max_row <= kpa_row + 3:
                    ws.unmerge_cells(str(rng))

            base_font = copy(ws.cell(row=kpa_row, column=kpa_col).font)

            # Tulis lengkap 3 baris jabatan KPA di sisi kiri
            for idx_line, text_line in enumerate([
                "Kuasa Pengguna Anggaran",
                "Cabang Dinas Pendidikan Wilayah I",
                "Provinsi Kepulauan Bangka Belitung"
            ]):
                c_left = ws.cell(row=kpa_row + idx_line, column=kpa_col)
                c_left.value = text_line
                c_left.font = copy(base_font)

            # Tulis lengkap Tanggal & Jabatan Bendahara di sisi kanan
            c_tgl = ws.cell(row=kpa_row, column=bnd_col)
            c_tgl.value = f"{wilayah_ttd},     {bln_thn_str}" if bln_thn_str else wilayah_ttd
            c_tgl.font = copy(base_font)

            c_bnd = ws.cell(row=kpa_row + 1, column=bnd_col)
            c_bnd.value = "Bendahara Pengeluaran Pembantu,"
            c_bnd.font = copy(base_font)

            # Cari baris nama KPA (4 s.d. 8 baris di bawah kpa_row)
            nama_kpa_r = kpa_row + 6
            for off in range(4, 9):
                v_chk = str(ws.cell(row=kpa_row + off, column=kpa_col).value or "").lower()
                if "wahyudi" in v_chk or "syahryanto" in v_chk or "nip" in str(ws.cell(row=kpa_row + off + 1, column=kpa_col).value or "").lower():
                    nama_kpa_r = kpa_row + off
                    break

            ws.cell(row=nama_kpa_r, column=kpa_col).value = ks_nama
            ws.cell(row=nama_kpa_r + 1, column=kpa_col).value = ks_nip if ks_nip.upper().startswith("NIP") else f"NIP. {ks_nip}"

            ws.cell(row=nama_kpa_r, column=bnd_col).value = bnd_nama
            ws.cell(row=nama_kpa_r + 1, column=bnd_col).value = bnd_nip if bnd_nip.upper().startswith("NIP") else f"NIP.{bnd_nip}"

def shift_merged_cells(ws, pivot_row, delta):
    from openpyxl.worksheet.cell_range import CellRange
    saved_ranges = []
    for rng in list(ws.merged_cells.ranges):
        saved_ranges.append((rng.min_col, rng.min_row, rng.max_col, rng.max_row))
        ws.unmerge_cells(str(rng))

    for min_c, min_r, max_c, max_r in saved_ranges:
        if min_r >= pivot_row:
            new_min_r = min_r + delta
            new_max_r = max_r + delta
            if new_min_r >= pivot_row and new_max_r >= new_min_r:
                ws.merge_cells(start_row=new_min_r, start_column=min_c, end_row=new_max_r, end_column=max_c)
        elif max_r < pivot_row:
            ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

def adjust_report_sheets(wb, target_count, sekolah_label=""):
    import re
    from copy import copy
    from openpyxl.formula.translate import Translator
    from openpyxl.utils import get_column_letter

    if target_count <= 0:
        return

    for sname in wb.sheetnames:
        if sname.strip().lower() == 'rekap_tpp':
            continue
        ws = wb[sname]

        if sekolah_label:
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(row=r, column=c).value
                    if isinstance(val, str) and not val.startswith('='):
                        if re.search(r'SMK\s*(?:NEGERI|N)\s*1\s*KOBA', val, re.IGNORECASE):
                            ws.cell(row=r, column=c).value = re.sub(
                                r'SMK\s*(?:NEGERI|N)\s*1\s*KOBA',
                                sekolah_label,
                                val,
                                flags=re.IGNORECASE
                            )

        data_rows = []
        for r in range(1, ws.max_row + 1):
            for c in range(1, min(ws.max_column + 1, 15)):
                val = ws.cell(row=r, column=c).value
                if isinstance(val, str) and val.startswith('='):
                    v_up = val.upper()
                    if ("NIP TIDAK DITEMUKAN" in v_up or "REKAP_TPP" in v_up or "VLOOKUP(" in v_up) and "SUM(" not in v_up:
                        data_rows.append(r)
                        break

        if len(data_rows) < 2:
            continue

        first_sheet_row = data_rows[0]
        last_sheet_row  = data_rows[-1]
        template_count  = last_sheet_row - first_sheet_row + 1
        src_height      = ws.row_dimensions[last_sheet_row].height or 28

        if target_count < template_count:
            del_start  = first_sheet_row + target_count
            del_amount = template_count - target_count

            # Unmerge dulu sebelum delete_rows, lalu geser merged cells di bawahnya ke atas
            saved_rngs = [(rng.min_col, rng.min_row, rng.max_col, rng.max_row) for rng in ws.merged_cells.ranges]
            for rng in list(ws.merged_cells.ranges):
                ws.unmerge_cells(str(rng))

            ws.delete_rows(del_start, amount=del_amount)

            for min_c, min_r, max_c, max_r in saved_rngs:
                if min_r >= del_start + del_amount:
                    ws.merge_cells(start_row=min_r - del_amount, start_column=min_c, end_row=max_r - del_amount, end_column=max_c)
                elif max_r < del_start:
                    ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

            new_end = del_start - 1
            for r in range(del_start, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(row=r, column=c).value
                    if isinstance(val, str) and val.startswith('='):
                        val = re.sub(rf'(:\$?[A-Z]+\$?){last_sheet_row}\b', rf'\g<1>{new_end}', val)
                        ws.cell(row=r, column=c).value = val

        elif target_count > template_count:
            ins_start  = last_sheet_row + 1
            ins_amount = target_count - template_count

            # Unmerge dulu sebelum insert_rows agar baris baru tidak tertimpa merge baris TOTAL
            saved_rngs = [(rng.min_col, rng.min_row, rng.max_col, rng.max_row) for rng in ws.merged_cells.ranges]
            for rng in list(ws.merged_cells.ranges):
                ws.unmerge_cells(str(rng))

            ws.insert_rows(ins_start, amount=ins_amount)

            for min_c, min_r, max_c, max_r in saved_rngs:
                if min_r >= ins_start:
                    ws.merge_cells(start_row=min_r + ins_amount, start_column=min_c, end_row=max_r + ins_amount, end_column=max_c)
                elif max_r < ins_start:
                    ws.merge_cells(start_row=min_r, start_column=min_c, end_row=max_r, end_column=max_c)

            max_c = ws.max_column
            for offset in range(ins_amount):
                curr_r = ins_start + offset
                ws.row_dimensions[curr_r].height = max(src_height, 28)

                for c in range(1, max_c + 1):
                    src_cell = ws.cell(row=last_sheet_row, column=c)
                    dst_cell = ws.cell(row=curr_r, column=c)
                    dst_cell.font = copy(src_cell.font)
                    dst_cell.fill = copy(src_cell.fill)
                    dst_cell.border = copy(src_cell.border)
                    dst_cell.alignment = copy(src_cell.alignment)
                    dst_cell.number_format = src_cell.number_format
                    val = src_cell.value
                    if isinstance(val, str) and val.startswith('='):
                        try:
                            dst_cell.value = Translator(val, origin=src_cell.coordinate).translate_formula(dst_cell.coordinate)
                        except Exception:
                            dst_cell.value = val
                    elif isinstance(val, str) and val.strip():
                        dst_cell.value = val

            new_end = last_sheet_row + ins_amount
            for r in range(new_end + 1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(row=r, column=c).value
                    if isinstance(val, str) and val.startswith('='):
                        val = re.sub(rf'(:\$?[A-Z]+\$?){last_sheet_row}\b', rf'\g<1>{new_end}', val)
                        ws.cell(row=r, column=c).value = val

        final_last_row = first_sheet_row + target_count - 1
        for idx_no, r_curr in enumerate(range(first_sheet_row, final_last_row + 1), start=1):
            c_no = ws.cell(row=r_curr, column=1)
            if not (isinstance(c_no.value, str) and c_no.value.startswith('=')):
                c_no.value = idx_no
            if (ws.row_dimensions[r_curr].height or 0) < 26:
                ws.row_dimensions[r_curr].height = max(src_height, 28)

        for c in range(2, ws.max_column + 1):
            col_letter = get_column_letter(c)
            curr_width = ws.column_dimensions[col_letter].width or 12
            max_len = 0
            for r_chk in range(first_sheet_row, final_last_row + 1):
                val = ws.cell(row=r_chk, column=c).value
                if isinstance(val, str) and not val.startswith('='):
                    longest_line = max((len(line) for line in val.split('\n')), default=0)
                    if longest_line > max_len:
                        max_len = longest_line
            if max_len > 0:
                needed_width = max_len + 4
                if needed_width > curr_width:
                    ws.column_dimensions[col_letter].width = min(needed_width, 45)

def write_xlsm(template_path, output_path, rows, periode_date, pejabat_cfg=None, detected_sekolah=''):
    import re
    from copy import copy
    from openpyxl.formula.translate import Translator

    wb = openpyxl.load_workbook(template_path, keep_vba=True)
    bpjs_sheet = next((n for n in wb.sheetnames if n.strip().lower() == 'bpjs'), None)
    if bpjs_sheet:
        wb[bpjs_sheet]['C5'].value = periode_date

    ws = wb['rekap_tpp']
    old_max_row  = ws.max_row
    max_col      = max(ws.max_column, 24)
    new_last_row = max(2, 1 + len(rows))

    row2_styles   = {}
    row2_formulas = {}
    for c in range(1, max_col + 1):
        cell2 = ws.cell(row=2, column=c)
        row2_styles[c] = {
            'font': copy(cell2.font),
            'fill': copy(cell2.fill),
            'border': copy(cell2.border),
            'alignment': copy(cell2.alignment),
            'number_format': cell2.number_format
        }
        if c > 24 and isinstance(cell2.value, str) and cell2.value.startswith('='):
            row2_formulas[c] = (cell2.coordinate, cell2.value)

    for idx, r_vals in enumerate(rows):
        row_num = 2 + idx
        for col_idx, val in enumerate(r_vals, start=1):
            c = ws.cell(row=row_num, column=col_idx, value=val)
            st_cfg = row2_styles.get(col_idx)
            if st_cfg:
                c.font = copy(st_cfg['font'])
                c.fill = copy(st_cfg['fill'])
                c.border = copy(st_cfg['border'])
                c.alignment = copy(st_cfg['alignment'])
                c.number_format = '@' if col_idx in (1, 4, 5, 21) else st_cfg['number_format']
            elif col_idx in (1, 4, 5, 21):
                c.number_format = '@'

        for col_idx, (orig_coord, orig_formula) in row2_formulas.items():
            c = ws.cell(row=row_num, column=col_idx)
            c.value = Translator(orig_formula, origin=orig_coord).translate_formula(c.coordinate)
            st_cfg = row2_styles.get(col_idx)
            if st_cfg:
                c.font = copy(st_cfg['font'])
                c.fill = copy(st_cfg['fill'])
                c.border = copy(st_cfg['border'])
                c.alignment = copy(st_cfg['alignment'])
                c.number_format = st_cfg['number_format']

    if old_max_row > new_last_row:
        for r_del in range(new_last_row + 1, old_max_row + 1):
            for c_del in range(1, max_col + 1):
                cell_del = ws.cell(row=r_del, column=c_del)
                cell_del.value = None
                cell_del.border = openpyxl.styles.Border()

    # Pertahankan huruf kolom asli Excel Table, hanya perbarui nomor baris akhirnya
    if ws.tables:
        for tbl in ws.tables.values():
            tbl.ref = re.sub(r'(\d+)$', str(new_last_row), tbl.ref)

    skl_final = (pejabat_cfg.get('nama_pd', '').strip() if pejabat_cfg else '') or detected_sekolah.replace('_', ' ')
    adjust_report_sheets(wb, len(rows), skl_final)

    # Set cell B10 (Nama & NIP) dan C10 (NIP) pada sheet 'bpjs' langsung dari 'rekap_tpp'
    if bpjs_sheet and len(rows) > 0:
        ws_bpjs = wb[bpjs_sheet]
        if pejabat_cfg:
            if pejabat_cfg.get("nama_pd", "").strip():
                ws_bpjs['C3'].value = f": {pejabat_cfg['nama_pd'].strip().upper()}"
            if pejabat_cfg.get("wilayah", "").strip():
                ws_bpjs['C4'].value = f": {pejabat_cfg['wilayah'].strip().upper()}"

        for idx in range(len(rows)):
            rekap_r = 2 + idx
            bpjs_r  = 10 + idx
            cell_b  = ws_bpjs.cell(row=bpjs_r, column=2)
            cell_b.value = f'=IF(rekap_tpp!A{rekap_r}="","",rekap_tpp!B{rekap_r}&CHAR(10)&"NIP."&rekap_tpp!A{rekap_r})'
            al = copy(cell_b.alignment) if cell_b.alignment else openpyxl.styles.Alignment()
            al.wrap_text = True
            cell_b.alignment = al

            # Pastikan kolom C (NIP) terhubung langsung ke rekap_tpp!A{rekap_r}
            cell_c = ws_bpjs.cell(row=bpjs_r, column=3)
            cell_c.value = f'=IF(rekap_tpp!A{rekap_r}="","",rekap_tpp!A{rekap_r})'
            cell_c.number_format = '@' 
    replace_pejabat_in_workbook(wb, pejabat_cfg or {}, periode_date)
    wb.save(output_path)

col_logo, col_judul = st.columns([1, 11], vertical_alignment="center")
with col_logo:
    if os.path.exists(LOGO_PATH):
        st.image(LOGO_PATH, width=68)
with col_judul:
    st.title("Sistem Web Otomatisasi TPP & Gaji (Multi-Sekolah)")
    st.caption("Pemerintah Provinsi Kepulauan Bangka Belitung — Dinas Pendidikan")

with st.sidebar:
    st.header("1️⃣ Upload Dokumen Bulanan")
    uploaded_pdfs = st.file_uploader("Upload PDF (Perhitungan, Lembar3, & Daftar Gaji)", type=["pdf"], accept_multiple_files=True)
    if uploaded_pdfs:
        for old_pdf in glob.glob(os.path.join(WORK_DIR, "*.pdf")): os.remove(old_pdf)
        for uf in uploaded_pdfs:
            with open(os.path.join(WORK_DIR, uf.name), "wb") as f: f.write(uf.getbuffer())
        st.success(f"{len(uploaded_pdfs)} PDF siap diproses.")

    with st.expander("2️⃣ File Master Sekolah (Opsional / Sekolah Lain)"):
        up_nik = st.file_uploader("Upload Master NIK Pegawai (.xlsx)", type=["xlsx"])
        if up_nik:
            for old_x in glob.glob(os.path.join(WORK_DIR, "*.xlsx")): os.remove(old_x)
            with open(os.path.join(WORK_DIR, up_nik.name), "wb") as f: f.write(up_nik.getbuffer())
            st.caption("✅ Master NIK sekolah digunakan.")

        up_tpl_pns = st.file_uploader("Upload Template PNS (.xlsm)", type=["xlsm"])
        if up_tpl_pns:
            with open(os.path.join(WORK_DIR, "custom_PNS.xlsm"), "wb") as f: f.write(up_tpl_pns.getbuffer())
            st.caption("✅ Template PNS kustom aktif.")

        up_tpl_p3k = st.file_uploader("Upload Template P3K (.xlsm)", type=["xlsm"])
        if up_tpl_p3k:
            with open(os.path.join(WORK_DIR, "custom_P3K.xlsm"), "wb") as f: f.write(up_tpl_p3k.getbuffer())
            st.caption("✅ Template P3K kustom aktif.")

    with st.expander("3️⃣ Identitas Sekolah & Pejabat (Kosongkan = Default)"):
        nama_pd  = st.text_input("Nama PD / Sekolah", placeholder="Contoh: SMKN 1 TOBOALI")
        wilayah  = st.text_input("Wilayah / Kabupaten", placeholder="Contoh: BANGKA SELATAN")
        ks_nama  = st.text_input("Nama Kepala Sekolah", placeholder="Contoh: Drs. Ahmad, M.Pd")
        ks_nip   = st.text_input("NIP Kepala Sekolah", placeholder="Contoh: 197001011995121001")
        bnd_nama = st.text_input("Nama Bendahara", placeholder="Contoh: Siti Aminah, S.E.")
        bnd_nip  = st.text_input("NIP Bendahara", placeholder="Contoh: 198505052010012002")

    st.divider()
    st.header("🤖 Pengaturan Asisten AI")
    saved_key = load_saved_api_key()
    api_key = st.text_input("Gemini API Key", value=saved_key, type="password")
    if api_key and api_key.strip() != saved_key:
        save_api_key(api_key)
        st.caption("✅ API Key tersimpan otomatis.")

    proses_btn = st.button("🚀 Proses Ekstraksi & Generate XLSM", type="primary", use_container_width=True)

if proses_btn:
    active_dir = WORK_DIR if glob.glob(os.path.join(WORK_DIR, "*.pdf")) else DEFAULT_INPUT
    all_pdfs = sorted(glob.glob(os.path.join(active_dir, "*.pdf")))
    perhitungan_files = [f for f in all_pdfs if identify_pdf_type(f) == 'PERHITUNGAN']
    lembar3_files     = [f for f in all_pdfs if identify_pdf_type(f) == 'LEMBAR3']

    if not perhitungan_files or not lembar3_files:
        st.error("File PDF 'perhitungan' dan 'lembar3' wajib diunggah terlebih dahulu!")
    else:
        with st.spinner("Mengekstrak data & menyusun file XLSM..."):
            periode_str, periode_date, nama_skl, tot_pdf_15 = get_pdf_info(perhitungan_files[0])
            nik_map = load_nik_map([WORK_DIR, DEFAULT_INPUT])
            p_map   = parse_perhitungan(perhitungan_files[0])
            l3_list = parse_lembar3(lembar3_files[0]) if lembar3_files else []
            l3_map  = {x["NIP"]: x for x in l3_list}
            g_map   = parse_gaji_pdfs(active_dir)

            master_pegawai = p_map.get("__LIST__", []) or l3_list

            tpl_pns = os.path.join(WORK_DIR, "custom_PNS.xlsm") if os.path.exists(os.path.join(WORK_DIR, "custom_PNS.xlsm")) else DEFAULT_TPL_PNS
            tpl_p3k = os.path.join(WORK_DIR, "custom_P3K.xlsm") if os.path.exists(os.path.join(WORK_DIR, "custom_P3K.xlsm")) else DEFAULT_TPL_P3K

            pns_rows, p3k_rows, all_records = [], [], []
            for p_item in master_pegawai:
                nip = p_item["NIP"]
                l3  = l3_map.get(nip, {})
                g   = g_map.get(nip, {})
                nik = nik_map.get(nip, "")

                nama_final = p_item.get("NAMA") or l3.get("NAMA", "")
                gol_final  = p_item.get("GOL") or l3.get("GOL", "")
                jab_final  = p_item.get("JABATAN") or l3.get("JABATAN", "")
                kls_final  = int(p_item.get("KELAS") or l3.get("KELAS") or 0)
                tpp_sblm   = float(p_item.get("BESARAN_TPP") or l3.get("BESARAN_TPP") or 0)
                kol13      = float(p_item.get("POT_KINERJA_13") or 0)

                tgl = g.get('Tanggal_Lahir') or f"{nip[6:8]}-{nip[4:6]}-{nip[0:4]}"
                st_k, j_anak, k_anak, j_istri = parse_kawin(g.get('Status_Kawin', ''), g.get('JMLH', 0), g.get('JIWA', 0))
                is_p3k = ('P3K' in g.get('Sumber', '').upper()) or ('PPPK' in g.get('Sumber', '').upper()) or ('(P3K)' in jab_final.upper()) or (gol_final in ['V', 'VII', 'IX', 'X', 'XI']) or (len(nip) >= 14 and nip[12:14] == '21')

                # Jika lembar3 tidak tersedia untuk pegawai ini, isi Beban Kerja dengan Besaran TPP agar tidak nol
                beban_k = float(l3.get("BEBAN_KERJA") if l3 else tpp_sblm)
                row = [
                    nip, nama_final, tgl, g.get('NPWP', ''), g.get('No_Rekening', ''),
                    st_k, j_anak, k_anak, j_istri, float(g.get('IWP_1pct') or 0),
                    gol_final, jab_final, kls_final,
                    tpp_sblm, kol13,
                    beban_k, float(l3.get("TEMPAT_BERTUGAS") or 0),
                    float(l3.get("KONDISI_KERJA") or 0), float(l3.get("PRESTASI_KERJA") or 0),
                    float(l3.get("KELANGKAAN_PROFESI") or 0), nik, 0,
                    g.get('Sumber', ''), g.get('Sumber_Halaman', '')
                ]
                if is_p3k: p3k_rows.append(row)
                else: pns_rows.append(row)
                all_records.append({"Status": "P3K" if is_p3k else "PNS", "NIP": nip, "Nama": nama_final, "Gol": gol_final, "Jabatan": jab_final, "Gaji_Pokok": g.get("Gaji_Pokok", 0), "Gaji_Kotor": g.get("Jumlah_Kotor", 0), "Gaji_Bersih": g.get("Jumlah_Bersih", 0), "IWP_1pct": row[9], "TPP_Sebelum": row[13], "ASN_Kolom_13": kol13})

            out_pns = os.path.join(WORK_DIR, f"TPP_PNS_{nama_skl}_{periode_str}.xlsm")
            out_p3k = os.path.join(WORK_DIR, f"TPP_P3K_{nama_skl}_{periode_str}.xlsm")
            pejabat_cfg = {"nama_pd": nama_pd, "wilayah": wilayah, "ks_nama": ks_nama, "ks_nip": ks_nip, "bnd_nama": bnd_nama, "bnd_nip": bnd_nip}
            write_xlsm(tpl_pns, out_pns, pns_rows, periode_date, pejabat_cfg, nama_skl)
            write_xlsm(tpl_p3k, out_p3k, p3k_rows, periode_date, pejabat_cfg, nama_skl)

            st.session_state["hasil"] = {
                "sekolah": nama_skl.replace("_", " "), "periode": periode_str,
                "sum_pns": sum(r[14] for r in pns_rows), "sum_p3k": sum(r[14] for r in p3k_rows),
                "tot_pdf": tot_pdf_15, "out_pns": out_pns, "out_p3k": out_p3k, "df": pd.DataFrame(all_records)
            }

if "hasil" in st.session_state:
    h = st.session_state["hasil"]
    tot_xl = h["sum_pns"] + h["sum_p3k"]
    selisih = round(tot_xl - h["tot_pdf"], 2)

    st.subheader(f"Unit Kerja: {h['sekolah']} — Periode: {h['periode'].replace('_', ' ')}")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Excel TPP PNS (Kolom 13)", format_rp(h["sum_pns"]))
    c2.metric("Excel TPP P3K (Kolom 13)", format_rp(h["sum_p3k"]))
    c3.metric("Total Excel (PNS + P3K)", format_rp(tot_xl))
    c4.metric("PDF Perhitungan (Kolom 15)", format_rp(h["tot_pdf"]), delta=f"Selisih: {format_rp(selisih)}", delta_color="normal" if abs(selisih) < 1 else "inverse")

    if abs(selisih) < 1:
        st.success("✔ CROSS-CHECK VALID — Selisih Rp 0,00")
    else:
        st.error(f"⚠ TERDAPAT SELISIH {format_rp(abs(selisih))}")

    dl1, dl2 = st.columns(2)
    with open(h["out_pns"], "rb") as f:
        dl1.download_button(f"⬇️ Download {os.path.basename(h['out_pns'])}", f, file_name=os.path.basename(h["out_pns"]), use_container_width=True)
    with open(h["out_p3k"], "rb") as f:
        dl2.download_button(f"⬇️ Download {os.path.basename(h['out_p3k'])}", f, file_name=os.path.basename(h["out_p3k"]), use_container_width=True)

    st.divider()
    st.subheader("🤖 Asisten Audit AI (Tanya Jawab Data TPP & Gaji)")
    tanya = st.text_input("Tanyakan sesuatu tentang data bulan ini:")
    if tanya:
        if not api_key:
            st.warning("Masukkan Gemini API Key di panel kiri terlebih dahulu.")
        else:
            client = genai.Client(api_key=api_key)
            prompt = f"Berikut adalah data rekapitulasi TPP & Gaji {h['sekolah']} periode {h['periode']}:\n{h['df'].to_csv(index=False)}\n\nPertanyaan pengguna: {tanya}"
            sukses_ai = False
            for mdl in ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-2.5-pro"]:
                try:
                    resp = client.models.generate_content(model=mdl, contents=prompt)
                    st.info(resp.text)
                    sukses_ai = True
                    break
                except Exception:
                    continue
            if not sukses_ai:
                st.warning("Server model Gemini sedang sibuk (503). Silakan coba kirim pertanyaan lagi dalam beberapa detik.")

    with st.expander("📋 Lihat Tabel Data Gabungan"):
        st.dataframe(h["df"], use_container_width=True)
