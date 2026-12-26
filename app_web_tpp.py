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
    pejabat_cfg = pejabat_cfg or {}
    ks_nama  = pejabat_cfg.get("ks_nama", "").strip() or "DR. H. Wahyudi Himawan, S.Si, MT"
    ks_nip   = pejabat_cfg.get("ks_nip", "").strip() or "19710723200312 1 001"
    bnd_nama = pejabat_cfg.get("bnd_nama", "").strip() or "Joko Santoso"
    bnd_nip  = pejabat_cfg.get("bnd_nip", "").strip() or "198004072005011007"
    wilayah_ttd = pejabat_cfg.get("wilayah", "").strip() or "Pangkalan Baru"

    BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    bln_thn_str = f"{BULAN_ID[periode_date.month - 1]} {periode_date.year}" if periode_date else ""
    tgl_kanan   = f"{wilayah_ttd},     {bln_thn_str}" if bln_thn_str else wilayah_ttd
    ks_nip_fmt  = ks_nip if ks_nip.upper().startswith("NIP") else f"NIP. {ks_nip}"
    bnd_nip_fmt = bnd_nip if bnd_nip.upper().startswith("NIP") else f"NIP.{bnd_nip}"

    target_sheets = ["rekap nominatif etukin", "daftar nominatif", "rekap per sekolah"]

    for sname in wb.sheetnames:
        sname_low = sname.strip().lower()
        if sname_low in ('rekap_tpp', 'sptjm'):
            continue
        if not any(t in sname_low for t in target_sheets):
            continue

        ws = wb[sname]
        nama_row, kpa_col, bnd_col, bend_title_row = None, None, None, None

        for r in range(1, min(ws.max_row + 1, 150)):
            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(row=r, column=c).value or "")
                v_low = val.lower()
                if ("wahyudi" in v_low or "syahryanto" in v_low) and not val.startswith('='):
                    nama_row = r
                    kpa_col = c
                if "joko santoso" in v_low and not val.startswith('='):
                    bnd_col = c
                if "bendahara pengeluaran" in v_low and not val.startswith('='):
                    bend_title_row = r
                    if bnd_col is None:
                        bnd_col = c

        if nama_row is not None and kpa_col is not None:
            top_row = (bend_title_row - 1) if bend_title_row else (nama_row - 7)
            if top_row < 1:
                top_row = max(1, nama_row - 7)
            if bnd_col is None:
                bnd_col = max(kpa_col + 4, 6)

            # Bersihkan seluruh nilai 0 di area blok tanda tangan (top_row - 1 s.d. nama_row + 1)
            for r_c in range(max(1, top_row - 1), min(ws.max_row + 1, nama_row + 2)):
                for c_c in range(1, ws.max_column + 1):
                    v_c = ws.cell(row=r_c, column=c_c).value
                    if v_c == 0:
                        ws.cell(row=r_c, column=c_c).value = None

            # Unmerge baris top_row s.d. top_row + 2 agar 3 baris jabatan tidak tertutup
            for rng in list(ws.merged_cells.ranges):
                if rng.min_row >= top_row and rng.max_row <= top_row + 2:
                    ws.unmerge_cells(str(rng))

            ws.cell(row=top_row,     column=kpa_col).value = "Kuasa Pengguna Anggaran"
            ws.cell(row=top_row + 1, column=kpa_col).value = "Cabang Dinas Pendidikan Wilayah I"
            ws.cell(row=top_row + 2, column=kpa_col).value = "Provinsi Kepulauan Bangka Belitung"

            ws.cell(row=top_row,     column=bnd_col).value = tgl_kanan
            ws.cell(row=top_row + 1, column=bnd_col).value = "Bendahara Pengeluaran Pembantu,"
            ws.cell(row=top_row + 2, column=bnd_col).value = None

            ws.cell(row=nama_row,     column=kpa_col).value = ks_nama
            ws.cell(row=nama_row + 1, column=kpa_col).value = ks_nip_fmt

            ws.cell(row=nama_row,     column=bnd_col).value = bnd_nama
            ws.cell(row=nama_row + 1, column=bnd_col).value = bnd_nip_fmt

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
        is_skema = 'skema' in sname.strip().lower()
        for r in range(1, ws.max_row + 1):
            for c in range(1, min(ws.max_column + 1, 25)):
                val = ws.cell(row=r, column=c).value
                if isinstance(val, str) and val.startswith('='):
                    v_up = val.upper()
                    if "SUM(" not in v_up and (
                        "NIP TIDAK DITEMUKAN" in v_up
                        or "REKAP_TPP" in v_up
                        or "VLOOKUP(" in v_up
                        or (is_skema and "BPJS!" in v_up)
                    ):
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
                    src_cell = ws.cell(row=first_sheet_row, column=c)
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
        if 'daftar nominatif' in sname.strip().lower():
            for r_nom in range(first_sheet_row, final_last_row + 1):
                if ws.cell(row=r_nom, column=8).value is None:
                    ws.cell(row=r_nom, column=8).value = 0
                if ws.cell(row=r_nom, column=9).value is None:
                    ws.cell(row=r_nom, column=9).value = 1
                if not ws.cell(row=r_nom, column=10).value:
                    ws.cell(row=r_nom, column=10).value = f'=G{r_nom}*I{r_nom}'
                if not ws.cell(row=r_nom, column=12).value:
                    ws.cell(row=r_nom, column=12).value = f'=J{r_nom}-K{r_nom}' 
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

        # 4. Hitung tinggi row cell otomatis menyesuaikan isi sel & sel wrap_text (termasuk kolom rumus jabatan/nama)
        import math
        for idx_r, r_curr in enumerate(range(first_sheet_row, final_last_row + 1)):
            max_visual_lines = 1
            for c_chk in range(1, ws.max_column + 1):
                cell_obj = ws.cell(row=r_curr, column=c_chk)
                val = cell_obj.value
                if val is None:
                    continue

                col_let = get_column_letter(c_chk)
                # Cek lebar gabungan jika sel ini merupakan awal dari merged cell
                col_w = ws.column_dimensions[col_let].width or 14
                for rng in ws.merged_cells.ranges:
                    if rng.min_row <= r_curr <= rng.max_row and rng.min_col == c_chk:
                        col_w = sum((ws.column_dimensions[get_column_letter(mc)].width or 14) for mc in range(rng.min_col, rng.max_col + 1))
                        break
                col_w = max(col_w, 8)

                txt = str(val)
                if txt.startswith('='):
                    # Evaluasi panjang teks aktual untuk sel rumus Nama+NIP atau Jabatan agar wrap_text tetap pas
                    v_up = txt.upper()
                    if c_chk == 2 and ('CHAR(10)' in v_up or 'BPJS!B' in v_up):
                        max_visual_lines = max(max_visual_lines, 2)
                    elif ('BPJS!E' in v_up or 'REKAP_TPP' in v_up) and c_chk in (5, 12):
                        # Kolom Jabatan (E di daftar nominatif) sering ter-wrap 2-3 baris
                        max_visual_lines = max(max_visual_lines, 2)
                    continue

                is_wrapped = bool(cell_obj.alignment and cell_obj.alignment.wrap_text)
                lines_in_cell = 0
                for sub_line in txt.split('\n'):
                    if is_wrapped or len(sub_line) > col_w:
                        lines_in_cell += max(1, math.ceil(len(sub_line) / max(col_w - 2, 4)))
                    else:
                        lines_in_cell += 1
                if lines_in_cell > max_visual_lines:
                    max_visual_lines = lines_in_cell

            ws.row_dimensions[r_curr].height = max(24, max_visual_lines * 16 + 6)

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
                c.border = openpyxl.styles.Border()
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

    # Hilangkan seluruh border pada sheet 'rekap_tpp'
    no_border = openpyxl.styles.Border()
    for r_b in range(1, ws.max_row + 1):
        for c_b in range(1, max_col + 1):
            ws.cell(row=r_b, column=c_b).border = no_border

    # Pertahankan huruf kolom asli Excel Table, hanya perbarui nomor baris akhirnya
    if ws.tables:
        for tbl in ws.tables.values():
            tbl.ref = re.sub(r'(\d+)$', str(new_last_row), tbl.ref)

    skl_final = (pejabat_cfg.get('nama_pd', '').strip() if pejabat_cfg else '') or detected_sekolah.replace('_', ' ')
    adjust_report_sheets(wb, len(rows), skl_final)

    # Sesuaikan tinggi baris untuk sel wrap_text yang menarik teks Jabatan panjang dari rekap_tpp
    import math
    for sname in wb.sheetnames:
        if sname.strip().lower() in ('rekap_tpp', 'template', 'rekap per sekolah', 'sptjm'):
            continue
        w_s = wb[sname]
        start_r = 12 if 'daftar nominatif' in sname.lower() else (10 if sname.lower() == 'bpjs' else None)
        if start_r:
            for idx_p, r_data in enumerate(rows):
                curr_r = start_r + idx_p
                nama_len = len(str(r_data[1] or ""))
                jab_len  = len(str(r_data[11] or ""))
                lines_nama = max(2, math.ceil(nama_len / 22) + 1)
                lines_jab  = max(1, math.ceil(jab_len / 24))
                needed_h   = max(lines_nama, lines_jab) * 15 + 6
                if (w_s.row_dimensions[curr_r].height or 0) < needed_h:
                    w_s.row_dimensions[curr_r].height = needed_h

    # Perbarui referensi baris TOTAL di sheet 'rekap per sekolah' agar sesuai jumlah pegawai dinamis
    rekap_skl_sheet = next((n for n in wb.sheetnames if 'rekap per sekolah' in n.strip().lower()), None)
    dn_sheet        = next((n for n in wb.sheetnames if 'daftar nominatif' in n.strip().lower()), None)

    if rekap_skl_sheet:
        ws_skl = wb[rekap_skl_sheet]

        def find_total_row(sheet_name, start_search_row, val_col_idx):
            if not sheet_name:
                return start_search_row
            w = wb[sheet_name]
            for r in range(start_search_row, min(w.max_row + 1, start_search_row + 10)):
                cell_val = str(w.cell(row=r, column=val_col_idx).value or "")
                lbl_txt  = " ".join(str(w.cell(row=r, column=c).value or "") for c in range(1, 5)).upper()
                if cell_val.startswith("=SUM") or "TOTAL" in lbl_txt or "JUMLAH" in lbl_txt:
                    return r
            return start_search_row

        dn_tot_r   = find_total_row(dn_sheet, 12 + len(rows), 7)    # Kolom G (7) pada daftar nominatif
        bpjs_tot_r = find_total_row(bpjs_sheet, 10 + len(rows), 15) # Kolom O (15) pada bpjs

        # C8 = Total TPP dari daftar nominatif; D8, E8, F8 = Total Pajak, BPJS 1%, BPJS 4% dari bpjs
        ws_skl['C8'].value = f"='daftar nominatif'!G{dn_tot_r}"
        ws_skl['D8'].value = f"=bpjs!O{bpjs_tot_r}"
        ws_skl['E8'].value = f"=bpjs!M{bpjs_tot_r}"
        ws_skl['F8'].value = f"=bpjs!L{bpjs_tot_r}"

    # Perbarui referensi 'daftar nominatif'!G39 pada seluruh sel sheet 'sptjm' (termasuk ArrayFormula)
    sptjm_sheet = next((n for n in wb.sheetnames if 'sptjm' in n.strip().lower()), None)
    if sptjm_sheet:
        ws_sptjm = wb[sptjm_sheet]
        dn_tot_r_sptjm = dn_tot_r if 'dn_tot_r' in locals() else (12 + len(rows))
        for row_cells in ws_sptjm.iter_rows():
            for cell in row_cells:
                val = cell.value
                is_arr = hasattr(val, 'text')
                formula_str = val.text if is_arr else (val if isinstance(val, str) else None)
                if formula_str and ('terbilang' in formula_str.lower() or 'nominatif' in formula_str.lower()):
                    new_formula = re.sub(
                        r"([!'\"]?\$?G\$?)\d+",
                        rf"\g<1>{dn_tot_r_sptjm}",
                        formula_str,
                        flags=re.IGNORECASE
                    )
                    if new_formula != formula_str:
                        if is_arr:
                            val.text = new_formula
                        else:
                            cell.value = new_formula

    # Sesuaikan jumlah baris, rumus/nilai tetap, Excel Table, dan hilangkan border pada sheet 'template'
    tpl_sheet = next((n for n in wb.sheetnames if n.strip().lower() == 'template'), None)
    if tpl_sheet:
        ws_tpl = wb[tpl_sheet]
        # Cari baris data pegawai pada sheet 'template' (baris ke-2 s.d. baris terakhir yang memiliki data/rumus)
        tpl_data_rows = []
        for r_t in range(2, ws_tpl.max_row + 1):
            has_val = any(ws_tpl.cell(row=r_t, column=c_t).value is not None for c_t in range(1, min(ws_tpl.max_column + 1, 20)))
            if has_val:
                tpl_data_rows.append(r_t)
            elif tpl_data_rows:
                break

        if tpl_data_rows:
            first_tpl_r = tpl_data_rows[0]
            last_tpl_r  = tpl_data_rows[-1]
            curr_tpl_cnt = last_tpl_r - first_tpl_r + 1
            target_cnt   = len(rows)
            max_tpl_c    = ws_tpl.max_column

            if target_cnt < curr_tpl_cnt:
                del_s = first_tpl_r + target_cnt
                for r_d in range(del_s, last_tpl_r + 1):
                    for c_d in range(1, max_tpl_c + 1):
                        ws_tpl.cell(row=r_d, column=c_d).value = None
            elif target_cnt > curr_tpl_cnt:
                # Salin nilai statis (2, 0, 1, 120, Sumsel Babel, dll.) & terjemahkan rumus dari first_tpl_r ke baris baru
                for offset in range(curr_tpl_cnt, target_cnt):
                    dst_r = first_tpl_r + offset
                    for c_t in range(1, max_tpl_c + 1):
                        src_c = ws_tpl.cell(row=first_tpl_r, column=c_t)
                        dst_c = ws_tpl.cell(row=dst_r, column=c_t)
                        dst_c.font = copy(src_c.font)
                        dst_c.fill = copy(src_c.fill)
                        dst_c.alignment = copy(src_c.alignment)
                        dst_c.number_format = src_c.number_format
                        v_src = src_c.value
                        if isinstance(v_src, str) and v_src.startswith('='):
                            try:
                                dst_c.value = Translator(v_src, origin=src_c.coordinate).translate_formula(dst_c.coordinate)
                            except Exception:
                                dst_c.value = v_src
                        else:
                            dst_c.value = v_src

            # Update rentang Excel Table pada sheet 'template' jika ada
            final_tpl_end = max(first_tpl_r, first_tpl_r + target_cnt - 1)
            if ws_tpl.tables:
                for tbl in ws_tpl.tables.values():
                    tbl.ref = re.sub(r'(\d+)$', str(final_tpl_end), tbl.ref)

        # Hilangkan seluruh garis border pada sheet 'template'
        no_bdr = openpyxl.styles.Border()
        for r_b in range(1, ws_tpl.max_row + 1):
            for c_b in range(1, ws_tpl.max_column + 1):
                ws_tpl.cell(row=r_b, column=c_b).border = no_bdr

        # Set tinggi baris (row height) pada sheet 'template' menjadi 14.5
        for r_h in range(2, ws_tpl.max_row + 1):
            ws_tpl.row_dimensions[r_h].height = 14.5

    # Rapikan tinggi baris, lebar kolom, dan perataan teks pada sheet 'bank'
    bank_sheet = next((n for n in wb.sheetnames if 'bank' in n.strip().lower()), None)
    if bank_sheet:
        ws_bank = wb[bank_sheet]
        # Perlebar kolom B (Nama + NIP) dan kolom C (Nama Pemilik Rekening)
        if (ws_bank.column_dimensions['B'].width or 0) < 32:
            ws_bank.column_dimensions['B'].width = 32
        if (ws_bank.column_dimensions['C'].width or 0) < 28:
            ws_bank.column_dimensions['C'].width = 28

        for r_bk in range(1, ws_bank.max_row + 1):
            val_a = str(ws_bank.cell(row=r_bk, column=1).value or "").strip()
            val_b = str(ws_bank.cell(row=r_bk, column=2).value or "").strip()
            # Deteksi baris data pegawai (kolom A berupa nomor urut atau kolom B berisi rumus/nama)
            if val_a.isdigit() or 'bpjs!b' in val_b.lower() or 'rekap_tpp!' in val_b.lower() or 'nip.' in val_b.lower():
                ws_bank.row_dimensions[r_bk].height = 34
                for c_bk in range(1, min(ws_bank.max_column + 1, 15)):
                    cell_bk = ws_bank.cell(row=r_bk, column=c_bk)
                    al_bk = copy(cell_bk.alignment) if cell_bk.alignment else openpyxl.styles.Alignment()
                    al_bk.vertical = 'center'
                    if c_bk in (2, 3):
                        al_bk.wrap_text = True
                    cell_bk.alignment = al_bk

    # Set cell B47 (dan seluruh area tanda tangan bawah) pada sheet 'bpjs' menjadi normal (wrap_text = False)
    if bpjs_sheet:
        ws_bpjs = wb[bpjs_sheet]
        for r_norm in range(38, min(ws_bpjs.max_row + 1, 80)):
            for c_norm in range(1, min(ws_bpjs.max_column + 1, 20)):
                cell_t = ws_bpjs.cell(row=r_norm, column=c_norm)
                if cell_t.value is not None or r_norm == 47:
                    al_norm = copy(cell_t.alignment) if cell_t.alignment else openpyxl.styles.Alignment()
                    al_norm.wrap_text = False
                    cell_t.alignment = al_norm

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

        # Temukan kolom paling kanan tabel bpjs termasuk batas akhir merged cell (misal S:T)
        last_table_col = 1
        for c_chk in range(1, ws_bpjs.max_column + 1):
            if ws_bpjs.cell(row=10, column=c_chk).value is not None:
                last_table_col = c_chk
        for rng in ws_bpjs.merged_cells.ranges:
            if rng.min_row <= 10 <= rng.max_row and rng.min_col <= last_table_col <= rng.max_col:
                last_table_col = max(last_table_col, rng.max_col)

        # Samakan gaya garis kanan dengan baris header INSTANSI (baris 7/8) agar 100% seragam dari atas sampai bawah
        hdr_side = copy(ws_bpjs.cell(row=8, column=last_table_col).border.right)
        outer_side = hdr_side if (hdr_side and hdr_side.style) else openpyxl.styles.Side(style='thin', color='000000')

        total_bpjs_row = bpjs_tot_r if 'bpjs_tot_r' in locals() else (10 + len(rows))
        for r_edge in range(7, total_bpjs_row + 1):
            # Pastikan tidak ada garis kanan berlebih di kolom dalam sebelum batas terluar
            for c_in in range(last_table_col - 2, last_table_col):
                if c_in >= 1:
                    c_inner = ws_bpjs.cell(row=r_edge, column=c_in)
                    b_in = c_inner.border
                    # Jika berada di dalam merge yang sama dengan last_table_col, kosongkan garis kanannya
                    in_same_merge = any(
                        rng.min_row <= r_edge <= rng.max_row and rng.min_col <= c_in and rng.max_col == last_table_col
                        for rng in ws_bpjs.merged_cells.ranges
                    )
                    if in_same_merge:
                        c_inner.border = openpyxl.styles.Border(
                            left=copy(b_in.left), right=openpyxl.styles.Side(style=None),
                            top=copy(b_in.top), bottom=copy(b_in.bottom)
                        )

            cell_edge = ws_bpjs.cell(row=r_edge, column=last_table_col)
            b_old = cell_edge.border
            cell_edge.border = openpyxl.styles.Border(
                left=copy(b_old.left),
                right=copy(outer_side),
                top=copy(b_old.top),
                bottom=copy(b_old.bottom)
            )

            # Bersihkan garis liar di sebelah kanan batas terluar tabel
            for c_ext in range(last_table_col + 1, last_table_col + 5):
                cell_after = ws_bpjs.cell(row=r_edge, column=c_ext)
                cell_after.border = openpyxl.styles.Border()

    replace_pejabat_in_workbook(wb, pejabat_cfg or {}, periode_date)
    wb.save(output_path)

col_logo, col_judul, col_ketentuan = st.columns([1, 7, 4], vertical_alignment="center")
with col_logo:
    if os.path.exists(LOGO_PATH):
        st.image(LOGO_PATH, width=68)
with col_judul:
    st.title("Sistem Web Otomatisasi TPP & Gaji")
    st.caption("Pemerintah Provinsi Kepulauan Bangka Belitung — Dinas Pendidikan")
with col_ketentuan:
    st.info(
        "**📋 Ketentuan File Master NIK (`.xlsx`)**\n"
        "- **Baris 1 (Header):** Kolom A = `NIP` | Kolom B = `NIK`\n"
        "- **Baris 2 dst.:** Isi **18 digit NIP** (Kolom A) & **16 digit NIK** (Kolom B)\n"
        "- **Format:** Simpan dalam satu sheet aktif (`.xlsx`), tanpa spasi/tanda baca"
    )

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
