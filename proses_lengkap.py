import warnings
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

import os, glob, re
from datetime import datetime, date
import pdfplumber
import openpyxl
from ekstrak_core import parse_perhitungan, parse_lembar3, parse_gaji_pdfs
from buat_ter import inject_sheet_tert, ekstrak_gaji_dari_pdf

BASE_DIR     = os.path.dirname(os.path.abspath(__file__))
INPUT_DIR    = os.path.join(BASE_DIR, 'input')
OUTPUT_DIR   = os.path.join(BASE_DIR, 'output')
TEMPLATE_PNS = os.path.join(BASE_DIR, 'template', 'TPP PNS.xlsm')
TEMPLATE_P3K = os.path.join(BASE_DIR, 'template', 'TPP P3K.xlsm')

BULAN_MAP = {
    "januari": 1, "februari": 2, "maret": 3, "april": 4,
    "mei": 5, "juni": 6, "juli": 7, "agustus": 8,
    "september": 9, "oktober": 10, "november": 11, "desember": 12
}
BULAN_INDO = [
    "Januari", "Februari", "Maret", "April", "Mei", "Juni",
    "Juli", "Agustus", "September", "Oktober", "November", "Desember"
]

def load_nik_map():
    nik_map = {}
    for xlsx_path in sorted(glob.glob(os.path.join(INPUT_DIR, "*.xlsx"))):
        if os.path.basename(xlsx_path).startswith("~$"):
            continue
        wb = openpyxl.load_workbook(xlsx_path, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or len(row) < 2 or not row[0]:
                continue
            nip_clean = re.sub(r'\D', '', str(row[0]).split('.')[0])
            nik_clean = re.sub(r'\D', '', str(row[1]).split('.')[0]) if row[1] else ""
            if len(nip_clean) == 18 and nik_clean:
                nik_map[nip_clean] = nik_clean
    return nik_map

def detect_periode_perhitungan(perhitungan_path):
    pattern = re.compile(
        r'\b(JANUARI|FEBRUARI|MARET|APRIL|MEI|JUNI|JULI|AGUSTUS|SEPTEMBER|OKTOBER|NOVEMBER|DESEMBER)\s+(20\d{2})\b',
        re.IGNORECASE
    )
    try:
        with pdfplumber.open(perhitungan_path) as pdf:
            for page in pdf.pages[:2]:
                text = page.extract_text() or ""
                m = pattern.search(text)
                if m:
                    bulan_str = m.group(1).capitalize()
                    bulan_num = BULAN_MAP[bulan_str.lower()]
                    tahun_num = int(m.group(2))
                    return f"{bulan_str}_{tahun_num}", date(tahun_num, bulan_num, 1)
    except Exception:
        pass
    now = datetime.now()
    return f"{BULAN_INDO[now.month - 1]}_{now.year}", date(now.year, now.month, 1)

def find_pdf_by_keyword(keyword):
    for f in sorted(glob.glob(os.path.join(INPUT_DIR, "*.pdf"))):
        if keyword.lower() in os.path.basename(f).lower():
            return f
    raise FileNotFoundError(f"File PDF '{keyword}' tidak ditemukan di {INPUT_DIR}")

def parse_kawin(status_raw, jml_anak_raw, jiwa_raw):
    s = (status_raw or "").upper().strip()
    is_k = s.startswith('K')
    is_jd = s.startswith('JD')

    if is_k:
        istri = 1
        m_istri = re.search(r'K\s*-?\s*(\d+)', s)
        if m_istri:
            istri = int(m_istri.group(1))
    else:
        istri = 0

    anak = int(jml_anak_raw or 0)
    if anak == 0 and int(jiwa_raw or 0) > (1 + istri):
        anak = int(jiwa_raw) - 1 - istri

    if is_k or istri > 0:
        st_text = "Kawin"
        ka_text = f"K/{anak}"
    elif is_jd:
        st_text = "Janda/Duda"
        ka_text = f"JD/{anak}"
    else:
        st_text = "Tidak Kawin"
        ka_text = f"TK/{anak}"

    return st_text, anak, ka_text, istri

def replace_pejabat_in_workbook(wb, pejabat_cfg=None, periode_date=None):
    pejabat_cfg = pejabat_cfg or {}
    kpa_nama = pejabat_cfg.get("kpa_nama", "").strip() or "DR. H. Wahyudi Himawan, S.Si, MT"
    kpa_nip  = pejabat_cfg.get("kpa_nip", "").strip() or "19710723200312 1 001"
    bnd_nama = pejabat_cfg.get("bnd_nama", "").strip() or "Joko Santoso"
    bnd_nip  = pejabat_cfg.get("bnd_nip", "").strip() or "198004072005011007"

    ks_nama  = pejabat_cfg.get("ks_nama", "").strip() or "SYAHRYANTO, S.T. M.Pd"
    ks_nip   = pejabat_cfg.get("ks_nip", "").strip() or "19770826 200604 1 005"

    wilayah_ttd = pejabat_cfg.get("wilayah", "").strip() or "Pangkalan Baru"
    wilayah_ks  = pejabat_cfg.get("wilayah_ks", "").strip() or "Koba"

    BULAN_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"]
    bln_thn_str = f"{BULAN_ID[periode_date.month - 1]} {periode_date.year}" if periode_date else ""
    tgl_kanan   = f"{wilayah_ttd},     {bln_thn_str}" if bln_thn_str else wilayah_ttd
    tgl_ks      = f"{wilayah_ks},     {bln_thn_str}" if bln_thn_str else wilayah_ks

    kpa_nip_fmt = kpa_nip if kpa_nip.upper().startswith("NIP") else f"NIP. {kpa_nip}"
    bnd_nip_fmt = bnd_nip if bnd_nip.upper().startswith("NIP") else f"NIP.{bnd_nip}"
    ks_nip_fmt  = ks_nip if ks_nip.upper().startswith("NIP") else f"NIP. {ks_nip}"

    def set_val_safe(ws, row_idx, col_idx, text_val):
        cell_t = ws.cell(row=row_idx, column=col_idx)
        if isinstance(cell_t, openpyxl.cell.cell.MergedCell):
            for rng in ws.merged_cells.ranges:
                if cell_t.coordinate in rng:
                    ws.cell(row=rng.min_row, column=rng.min_col).value = text_val
                    return
        cell_t.value = text_val

    for sname in wb.sheetnames:
        sname_low = sname.strip().lower()
        if sname_low == 'rekap_tpp':
            continue
        ws = wb[sname]

        # Khusus sheet SPTJM: JANGAN sentuh baris di atas baris 22 (isi poin 1, 2, 3 tetap utuh)
        if 'sptjm' in sname_low:
            start_row = 22
            ks_col = 3  # Kolom C

            # Hanya bersihkan blok tanda tangan mulai baris 22 ke bawah (bukan paragraf poin 3 di atasnya)
            for r_clr in range(start_row, 36):
                for c_clr in range(1, min(ws.max_column + 1, 15)):
                    cell_clr = ws.cell(row=r_clr, column=c_clr)
                    if not isinstance(cell_clr, openpyxl.cell.cell.MergedCell):
                        val_str = str(cell_clr.value or "")
                        if val_str and not val_str.startswith('='):
                            cell_clr.value = None

            # Tulis blok tanda tangan Kepala Sekolah mulai dari C22
            set_val_safe(ws, start_row,     ks_col, tgl_ks)
            set_val_safe(ws, start_row + 1, ks_col, "Kepala SMKN 1 Koba,")
            set_val_safe(ws, start_row + 2, ks_col, None)
            set_val_safe(ws, start_row + 3, ks_col, None)
            set_val_safe(ws, start_row + 4, ks_col, None)
            set_val_safe(ws, start_row + 5, ks_col, ks_nama)
            set_val_safe(ws, start_row + 6, ks_col, ks_nip_fmt)
            continue

        # Sheet selain SPTJM & rekap_tpp: KPA (Kiri) dan Bendahara Pengeluaran Pembantu (Kanan)
        nama_row, kpa_col, bnd_col = None, None, None
        bend_title_row = None

        for r in range(1, min(ws.max_row + 1, 150)):
            for c in range(1, ws.max_column + 1):
                val = str(ws.cell(row=r, column=c).value or "")
                v_low = val.lower()
                if ("wahyudi" in v_low or "syahryanto" in v_low) and not val.startswith('='):
                    nama_row = r
                    kpa_col = c
                if ("joko santoso" in v_low) and not val.startswith('='):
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

            for rng in list(ws.merged_cells.ranges):
                if rng.min_row >= top_row and rng.max_row <= top_row + 2:
                    ws.unmerge_cells(str(rng))

            ws.cell(row=top_row,     column=kpa_col).value = "Kuasa Pengguna Anggaran"
            ws.cell(row=top_row + 1, column=kpa_col).value = "Cabang Dinas Pendidikan Wilayah I"
            ws.cell(row=top_row + 2, column=kpa_col).value = "Provinsi Kepulauan Bangka Belitung"

            ws.cell(row=top_row,     column=bnd_col).value = tgl_kanan
            ws.cell(row=top_row + 1, column=bnd_col).value = "Bendahara Pengeluaran Pembantu,"
            ws.cell(row=top_row + 2, column=bnd_col).value = None

            ws.cell(row=nama_row,     column=kpa_col).value = kpa_nama
            ws.cell(row=nama_row + 1, column=kpa_col).value = kpa_nip_fmt

            ws.cell(row=nama_row,     column=bnd_col).value = bnd_nama
            ws.cell(row=nama_row + 1, column=bnd_col).value = bnd_nip_fmt

def write_xlsm(template_path, output_path, rows, periode_date, pejabat_cfg=None):
    from copy import copy
    from openpyxl.utils import get_column_letter
    from openpyxl.formula.translate import Translator

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    wb = openpyxl.load_workbook(template_path, keep_vba=True)
    bpjs_sheet = next((n for n in wb.sheetnames if n.strip().lower() == 'bpjs'), None)
    if bpjs_sheet:
        wb[bpjs_sheet]["C5"].value = periode_date
        for r_hdr_bpjs in (7, 8):
            if (wb[bpjs_sheet].row_dimensions[r_hdr_bpjs].height or 0) < 34:
                wb[bpjs_sheet].row_dimensions[r_hdr_bpjs].height = 34
    if pejabat_cfg:
        replace_pejabat_in_workbook(wb, pejabat_cfg)

    ws = wb['rekap_tpp']
    old_max_row = ws.max_row
    max_col = max(ws.max_column, 24)
    new_last_row = max(2, 1 + len(rows))

    row2_styles = {}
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

    if ws.tables:
        end_col_letter = get_column_letter(max_col)
        for tbl in ws.tables.values():
            tbl.ref = f"A1:{end_col_letter}{new_last_row}"

    replace_pejabat_in_workbook(wb, pejabat_cfg or {}, periode_date)
    inject_sheet_tert(wb, data_pdf=ekstrak_gaji_dari_pdf([INPUT_DIR]), sheet_sumber="rekap_tpp", sheet_name="TERT")
    wb.save(output_path)
    print(f"Selesai (+ sheet TERT): {output_path} ({len(rows)} pegawai | bpjs!C5 = {periode_date.strftime('%Y-%m-%d')})")

def main():
    perhitungan_pdf = find_pdf_by_keyword('perhitungan')
    lembar3_pdf     = find_pdf_by_keyword('lembar3')

    periode_str, periode_date = detect_periode_perhitungan(perhitungan_pdf)
    output_pns = os.path.join(OUTPUT_DIR, f"TPP_PNS_{periode_str}.xlsm")
    output_p3k = os.path.join(OUTPUT_DIR, f"TPP_P3K_{periode_str}.xlsm")

    nik_map         = load_nik_map()
    perhitungan_map = parse_perhitungan(perhitungan_pdf)
    lembar3_list    = parse_lembar3(lembar3_pdf)
    gaji_map        = parse_gaji_pdfs(INPUT_DIR)

    ks_cfg = {}
    for item in lembar3_list:
        if "kepala sekolah" in item.get("JABATAN", "").lower():
            ks_cfg["ks_nip"] = item["NIP"]
            break

    pns_rows, p3k_rows = [], []
    for item in lembar3_list:
        nip = item["NIP"]
        p   = perhitungan_map.get(nip, {})
        g   = gaji_map.get(nip, {})
        nik = nik_map.get(nip, "")

        tgl = g.get('Tanggal_Lahir') or f"{nip[6:8]}-{nip[4:6]}-{nip[0:4]}"
        st_kawin, jml_anak, kawin_anak, jml_istri = parse_kawin(
            g.get('Status_Kawin', ''),
            g.get('JMLH_ANAK', 0),
            g.get('JIWA', 0)
        )
        is_p3k = ('P3K' in g.get('Sumber', '').upper()) or ('(P3K)' in item['JABATAN'].upper()) or (len(nip) >= 14 and nip[12:14] == '21')

        row = [
            nip,                                                # 1. NIP
            item["NAMA"],                                       # 2. Nama
            tgl,                                                # 3. Tanggal Lahir
            g.get('NPWP', ''),                                  # 4. NPWP
            g.get('No_Rekening', ''),                           # 5. No. Rekening Bank
            st_kawin,                                           # 6. Status Kawin
            jml_anak,                                           # 7. Jumlah Anak
            kawin_anak,                                         # 8. Kawin_anak
            jml_istri,                                          # 9. Jumlah Istri/Suami
            float(g.get('IWP_1pct') or 0),                      # 10. IWP 1%
            item["GOL"],                                        # 11. Golongan
            item["JABATAN"],                                    # 12. Jabatan/Eselon
            item["KELAS"],                                      # 13. Kelas (K)
            float(p.get("BESARAN_TPP") or item["BESARAN_TPP"]), # 14. TPP (Sebelum)
            float(p.get("POT_KINERJA_13") or 0),                # 15. ASN (Kolom 13)
            float(item["BEBAN_KERJA"]),                         # 16. Beban Kerja (7)
            float(item["TEMPAT_BERTUGAS"]),                     # 17. Tempat Bertugas (8)
            float(item["KONDISI_KERJA"]),                       # 18. Kondisi Kerja (9)
            float(item["PRESTASI_KERJA"]),                      # 19. Prestasi Kerja (10)
            float(item["KELANGKAAN_PROFESI"]),                  # 20. Kelangkaan Profesi (11)
            nik,                                                # 21. NIK Pegawai
            0,                                                  # 22. SISA UTANG POT. BPJS 1% TPG TA 2020-2021
            g.get('Sumber', ''),                                # 23. Sumber
            g.get('Sumber_Halaman', '')                         # 24. Sumber Halaman
        ]
        if is_p3k: p3k_rows.append(row)
        else: pns_rows.append(row)

    write_xlsm(TEMPLATE_PNS, output_pns, pns_rows, periode_date, ks_cfg)
    write_xlsm(TEMPLATE_P3K, output_p3k, p3k_rows, periode_date, ks_cfg)

if __name__ == '__main__':
    main()
