import os
import re
import glob
import logging
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber

logging.getLogger("pdfminer").setLevel(logging.ERROR)

TER_A = [
    (0, 5400000, 0.00), (5400000, 5650000, 0.0025), (5650000, 5950000, 0.005),
    (5950000, 6300000, 0.0075), (6300000, 6750000, 0.01), (6750000, 7500000, 0.0125),
    (7500000, 8550000, 0.015), (8550000, 9650000, 0.0175), (9650000, 10050000, 0.02),
    (10050000, 10350000, 0.0225), (10350000, 10700000, 0.025), (10700000, 11050000, 0.03),
    (11050000, 11600000, 0.035), (11600000, 12500000, 0.04), (12500000, 13750000, 0.05),
    (13750000, 15100000, 0.06), (15100000, 16950000, 0.07), (16950000, 19750000, 0.08),
    (19750000, 24150000, 0.09), (24150000, 26450000, 0.10), (26450000, 28000000, 0.11),
    (28000000, 30050000, 0.12), (30050000, 32400000, 0.13), (32400000, 35400000, 0.14),
    (35400000, 39100000, 0.15), (39100000, 43850000, 0.16), (43850000, 47800000, 0.17),
    (47800000, 51400000, 0.18), (51400000, 56300000, 0.19), (56300000, 62200000, 0.20),
    (62200000, 68600000, 0.21), (68600000, 77500000, 0.22), (77500000, 89000000, 0.23),
    (89000000, 103000000, 0.24), (103000000, 125000000, 0.25), (125000000, 157000000, 0.26),
    (157000000, 206000000, 0.27), (206000000, 337000000, 0.28), (337000000, 454000000, 0.29),
    (454000000, 550000000, 0.30), (550000000, 695000000, 0.31), (695000000, 910000000, 0.32),
    (910000000, 1400000000, 0.33), (1400000000, 999999999999, 0.34)
]

TER_B = [
    (0, 6200000, 0.00), (6200000, 6500000, 0.0025), (6500000, 6850000, 0.005),
    (6850000, 7300000, 0.0075), (7300000, 9200000, 0.01), (9200000, 10750000, 0.015),
    (10750000, 11250000, 0.02), (11250000, 11600000, 0.025), (11600000, 12600000, 0.03),
    (12600000, 13600000, 0.04), (13600000, 14950000, 0.05), (14950000, 16400000, 0.06),
    (16400000, 18450000, 0.07), (18450000, 21850000, 0.08), (21850000, 26000000, 0.09),
    (26000000, 27700000, 0.10), (27700000, 29350000, 0.11), (29350000, 31450000, 0.12),
    (31450000, 33950000, 0.13), (33950000, 37100000, 0.14), (37100000, 41100000, 0.15),
    (41100000, 45800000, 0.16), (45800000, 49500000, 0.17), (49500000, 53800000, 0.18),
    (53800000, 58500000, 0.19), (58500000, 64000000, 0.20), (64000000, 71000000, 0.21),
    (71000000, 80000000, 0.22), (80000000, 93000000, 0.23), (93000000, 109000000, 0.24),
    (109000000, 129000000, 0.25), (129000000, 163000000, 0.26), (163000000, 211000000, 0.27),
    (211000000, 374000000, 0.28), (374000000, 459000000, 0.29), (459000000, 555000000, 0.30),
    (555000000, 704000000, 0.31), (704000000, 957000000, 0.32), (957000000, 1405000000, 0.33),
    (1405000000, 999999999999, 0.34)
]

TER_C = [
    (0, 6600000, 0.00), (6600000, 6950000, 0.0025), (6950000, 7350000, 0.005),
    (7350000, 7800000, 0.0075), (7800000, 8850000, 0.01), (8850000, 9800000, 0.0125),
    (9800000, 10950000, 0.015), (10950000, 11200000, 0.0175), (11200000, 12050000, 0.02),
    (12050000, 12950000, 0.03), (12950000, 14150000, 0.04), (14150000, 15550000, 0.05),
    (15550000, 17050000, 0.06), (17050000, 19500000, 0.07), (19500000, 22700000, 0.08),
    (22700000, 26600000, 0.09), (26600000, 28100000, 0.10), (28100000, 30100000, 0.11),
    (30100000, 32600000, 0.12), (32600000, 35400000, 0.13), (35400000, 38900000, 0.14),
    (38900000, 43000000, 0.15), (43000000, 47400000, 0.16), (47400000, 51200000, 0.17),
    (51200000, 55800000, 0.18), (55800000, 60400000, 0.19), (60400000, 66700000, 0.20),
    (66700000, 74500000, 0.21), (74500000, 83200000, 0.22), (83200000, 95600000, 0.23),
    (95600000, 110000000, 0.24), (110000000, 134000000, 0.25), (134000000, 169000000, 0.26),
    (169000000, 221000000, 0.27), (221000000, 390000000, 0.28), (390000000, 463000000, 0.29),
    (463000000, 561000000, 0.30), (561000000, 709000000, 0.31), (709000000, 965000000, 0.32),
    (965000000, 1419000000, 0.33), (1419000000, 999999999999, 0.34)
]

COL_BOUNDS = {
    "no": (0.000, 0.036), "identitas": (0.036, 0.205), "status": (0.205, 0.242),
    "gaji": (0.242, 0.335), "tunj_jabatan": (0.335, 0.422), "tunj_lain": (0.422, 0.506),
    "kotor": (0.506, 0.594), "pot_pajak_iwp": (0.592, 0.682), "bersih": (0.680, 0.778),
    "rekening": (0.776, 0.885),
}

def identify_pdf_type_local(pdf_path):
    fname = os.path.basename(pdf_path).lower()
    if any(k in fname for k in ["perhitungan", "lembar3", "lembar_3", "lembar 3", "pembayaran"]):
        return "OTHER"
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if pdf.pages:
                txt = (pdf.pages[0].extract_text() or "").upper()
                if "PERHITUNGAN" in txt and ("POT." in txt or "SKP" in txt or "PRESENSI" in txt):
                    return "OTHER"
                if "BEBAN KERJA" in txt and "TEMPAT BERTUGAS" in txt and "KELANGKAAN PROFESI" in txt:
                    return "OTHER"
                if "PEMBAYARAN" in txt and "TUNJANGAN PLT" in txt:
                    return "OTHER"
    except Exception:
        pass
    return "GAJI"

def _deteksi_jangkar_nip(page, w):
    words = page.extract_words(x_tolerance=2)
    nip_anchors = [wd["top"] for wd in words if re.fullmatch(r"\d{18}", re.sub(r"\s+", "", wd["text"])) and wd["x0"] < (0.22 * w)]
    if nip_anchors:
        return sorted(nip_anchors)
    id_area = page.crop((0.030 * w, 0, 0.22 * w, page.height))
    for ln in id_area.extract_text_lines(layout=False):
        if re.search(r"(?<!\d)\d{18}(?!\d)", re.sub(r"\s+", "", ln["text"])):
            nip_anchors.append(ln["top"])
    return sorted(nip_anchors)

def _parse_nip_identitas(text):
    full_text = "\n".join([line.strip() for line in text.split("\n") if line.strip()])
    m = re.search(r"(?<!\d)((?:\d\s*){18})(?!\d)", full_text)
    return re.sub(r"\s+", "", m.group(1)) if m else ""

def ekstrak_gaji_dari_pdf(search_dirs=None):
    gaji_map = {}
    if search_dirs is None:
        search_dirs = [".", "input", ".."]
    kandidat_pdf = sorted(set(f for d in search_dirs if d and os.path.exists(d) for f in glob.glob(os.path.join(d, "*.pdf"))))
    for pdf_path in kandidat_pdf:
        if identify_pdf_type_local(pdf_path) != "GAJI":
            continue
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    w, h = page.width, page.height
                    nip_tops = _deteksi_jangkar_nip(page, w)
                    for i, y_center in enumerate(nip_tops):
                        y0 = max(0.16 * h, y_center - 24)
                        y1 = min(nip_tops[i + 1] - 22, y_center + 54) if i + 1 < len(nip_tops) else min(0.96 * h, y_center + 54)
                        def get_col_text(col_key):
                            x0_rel, x1_rel = COL_BOUNDS[col_key]
                            return page.crop((x0_rel * w, y0, x1_rel * w, y1)).extract_text() or ""
                        nip = _parse_nip_identitas(get_col_text("identitas"))
                        if not nip:
                            continue
                        angka_kotor = re.findall(r"\b\d{1,3}(?:,\d{3})*\b", get_col_text("kotor"))
                        juml_kotor = max((int(x.replace(",", "")) for x in angka_kotor), default=0)
                        if juml_kotor > 0:
                            gaji_map[nip] = juml_kotor
        except Exception as e:
            print(f"Peringatan membaca {pdf_path}: {e}")
    return gaji_map

def is_valid_nip(val):
    if val is None:
        return False
    s = str(val).replace(" ", "").strip()
    return s.isdigit() and len(s) >= 15

def inject_sheet_tert(wb, data_pdf=None, sheet_sumber="rekap_tpp", sheet_name="TERT"):
    if data_pdf is None:
        data_pdf = ekstrak_gaji_dari_pdf()
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    bank_idx = next((i for i, n in enumerate(wb.sheetnames) if "bank" in n.strip().lower()), None)
    ws_ter = wb.create_sheet(title=sheet_name, index=bank_idx + 1) if bank_idx is not None else wb.create_sheet(title=sheet_name)
    ws_src = wb[sheet_sumber] if sheet_sumber in wb.sheetnames else wb.worksheets[0]

    font_title = Font(name="Calibri", size=12, bold=True, color="1F4E78")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10)
    font_bold = Font(name="Calibri", size=10, bold=True)
    fill_hdr = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_ref_hdr = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin = Side(border_style="thin", color="BFBFBF")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=False)
    align_r = Alignment(horizontal="right", vertical="center")

    ws_ter["A1"] = "PERHITUNGAN PAJAK PENGHASILAN (PPh PASAL 21) TARIF EFEKTIF RATA-RATA (TER)"
    ws_ter["A1"].font = font_title
    ws_ter["A2"] = f"Sumber Data: Sheet '{ws_src.title}' & Daftar Gaji Induk (JUML. KOTOR) | PP 58/2023 & PMK 168/2023"
    ws_ter["A2"].font = Font(name="Calibri", size=10, italic=True)

    headers = [
        "No", "Nama Pegawai", "NIP / NIPPPK", "Status PTKP", "Kategori TER",
        "Gaji Bruto (Rp)", "TPP Bruto (Rp)", "Total Bruto (Rp)",
        "Tarif TER (%)", "PPh 21 Total (Rp)", "PPh 21 Gaji DTP (Rp)",
        "PPh 21 TPP (Rp)", "IWP 1% (Rp)", "Potongan Presensi (Rp)",
        "TPP Bersih Diterima (Rp)"
    ]
    ws_ter.row_dimensions[4].height = 28
    for col_idx, h in enumerate(headers, 1):
        cell = ws_ter.cell(4, col_idx, h)
        cell.font, cell.fill, cell.alignment, cell.border = font_hdr, fill_hdr, align_c, border_all

    start_row, current_row = 5, 5
    max_nama_len, max_nip_len, matched_pdf_count = 14, 18, 0

    for row_idx in range(2, ws_src.max_row + 1):
        nip_val = ws_src[f"A{row_idx}"].value
        nama_val = ws_src[f"B{row_idx}"].value
        if not is_valid_nip(nip_val):
            if not nama_val or any(k in str(nama_val).strip().upper() for k in ["NAMA", "TOTAL", "JUMLAH", "NIP", "JABATAN", "GOLONGAN"]):
                continue
        nip_clean = re.sub(r"\D", "", str(nip_val))
        if nama_val: max_nama_len = max(max_nama_len, len(str(nama_val).strip()))
        if nip_clean: max_nip_len = max(max_nip_len, len(nip_clean))

        r = current_row
        ws_ter.row_dimensions[r].height = 14.5
        ws_ter[f"A{r}"] = r - start_row + 1
        ws_ter[f"B{r}"] = f"='{ws_src.title}'!B{row_idx}"
        ws_ter[f"C{r}"] = f"='{ws_src.title}'!A{row_idx}"
        ws_ter[f"D{r}"] = f"='{ws_src.title}'!H{row_idx}"
        ws_ter[f"E{r}"] = f'=IF(OR(D{r}="TK/0",D{r}="TK/1",D{r}="K/0"),"A",IF(OR(D{r}="TK/2",D{r}="TK/3",D{r}="K/1",D{r}="K/2"),"B",IF(D{r}="K/3","C","-")))'
        if nip_clean in data_pdf:
            ws_ter[f"F{r}"] = data_pdf[nip_clean]
            matched_pdf_count += 1
        else:
            ws_ter[f"F{r}"] = f"=ROUND(('{ws_src.title}'!J{row_idx}*104.96)+((1+'{ws_src.title}'!I{row_idx}+'{ws_src.title}'!G{row_idx})*72420),0)"
        ws_ter[f"G{r}"] = f"='{ws_src.title}'!N{row_idx}"
        ws_ter[f"H{r}"] = f"=F{r}+G{r}"
        ws_ter[f"I{r}"] = f'=IF(H{r}<=0,0,IF(E{r}="A",INDEX($T$5:$T$48,MATCH(H{r},$R$5:$R$48,1)),IF(E{r}="B",INDEX($W$5:$W$44,MATCH(H{r},$U$5:$U$44,1)),IF(E{r}="C",INDEX($Z$5:$Z$45,MATCH(H{r},$X$5:$X$45,1)),0))))'
        ws_ter[f"J{r}"] = f"=ROUNDDOWN(H{r}*I{r},0)"
        ws_ter[f"K{r}"] = f"=IF(H{r}>0,ROUNDDOWN(J{r}*(F{r}/H{r}),0),0)"
        ws_ter[f"L{r}"] = f"=J{r}-K{r}"
        ws_ter[f"M{r}"] = f"=ROUND(G{r}*1%,0)"
        ws_ter[f"N{r}"] = f"=SUM('{ws_src.title}'!O{row_idx})"
        ws_ter[f"O{r}"] = f"=G{r}-J{r}-M{r}-N{r}"

        for col_idx in range(1, 16):
            cell = ws_ter.cell(r, col_idx)
            cell.font, cell.border = font_data, border_all
            cell.alignment = align_c if col_idx in [1, 4, 5] else (align_l if col_idx in [2, 3] else align_r)
            if col_idx in [6, 7, 8, 10, 11, 12, 13, 14, 15]: cell.number_format = "#,##0"
            elif col_idx == 9: cell.number_format = "0.00%"
        current_row += 1

    end_row = current_row - 1
    if end_row >= start_row:
        tot_row = end_row + 1
        ws_ter.row_dimensions[tot_row].height = 18
        ws_ter.cell(tot_row, 1, "TOTAL").font = font_bold
        ws_ter.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=5)
        ws_ter.cell(tot_row, 1).alignment = align_c
        for col_idx in range(1, 16):
            cell = ws_ter.cell(tot_row, col_idx)
            cell.font, cell.fill, cell.border = font_bold, fill_total, border_all
            if col_idx in [6, 7, 8, 10, 11, 12, 13, 14, 15]:
                col_ltr = get_column_letter(col_idx)
                cell.value = f"=SUM({col_ltr}{start_row}:{col_ltr}{end_row})"
                cell.number_format, cell.alignment = "#,##0", align_r

    ws_ter["R3"] = "TABEL REFERENSI TARIF TER (PP 58/2023)"
    ws_ter["R3"].font = font_title
    ref_headers = [("R","Kat A - Min"),("S","Kat A - Max"),("T","Tarif A"),("U","Kat B - Min"),("V","Kat B - Max"),("W","Tarif B"),("X","Kat C - Min"),("Y","Kat C - Max"),("Z","Tarif C")]
    for col_ltr, h_text in ref_headers:
        c = ws_ter[f"{col_ltr}4"]
        c.value, c.font, c.fill, c.alignment, c.border = h_text, font_hdr, fill_ref_hdr, align_c, border_all

    for tbl, cols in [(TER_A, ("R","S","T")), (TER_B, ("U","V","W")), (TER_C, ("X","Y","Z"))]:
        for idx, (mn, mx, rt) in enumerate(tbl):
            rr = 5 + idx
            ws_ter[f"{cols[0]}{rr}"], ws_ter[f"{cols[1]}{rr}"], ws_ter[f"{cols[2]}{rr}"] = mn, mx, rt
            for cl in cols:
                ws_ter[f"{cl}{rr}"].font = font_data
                ws_ter[f"{cl}{rr}"].border = border_all
                ws_ter[f"{cl}{rr}"].number_format = "0.00%" if cl == cols[2] else "#,##0"

    col_widths = {"A":6,"B":max_nama_len+4,"C":max_nip_len+4,"D":13,"E":14,"F":18,"G":18,"H":18,"I":14,"J":18,"K":18,"L":18,"M":16,"N":23,"O":25,"P":3,"Q":3,"R":15,"S":15,"T":10,"U":15,"V":15,"W":10,"X":15,"Y":15,"Z":10}
    for col_ltr, w in col_widths.items():
        ws_ter.column_dimensions[col_ltr].width = w
    ws_ter.freeze_panes = None
    inject_sheet_slip_ter(wb, sheet_ter=sheet_name, sheet_slip="Slip_TER")
    return matched_pdf_count


def inject_sheet_slip_ter(wb, sheet_ter="TERT", sheet_slip="Slip_TER"):
    from openpyxl.worksheet.datavalidation import DataValidation
    if sheet_ter not in wb.sheetnames:
        return
    if sheet_slip in wb.sheetnames:
        del wb[sheet_slip]

    idx_ter = wb.sheetnames.index(sheet_ter)
    ws_slip = wb.create_sheet(title=sheet_slip, index=idx_ter + 1)
    ws_ter = wb[sheet_ter]

    # Cari baris terakhir data pegawai di sheet TERT (sebelum baris TOTAL)
    last_data_row = 5
    for r in range(5, ws_ter.max_row + 1):
        val_a = ws_ter[f"A{r}"].value
        if val_a == "TOTAL" or val_a is None:
            break
        last_data_row = r

    font_kop = Font(name="Calibri", size=12, bold=True, color="1F4E78")
    font_sub = Font(name="Calibri", size=10, italic=True, color="333333")
    font_sec = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_lbl = Font(name="Calibri", size=10)
    font_val = Font(name="Calibri", size=10, bold=True)
    font_net = Font(name="Calibri", size=11, bold=True, color="1F4E78")

    fill_sec = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_pick = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_net = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

    thin = Side(border_style="thin", color="BFBFBF")
    med_b = Side(border_style="medium", color="1F4E78")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_net = Border(left=thin, right=thin, top=thin, bottom=med_b)

    align_c = Alignment(horizontal="center", vertical="center")
    align_l = Alignment(horizontal="left", vertical="center")
    align_r = Alignment(horizontal="right", vertical="center")

    # Header Judul
    ws_slip.merge_cells("B2:D2")
    ws_slip["B2"] = "RINCIAN PERHITUNGAN PPh PASAL 21 (TER) & TPP PEGAWAI"
    ws_slip["B2"].font = font_kop
    ws_slip["B2"].alignment = align_c

    ws_slip.merge_cells("B3:D3")
    ws_slip["B3"] = "Berdasarkan PP No. 58 Tahun 2023 & PMK No. 168 Tahun 2023"
    ws_slip["B3"].font = font_sub
    ws_slip["B3"].alignment = align_c

    # Pemilih Nama Pegawai (Dropdown)
    ws_slip["B5"] = "Pilih Nama Pegawai :"
    ws_slip["B5"].font = font_val
    ws_slip["B5"].alignment = align_l
    ws_slip["B5"].border = border_cell

    ws_slip.merge_cells("C5:D5")
    ws_slip["C5"] = f"={sheet_ter}!B5"
    ws_slip["C5"].font = Font(name="Calibri", size=11, bold=True, color="000000")
    ws_slip["C5"].fill = fill_pick
    ws_slip["C5"].alignment = align_l
    for col_c in ("C", "D"):
        ws_slip[f"{col_c}5"].border = border_cell

    dv = DataValidation(type="list", formula1=f"={sheet_ter}!$B$5:$B${last_data_row}", allow_blank=False)
    dv.promptTitle = "Pilih Pegawai"
    dv.prompt = "Klik tanda panah untuk memilih nama pegawai"
    ws_slip.add_data_validation(dv)
    dv.add("C5")

    ws_slip.row_dimensions[5].height = 24

    # Helper pembuat section & baris data
    def add_section(row_num, title):
        ws_slip.merge_cells(f"B{row_num}:D{row_num}")
        ws_slip[f"B{row_num}"] = title
        ws_slip[f"B{row_num}"].font = font_sec
        ws_slip[f"B{row_num}"].fill = fill_sec
        ws_slip[f"B{row_num}"].alignment = align_l
        ws_slip.row_dimensions[row_num].height = 20
        for col_c in ("B", "C", "D"):
            ws_slip[f"{col_c}{row_num}"].border = border_cell

    rng_nama = f"{sheet_ter}!$B$5:$B${last_data_row}"
    def lookup_col(col_ltr):
        return f"=IFERROR(INDEX({sheet_ter}!${col_ltr}$5:${col_ltr}${last_data_row},MATCH($C$5,{rng_nama},0)),0)"

    # Section A: Identitas
    add_section(7, "A. IDENTITAS & STATUS PAJAK PEGAWAI")
    ident_rows = [
        (8, "NIP / NIPPPK", lookup_col("C"), "@"),
        (9, "Status PTKP", lookup_col("D"), "@"),
        (10, "Kategori Tarif TER", lookup_col("E"), "@"),
    ]
    for r, lbl, fml, num_fmt in ident_rows:
        ws_slip.row_dimensions[r].height = 19
        ws_slip[f"B{r}"] = lbl
        ws_slip[f"B{r}"].font = font_lbl
        ws_slip[f"B{r}"].alignment = align_l
        ws_slip.merge_cells(f"C{r}:D{r}")
        ws_slip[f"C{r}"] = fml
        ws_slip[f"C{r}"].font = font_val
        ws_slip[f"C{r}"].alignment = align_l
        ws_slip[f"C{r}"].number_format = num_fmt
        for col_c in ("B", "C", "D"):
            ws_slip[f"{col_c}{r}"].border = border_cell

    # Section B: Penghasilan Bruto & Tarif TER
    add_section(12, "B. DASAR PENGENAAN PAJAK (PENGHASILAN BRUTO)")
    bruto_rows = [
        (13, "1. Gaji Bruto Induk (Rp)", lookup_col("F"), "#,##0", False),
        (14, "2. Tambahan Penghasilan Pegawai / TPP Bruto (Rp)", lookup_col("G"), "#,##0", False),
        (15, "Total Penghasilan Bruto Sebulan (Rp)", lookup_col("H"), "#,##0", True),
        (16, "Tarif Efektif Rata-Rata (TER) Berlaku", lookup_col("I"), "0.00%", True),
    ]
    for r, lbl, fml, num_fmt, is_bold in bruto_rows:
        ws_slip.row_dimensions[r].height = 19
        ws_slip[f"B{r}"] = lbl
        ws_slip[f"B{r}"].font = font_val if is_bold else font_lbl
        ws_slip[f"B{r}"].alignment = align_l
        ws_slip.merge_cells(f"C{r}:D{r}")
        ws_slip[f"C{r}"] = fml
        ws_slip[f"C{r}"].font = font_val
        ws_slip[f"C{r}"].alignment = align_r
        ws_slip[f"C{r}"].number_format = num_fmt
        for col_c in ("B", "C", "D"):
            ws_slip[f"{col_c}{r}"].border = border_cell
            if is_bold:
                ws_slip[f"{col_c}{r}"].fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

    # Section C: Rincian PPh 21 & Potongan TPP
    add_section(18, "C. PERHITUNGAN PPh PASAL 21 & PENERIMAAN BERSIH TPP")
    pot_rows = [
        (19, "PPh Pasal 21 Total (Bruto x Tarif TER)", lookup_col("J"), "#,##0", False),
        (20, "Dikurangi: PPh Pasal 21 Gaji Ditanggung Pemerintah (DTP)", lookup_col("K"), "#,##0", False),
        (21, "Potongan PPh Pasal 21 atas TPP (Rp)", lookup_col("L"), "#,##0", True),
        (22, "Potongan IWP 1% (Rp)", lookup_col("M"), "#,##0", False),
        (23, "Potongan Disiplin / Presensi / SKP (Rp)", lookup_col("N"), "#,##0", False),
    ]
    for r, lbl, fml, num_fmt, is_bold in pot_rows:
        ws_slip.row_dimensions[r].height = 19
        ws_slip[f"B{r}"] = lbl
        ws_slip[f"B{r}"].font = font_val if is_bold else font_lbl
        ws_slip[f"B{r}"].alignment = align_l
        ws_slip.merge_cells(f"C{r}:D{r}")
        ws_slip[f"C{r}"] = fml
        ws_slip[f"C{r}"].font = font_val
        ws_slip[f"C{r}"].alignment = align_r
        ws_slip[f"C{r}"].number_format = num_fmt
        for col_c in ("B", "C", "D"):
            ws_slip[f"{col_c}{r}"].border = border_cell

    # Baris Akhir: TPP Bersih Diterima
    ws_slip.row_dimensions[24].height = 24
    ws_slip["B24"] = "TPP BERSIH DITERIMA PEGAWAI (Rp)"
    ws_slip["B24"].font = font_net
    ws_slip["B24"].alignment = align_l
    ws_slip.merge_cells("C24:D24")
    ws_slip["C24"] = lookup_col("O")
    ws_slip["C24"].font = font_net
    ws_slip["C24"].alignment = align_r
    ws_slip["C24"].number_format = "#,##0"
    for col_c in ("B", "C", "D"):
        ws_slip[f"{col_c}24"].fill = fill_net
        ws_slip[f"{col_c}24"].border = border_net

    ws_slip["B26"] = "*Catatan: Pilih nama Anda pada kotak kuning di atas (sel C5) untuk melihat rincian pribadi."
    ws_slip["B26"].font = font_sub

    ws_slip.column_dimensions["A"].width = 4
    ws_slip.column_dimensions["B"].width = 48
    ws_slip.column_dimensions["C"].width = 22
    ws_slip.column_dimensions["D"].width = 16

    # Pengaturan Cetak A4 1 Halaman
    ws_slip.page_setup.orientation = ws_slip.ORIENTATION_PORTRAIT
    ws_slip.page_setup.paperSize = ws_slip.PAPERSIZE_A4
    ws_slip.sheet_properties.pageSetUpPr.fitToPage = True
    ws_slip.page_setup.fitToWidth = 1
    ws_slip.page_setup.fitToHeight = 1
    ws_slip.print_area = "B2:D26"

def tambah_sheet_ter(file_input, data_pdf, folder_out="output", sheet_sumber="rekap_tpp", sheet_name="TERT"):
    os.makedirs(folder_out, exist_ok=True)
    nama_dasar, ekstensi = os.path.splitext(os.path.basename(file_input))
    file_output = os.path.join(folder_out, f"{nama_dasar}_{sheet_name}{ekstensi}")
    wb = openpyxl.load_workbook(file_input, keep_vba=(ekstensi.lower() == ".xlsm"))
    matched = inject_sheet_tert(wb, data_pdf=data_pdf, sheet_sumber=sheet_sumber, sheet_name=sheet_name)
    wb.save(file_output)
    print(f"Berhasil diproses -> {file_output} (Cocok PDF: {matched} pegawai)")

if __name__ == "__main__":
    data_pdf = ekstrak_gaji_dari_pdf()
    print(f"Total data pegawai terbaca dari PDF Daftar Gaji: {len(data_pdf)} NIP")
    kandidat = glob.glob(os.path.join("output", "*.xls*")) + glob.glob(os.path.join("template", "*.xls*"))
    for fx in [f for f in kandidat if not os.path.basename(f).startswith("~$") and "_TER" not in f]:
        tambah_sheet_ter(fx, data_pdf, folder_out="output", sheet_name="TERT")
