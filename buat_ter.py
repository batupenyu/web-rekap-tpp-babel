import os
import re
import glob
import logging
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pdfplumber

# Sembunyikan peringatan font dari pdfminer (FontBBox)
logging.getLogger("pdfminer").setLevel(logging.ERROR)

# Tabel TER PP 58/2023 (Kategori A, B, C)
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

# Koordinat kolom dari ekstrak_core.py
COL_BOUNDS = {
    "no": (0.000, 0.036),
    "identitas": (0.036, 0.205),
    "status": (0.205, 0.242),
    "gaji": (0.242, 0.335),
    "tunj_jabatan": (0.335, 0.422),
    "tunj_lain": (0.422, 0.506),
    "kotor": (0.506, 0.594),
    "pot_pajak_iwp": (0.592, 0.682),
    "bersih": (0.680, 0.778),
    "rekening": (0.776, 0.885),
}

def identify_pdf_type(pdf_path):
    fname = os.path.basename(pdf_path).lower()
    if any(k in fname for k in ['perhitungan', 'lembar3', 'lembar_3', 'lembar 3', 'pembayaran']):
        return 'OTHER'
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if pdf.pages:
                txt = (pdf.pages[0].extract_text() or "").upper()
                if "PERHITUNGAN" in txt and ("POT." in txt or "SKP" in txt or "PRESENSI" in txt):
                    return 'OTHER'
                if "BEBAN KERJA" in txt and "TEMPAT BERTUGAS" in txt and "KELANGKAAN PROFESI" in txt:
                    return 'OTHER'
                if "PEMBAYARAN" in txt and "TUNJANGAN PLT" in txt:
                    return 'OTHER'
    except Exception:
        pass
    return 'GAJI'

def _deteksi_jangkar_nip(page, w):
    words = page.extract_words(x_tolerance=2)
    nip_anchors = []
    for wd in words:
        clean_txt = re.sub(r"\s+", "", wd["text"])
        if re.fullmatch(r"\d{18}", clean_txt) and wd["x0"] < (0.22 * w):
            nip_anchors.append(wd["top"])

    if nip_anchors:
        return sorted(nip_anchors)

    id_area = page.crop((0.030 * w, 0, 0.22 * w, page.height))
    lines = id_area.extract_text_lines(layout=False)
    for ln in lines:
        clean_line = re.sub(r"\s+", "", ln["text"])
        if re.search(r"(?<!\d)\d{18}(?!\d)", clean_line):
            nip_anchors.append(ln["top"])

    return sorted(nip_anchors)

def _parse_nip_identitas(text):
    full_text = "\n".join([line.strip() for line in text.split("\n") if line.strip()])
    nip_match = re.search(r"(?<!\d)((?:\d\s*){18})(?!\d)", full_text)
    return re.sub(r"\s+", "", nip_match.group(1)) if nip_match else ""

def _parse_angka_kolom(text, expected_count, pad_front=False):
    if not text:
        return [0] * expected_count
    angka_list = [int(x.replace(",", "")) for x in re.findall(r"\b\d{1,3}(?:,\d{3})*\b", text)]
    if len(angka_list) < expected_count:
        kurang = expected_count - len(angka_list)
        if pad_front:
            angka_list = ([0] * kurang) + angka_list
        else:
            angka_list.extend([0] * kurang)
    return angka_list[:expected_count]

def ekstrak_gaji_dari_pdf():
    """
    Mencari PDF daftar gaji di folder saat ini (.), subfolder 'input', dan folder induk (..),
    lalu mengekstrak kolom 'kotor' menggunakan COL_BOUNDS dan _deteksi_jangkar_nip.
    """
    gaji_map = {}
    kandidat_pdf = sorted(set(
        glob.glob("*.pdf") +
        glob.glob(os.path.join("input", "*.pdf")) +
        glob.glob(os.path.join("..", "*.pdf"))
    ))
    
    for pdf_path in kandidat_pdf:
        if identify_pdf_type(pdf_path) != 'GAJI':
            continue
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    w, h = page.width, page.height
                    nip_tops = _deteksi_jangkar_nip(page, w)

                    for i, y_center in enumerate(nip_tops):
                        y0 = max(0.16 * h, y_center - 24)
                        if i + 1 < len(nip_tops):
                            y1 = min(nip_tops[i + 1] - 22, y_center + 54)
                        else:
                            y1 = min(0.96 * h, y_center + 54)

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

def tambah_sheet_ter(file_input, data_pdf, folder_out="output", sheet_sumber="rekap_tpp", sheet_name="TERT"):
    os.makedirs(folder_out, exist_ok=True)
    nama_file_saja = os.path.basename(file_input)
    nama_dasar, ekstensi = os.path.splitext(nama_file_saja)
    file_output = os.path.join(folder_out, f"{nama_dasar}_{sheet_name}{ekstensi}")
    
    is_xlsm = ekstensi.lower() == ".xlsm"
    wb = openpyxl.load_workbook(file_input, keep_vba=is_xlsm)
    
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
        
    if "bank" in wb.sheetnames:
        idx_bank = wb.sheetnames.index("bank")
        ws_ter = wb.create_sheet(title=sheet_name, index=idx_bank + 1)
    else:
        ws_ter = wb.create_sheet(title=sheet_name)
        
    ws_src = wb[sheet_sumber] if sheet_sumber in wb.sheetnames else wb.worksheets[0]
    
    # Styling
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
    align_l_nowrap = Alignment(horizontal="left", vertical="center", wrap_text=False)
    align_r = Alignment(horizontal="right", vertical="center")
    
    # Judul Sheet
    ws_ter["A1"] = "PERHITUNGAN PAJAK PENGHASILAN (PPh PASAL 21) TARIF EFEKTIF RATA-RATA (TER)"
    ws_ter["A1"].font = font_title
    ws_ter["A2"] = f"Sumber Data: Sheet '{ws_src.title}' & Daftar Gaji Induk (JUML. KOTOR) | Sesuai PP No. 58 Tahun 2023 & PMK No. 168 Tahun 2023"
    ws_ter["A2"].font = Font(name="Calibri", size=10, italic=True)
    
    headers = [
        "No", "Nama Pegawai", "NIP / NIPPPK", "Status PTKP", "Kategori TER",
        "Gaji Bruto (Rp)", "TPP Bruto (Rp)", "Total Bruto (Rp)",
        "Tarif TER (%)", "PPh 21 Total (Rp)", "PPh 21 Gaji DTP (Rp)", 
        "PPh 21 TPP (Rp)", "IWP 1% (Rp)", "Potongan Presensi (Rp)",
        "TPP Bersih Diterima (Rp)"
    ]
    
    hdr_row = 4
    ws_ter.row_dimensions[hdr_row].height = 28
    for col_idx, h in enumerate(headers, 1):
        cell = ws_ter.cell(hdr_row, col_idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = align_c
        cell.border = border_all
        
    start_row = 5
    current_row = start_row
    max_nama_len = len("Nama Pegawai")
    max_nip_len = len("NIP / NIPPPK")
    matched_pdf_count = 0
    
    for row_idx in range(2, ws_src.max_row + 1):
        nip_val = ws_src[f"A{row_idx}"].value
        nama_val = ws_src[f"B{row_idx}"].value
        
        if not is_valid_nip(nip_val):
            if not nama_val or any(k in str(nama_val).strip().upper() for k in ["NAMA", "TOTAL", "JUMLAH", "NIP", "JABATAN", "GOLONGAN"]):
                continue
        
        nip_clean = re.sub(r"\D", "", str(nip_val))
        if nama_val:
            max_nama_len = max(max_nama_len, len(str(nama_val).strip()))
        if nip_clean:
            max_nip_len = max(max_nip_len, len(nip_clean))
            
        r = current_row
        ws_ter.row_dimensions[r].height = 14.5
        
        ws_ter[f"A{r}"] = r - start_row + 1
        ws_ter[f"B{r}"] = f"='{ws_src.title}'!B{row_idx}"
        ws_ter[f"C{r}"] = f"='{ws_src.title}'!A{row_idx}"
        ws_ter[f"D{r}"] = f"='{ws_src.title}'!H{row_idx}"
        
        # Kategori TER otomatis dari Status PTKP
        ws_ter[f"E{r}"] = f'=IF(OR(D{r}="TK/0",D{r}="TK/1",D{r}="K/0"),"A",IF(OR(D{r}="TK/2",D{r}="TK/3",D{r}="K/1",D{r}="K/2"),"B",IF(D{r}="K/3","C","-")))'
        
        # Gaji Bruto = JUML. KOTOR dari PDF Daftar Gaji
        if nip_clean in data_pdf:
            ws_ter[f"F{r}"] = data_pdf[nip_clean]
            matched_pdf_count += 1
        else:
            ws_ter[f"F{r}"] = f"=ROUND(('{ws_src.title}'!J{row_idx}*104.96)+((1+'{ws_src.title}'!I{row_idx}+'{ws_src.title}'!G{row_idx})*72420),0)"
        
        # TPP Bruto = Kolom N + Kolom O
        ws_ter[f"G{r}"] = f"=SUM('{ws_src.title}'!N{row_idx},'{ws_src.title}'!O{row_idx})"
        ws_ter[f"H{r}"] = f"=F{r}+G{r}"
        
        # RUMUS LOOKUP TARIF TER OTOMATIS (INDEX + MATCH ke Tabel Referensi Kolom R:Z)
        ws_ter[f"I{r}"] = f'=IF(H{r}<=0,0,IF(E{r}="A",INDEX($T$5:$T$48,MATCH(H{r},$R$5:$R$48,1)),IF(E{r}="B",INDEX($W$5:$W$44,MATCH(H{r},$U$5:$U$44,1)),IF(E{r}="C",INDEX($Z$5:$Z$45,MATCH(H{r},$X$5:$X$45,1)),0))))'
        
        # Perhitungan PPh 21
        ws_ter[f"J{r}"] = f"=ROUNDDOWN(H{r}*I{r},0)"
        ws_ter[f"K{r}"] = f"=IF(H{r}>0,ROUNDDOWN(J{r}*(F{r}/H{r}),0),0)"
        ws_ter[f"L{r}"] = f"=J{r}-K{r}"
        # Pengurangan: IWP 1% dan potongan presensi (kolom O)
        ws_ter[f"M{r}"] = f"=ROUND(G{r}*1%,0)"
        ws_ter[f"N{r}"] = f"=SUM('{ws_src.title}'!O{row_idx})"
        ws_ter[f"O{r}"] = f"=G{r}-J{r}-M{r}-N{r}"
        
        for col_idx in range(1, 16):
            cell = ws_ter.cell(r, col_idx)
            cell.font = font_data
            cell.border = border_all
            if col_idx in [1, 4, 5]:
                cell.alignment = align_c
            elif col_idx in [2, 3]:
                cell.alignment = align_l_nowrap
            else:
                cell.alignment = align_r
                
            if col_idx in [6, 7, 8, 10, 11, 12, 13, 14, 15]:
                cell.number_format = "#,##0"
            elif col_idx == 9:
                cell.number_format = "0.00%"
                
        current_row += 1
        
    end_row = current_row - 1
    
    # Baris Total
    if end_row >= start_row:
        tot_row = end_row + 1
        ws_ter.row_dimensions[tot_row].height = 18
        ws_ter.cell(tot_row, 1, "TOTAL").font = font_bold
        ws_ter.merge_cells(start_row=tot_row, start_column=1, end_row=tot_row, end_column=5)
        ws_ter.cell(tot_row, 1).alignment = align_c
        
        for col_idx in range(1, 16):
            cell = ws_ter.cell(tot_row, col_idx)
            cell.font = font_bold
            cell.fill = fill_total
            cell.border = border_all
            if col_idx in [6, 7, 8, 10, 11, 12, 13, 14, 15]:
                col_ltr = get_column_letter(col_idx)
                cell.value = f"=SUM({col_ltr}{start_row}:{col_ltr}{end_row})"
                cell.number_format = "#,##0"
                cell.alignment = align_r

    # Tabel Referensi Tarif TER di Kolom R - Z (Baris 5 dst)
    ws_ter["R3"] = "TABEL REFERENSI TARIF TER (PP 58/2023)"
    ws_ter["R3"].font = font_title
    
    ref_headers = [
        ("R", "Kat A - Min"), ("S", "Kat A - Max"), ("T", "Tarif A"),
        ("U", "Kat B - Min"), ("V", "Kat B - Max"), ("W", "Tarif B"),
        ("X", "Kat C - Min"), ("Y", "Kat C - Max"), ("Z", "Tarif C")
    ]
    for col_ltr, h_text in ref_headers:
        c = ws_ter[f"{col_ltr}4"]
        c.value = h_text
        c.font = font_hdr
        c.fill = fill_ref_hdr
        c.alignment = align_c
        c.border = border_all
        
    for idx, (mn, mx, rt) in enumerate(TER_A):
        rr = 5 + idx
        ws_ter.row_dimensions[rr].height = 14.5
        ws_ter[f"R{rr}"] = mn
        ws_ter[f"S{rr}"] = mx
        ws_ter[f"T{rr}"] = rt
        for cl in ["R", "S", "T"]:
            ws_ter[f"{cl}{rr}"].font = font_data
            ws_ter[f"{cl}{rr}"].border = border_all
            ws_ter[f"{cl}{rr}"].number_format = "0.00%" if cl == "T" else "#,##0"
            
    for idx, (mn, mx, rt) in enumerate(TER_B):
        rr = 5 + idx
        ws_ter[f"U{rr}"] = mn
        ws_ter[f"V{rr}"] = mx
        ws_ter[f"W{rr}"] = rt
        for cl in ["U", "V", "W"]:
            ws_ter[f"{cl}{rr}"].font = font_data
            ws_ter[f"{cl}{rr}"].border = border_all
            ws_ter[f"{cl}{rr}"].number_format = "0.00%" if cl == "W" else "#,##0"
            
    for idx, (mn, mx, rt) in enumerate(TER_C):
        rr = 5 + idx
        ws_ter[f"X{rr}"] = mn
        ws_ter[f"Y{rr}"] = mx
        ws_ter[f"Z{rr}"] = rt
        for cl in ["X", "Y", "Z"]:
            ws_ter[f"{cl}{rr}"].font = font_data
            ws_ter[f"{cl}{rr}"].border = border_all
            ws_ter[f"{cl}{rr}"].number_format = "0.00%" if cl == "Z" else "#,##0"
            
    # Atur lebar kolom menyesuaikan isi teks
    col_widths = {
        "A": 6, "B": max_nama_len + 4, "C": max_nip_len + 4, "D": 13, "E": 14,
        "F": 18, "G": 18, "H": 18, "I": 14, "J": 18, "K": 18, "L": 18,
        "M": 16, "N": 23, "O": 25, "P": 3, "Q": 3,
        "R": 15, "S": 15, "T": 10, "U": 15, "V": 15, "W": 10,
        "X": 15, "Y": 15, "Z": 10
    }
    for col_ltr, w in col_widths.items():
        ws_ter.column_dimensions[col_ltr].width = w
        
    ws_ter.freeze_panes = "D5"
    wb.save(file_output)
    print(f"Berhasil diproses -> {file_output} (Cocok PDF: {matched_pdf_count} pegawai)")

if __name__ == "__main__":
    data_pdf = ekstrak_gaji_dari_pdf()
    print(f"Total data pegawai terbaca dari PDF Daftar Gaji: {len(data_pdf)} NIP")
    
    # Cari file Excel di folder 'output' dan 'template'
    kandidat_excel = (
        glob.glob(os.path.join("output", "*.xls*")) +
        glob.glob(os.path.join("template", "*.xls*"))
    )
    
    semua_excel = [
        f for f in kandidat_excel
        if not os.path.basename(f).startswith("~$")
        and "_TER." not in f
        and "_TERT." not in f
    ]

    if not semua_excel:
        print("Tidak ada file .xlsx atau .xlsm di folder 'output' maupun 'template'!")
    else:
        for file_excel in semua_excel:
            tambah_sheet_ter(file_excel, data_pdf, folder_out="output", sheet_name="TERT")
