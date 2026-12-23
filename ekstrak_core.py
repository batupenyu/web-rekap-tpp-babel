import os, glob, re
import pdfplumber

def clean_num(val):
    if val is None: return 0.0
    val = str(val).strip().replace('%', '')
    if val in ["", "-"]: return 0.0
    if ',' in val and '.' in val: val = val.replace('.', '').replace(',', '.')
    elif ',' in val: val = val.replace(',', '.')
    else: val = val.replace('.', '')
    try: return float(val)
    except ValueError: return 0.0

def clean_text(val):
    return str(val).strip() if val else ""

def identify_pdf_type(pdf_path):
    fname = os.path.basename(pdf_path).lower()
    if 'perhitungan' in fname:
        return 'PERHITUNGAN'
    if 'lembar3' in fname or 'lembar_3' in fname or 'lembar 3' in fname:
        return 'LEMBAR3'
    if 'pembayaran' in fname:
        return 'PEMBAYARAN'
    try:
        with pdfplumber.open(pdf_path) as pdf:
            if pdf.pages:
                txt = (pdf.pages[0].extract_text() or "").upper()
                if "PERHITUNGAN" in txt and ("POT." in txt or "SKP" in txt or "PRESENSI" in txt):
                    return 'PERHITUNGAN'
                if "BEBAN KERJA" in txt and "TEMPAT BERTUGAS" in txt and "KELANGKAAN PROFESI" in txt:
                    return 'LEMBAR3'
                if "PEMBAYARAN" in txt and "TUNJANGAN PLT" in txt:
                    return 'PEMBAYARAN'
    except Exception:
        pass
    return 'GAJI'

def parse_perhitungan(pdf_path):
    data_map = {}
    ordered_list = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                for row in table:
                    if not row or not any(row): continue
                    first = clean_text(row[0])
                    second = clean_text(row[1]) if len(row) > 1 else ""
                    if not first.isdigit() or not re.search(r"[A-Za-z]", second): continue
                    if len(row) < 28: row = list(row) + [None] * (28 - len(row))
                    besaran_tpp = clean_num(row[5])
                    if besaran_tpp < 100_000: continue
                    m_nip = re.search(r'(\d{18})', re.sub(r'\s+', '', second))
                    if not m_nip: continue
                    nip = m_nip.group(1)
                    nama_only = re.sub(r'NIP\.?\s*[\d\s]+', '', second, flags=re.IGNORECASE).strip()
                    nama_only = re.sub(r'\s+', ' ', nama_only)
                    gol = clean_text(row[2])
                    jab = re.sub(r'\s+', ' ', clean_text(row[3]))
                    kls_str = re.sub(r'\D', '', clean_text(row[4]))
                    kls = int(kls_str) if kls_str else 0
                    pot13 = clean_num(row[12])
                    rec = {
                        "NO": int(first),
                        "NAMA": nama_only,
                        "NIP": nip,
                        "GOL": gol,
                        "JABATAN": jab,
                        "KELAS": kls,
                        "BESARAN_TPP": besaran_tpp,
                        "POT_KINERJA_13": pot13,
                    }
                    if nip not in data_map:
                        data_map[nip] = rec
                        ordered_list.append(rec)
    data_map["__LIST__"] = ordered_list
    return data_map

def bersihkan_nama(nama):
    if not nama: return nama
    nama = re.sub(r'\s+', ' ', nama).strip()
    nama = re.sub(r'NIP\.\s*\d+', '', nama).strip()
    nama = re.sub(r'^(Tengah|Koba|Bangka)\s+', '', nama)
    for kw in ['Analis', 'Kepala Sekolah', 'Penelaah', 'Guru Ahli', 'Guru Muda', 'Guru Pertama', 'Ahli Muda', 'Ahli Madya', 'Ahli Pertama', 'SMKN', 'SMAN', 'SMPN', 'SDN']:
        idx = nama.find(kw)
        if idx > 0:
            nama = nama[:idx].strip()
            break
    nama = re.sub(r'^\d+\s+', '', nama).strip()
    return re.sub(r'\s+\d+$', '', nama).strip()

def parse_lembar3(pdf_path):
    all_data = []
    nip_re = re.compile(r'NIP\.\s*(\d{18})')
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text(layout=True)
            if not text: continue
            lines = [l.rstrip() for l in text.split('\n')]
            for i, line in enumerate(lines):
                nip_match = nip_re.search(line)
                if not nip_match: continue
                nip = nip_match.group(1)
                data_raw = lines[i-1].strip() if i-1 >= 0 else ""
                nama_raw = lines[i-2].strip() if i-2 >= 0 else ""
                no_match = re.match(r'^(\d{1,2})\s+(.+)$', data_raw)
                if not no_match: continue
                no, rest = no_match.group(1), no_match.group(2).strip()
                gol_match = re.match(r'^(IV/[a-z]|III/[a-z]|II/[a-z]|I/[a-z]|IX|X)\s+', rest)
                gol = gol_match.group(1) if gol_match else ""
                if gol_match: rest = rest[gol_match.end():].strip()
                besaran_match = re.search(r'(\d{1,3}(?:\.\d{3})+|\d{6,})', rest)
                if not besaran_match: continue
                jabatan_kelas_str = rest[:besaran_match.start()].strip()
                angka_str = rest[besaran_match.start():]
                kelas_match = re.search(r'\s+(\d{1,2})\s*$', jabatan_kelas_str)
                kelas_jabatan = int(kelas_match.group(1)) if kelas_match else 0
                jabatan = jabatan_kelas_str[:kelas_match.start()].strip() if kelas_match else jabatan_kelas_str
                numbers = [clean_num(n) for n in re.findall(r'\d{1,3}(?:\.\d{3})+|\d+', angka_str)]
                while len(numbers) < 6: numbers.append(0.0)
                all_data.append({
                    "NO": int(no), "NAMA": bersihkan_nama(nama_raw), "NIP": nip, "GOL": gol,
                    "JABATAN": jabatan, "KELAS": kelas_jabatan, "BESARAN_TPP": numbers[0],
                    "BEBAN_KERJA": numbers[1], "TEMPAT_BERTUGAS": numbers[2],
                    "KONDISI_KERJA": numbers[3], "PRESTASI_KERJA": numbers[4],
                    "KELANGKAAN_PROFESI": numbers[5],
                })
    overrides = {
        "197406182006041009": {"NO": 13, "NAMA": "HENDRI", "GOL": "III/d", "JABATAN": "Analis Sumber Daya Manusia Aparatur Ahli Muda", "KELAS": 8},
        "197708262006041005": {"NO": 38, "NAMA": "SYAHRYANTO", "GOL": "IV/b", "JABATAN": "Kepala Sekolah SMKN 1 Koba Bangka Tengah", "KELAS": 11},
    }
    for item in all_data:
        if item["NIP"] in overrides: item.update(overrides[item["NIP"]])
    all_data.sort(key=lambda x: x["NO"])
    return all_data

def to_int(s):
    try: return int(re.sub(r'[.,]', '', str(s).strip()))
    except: return None

def parse_gaji_pdfs(input_dir):
    gaji_map = {}
    nama_re = re.compile(r'^(\d{1,3})\s*(.+?)\s+(K\s*-?\s*\d+|JD\s*-?\s*\d+|TK\s*-?\s*\d+)(?:\s|$)')
    npwp_re = re.compile(r'(\d{2}\.\d{3}\.\d{3}\.\d-\d{3}\.\d{3})')
    tgl_re  = re.compile(r'\b(\d{2}-\d{2}-\d{4})\b')
    num_re  = re.compile(r'^[\d.,]+$')
    rek_re  = re.compile(r'^\d{10,12}$')

    for pdf_path in sorted(glob.glob(os.path.join(input_dir, "*.pdf"))):
        fname = os.path.basename(pdf_path)
        if identify_pdf_type(pdf_path) != 'GAJI': continue
        with pdfplumber.open(pdf_path) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                lines = {}
                for w in page.extract_words():
                    lines.setdefault(round(w['top'] / 3) * 3, []).append(w)
                sorted_ys = sorted(lines.keys())
                starts = []
                for y in sorted_ys:
                    txt = ' '.join(w['text'] for w in sorted(lines[y], key=lambda w: w['x0']))
                    m = nama_re.match(txt)
                    if m: starts.append({'y': y, 'status': m.group(3).replace(' ', '')})
                for i, s in enumerate(starts):
                    y_start, y_end = s['y'], (starts[i+1]['y'] if i+1 < len(starts) else s['y'] + 90)
                    block = sorted([w for y in sorted_ys if y_start - 2 <= y < y_end for w in lines[y]], key=lambda w: (w['top'], w['x0']))
                    blines = {}
                    for w in block: blines.setdefault(round(w['top'] / 3) * 3, []).append(w)
                    nip = ""
                    for y in sorted(blines.keys()):
                        lt = ' '.join(w['text'] for w in sorted(blines[y], key=lambda w: w['x0']) if w['x0'] < 235)
                        dg = ''.join(ch for ch in lt if ch.isdigit())
                        if len(dg) == 18 and 1940 <= int(dg[:4]) <= 2010 and 1 <= int(dg[4:6]) <= 12:
                            nip = dg; break
                    if not nip: continue
                    full = ' '.join(w['text'] for w in block)
                    tgl = tgl_re.search(full)
                    npwp_area = ' '.join(w['text'] for w in block if 100 <= (w['x0'] + w['x1']) / 2 <= 260)
                    m_npwp = npwp_re.search(npwp_area) or npwp_re.search(full)
                    rek = next((w['text'] for w in block if w['x0'] > 820 and rek_re.match(w['text']) and w['text'] not in nip), "")
                    jj = sorted([{'y': w['top'], 'val': to_int(w['text'])} for w in block if num_re.match(w['text'].strip()) and 238 <= w['x1'] <= 248 and to_int(w['text']) is not None], key=lambda x: x['y'])
                    iwp_nums = sorted([w for w in block if num_re.match(w['text'].strip()) and 715 <= w['x1'] <= 725], key=lambda w: w['top'])
                    iwp_1 = to_int(iwp_nums[2]['text']) if len(iwp_nums) >= 3 else 0
                    gaji_map[nip] = {
                        'Tanggal_Lahir': tgl.group(1) if tgl else '',
                        'NPWP': m_npwp.group(1) if m_npwp else '',
                        'No_Rekening': rek,
                        'Status_Kawin': s['status'],
                        'JMLH': jj[0]['val'] if len(jj) >= 1 else 0,
                        'JIWA': jj[1]['val'] if len(jj) >= 2 else 0,
                        'IWP_1pct': iwp_1 or 0,
                        'Sumber': fname,
                        'Sumber_Halaman': str(page_num)
                    }
    return gaji_map
