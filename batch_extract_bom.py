"""
IsoMTO - Bill of Materials extractor for piping isometric drawings.

Reads a folder of isometric PDFs, OCRs each Bill of Materials, and (optionally)
reconciles the item codes against a code-master spreadsheet. Writes one combined
Excel/CSV for material take-off.

Usage:
    python batch_extract_bom.py "path/to/drawings"
See README for configuration and the meaning of the MATCH / FLAG columns.
"""

import re, sys, os, io, glob
import fitz
import pytesseract
from PIL import Image
import pandas as pd


# ─── Config ─────────────────────────────────────────────────────────────────
FOLDER     = os.environ.get("BOM_FOLDER", r"")
OUTPUT_DIR = os.environ.get("BOM_OUTPUT", r"output")
TESSERACT_PATH = os.environ.get("BOM_TESSERACT", r"")     # tesseract.exe path, or "" if on PATH
MASTER_PATH = os.environ.get("BOM_MASTER", r"")           # code-master .xlsx/.csv, or "" to skip
if os.environ.get("BOM_TESSDATA"):
    os.environ["TESSDATA_PREFIX"] = os.environ["BOM_TESSDATA"]

BOM = (0.58, 0.00, 1.00, 0.74)    # BOM region as fractions of the page
SCALE = 5                         # render zoom

if TESSERACT_PATH:
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH

CODE = re.compile(r'^([I1l]?\d{4,9}|[A-Z]{2,4}\d{2,4})$')
QCFG = '--psm 7 -c tessedit_char_whitelist=0123456789.M'
SCFG = '--psm 7 -c tessedit_char_whitelist=0123456789Xx/.'
QTOK = re.compile(r'\d+\.?\d*M?')
JUNK = re.compile(r'^[|=\-—_:.,]+$')


def _words(img):
    d = pytesseract.image_to_data(img, output_type=pytesseract.Output.DATAFRAME)
    d = d[d.conf > 40].dropna(subset=['text'])
    d['text'] = d['text'].astype(str).str.strip()
    d = d[d['text'] != '']
    d['xc'] = d['left'] + d['width']/2
    d['yc'] = d['top'] + d['height']/2
    d['xr'] = d['left'] + d['width']
    d['yb'] = d['top'] + d['height']
    return d


def _cell(img, box, cfg):
    c = img.crop(box)
    c = c.resize((max(c.width*3, 1), max(c.height*3, 1)))
    return pytesseract.image_to_string(c, config=cfg).strip().replace(' ', '')


def extract_one(pdf_path):
    doc = fitz.open(pdf_path); page = doc[0]
    W, H = page.rect.width, page.rect.height
    clip = fitz.Rect(W*BOM[0], H*BOM[1], W*BOM[2], H*BOM[3])
    img = Image.open(io.BytesIO(page.get_pixmap(matrix=fitz.Matrix(SCALE, SCALE), clip=clip)
                                .tobytes("png"))).convert('L')
    doc.close()

    d = _words(img); recs = d.to_dict('records'); up = d['text'].str.upper()
    field_y = d[up.str.contains('FIELD', na=False)]['yc'].min() if up.str.contains('FIELD', na=False).any() else None
    Lh = lambda ws: (d[up.isin(ws)]['left'].min() if up.isin(ws).any() else None)
    Rh = lambda ws: (d[up.isin(ws)]['xr'].max() if up.isin(ws).any() else None)
    Cx = lambda ws: (d[up.isin(ws)]['xc'].median() if up.isin(ws).any() else None)
    item_left = Lh(['ITEM']); pt_right = Rh(['PT', 'NO']); pt_cx = Cx(['PT', 'NO'])
    inches_cx = Cx(['(INCHES)']); qty_left = Lh(['QTY'])
    ch = d[up == 'CODE']
    cband = ((ch['xc'].median()-180, ch['xc'].median()+220) if len(ch) else (0, 1e9))
    mh = d['height'].median()
    # column bands from the BOM headers
    desc_band = (pt_right+10 if pt_right else 0, (item_left-215) if item_left else 1e9)
    if inches_cx is not None:
        size_box_l, size_box_r = inches_cx-80, inches_cx+80
    elif item_left is not None:
        size_box_l, size_box_r = item_left-200, item_left-30
    else:
        size_box_l = size_box_r = None

    # anchors: codes, plus PT numbers on lines with no detected code
    code_anchors = [t for t in recs if CODE.match(t['text']) and cband[0] <= t['xc'] <= cband[1]]
    anchors = list(code_anchors)
    if pt_cx is not None:
        for t in recs:
            if re.fullmatch(r'\d{1,2}', t['text']) and abs(t['xc']-pt_cx) < 55:
                if not any(abs(t['yc']-a['yc']) < mh*0.8 for a in code_anchors):
                    anchors.append(t)
    anchors = sorted(anchors, key=lambda t: t['yc'])

    rows = []
    for i, a in enumerate(anchors):
        h = a['height'] or mh; yc = a['yc']
        y0 = a['top'] - h*0.4
        nxt = anchors[i+1]['top'] - h*0.4 if i+1 < len(anchors) else 1e9
        y1 = min(nxt, a['top'] + h*4.5)
        sec = 'FIELD MATERIALS' if (field_y is not None and yc >= field_y) else 'SHOP MATERIALS'

        # item code
        ct = sorted([t for t in recs if cband[0] <= t['xc'] <= cband[1]
                     and abs(t['yc']-yc) < h*0.7], key=lambda t: t['left'])
        if CODE.match(a['text']) and cband[0] <= a['xc'] <= cband[1]:
            code = a['text']; code_xr = a['xr']
        else:
            code = ' '.join(t['text'] for t in ct)
            code_xr = max([t['xr'] for t in ct], default=a['xr'])

        # pt number
        ptt = [t for t in recs if re.fullmatch(r'\d{1,2}', t['text'])
               and pt_cx is not None and abs(t['xc']-pt_cx) < 55 and abs(t['yc']-yc) < h*0.7]
        pt = ptt[0]['text'] if ptt else ''

        # description
        dt = [t for t in recs if desc_band[0] <= t['xc'] <= desc_band[1]
              and y0 <= t['yc'] < y1 and not JUNK.match(t['text'])]
        dt = sorted(dt, key=lambda t: (round(t['yc']/(h*0.8)), t['left']))
        desc = ' '.join(t['text'] for t in dt).strip(' |=-')

        # size
        sbox = (size_box_l if size_box_l else a['left']-int(h*5), a['top']-int(h*0.3),
                size_box_r if size_box_r else a['left']-int(h*0.3), a['yb']+int(h*0.3))
        size = _cell(img, sbox, SCFG).upper().replace('XX', 'X').strip('/. ')

        # qty
        qbox = (code_xr+int(h*0.35), a['top']-int(h*0.35), code_xr+int(h*8), a['yb']+int(h*0.35))
        raw = _cell(img, qbox, QCFG)
        m = QTOK.search(raw); qty = m.group(0) if m else ''
        if qty == '':                              # retry blanks at higher zoom
            c2 = img.crop(qbox); c2 = c2.resize((max(c2.width*5, 1), max(c2.height*5, 1)))
            raw2 = pytesseract.image_to_string(c2, config=QCFG).strip().replace(' ', '')
            m = QTOK.search(raw2); qty = m.group(0) if m else ''
        if '.' in qty:
            try:
                qty = f"{float(qty.rstrip('M')):.2f}".rstrip('0').rstrip('.') + 'M'
            except ValueError:
                pass

        rows.append({'FILE': os.path.basename(pdf_path), 'SECTION': sec, 'PT_NO': pt,
                     'DESCRIPTION': desc, 'SIZE': size, 'ITEM_CODE': code,
                     'QTY': qty, 'FLAG': 'check' if qty == '' else ''})
    return rows


def _digits_key(code):
    """Digit string with any leading I/1/l dropped."""
    s = re.sub(r'^[I1Ll]', '', str(code).strip().upper())
    return re.sub(r'\D', '', s)


def _size_to_dec(sz):
    """Convert a size string to a decimal for comparison (1.1/2 -> 1.5, 3/4 -> 0.75, 8X6 -> 8.0)."""
    if not sz:
        return None
    s = str(sz).upper().split('X')[0]
    m = re.match(r'^(\d+)\.(\d+)/(\d+)$', s)
    if m: a, b, c = map(int, m.groups()); return a + b/c
    m = re.match(r'^(\d+)/(\d+)$', s)
    if m: b, c = map(int, m.groups()); return b/c
    m = re.match(r'^(\d+(\.\d+)?)$', s)
    if m: return float(m.group(1))
    return None


def _lev(a, b):
    if abs(len(a)-len(b)) > 2:
        return 9
    dp = list(range(len(b)+1))
    for i, ca in enumerate(a, 1):
        prev = dp[0]; dp[0] = i
        for j, cb in enumerate(b, 1):
            cur = dp[j]; dp[j] = min(dp[j]+1, dp[j-1]+1, prev + (ca != cb)); prev = cur
    return dp[-1]


def load_master(path):
    """Load the code master and build lookup indexes. Returns dict of indexes or None."""
    if not path or not os.path.isfile(path):
        return None
    m = pd.read_excel(path) if path.lower().endswith(('.xlsx', '.xls')) else pd.read_csv(path)
    m.columns = [str(c).strip() for c in m.columns]
    m['_key'] = m['ItemCode'].map(_digits_key)
    m['_desc_up'] = m['Description'].astype(str).str.upper()
    exact, buckets, comp_first = {}, {}, {}
    for i, k in m['_key'].items():
        if k:
            exact.setdefault(k, []).append(i)
            buckets.setdefault(len(k), set()).add(k)
    if 'Component' in m.columns:
        for i, c in m['Component'].items():
            w = str(c).strip().upper().split()
            if w:
                comp_first.setdefault(w[0], []).append(i)
    print(f"Loaded master: {len(m):,} rows, {len(exact):,} unique codes")
    return {'m': m, 'exact': exact, 'buckets': buckets, 'comp_first': comp_first}


def match_master(master, ocr_code, ocr_size, ocr_desc):
    """Return (code, component, description, dimension, class, match).
    Order: exact code -> fuzzy code (1 char) -> reverse lookup by description -> none."""
    from difflib import SequenceMatcher
    m, exact, buckets, comp_first = master['m'], master['exact'], master['buckets'], master['comp_first']
    desc_up = (ocr_desc or '').upper()
    k = _digits_key(ocr_code)

    def pack(rows, how):
        if len(rows) > 1:                      # same code/candidate set -> pick by DESCRIPTION
            sd = _size_to_dec(ocr_size)
            def score(r):
                s = SequenceMatcher(None, str(r['_desc_up']), desc_up).ratio()
                if sd is not None and r.get('Dimension1', None) == sd:
                    s += 0.15
                return s
            rows = rows.loc[[rows.apply(score, axis=1).idxmax()]]
        r = rows.iloc[0]
        return (r['ItemCode'], r.get('Component', ''), r['Description'],
                r.get('Dimension1', ''), r.get('Class', ''), how)

    # 1) exact code, 2) fuzzy code (single-char slip)
    if k:
        if k in exact:
            return pack(m.loc[exact[k]], 'exact')
        best = None
        for L in (len(k)-1, len(k), len(k)+1):
            for kk in buckets.get(L, ()):
                dgt = _lev(k, kk)
                if best is None or dgt < best[0]:
                    best = (dgt, kk)
        if best and best[0] <= 1:
            return pack(m.loc[exact[best[1]]], 'fuzzy')

    # 3) reverse lookup: code failed -> find it by DESCRIPTION (component-filtered, high bar)
    if desc_up and comp_first:
        idx = set()
        for w, ids in comp_first.items():
            if w and w in desc_up:
                idx.update(ids)
        if idx:
            sub = m.loc[list(idx)]
            if k:                              # narrow to same code-length when we have digits
                same = sub[sub['_key'].str.len() == len(k)]
                if len(same):
                    sub = same
            base = sub['_desc_up'].map(lambda x: SequenceMatcher(None, x, desc_up).ratio())
            boost = sub['_key'].map(lambda kk: 0.06 if (k and _lev(k, kk) <= 3) else 0.0) if k else 0
            sc = base + boost
            bi = sc.idxmax()
            if base[bi] >= 0.86:               # only adopt a description match we're confident in
                return pack(m.loc[[bi]], 'by-description')

    return (ocr_code, '', ocr_desc, '', '', 'none')


def main():
    folder = sys.argv[1] if len(sys.argv) > 1 else FOLDER
    if not folder or not os.path.isdir(folder):
        print("Set a valid FOLDER at the top, or pass one as an argument."); sys.exit(1)
    pdfs = sorted(glob.glob(os.path.join(folder, "*.pdf")))
    if not pdfs:
        print("No PDF files found in:", folder); sys.exit(1)

    print(f"\nFound {len(pdfs)} PDF(s) in {folder}\n" + "="*55)
    all_rows, failed = [], []
    for i, p in enumerate(pdfs, 1):
        name = os.path.basename(p)
        try:
            rows = extract_one(p)
            if rows:
                all_rows += rows
                nflag = sum(1 for r in rows if r['FLAG'])
                # completeness: if the highest PT number exceeds the row count, lines may be missing
                pts = [int(r['PT_NO']) for r in rows if str(r['PT_NO']).isdigit()]
                gap = ''
                if pts and max(pts) > len(rows):
                    gap = f"  !! highest PT={max(pts)} but only {len(rows)} rows - possible missing line(s)"
                print(f"[{i}/{len(pdfs)}] OK   {name}  ->  {len(rows)} items"
                      + (f"  ({nflag} to check)" if nflag else "") + gap)
            else:
                failed.append(name); print(f"[{i}/{len(pdfs)}] ---  {name}  ->  no BOM rows")
        except Exception as e:
            failed.append(name); print(f"[{i}/{len(pdfs)}] FAIL {name}  ->  {e}")

    if not all_rows:
        print("\nNothing extracted. Check crop ratios or Tesseract install."); sys.exit(1)

    cols = ["FILE", "SECTION", "PT_NO", "DESCRIPTION", "SIZE", "ITEM_CODE", "QTY", "FLAG"]
    df = pd.DataFrame(all_rows)[cols]

    # ── Validate / correct against the code master (if provided) ──────────────
    master = load_master(MASTER_PATH)
    if master is not None:
        out = df.apply(lambda r: match_master(master, r['ITEM_CODE'], r['SIZE'], r['DESCRIPTION']),
                       axis=1, result_type='expand')
        out.columns = ['M_ITEM_CODE', 'M_COMPONENT', 'M_DESCRIPTION', 'M_DIMENSION', 'M_CLASS', 'MATCH']
        df = pd.concat([df, out], axis=1)
        matched = df['MATCH'] != 'none'
        # authoritative fields from the master when matched, OCR values when not
        df['ITEM_CODE_FINAL'] = df['M_ITEM_CODE']
        df['DESCRIPTION_FINAL'] = df['M_DESCRIPTION'].where(matched, df['DESCRIPTION'])
        df['DIMENSION_FINAL'] = df['M_DIMENSION'].where(matched, df['SIZE'])
        df.loc[df['MATCH'] == 'none', 'FLAG'] = df.loc[df['MATCH'] == 'none', 'FLAG'].replace('', 'verify-code')
        df.loc[df['MATCH'] == 'fuzzy', 'FLAG'] = df.loc[df['MATCH'] == 'fuzzy', 'FLAG'].replace('', 'verify-fuzzy')
        df.loc[df['MATCH'] == 'by-description', 'FLAG'] = df.loc[df['MATCH'] == 'by-description', 'FLAG'].replace('', 'verify-desc')
        df = df[["FILE", "SECTION", "PT_NO", "ITEM_CODE_FINAL", "DESCRIPTION_FINAL", "M_COMPONENT",
                 "DIMENSION_FINAL", "M_CLASS", "QTY", "MATCH", "FLAG", "SIZE"]].rename(columns={
                     "ITEM_CODE_FINAL": "ITEM_CODE", "DESCRIPTION_FINAL": "DESCRIPTION",
                     "M_COMPONENT": "COMPONENT", "DIMENSION_FINAL": "DIMENSION", "M_CLASS": "CLASS",
                     "SIZE": "SIZE_OCR"})

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    xlsx = os.path.join(OUTPUT_DIR, "BOM_combined.xlsx")
    csv  = os.path.join(OUTPUT_DIR, "BOM_combined.csv")
    df.to_excel(xlsx, index=False); df.to_csv(csv, index=False)

    print("="*55)
    line = f"Rows: {len(df)} | Files OK: {len(pdfs)-len(failed)} | Failed: {len(failed)}"
    if 'MATCH' in df.columns:
        vc = df['MATCH'].value_counts()
        line += f" | master: {vc.get('exact',0)} exact, {vc.get('fuzzy',0)} fuzzy, {vc.get('none',0)} unmatched"
    print(line)
    if failed: print("No BOM found in:", ", ".join(failed))
    print(f"\nSaved:\n  {xlsx}\n  {csv}")


if __name__ == "__main__":
    main()
