#!/usr/bin/env python3
"""
ใส่ชีตยอดขายรายปี (2023, 2024, ...) จากเทมเพลตกลับเข้าไปในไฟล์ Rank ที่สร้างเสร็จแล้ว
พร้อมต่อท้ายแถว CSR เดือนใหม่ในชีตปีนั้น  (ไม่โหลดทั้งไฟล์เข้าหน่วยความจำ ทำงานแบบ stream บน XML)

แนวคิด: ชีตปีของเทมเพลตใหญ่มาก (หลายแสนแถว) openpyxl เปิดไม่ไหว
  -> คัดลอกไฟล์ XML ของชีตปีเข้าไปในไฟล์ผลลัพธ์ตรงๆ
  -> รวม styles.xml และ sharedStrings.xml ของเทมเพลตเข้ากับของผลลัพธ์ แล้วเลื่อนเลข index ให้ถูก
"""
import copy, datetime as dt, os, re, shutil, tempfile, zipfile
from xml.sax.saxutils import escape
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "http://schemas.openxmlformats.org/package/2006/content-types"
MONTHS = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
COLS26 = [chr(65 + i) for i in range(26)]            # A..Z  (ชีตปีใหม่มี 26 คอลัมน์ A..X + เดือน(Y) + ปี(Z))
CHUNK = 16 << 20


def q(tag):
    return "{%s}%s" % (NS, tag)


# ------------------------------------------------------------------ อ่านโครงสมุดงาน
def sheet_map(z):
    """{ชื่อชีต: path ใน zip}"""
    wb = etree.fromstring(z.read("xl/workbook.xml"))
    rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid = {r.get("Id"): r.get("Target") for r in rels}
    out = {}
    for s in wb.find(q("sheets")):
        t = rid[s.get("{%s}id" % RNS)]
        t = t.lstrip("/")
        out[s.get("name")] = t if t.startswith("xl/") else "xl/" + t
    return out


def year_sheets(path):
    """คืน {ปี: path ใน zip} ของชีตที่ชื่อเป็นตัวเลข 4 หลัก"""
    with zipfile.ZipFile(path) as z:
        sm = sheet_map(z)
    return {int(n.strip()): p for n, p in sm.items() if re.fullmatch(r"\d{4}", n.strip())}


# ------------------------------------------------------------------ รวม styles
def merge_styles(out_xml, tpl_xml):
    """ต่อ font/fill/border/numFmt/cellXfs ของเทมเพลตท้ายของผลลัพธ์  คืน (xml ใหม่ bytes, ระยะเลื่อน cellXfs)"""
    o = etree.fromstring(out_xml)
    t = etree.fromstring(tpl_xml)

    def sect(root, name, create_first=False):
        el = root.find(q(name))
        if el is None:
            el = etree.Element(q(name))
            if create_first:
                root.insert(0, el)
            else:
                root.append(el)
        return el
    off = {}
    for name in ("fonts", "fills", "borders"):
        os_, ts = sect(o, name), sect(t, name)
        off[name] = len(os_)
        for ch in ts:
            os_.append(copy.deepcopy(ch))
        os_.set("count", str(len(os_)))
    # เลขรูปแบบตัวเลข/วันที่แบบกำหนดเอง
    onf = o.find(q("numFmts"))
    if onf is None:
        onf = etree.Element(q("numFmts"))
        o.insert(0, onf)
    codes = {nf.get("formatCode"): int(nf.get("numFmtId")) for nf in onf}
    nextid = max([163] + list(codes.values())) + 1
    tnf = t.find(q("numFmts"))
    tcode = {int(nf.get("numFmtId")): nf.get("formatCode") for nf in tnf} if tnf is not None else {}
    nmap = {}

    def numfmt(i):
        nonlocal nextid
        if i < 164:
            return i
        if i in nmap:
            return nmap[i]
        code = tcode.get(i)
        if code is None:
            nmap[i] = 0
        elif code in codes:
            nmap[i] = codes[code]
        else:
            nmap[i] = nextid
            codes[code] = nextid
            etree.SubElement(onf, q("numFmt"), numFmtId=str(nextid), formatCode=code)
            nextid += 1
        return nmap[i]
    ocx, tcx = sect(o, "cellXfs"), sect(t, "cellXfs")
    xf_off = len(ocx)
    for xf in tcx:
        x = copy.deepcopy(xf)
        x.set("fontId", str(int(x.get("fontId", 0)) + off["fonts"]))
        x.set("fillId", str(int(x.get("fillId", 0)) + off["fills"]))
        x.set("borderId", str(int(x.get("borderId", 0)) + off["borders"]))
        x.set("numFmtId", str(numfmt(int(x.get("numFmtId", 0)))))
        x.set("xfId", "0")
        for a in ("applyFont", "applyFill", "applyBorder", "applyNumberFormat"):
            x.set(a, "1")
        ocx.append(x)
    ocx.set("count", str(len(ocx)))
    onf.set("count", str(len(onf)))
    if not len(onf):
        o.remove(onf)
    return etree.tostring(o, xml_declaration=True, encoding="UTF-8", standalone=True), xf_off


# ------------------------------------------------------------------ รวม sharedStrings
def merge_sst(out_bytes, tpl_path_in_zip, tpl_zip, dst_file):
    """เขียน sharedStrings รวมลง dst_file  คืนจำนวน string เดิมของผลลัพธ์ (= ระยะเลื่อน)"""
    head_end = out_bytes.rfind(b"</sst>")
    n_out = len(re.findall(rb"<si[ >]", out_bytes))
    tail_total = 0
    with tpl_zip.open(tpl_path_in_zip) as f, open(dst_file, "wb") as w:
        w.write(out_bytes[:head_end])
        buf = b""
        started = False
        while True:
            d = f.read(CHUNK)
            buf += d
            if not started:
                i = buf.find(b"<sst")
                if i < 0:
                    continue
                j = buf.find(b">", i)
                if j < 0:
                    continue
                buf = buf[j + 1:]
                started = True
            if not d:
                k = buf.rfind(b"</sst>")
                w.write(buf[:k] if k >= 0 else buf)
                break
            cut = buf.rfind(b"</si>")
            if cut >= 0:
                w.write(buf[:cut + 5]); buf = buf[cut + 5:]
        w.write(b"</sst>")
    return n_out


def fix_sst_counts(path, total):
    """แก้ count / uniqueCount ในแท็กราก (ไฟล์ใหญ่ เขียนทับเฉพาะส่วนหัว)"""
    with open(path, "rb") as f:
        head = f.read(4000)
    m = re.search(rb"<sst[^>]*>", head)
    tag = m.group(0)
    new = re.sub(rb' count="\d+"', b"", tag)
    new = re.sub(rb' uniqueCount="\d+"', b"", new)
    new = new.replace(b"<sst", b'<sst count="%d" uniqueCount="%d"' % (total, total), 1)
    tmp = path + ".tmp"
    with open(path, "rb") as f, open(tmp, "wb") as w:
        w.write(head[:m.start()] + new)
        f.seek(m.end())
        shutil.copyfileobj(f, w, CHUNK)
    os.replace(tmp, path)


def sst_lookup(tpl_zip, path, wanted):
    """คืน {index: ข้อความ} เฉพาะ index ที่ต้องการ (หยุดอ่านเมื่อครบ)"""
    wanted = set(wanted); got = {}
    if not wanted:
        return got
    top = max(wanted)
    i = 0
    with tpl_zip.open(path) as f:
        for _, el in etree.iterparse(f, tag=q("si")):
            if i in wanted:
                got[i] = "".join(el.itertext())
            el.clear()
            i += 1
            if i > top:
                break
    return got


# ------------------------------------------------------------------ แปลงชีตปี
ROW_TAG = re.compile(rb"<row\b[^>]*>")
CELL_S = re.compile(rb'(<c r="[A-Z]+\d+" s=")(\d+)(")')
CELL_T = re.compile(rb'(t="s"><v>)(\d+)(</v>)')
COL_STYLE = re.compile(rb'(<col\b[^>]*?\bstyle=")(\d+)(")')
ROW_S = re.compile(rb'( s=")(\d+)(")')


def make_transform(xf_off, sst_off):
    def row_tag(m):
        t = m.group(0)
        t = ROW_S.sub(lambda x: x.group(1) + str(int(x.group(2)) + xf_off).encode() + x.group(3), t)
        return t.replace(b' hidden="1"', b"")

    def tr(b):
        b = ROW_TAG.sub(row_tag, b)
        b = CELL_S.sub(lambda x: x.group(1) + str(int(x.group(2)) + xf_off).encode() + x.group(3), b)
        b = CELL_T.sub(lambda x: x.group(1) + str(int(x.group(2)) + sst_off).encode() + x.group(3), b)
        b = COL_STYLE.sub(lambda x: x.group(1) + str(int(x.group(2)) + xf_off).encode() + x.group(3), b)
        return b
    return tr


def serial(d):
    if isinstance(d, dt.datetime):
        delta = d - dt.datetime(1899, 12, 30)
        return delta.days + delta.seconds / 86400.0
    if isinstance(d, dt.date):
        return (d - dt.date(1899, 12, 30)).days
    return None


def build_row(r, vals, row_tag, styles):
    tag = re.sub(rb' r="\d+"', b' r="%d"' % r, row_tag, count=1)
    cells = []
    for ci, col in enumerate(COLS26):
        v = vals[ci] if ci < len(vals) else None
        s = styles.get(col)
        sa = f' s="{s}"' if s is not None else ""
        ref = f"{col}{r}"
        if hasattr(v, "to_pydatetime"):
            v = v.to_pydatetime()
        if v is None or (isinstance(v, float) and v != v):
            cells.append(f'<c r="{ref}"{sa}/>')
        elif isinstance(v, (dt.datetime, dt.date)):
            cells.append(f'<c r="{ref}"{sa}><v>{serial(v)!r}</v></c>')
        elif isinstance(v, bool):
            cells.append(f'<c r="{ref}"{sa} t="b"><v>{int(v)}</v></c>')
        elif isinstance(v, (int, float)) or hasattr(v, "item"):
            x = v.item() if hasattr(v, "item") else v
            cells.append(f'<c r="{ref}"{sa}><v>{x!r}</v></c>')
        else:
            t = escape(ILLEGAL.sub("", str(v)))
            cells.append(f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">{t}</t></is></c>')
    return tag + "".join(cells).encode("utf-8") + b"</row>"


def convert_sheet(zin, src, dst, tr, groups, sst_path_lookup, log):
    """แปลงชีตปี 1 ชีต เขียนลง dst  groups = [((ปี, เดือน0), [แถว...])] ที่จะต่อท้าย
    คืน dict(head, first_row, last_row_tag, styles, last_row, added)"""
    info = dict(head=None, first_row=None, row_tag=None, styles={}, last=0, added=0)
    last_row_raw = b""
    with zin.open(src) as f, open(dst, "wb") as w:
        buf = b""
        first = True
        final = False
        while not final:
            d = f.read(CHUNK)
            buf += d
            final = not d
            if not final:
                cut = buf.rfind(b"</row>")
                if cut < 0:
                    continue
                piece, buf = buf[:cut + 6], buf[cut + 6:]
            else:
                piece, buf = buf, b""
            has_end = piece.find(b"</sheetData>")
            rows_part = piece if has_end < 0 else piece[:has_end]
            rest = b"" if has_end < 0 else piece[has_end + len(b"</sheetData>"):]
            i = rows_part.rfind(b"<row ")
            if i >= 0:
                last_row_raw = rows_part[i:]
            out = tr(rows_part)
            if first:
                k = out.find(b"<sheetData>")
                info["head"] = out[:k + len(b"<sheetData>")] if k >= 0 else out
                m = re.search(rb'<row r="1"\b.*?</row>', out, re.S)
                info["first_row"] = m.group(0) if m else None
                first = False
            w.write(out)
            if has_end >= 0:
                lt = tr(last_row_raw)
                m = ROW_TAG.match(lt)
                info["row_tag"] = m.group(0) if m else b'<row r="1">'
                info["styles"] = {c.decode(): int(s) for c, s in re.findall(rb'<c r="([A-Z]+)\d+" s="(\d+)"', lt)}
                mr = re.match(rb'<row r="(\d+)"', last_row_raw)
                info["last"] = int(mr.group(1)) if mr else 0
                info["last_raw"] = last_row_raw
                w.write(b"@@APPEND@@")           # จุดแทรกแถวใหม่ (แทนที่ทีหลังใน finish_sheet)
                w.write(b"</sheetData>")
                w.write(rest)
    return info


def finish_sheet(dst, info, add_rows, new_last, filt_ref_fix=True):
    """คืน (คอลัมน์เริ่ม, คอลัมน์จบ) ของ autoFilter ถ้ามี"""
    found = []
    """แทรกแถวที่ต่อท้าย + แก้ dimension / autoFilter / filterMode / pageSetup (ไฟล์ใหญ่ ทำทีละก้อน)"""
    tmp = dst + ".tmp"
    with open(dst, "rb") as f, open(tmp, "wb") as w:
        buf = b""
        done = False
        head_done = False
        while True:
            d = f.read(CHUNK)
            buf += d
            if not d:
                piece, buf = buf, b""
            else:
                keep = buf.rfind(b"</row>")
                if keep < 0:
                    continue
                piece, buf = buf[:keep + 6], buf[keep + 6:]
            if not head_done:
                piece = re.sub(rb"<sheetPr filterMode=\"1\"/>", b"", piece, count=1)
                piece = re.sub(rb'(<dimension ref="[A-Z]+\d+:[A-Z]+)\d+("/>)',
                               lambda m: m.group(1) + str(new_last).encode() + m.group(2), piece, count=1)
                head_done = True
            if b"@@APPEND@@" in piece:
                piece = piece.replace(b"@@APPEND@@", add_rows, 1)
            if b"</sheetData>" in piece:
                a, b_ = piece.split(b"</sheetData>", 1)
                mm = re.search(rb'<autoFilter ref="([A-Z]+)\d+:([A-Z]+)\d+"', b_)
                if mm:
                    found.append((mm.group(1).decode(), mm.group(2).decode()))
                b_ = re.sub(rb"<autoFilter\b[^>]*?(?:/>|>.*?</autoFilter>)",
                            lambda m: re.sub(rb'^(<autoFilter ref="[A-Z]+\d+:[A-Z]+)\d+".*$',
                                             lambda x: x.group(1) + str(new_last).encode() + b'"/>', m.group(0), flags=re.S),
                            b_, flags=re.S)
                b_ = re.sub(rb"<pageSetup\b[^>]*/>", b"", b_)
                piece = a + b"</sheetData>" + b_
            w.write(piece)
            if not d:
                break
    os.replace(tmp, dst)
    return found[0] if found else None


# ------------------------------------------------------------------ CSR
HEADERS26 = ["วันที่เอกสาร", None, "เลขที่เอกสาร", "เลขที่เอกสารอ้างอิง", None, None, "รหัสลูกหนี้", "ชื่อลูกค้า",
             "รหัสสินค้า", "บาร์โค้ด", "รายละเอียด", None, "จำนวนที่สั่ง", None, None, "จำนวนที่ส่ง", "หน่วย",
             "ราคา/หน่วย", "อื่นๆ", "ส่วนลด", "ราคารวม", "จำนวนเงินมัดจำ", "พนักงานขาย", "สาขา", "เดือน", "ปี"]


def load_csr_rows(paths):
    """อ่านไฟล์ CSR  คืน {(ปี, เดือน0): [แถว 26 ค่า A..Z]}
    จับคู่คอลัมน์ด้วย 'ชื่อหัวคอลัมน์' (CSR บางเดือนไม่มีคอลัมน์ว่าง/เดือน/ปี) ถ้าไม่มีเดือน/ปี ให้คำนวณจากวันที่เอกสาร"""
    import pandas as pd
    groups = {}
    for p in paths:
        df = pd.read_csv(p, dtype=str) if p.lower().endswith(".csv") else pd.read_excel(p)
        df.columns = [str(c).strip() for c in df.columns]
        if "รหัสสินค้า" not in df.columns:
            raise SystemExit(f"{os.path.basename(p)}: ไม่พบคอลัมน์ รหัสสินค้า")
        pos = {h: i for i, h in enumerate(HEADERS26) if h}
        cols = df.columns.tolist()
        for row in df.to_dict("records"):
            d = row.get("วันที่เอกสาร")
            if isinstance(d, (int, float)) and d == d:
                d = dt.datetime(1899, 12, 30) + dt.timedelta(days=float(d))
            d = pd.to_datetime(d, errors="coerce")
            mon, yr = row.get("เดือน"), row.get("ปี")
            if isinstance(mon, str) and mon.strip() in MONTHS and yr == yr and yr is not None:
                key = (int(float(yr)), MONTHS.index(mon.strip()))
            elif d == d:
                key = (int(d.year), int(d.month) - 1)
            else:
                continue
            if row.get("รหัสสินค้า") != row.get("รหัสสินค้า") or row.get("รหัสสินค้า") is None:
                continue
            out = [None] * 26
            for h, i in pos.items():
                v = row.get(h)
                out[i] = None if (isinstance(v, float) and v != v) else v
            out[0] = d.to_pydatetime() if d == d else out[0]
            out[24], out[25] = MONTHS[key[1]], key[0]
            groups.setdefault(key, []).append(out)
    return groups


# ------------------------------------------------------------------ ตัวหลัก
def inject(out_path, tpl_path, years, csr_paths=(), log=print):
    """ใส่ชีตปีของเทมเพลต (เฉพาะปีใน years) + ต่อท้าย CSR  ลงในไฟล์ out_path (เขียนทับ)"""
    tz = zipfile.ZipFile(tpl_path)
    tsm = sheet_map(tz)
    tyears = {int(n.strip()): p for n, p in tsm.items() if re.fullmatch(r"\d{4}", n.strip())}
    if not tyears:
        log("! เทมเพลตไม่มีชีตปี (2023, 2024, ...) จึงไม่ใส่ชีตปีในไฟล์ผลลัพธ์")
        return False
    keep = sorted(y for y in tyears if y in years)
    csr = load_csr_rows(csr_paths) if csr_paths else {}
    need_new = sorted({y for (y, _) in csr if y not in tyears and y in years})
    work = tempfile.mkdtemp()
    oz = zipfile.ZipFile(out_path)

    # 1) styles + sharedStrings
    tpl_styles = tz.read("xl/styles.xml")
    new_styles, xf_off = merge_styles(oz.read("xl/styles.xml"), tpl_styles)
    sst_dst = os.path.join(work, "sharedStrings.xml")
    sst_name = next((n for n in oz.namelist() if n.lower() == "xl/sharedstrings.xml"), None)
    tpl_sst = next((n for n in tz.namelist() if n.lower() == "xl/sharedstrings.xml"), None)
    if not tpl_sst:
        raise SystemExit("เทมเพลตไม่มี sharedStrings.xml")
    no_sst = sst_name is None
    if no_sst:                                   # ไฟล์ผลลัพธ์เก็บข้อความแบบ inline ไม่มี sharedStrings
        sst_name = "xl/sharedStrings.xml"
        out_sst = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   b'<sst xmlns="%s" count="0" uniqueCount="0"></sst>' % NS.encode())
    else:
        out_sst = oz.read(sst_name)
    sst_off = merge_sst(out_sst, tpl_sst, tz, sst_dst)
    tr = make_transform(xf_off, sst_off)
    n_tpl = 0
    with tz.open(tpl_sst) as f:
        head = f.read(3000)
    m = re.search(rb'uniqueCount="(\d+)"', head)
    n_tpl = int(m.group(1)) if m else 0
    fix_sst_counts(sst_dst, sst_off + n_tpl)

    # 2) ชีตปี
    new_files = []                      # (ชื่อชีต, path ชั่วคราว)
    filters = {}
    latest_info = None
    for y in keep:
        dst = os.path.join(work, f"y{y}.xml")
        info = convert_sheet(tz, tyears[y], dst, tr, None, None, log)
        add, last = b"", info["last"]
        mine = sorted(k for k in csr if k[0] == y)
        if mine:
            head_s = info["head"] or b""
            ok_layout = bool(re.search(rb'<dimension ref="A1:Z\d+"', head_s))
            lr = info.get("last_raw", b"")
            lm = re.search(rb'<c r="Y\d+"[^>]*? t="s"><v>(\d+)</v>', lr)
            li = re.search(rb'<c r="Y\d+"[^>]*? t="inlineStr"><is><t[^>]*>([^<]*)</t>', lr)   # แถวที่แอปต่อท้ายไว้ก่อนหน้า
            ly = re.search(rb'<c r="Z\d+"[^>]*><v>(\d+)</v>', lr)
            last_key = None
            buddhist = False
            mon = None
            if lm:
                mon = sst_lookup(tz, tpl_sst, [int(lm.group(1))]).get(int(lm.group(1)), "").strip()
            elif li:
                mon = li.group(1).decode("utf-8").strip()
            if mon in MONTHS and ly:
                yy = int(ly.group(1))
                buddhist = yy > 2400                  # บางเดือนคอลัมน์ ปี เป็น พ.ศ. (เช่น 2569)
                last_key = (yy - 543 if buddhist else yy, MONTHS.index(mon))
            if not ok_layout or last_key is None:
                log(f"! ชีต {y}: อ่านเดือนล่าสุดไม่ได้/โครงคอลัมน์ไม่ใช่ A..Z จึงไม่ต่อ CSR ในชีตนี้")
            else:
                parts = []
                r = last
                for key in mine:
                    if key <= last_key:
                        log(f"  ชีต {y}: มีเดือน {MONTHS[key[1]]} อยู่แล้ว ข้ามการต่อ CSR เดือนนี้")
                        continue
                    for vals in csr[key]:
                        r += 1
                        vals = list(vals)
                        if buddhist:
                            vals[25] = key[0] + 543
                        parts.append(build_row(r, vals, info["row_tag"], info["styles"]))
                    log(f"  ชีต {y}: ต่อท้าย CSR {MONTHS[key[1]]} {len(csr[key]):,} แถว")
                add, last = b"".join(parts), r
        filt = finish_sheet(dst, info, add, last)
        new_files.append((str(y), dst))
        filters[str(y)] = (filt, last)
        latest_info = (info, last)
    # ชีตของปีใหม่ (ยังไม่มีในเทมเพลต) สร้างจากชีตปีล่าสุดที่มี
    if need_new and latest_info:
        info = latest_info[0]
        for y in need_new:
            dst = os.path.join(work, f"y{y}.xml")
            head = re.sub(rb'\sxr:uid="\{[^}]*\}"', b"", info["head"])
            head = re.sub(rb'<sheetPr filterMode="1"/>', b"", head)
            r = 1
            parts = [info["first_row"] or b""]
            for key in sorted(k for k in csr if k[0] == y):
                for vals in csr[key]:
                    r += 1
                    parts.append(build_row(r, vals, info["row_tag"], info["styles"]))
                log(f"  ชีต {y} (สร้างใหม่): CSR {MONTHS[key[1]]} {len(csr[key]):,} แถว")
            head = re.sub(rb'(<dimension ref="[A-Z]+\d+:[A-Z]+)\d+("/>)',
                          lambda m: m.group(1) + str(r).encode() + m.group(2), head, count=1)
            with open(dst, "wb") as w:
                w.write(head + b"".join(parts) + b"</sheetData>"
                        + b'<autoFilter ref="A1:Z%d"/>' % r
                        + b'<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>')
            new_files.append((str(y), dst))
            filters[str(y)] = (("A", "Z"), r)
        new_files.sort(key=lambda x: int(x[0]))
    tz.close()

    # 3) ประกอบ zip ใหม่
    wbx = etree.fromstring(oz.read("xl/workbook.xml"))
    rels = etree.fromstring(oz.read("xl/_rels/workbook.xml.rels"))
    ct = etree.fromstring(oz.read("[Content_Types].xml"))
    sheets = wbx.find(q("sheets"))
    maxid = max(int(s.get("sheetId")) for s in sheets)
    rid_n = 1000
    pos = len(sheets) - 1                  # แทรกก่อนชีตสุดท้าย (Data RANK) ให้ชีตปีอยู่ถัดจากชีต Rank
    dn = wbx.find(q("definedNames"))
    if dn is not None:
        for d in dn:
            li = d.get("localSheetId")
            if li is not None and int(li) >= pos:
                d.set("localSheetId", str(int(li) + len(new_files)))
    if dn is None:
        dn = etree.Element(q("definedNames"))
        anchor = wbx.find(q("calcPr"))
        if anchor is not None:
            anchor.addprevious(dn)
        else:
            wbx.append(dn)
    for j, (name, _) in enumerate(new_files):
        flt, lastrow = filters.get(name, (None, 0))
        if flt:
            d = etree.SubElement(dn, q("definedName"), name="_xlnm._FilterDatabase", localSheetId=str(pos + j), hidden="1")
            d.text = f"'{name}'!${flt[0]}$1:${flt[1]}${lastrow}"
        rid = f"rIdYR{rid_n + j}"
        el = etree.Element(q("sheet"))
        el.set("name", name); el.set("sheetId", str(maxid + 1 + j)); el.set("{%s}id" % RNS, rid)
        sheets.insert(pos + j, el)
        etree.SubElement(rels, "{%s}Relationship" % PKG, Id=rid,
                         Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                         Target=f"worksheets/sheetYR{j + 1}.xml")
        etree.SubElement(ct, "{%s}Override" % CT, PartName=f"/xl/worksheets/sheetYR{j + 1}.xml",
                         ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
    if no_sst:
        etree.SubElement(rels, "{%s}Relationship" % PKG, Id="rIdYRsst",
                         Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                         Target="sharedStrings.xml")
        etree.SubElement(ct, "{%s}Override" % CT, PartName="/xl/sharedStrings.xml",
                         ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
    tmpzip = out_path + ".tmp"
    skip = {"xl/styles.xml", sst_name, "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"}
    with zipfile.ZipFile(tmpzip, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zo:
        for it in oz.infolist():
            if it.filename in skip:
                continue
            zo.writestr(it, oz.read(it.filename))
        zo.writestr("[Content_Types].xml", etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True))
        zo.writestr("xl/workbook.xml", etree.tostring(wbx, xml_declaration=True, encoding="UTF-8", standalone=True))
        zo.writestr("xl/_rels/workbook.xml.rels", etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True))
        zo.writestr("xl/styles.xml", new_styles)
        zo.write(sst_dst, sst_name)
        for j, (name, p) in enumerate(new_files):
            zo.write(p, f"xl/worksheets/sheetYR{j + 1}.xml")
    oz.close()
    os.replace(tmpzip, out_path)
    shutil.rmtree(work, ignore_errors=True)
    log("ใส่ชีตปีกลับเข้าไฟล์แล้ว: " + ", ".join(n for n, _ in new_files))
    return True
