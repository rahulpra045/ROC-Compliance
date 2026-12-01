"""Import: read a company's earlier documents (Word / PDF) and pull the data back out into the form.
Works on the layouts used by the seven documents (letterhead block, NOTICE paragraph, lists, MGT-7 tables ...).
Nothing is saved here - the caller shows the result for checking first."""
import io, os, re, shutil, subprocess, tempfile
from collections import Counter
from datetime import date

import docx
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

# ------------------------------------------------------------------ reading
def _norm(s):
    return re.sub(r"[ \t ]+", " ", (s or "").replace("\r", "")).strip()


def _docx_segments(data, name):
    d = docx.Document(io.BytesIO(data))
    lines, tables = [], []

    def cell_text(c):
        return "\n".join(_norm(p.text) for p in c.paragraphs if _norm(p.text))

    def walk(body):
        for ch in body.iterchildren():
            if ch.tag == qn("w:p"):
                t = _norm(Paragraph(ch, d._body).text)
                if t:
                    lines.append(t)
            elif ch.tag == qn("w:tbl"):
                tb = Table(ch, d._body)
                rows = []
                for r in tb.rows:
                    seen, cells = set(), []
                    for c in r.cells:
                        if id(c._tc) in seen:
                            continue
                        seen.add(id(c._tc))
                        cells.append(cell_text(c))
                    rows.append(cells)
                    lines.append(" ".join(x.replace("\n", " ") for x in cells if x))
                tables.append(rows)
            elif ch.tag == qn("w:sdt"):
                c = ch.find(qn("w:sdtContent"))
                if c is not None:
                    walk(c)
    walk(d.element.body)
    return [{"name": name, "text": "\n".join(lines), "tables": tables}]


def _pdf_segments(data, name):
    import pdfplumber
    segs = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for i, pg in enumerate(pdf.pages):
            try:
                txt = pg.extract_text() or ""
            except Exception:
                txt = ""
            try:
                tabs = [[[_norm(c) if c else "" for c in row] for row in t] for t in pg.extract_tables()]
            except Exception:
                tabs = []
            segs.append({"name": f"{name} p.{i + 1}", "text": "\n".join(_norm(x) for x in txt.split("\n")), "tables": tabs})
    return segs


def _doc_to_docx(data):
    """old .doc -> .docx through LibreOffice when it is installed"""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    with tempfile.TemporaryDirectory() as td:
        src = os.path.join(td, "in.doc")
        open(src, "wb").write(data)
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "docx", "--outdir", td, src], capture_output=True, timeout=120)
            out = os.path.join(td, "in.docx")
            return open(out, "rb").read() if os.path.exists(out) else None
        except Exception:
            return None


def read_files(files):
    """files: [(filename, bytes)] -> (segments, messages)"""
    segs, msgs = [], []
    for name, data in files:
        ext = os.path.splitext(name)[1].lower()
        try:
            if ext == ".docx":
                segs += _docx_segments(data, name)
            elif ext == ".pdf":
                s = _pdf_segments(data, name)
                if not any(len(x["text"]) > 40 for x in s):
                    msgs.append(f"{name}: no readable text (a scanned PDF?) - use the Word file or a text PDF.")
                segs += s
            elif ext == ".doc":
                conv = _doc_to_docx(data)
                if conv:
                    segs += _docx_segments(conv, name)
                else:
                    msgs.append(f"{name}: old .doc format - please save it as .docx (Word: File > Save As) and import that.")
            else:
                msgs.append(f"{name}: not a Word or PDF file - skipped.")
        except Exception as e:
            msgs.append(f"{name}: could not be read ({e.__class__.__name__}).")
    return segs, msgs


# ------------------------------------------------------------------ helpers
MONTHS = {m: i + 1 for i, m in enumerate(["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"])}


def _num(s):
    s = ((s or "").strip().split("\n") or [""])[0]
    s = re.sub(r"[^\d.\-]", "", s)
    if s in ("", "-", ".", "-."):
        return ""
    try:
        f = float(s)
    except ValueError:
        return ""
    return str(int(f)) if f == int(f) else str(f)


def _iso(d, m, y):
    try:
        return date(int(y), int(m), int(d)).isoformat()
    except Exception:
        return ""


def _dmy_to_iso(s):
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$", (s or "").strip())
    return _iso(m.group(1), m.group(2), m.group(3)) if m else ""


def _nkey(n):
    """name key for matching: no Mr./Mrs./Shri..., no punctuation, lower case"""
    n = re.sub(r"^\s*(?:mr|mrs|ms|miss|shri|smt|sh|dr)\b\.?\s*", "", (n or "").strip(), flags=re.I)
    return " ".join(re.sub(r"[^a-z ]", "", n.lower()).split())


def _clean_name(n):
    n = re.sub(r"^\s*(?:mr|mrs|ms|miss|shri|smt|sh|dr)\b\.?\s*", "", (n or "").strip(), flags=re.I).strip()
    return n.title() if n.isupper() else n


def _long_date(s):
    """'30th OF NOVEMBER , 2024' / '30 November 2024' / '30-11-2024' -> ISO"""
    s = (s or "").strip()
    iso = _dmy_to_iso(s)
    if iso:
        return iso
    m = re.search(r"(\d{1,2})\s*(?:st|nd|rd|th)?\s*(?:day\s+)?(?:of\s+)?([A-Za-z]+)\s*,?\s*(\d{4})", s, re.I)
    if m and m.group(2).lower() in MONTHS:
        return _iso(m.group(1), MONTHS[m.group(2).lower()], m.group(3))
    return ""


def _flat(t):
    return re.sub(r"\s+", " ", t)


class Report:
    def __init__(self):
        self.rows = []

    def add(self, label, value, ok, note=""):
        self.rows.append({"label": label, "value": value if isinstance(value, str) else str(value), "ok": bool(ok), "note": note})


# ------------------------------------------------------------------ extraction
def extract(segs):
    text = "\n".join(s["text"] for s in segs)
    flat = _flat(text)
    tables = [t for s in segs for t in s["tables"]]
    f, rep = {}, Report()

    # --- letterhead: COMPANY / CIN / address / Mail id / phones
    lines = [l for l in text.split("\n")]
    for i, l in enumerate(lines):
        m = re.match(r"^\s*CIN\s*:\s*([A-Z0-9]{8,25})\s*$", l, re.I)
        if m and i > 0:
            f["cin"] = m.group(1).upper()
            f["company"] = lines[i - 1].strip()
            addr = []
            j = i + 1
            while j < len(lines) and not re.match(r"^\s*(Mail|E-?mail)\b", lines[j], re.I) and len(addr) < 4 and lines[j].strip():
                addr.append(lines[j].strip()); j += 1
            f["address"] = " ".join(addr)
            if j < len(lines):
                ml = lines[j]
                em = re.search(r"[A-Za-z0-9][\w.+-]*@[\w-]+(?:\.[\w-]+)+", ml)
                if em:
                    f["email"] = em.group(0)
                ph = re.search(r"\bM\s*:\s*(.*)$", ml)
                if ph:
                    nums = [re.sub(r"\D", "", x) for x in re.split(r"[,;/]", ph.group(1))]
                    nums = [n[-10:] if len(n) > 10 else n for n in nums if n]
                    if nums:
                        f["phone1"] = nums[0]
                    if len(nums) > 1:
                        f["phone2"] = nums[1]
            break
    for k, lab in (("company", "Company name"), ("cin", "CIN"), ("address", "Registered office address"), ("email", "Email"), ("phone1", "Phone 1")):
        rep.add(lab, f.get(k, ""), bool(f.get(k)))
    if f.get("company"):
        n = f["company"].upper()
        f["category"] = ("One Person Company" if "OPC" in n or "ONE PERSON" in n else
                         "Private Limited Company" if "PRIVATE LIMITED" in n or "PVT" in n else "Public Limited Company" if "LIMITED" in n else "Private Limited Company")

    # --- financial year
    fy = None
    for pat in (r"AS ON 31\s*(?:ST|st)?\s*MARCH,?\s*(\d{4})", r"year ended\s+(?:on\s+)?31\s*(?:st)?\s*March,?\s*(\d{4})", r"31\s*(?:st|ST)\s*March,?\s*(\d{4})"):
        m = re.search(pat, flat, re.I)
        if m:
            fy = int(m.group(1)); break
    if fy:
        f["fy_end_year"] = fy
    rep.add("Financial year", f"{fy - 1}-{str(fy)[2:]}" if fy else "", bool(fy), "" if fy else "Choose the year yourself after import")

    # --- notice paragraph (AGM no, date, time, venue)
    m = re.search(r"(?:Shorter\s+)?Notice is hereby given that the (\d+)\s*(?:st|nd|rd|th)\s+Annual General Meeting of the Members of (.+?),?\s+will be held on\s+(\w+)\s+the\s+(\d+)\s*(?:st|nd|rd|th)?\s*Day of\s+(\w+),?\s*(\d{4})\s*,?\s*at\s+(\d{1,2})[:.](\d{2})\s*([AaPp])\.?\s*[Mm]\.?\s*,?\s*(.+?),?\s+to transact", flat)
    if m:
        f["agm_no"] = int(m.group(1))
        mo = MONTHS.get(m.group(5).lower())
        if mo:
            f["agm_date"] = _iso(m.group(4), mo, m.group(6))
        h = int(m.group(7)) % 12 + (12 if m.group(9).lower() == "p" else 0)
        f["agm_time"] = f"{h:02d}:{m.group(8)}"
        v = m.group(10).strip()
        vm = re.match(r"(?:at\s+)?the registered office of the Company(?:\s+at\s+(.*))?$", v, re.I)
        if vm:
            f["venue_mode"] = "registered"
        else:
            f["venue_mode"] = "other"; f["venue_text"] = re.sub(r"^at\s+", "", v, flags=re.I)
        f["_shorter_in_source"] = bool(re.search(r"Shorter\s+Notice is hereby given", flat))
        if re.search(r"RESOLVED FURTHER THAT.{0,400}?appointed as the Statutory Auditors.{0,80}?consecutive\s+5\s+years", flat, re.S | re.I):
            f["first_agm"] = "yes"          # the first-AGM auditor appointment item is in the old Notice
    rep.add("AGM number", str(f.get("agm_no", "")), "agm_no" in f)
    rep.add("AGM date", f.get("agm_date", ""), bool(f.get("agm_date")))
    rep.add("AGM time / venue", f"{f.get('agm_time', '')}  {f.get('venue_mode', '')}", "agm_time" in f)

    # --- place / date of signing
    places = [x.strip() for x in re.findall(r"^\s*Place\s*:\s*(.+?)\s*$", text, re.M | re.I) if x.strip()]
    dates = [x for x in re.findall(r"^\s*Date\s*[:\-]+\s*-?\s*(\d{1,2}[-/.]\d{1,2}[-/.]\d{4})\s*$", text, re.M | re.I)]
    if places:
        f["sign_place"] = Counter(places).most_common(1)[0][0]
    if dates:
        f["sign_date"] = _dmy_to_iso(Counter(dates).most_common(1)[0][0])
    rep.add("Place of signing", f.get("sign_place", ""), "sign_place" in f)
    rep.add("Date of signing", f.get("sign_date", ""), bool(f.get("sign_date")))

    # --- CA / auditor
    ca = {}
    m = re.search(r"^\s*To,?\s*\n\s*M/s\.?\s*(.+?)\s*\n(?:\s*Chartered Accountants?\s*\n)?\s*(.+?)\s*,?\s*\n\s*(\d{6}),?\s*([A-Za-z .]+?)\.?\s*$", text, re.M)
    if m:
        ca.update(firm=m.group(1).strip(), address=m.group(2).strip().rstrip(","), pincode=m.group(3), state=m.group(4).strip())
    if not ca.get("firm"):
        m = re.search(r"Auditors?\s+M/s\.?\s*(.+)", text)
        if m:
            ca["firm"] = m.group(1).strip()
    m = re.search(r"(?:Firm\s+Registration\s+(?:No\.?|Number)|registration\s+(?:No\.?|number)|FRN)\s*[:.\-]?\s*([A-Z0-9]{5,12})", flat, re.I)
    if m:
        ca["frn"] = m.group(1)
    m = re.search(r"Membership\s*(?:No\.?|Number)\s*[:.\-]?\s*(\d{5,7})", flat, re.I)
    if m:
        ca["membership"] = m.group(1)
    f["ca"] = ca
    rep.add("CA firm", ca.get("firm", ""), bool(ca.get("firm")))
    rep.add("CA address / pincode / state", " | ".join(ca.get(k, "") for k in ("address", "pincode", "state")), bool(ca.get("address")))
    rep.add("CA FRN", ca.get("frn", ""), bool(ca.get("frn")), "" if ca.get("frn") else "enter in the CA box")

    # --- directors
    sig = {}                                    # DIN -> (name, designation) from the signature blocks (stacked or side by side)
    L = text.split("\n")
    for i, l in enumerate(L):
        dins = re.findall(r"\bDIN\s*[:\-]?\s*(\d{7,8})", l, re.I)
        if not dins:
            continue
        prev = [x for x in L[max(0, i - 4):i] if x.strip()]
        if len(prev) < 2:
            continue
        dl, nl = prev[-1].strip(), prev[-2].strip()
        n = len(dins)
        cols = [c for c in re.split(r"\t+|\s{2,}", nl) if c.strip()]
        dcols = [c for c in re.split(r"\t+|\s{2,}", dl) if c.strip()]
        if len(cols) != n:
            tok = nl.split()
            cols = [" ".join(tok[k * len(tok) // n:(k + 1) * len(tok) // n]) for k in range(n)] if n > 1 and len(tok) % n == 0 else [nl]
        if len(dcols) != n:
            dcols = re.findall(r"(Managing Director|Whole[- ]time Director|Additional Director|Director)", dl, re.I) or ["Director"]
        for k, dn in enumerate(dins):
            if k < len(cols) and "director" not in cols[k].lower():
                ds = dcols[k] if k < len(dcols) else "Director"
                ds = "Whole-time Director" if ds.lower().startswith("whole") else ds.strip().title()
                sig[dn] = (_clean_name(cols[k]), ds)
    dirs = []
    for t in tables:
        if t and any("name of director" in (c or "").lower() for c in t[0]) and any("address" in (c or "").lower() for c in t[0]):
            hd = [(c or "").lower().replace("\n", " ") for c in t[0]]
            iname = next(i for i, c in enumerate(hd) if "name" in c)
            idin = next((i for i, c in enumerate(hd) if re.search(r"\bdin\b", c)), None)
            iad = next((i for i, c in enumerate(hd) if "address" in c), None)
            for r in t[1:]:
                r = [(c or "").replace("\n", " ").strip() for c in r]
                if len(r) <= iname or not r[iname] or r[iname].lower().startswith("total"):
                    continue
                din = re.sub(r"\D", "", r[idin]) if idin is not None and idin < len(r) else ""
                if not din:
                    din = next((c for c in r if re.fullmatch(r"\d{8}", c)), "")
                addr = r[iad] if iad is not None and iad < len(r) else ""
                if re.fullmatch(r"[\d\s]{7,}", addr):          # a bare number in the address column is a DIN, not an address
                    din = din or re.sub(r"\D", "", addr); addr = ""
                dirs.append({"name": _clean_name(r[iname]), "din": din, "address": addr, "desig": "Director",
                             "appointed": "", "ceased": "", "remuneration": ""})
            break

    def find_dir(name):
        k = _nkey(name)
        return next((d for d in dirs if _nkey(d["name"]) == k), None) if k else None

    # appointment / cessation dates (Directors' Report table: [S.No.] | Name of Director | [DIN] | Date of Appointment | Date of Cessation)
    got_dates = 0
    for t in tables:
        hd = [(c or "").lower().replace("\n", " ") for c in t[0]] if t else []
        if any("name of director" in c for c in hd) and any("appointment" in c for c in hd):
            iname = next(i for i, c in enumerate(hd) if "name" in c)
            ia = next(i for i, c in enumerate(hd) if "appointment" in c)
            ic = next((i for i, c in enumerate(hd) if "cessation" in c), None)
            idn = next((i for i, c in enumerate(hd) if re.search(r"\bdin\b", c)), None)
            for r in t[1:]:
                r = [(c or "").replace("\n", " ").strip() for c in r]
                if len(r) <= max(ia, iname) or not r[iname]:
                    continue
                ap = _long_date(r[ia]); ce = _long_date(r[ic]) if ic is not None and ic < len(r) else ""
                din = re.sub(r"\D", "", r[idn]) if idn is not None and idn < len(r) else ""
                hit = find_dir(r[iname])
                if hit is None:                  # a director who is not in the List of Directors (e.g. appointed after year end)
                    hit = {"name": _clean_name(r[iname]), "din": din, "address": "", "desig": "Director", "appointed": "", "ceased": "", "remuneration": ""}
                    dirs.append(hit)
                hit["appointed"], hit["ceased"] = ap, ce
                got_dates += 1
            break
    for dn, (nm, ds) in sig.items():             # fill DINs / designations from the signature blocks; add signatories not yet listed
        hit = find_dir(nm)
        if hit is None:
            hit = {"name": nm, "din": dn, "address": "", "desig": ds, "appointed": "", "ceased": "", "remuneration": ""}
            dirs.append(hit)
        if not hit["din"]:
            hit["din"] = dn
        if hit["din"] == dn:
            hit["desig"] = ds
    if dirs:
        f["directors"] = dirs
    rep.add("Directors", ", ".join(d["name"] for d in dirs), bool(dirs), "" if dirs else "list of directors not found")
    if dirs:
        rep.add("Directors' appointment dates", ", ".join(d["appointed"] for d in dirs), got_dates > 0,
                "" if got_dates else "not found - enter them (needed for board-meeting attendance)")

    # --- date of incorporation (MGT-7 "Registration Date")
    rd = ""
    for t in tables:
        for r in t:
            cells = [(c or "").replace("\n", " ").strip() for c in r]
            for i, c in enumerate(cells):
                if re.search(r"registration date|date of incorporation", c, re.I):
                    rd = next((_long_date(x) for x in cells[i + 1:] if _long_date(x)), "")
                    break
            if rd:
                break
        if rd:
            break
    if not rd:
        m = re.search(r"(?:Registration Date|Date of Incorporation)\s*[:\-]?\s*(\d{1,2}\s*(?:st|nd|rd|th)?\s*(?:day\s+)?(?:of\s+)?[A-Za-z]+\s*,?\s*\d{4})", flat, re.I)
        rd = _long_date(m.group(1)) if m else ""
    if rd:
        f["reg_date"] = rd
    rep.add("Date of incorporation", rd, bool(rd), "" if rd else "not found - enter it in Company details")

    # --- shareholders
    shs = []
    for t in tables:
        hdr = " ".join((c or "") for c in t[0]).lower() if t else ""
        if "shareholder" in hdr and "beginning" in hdr and len(t) > 2:          # MGT-7 promoter table
            for r in t[2:]:
                r = [(c or "").replace("\n", " ").strip() for c in r]
                if len(r) >= 6 and r[1] and r[0].rstrip(".").isdigit():
                    shs.append({"name": r[1], "type": "Individual/HUF", "promoter": True, "begin": _num(r[2]) or "0", "end": _num(r[5]) or "0"})
            if shs:
                break
    note = ""
    if not shs:
        for t in tables:
            if t and any("name of shareholder" in (c or "").lower() for c in t[0]):
                for r in t[1:]:
                    r = [(c or "").replace("\n", " ").strip() for c in r]
                    if len(r) >= 4 and r[1]:
                        n = _num(r[3])
                        shs.append({"name": r[1], "type": "Individual/HUF", "promoter": True, "begin": n, "end": n})
                if shs:
                    note = "opening shares not found - set equal to closing; please check"
                    if len(t) > 1 and len(t[1]) > 2 and t[1][2]:
                        f["share_class"] = t[1][2].strip()
                break
    if shs:
        f["shareholders"] = shs
    rep.add("Shareholders", ", ".join(f"{s['name']} ({s['begin']}→{s['end']})" for s in shs), bool(shs), note or ("" if shs else "list of shareholders not found"))
    m = re.search(r"paid\s*-?\s*up[^.]{0,40}?Rs\.?\s*-?\s*([\d,]+)", flat, re.I)
    tot = sum(int(s["end"] or 0) for s in shs)
    if m and tot:
        paid = int(m.group(1).replace(",", ""))
        if paid % tot == 0:
            f["face_value"] = str(paid // tot)
    m = re.search(r"Rs\.?\s*(\d+)\s*each", flat)
    if m and "face_value" not in f:
        f["face_value"] = m.group(1)

    # --- board meetings
    meet = []
    for t in tables:
        hdr = " ".join((c or "") for c in t[0]).lower() if t else ""
        if "date of board" in hdr:
            for r in t[1:]:
                r = [(c or "").strip() for c in r]
                if len(r) >= 5 and re.match(r"^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$", r[1]):
                    ab = [x.strip() for x in r[-1].split("\n") if x.strip() and x.strip() != "-"]
                    meet.append({"date": _dmy_to_iso(r[1]), "absent": ab})
            break
    if not meet:                        # text fallback: 01-01-2026 Ansh ...
        for dt in re.findall(r"^\s*\d+\.\s+(\d{1,2}-\d{1,2}-\d{4})\b", text, re.M):
            meet.append({"date": _dmy_to_iso(dt), "absent": []})
    if meet:
        f["meetings"] = meet
    rep.add("Board meetings", ", ".join(m_["date"] for m_ in meet), bool(meet), "" if meet else "not found")

    # --- financial results table
    fin = {"cur": {}, "prev": {}}
    unit = None
    pbd = ("", "")
    for t in tables:
        if t and "financial results" in (t[0][0] or "").lower():
            hd = " ".join(t[0]).lower()
            unit = "hundreds" if "hundred" in hd else "thousands" if "thousand" in hd else "lakhs" if "lakh" in hd else "absolute"
            key = [("revenue", "rev"), ("expenditure", "exp"), ("depreciation", "dep"), ("exceptional", "exc"), ("transfer to reserve", "reserve")]
            for r in t[1:]:
                lab = (r[0] or "").lower().replace("\n", " ")
                vals = [(c or "") for c in r[1:3]] + [""] * 2
                if "income tax" in lab or "current tax" in lab:
                    for col, side in ((0, "cur"), (1, "prev")):
                        parts = [x.strip() for x in vals[col].split("\n") if x.strip()]
                        nums = [_num(x) for x in parts]
                        if len(nums) >= 3:               # "Less: Income Tax / Current Tax / Deferred Tax" -> 3 stacked values
                            fin[side]["tax"], fin[side]["dtax"] = nums[1], nums[2]
                        elif len(nums) == 2:
                            fin[side]["tax"], fin[side]["dtax"] = nums[0], nums[1]
                        elif nums:
                            fin[side]["tax"] = nums[0]
                    continue
                if "before depreciation" in lab:
                    pbd = (_num(vals[0]), _num(vals[1]))
                    continue
                if lab.startswith("profit") or lab.startswith("earning") or "before" in lab and "profit" in lab:
                    continue
                for kw, k in key:
                    if kw in lab and not lab.startswith("profit"):
                        fin["cur"][k], fin["prev"][k] = _num(vals[0]), _num(vals[1])
                        break
            break
    for k, side in enumerate(("cur", "prev")):       # Expenditure cell left blank in the source -> Revenue - Profit before depreciation
        d_ = fin[side]
        if d_ and not d_.get("exp") and d_.get("rev") not in ("", None) and pbd[k] != "":
            try:
                d_["exp"] = _num(str(float(d_["rev"]) - float(pbd[k])))
            except ValueError:
                pass
    if fin["cur"]:
        f["fin"] = fin
        f["unit"] = unit or "hundreds"
    rep.add("Financial results (current & previous year)", ", ".join(f"{k}={v}" for k, v in fin["cur"].items() if v), bool(fin["cur"]), "" if fin["cur"] else "not found")
    for k in ("fx_earn", "fx_out"):
        pass
    f.pop("_shorter_in_source", None)
    return f, rep.rows


def parse_files(files):
    segs, msgs = read_files(files)
    if not segs:
        return {}, [], msgs
    form, rows = extract(segs)
    return form, rows, msgs
