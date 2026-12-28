"""Conservative, local passport-copy extraction and identity association.

Only explicitly printed labels or checksum-validated MRZ data are interpreted.
Passport nationality/issue/expiry are not residence/travel fields. No image or
OCR text is sent to a model or written to disk.
"""
from __future__ import annotations

import re
from datetime import date, datetime

IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".bmp"}
PASSPORT_SOURCE = "Passport"
PROVENANCE = ("source_file", "source_sheet_name", "source_row")
CORE = ("passport_number", "full_name", "given_name", "surname", "dob", "gender")
FIELDS = {"passport_number", "given_name", "surname", "full_name", "dob", "gender",
          "address_line_1", "pincode", "city", "district", "state", "country", "nationality"}

_LABELS = {
    "passport number": "passport_number", "passport no": "passport_number",
    "passport no.": "passport_number", "passport no /": "passport_number",
    "document number": "passport_number", "document no": "passport_number",
    "current passport number": "passport_number", "current passport no": "passport_number",
    "given names": "given_name", "given name": "given_name",
    "surname": "surname", "family name": "surname", "last name": "surname",
    "full name": "full_name", "name": "full_name", "name of holder": "full_name",
    "date of birth": "dob", "dob": "dob", "sex": "gender", "gender": "gender",
    "nationality": "nationality", "residential address": "address_line_1",
    "permanent address": "address_line_1", "address": "address_line_1",
    "pin code": "pincode", "pincode": "pincode", "postal code": "pincode",
    "city": "city", "district": "district", "state": "state",
    "country of residence": "country", "residence country": "country",
    "residential country": "country",
}
_STOP = re.compile(r"(?i)\b(?:date of issue|date of expiry|expiry date|issue date|place of (?:issue|birth)|"
                   r"old passport|previous passport|file no\.?|name of (?:father|mother|spouse|legal guardian)|"
                   r"type|country code|issuing state|signature|authority|observations|endorsements)\b")
_LABEL_PATTERN = "|".join(re.escape(k) for k in sorted(_LABELS, key=len, reverse=True))
_LABEL_START = re.compile(r"^\s*(" + _LABEL_PATTERN + r")\s*(?::|\.\s*:?)?\s*(.*)$", re.I)
_DOCUMENT_CONTEXT = re.compile(r"(?i)\b(?:date of issue|date of expiry|place of issue|place of birth|"
                               r"old passport|file no\.?|name of father|name of mother|issuing state|republic of)\b")
_TRAVEL_CONTEXT = re.compile(r"(?i)\b(?:travel start|travel end|start date|end date|commence date|"
                             r"insurance|policy|nominee|travel destination)\b")


def _clean(value):
    return " ".join(str(value or "").split())


def normalized_number(value):
    """Only normalize case and literal whitespace, never fuzzy-match characters."""
    number = re.sub(r"\s+", "", str(value or "")).upper()
    return number if re.fullmatch(r"[A-Z0-9]{5,12}", number) and re.search(r"\d", number) else ""


def mrz_checksum(value):
    total = 0
    for i, c in enumerate(value):
        if c == "<":
            v = 0
        elif c.isdigit() and c.isascii():
            v = ord(c) - 48
        elif "A" <= c <= "Z":
            v = ord(c) - 55
        else:
            raise ValueError("invalid MRZ character")
        total += v * (7, 3, 1)[i % 3]
    return str(total % 10)


def _checksum(value, expected):
    try:
        return expected.isdigit() and mrz_checksum(value) == expected
    except ValueError:
        return False


def _date4(text):
    text = _clean(text)
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d %b %Y", "%d %B %Y", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(text, fmt).date()
            if dt <= date.today() and dt.year >= date.today().year - 120:
                return dt.strftime("%d/%m/%Y")
        except ValueError:
            continue
    return ""


def _dob_candidates(value):
    if not re.fullmatch(r"\d{6}", value):
        return []
    now = date.today()
    candidates = []
    for year in (1900 + int(value[:2]), 2000 + int(value[:2])):
        try:
            dt = date(year, int(value[2:4]), int(value[4:6]))
            if dt <= now and (now.year - dt.year - ((now.month,now.day)<(dt.month,dt.day))) <= 120:
                candidates.append(dt.strftime("%d/%m/%Y"))
        except ValueError:
            pass
    return candidates


def _mrz_lines(text):
    # Tesseract sometimes inserts spaces around filler characters. Whitespace
    # can be normalized, but no O/0 or I/1 replacement is attempted.
    lines = [re.sub(r"\s+", "", s).upper() for s in str(text or "").splitlines()]
    return [s for s in lines if re.fullmatch(r"[A-Z0-9<]{15,52}", s)]


def _mrz_matches(text):
    lines = _mrz_lines(text)
    pairs = []
    for i, first in enumerate(lines):
        if first.startswith("P<") and 15 <= len(first) <= 52:
            for second in lines[i+1:i+3]:
                if second.startswith("P<"):
                    continue
                if len(first)==44 and len(second)==44:
                    pairs.append((first,second));break
                # OCR often loses trailing filler glyphs. A tightly structured
                # 28-char MRZ core can still establish the document number and
                # birth date independently. Never fabricate missing fillers.
                core=second[:28]
                if (28<=len(second)<=52 and
                    re.fullmatch(r"[A-Z0-9<]{9}\d[A-Z<]{3}\d{6}\d[MF<X]\d{6}\d",core) and
                    _checksum(core[:9],core[9]) and _checksum(core[13:19],core[19])):
                    pairs.append((first,second));break
    return pairs


def _print_label(line):
    # Exact English label, optional colon; do not treat words merely containing
    # the label as fields (e.g. previous/old passport number).
    line = line.strip()
    if _STOP.search(line) and not re.match(r"^(?:address|residential address|permanent address)\b",line,re.I):
        return "__stop__", ""
    m = _LABEL_START.match(line)
    if not m:
        return None, ""
    key = m.group(1).lower()
    trailing = m.group(2).strip()
    if trailing and not re.match(r"\s", line[len(m.group(1)):len(m.group(1))+1]) and not (
       line[len(m.group(1)):len(m.group(1))+1] in (":", ".")):
        return None, ""
    return _LABELS[key], trailing


def _value(field, value):
    value = _clean(value)
    if not value:
        return ""
    if field == "passport_number":
        return normalized_number(value)
    if field == "dob":
        return _date4(value)
    if field == "gender":
        return {"M":"MALE","MALE":"MALE","F":"FEMALE","FEMALE":"FEMALE","X":"X"}.get(value.upper(),"")
    if field in ("full_name", "given_name", "surname"):
        return value.upper() if re.fullmatch(r"[A-ZÀ-ÖØ-Ý][A-ZÀ-ÖØ-Ý .'-]*", value.upper()) else ""
    if field == "pincode":
        return value if re.fullmatch(r"\d{5,9}",value) else ""
    return value


def _printed(text):
    """Extract explicit labels, including simple label/value rows and paragraphs."""
    lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    out = {}; conflicts=set(); uncertain=set()
    def put(field, raw):
        value = _value(field,raw)
        if not value:
            uncertain.add(field); return
        if field in conflicts: return
        if field in out and out[field].casefold() != value.casefold():
            out.pop(field,None); conflicts.add(field); return
        out[field]=value
    i=0
    while i<len(lines):
        line=lines[i]
        if re.fullmatch(r"[A-Z0-9<\s]{36,60}",line.upper()) and "<" in line:
            i+=1; continue
        pieces=re.split(r"(?:\t+| {3,})",line)
        labelled=[_print_label(piece) for piece in pieces]
        # Positional rows with multiple known labels and no inline values:
        # accept data only from an equally sized next row.
        if len(pieces)>1 and all(f and f!="__stop__" and not v for f,v in labelled) and i+1<len(lines):
            next_parts=re.split(r"(?:\t+| {3,})",lines[i+1])
            if len(next_parts)==len(pieces) and not any(_print_label(x)[0] for x in next_parts):
                for (field,_), val in zip(labelled,next_parts):
                    put(field,val)
                i+=2;continue
        field,value=_print_label(line)
        if not field or field=="__stop__":
            i+=1;continue
        # A single field followed by a layout gap is often a printed label/value.
        if len(pieces)>1 and labelled[0][0] and all(f is None for f,_ in labelled[1:]):
            field=labelled[0][0]
            value=" ".join([labelled[0][1],*pieces[1:]]).strip()
        if len(pieces)>1 and sum(bool(f and f!="__stop__") for f,_ in labelled)>1:
            for f,v in labelled:
                if f and f!="__stop__" and v:put(f,v)
            i+=1;continue
        if not value and i+1<len(lines) and not _print_label(lines[i+1])[0] and "<" not in lines[i+1]:
            value=lines[i+1];i+=1
        if field=="address_line_1" and value:
            # Up to three explicitly contiguous address lines, stop at all other
            # labels, MRZ, identity numbers, or passport section headers.
            for _ in range(3):
                if i+1>=len(lines):break
                nxt=lines[i+1]
                if (_print_label(nxt)[0] or _STOP.search(nxt) or "<" in nxt or
                    re.fullmatch(r"[A-Z0-9]{5,12}",nxt) or re.search(r"(?i)\b(?:passport|republic|signature)\b",nxt)):
                    break
                value+=" "+nxt;i+=1
        if value:put(field,value)
        else: uncertain.add(field)
        i+=1
    return out, conflicts, uncertain


def _standalone_current(text, printed):
    """Recognize an Indian back-page standalone accession only in clear context.

    Old passport and file identifiers are explicitly excluded. Multiple possible
    current numbers or a generic address block are not resolved by guessing.
    """
    if printed.get("passport_number") or not printed.get("address_line_1"):
        return "", False
    if _TRAVEL_CONTEXT.search(text or ""):
        return "", False
    address_context=bool(re.search(r"(?i)\bpassport\s+(?:address|back)\s*(?:page)?\b",text or ""))
    relative_labels=len(re.findall(r"(?i)\bname of (?:father|mother|spouse|legal guardian)\b",text or ""))
    has_old_or_file=bool(re.search(r"(?i)\b(?:old passport|previous passport|file no\.?)\b",text or ""))
    if not (address_context or (relative_labels>=1 and has_old_or_file)):
        return "",False
    lines=[line.strip() for line in str(text or "").splitlines() if line.strip()]
    candidates=set();excluded=set()
    stop_pending=False
    for line in lines:
        if re.search(r"(?i)\b(?:old passport|previous passport|file no\.?)\b",line):
            numbers=re.findall(r"(?i)\b[A-Z]\s*\d(?:\s*\d){6}\b",line)
            excluded.update(normalized_number(n) for n in numbers)
            stop_pending=not bool(numbers)
            continue
        n=normalized_number(line)
        if stop_pending:
            # The immediately following value belongs to the previous/file
            # label unless another recognized label starts a new field.
            if n and re.fullmatch(r"[A-Z]\d{7}",n):
                excluded.add(n);stop_pending=False;continue
            if _print_label(line)[0] or re.search(r"(?i)\bdate\b",line):stop_pending=False
        if n and re.fullmatch(r"[A-Z]\d{7}",n):
            candidates.add(n)
    candidates-=excluded
    if len(candidates)==1:return next(iter(candidates)),False
    return "",len(candidates)>1


def _name_parts(first):
    raw=first[5:]
    if "<<" not in raw:
        return "", ""
    surname, given=raw.split("<<",1)
    return _clean(surname.replace("<"," ")), _clean(given.replace("<"," "))


def _same_text(a,b):
    return re.sub(r"[^A-Z0-9]", "", str(a or "").upper()) == re.sub(r"[^A-Z0-9]", "", str(b or "").upper())


def parse_passport_text(text, mrz_text="", image_hint=False):
    """Returns (recognized, records, (severity,field,reason) notices).

    A page without an explicit current passport number is never linked to another
    person. An address-only page may form a pending row only if its own current
    passport number is shown.
    """
    printed, conflicts, uncertain = _printed(text)
    standalone,standalone_ambiguous=_standalone_current(text,printed)
    if standalone and "passport_number" not in conflicts:
        printed["passport_number"]=standalone
    # Multiple OCR passes of the same validated core are one identity. Prefer a
    # whole TD3 pair with composite validation if present, otherwise first.
    by_core={}
    for pair in [*_mrz_matches(mrz_text), *_mrz_matches(text)]:
        first,second=pair
        key=second[:28] if len(second)>=28 else second
        score=int(len(first)==44)+int(len(second)==44)
        if len(second)==44 and _checksum(second[:10]+second[13:20]+second[21:43],second[43]):
            score+=3
        if key not in by_core or score>by_core[key][0]:
            by_core[key]=(score,pair)
    combined_pairs=[p for _,p in by_core.values()]
    mrz_marker = bool(combined_pairs or re.search(r"(?im)^\s*P\s*<\s*[A-Z]{2,3}",text or ""))
    passport_pattern = bool(re.search(r"(?i)\bpassport\b",text or ""))
    context = bool(_DOCUMENT_CONTEXT.search(text or ""))
    travel_context=bool(_TRAVEL_CONTEXT.search(text or ""))
    recognized = (mrz_marker or standalone or standalone_ambiguous or (passport_pattern and context and not travel_context)
                  or (passport_pattern and not travel_context and
                      ("given_name" in printed or "surname" in printed or
                       ("passport_number" in printed and "address_line_1" in printed and
                        not ({"dob","full_name"} <= set(printed)))))
                  or (image_hint and not travel_context and
                      ("passport_number" in printed or (passport_pattern and context))))
    if not recognized:
        return False, [], []
    notices=[]
    if standalone:
        notices.append(("warning","passport_number","Standalone number on a recognizable passport address page; verify it is the current number before upload"))
    elif standalone_ambiguous:
        notices.append(("error","passport_number","More than one possible standalone passport number on address page; cannot safely associate the address"))
    for field in conflicts:
        notices.append(("warning",field,"Conflicting printed passport fields; verify against original"))
    for field in sorted(uncertain-conflicts):
        notices.append(("warning",field,"Printed passport field could not be read reliably; verify"))
    if len(combined_pairs)>1:
        # Two MRZ blocks on one page cannot safely share the adjacent printed
        # fields; parse each independently, and ask for individual copies.
        notices.append(("warning","input","Multiple MRZ blocks on one page; printed fields cannot safely be assigned to one identity"))
        printed={}
    records=[]
    for first, second in combined_pairs:
        rec=dict(printed)
        number_raw = second[:9]
        number = normalized_number(number_raw.rstrip("<"))
        number_ok = bool(number and _checksum(number_raw,second[9]))
        dob_ok = _checksum(second[13:19],second[19])
        expiry_ok = _checksum(second[21:27],second[27])
        personal_ok = len(second)==44 and (_checksum(second[28:42],second[42]) or (second[42]=="<" and set(second[28:42])=={"<"}))
        composite_ok = len(second)==44 and _checksum(second[:10]+second[13:20]+second[21:43],second[43])
        if not (number_ok and dob_ok and expiry_ok and personal_ok and composite_ok):
            notices.append(("warning","input","Passport MRZ checksum validation was incomplete; verify every extracted field"))
        if number_ok:
            if rec.get("passport_number") and rec["passport_number"]!=number:
                rec.pop("passport_number", None)
                notices.append(("error","passport_number","Printed and checksum-validated MRZ passport numbers disagree; enter the correct number"))
            else:rec["passport_number"]=number
        else:
            notices.append(("warning","passport_number","MRZ passport-number checksum failed; MRZ number not imported"))
        if dob_ok:
            dates=_dob_candidates(second[13:19])
            if rec.get("dob") and rec["dob"] not in dates:
                rec.pop("dob",None)
                notices.append(("error","dob","Printed birth date disagrees with checksum-validated MRZ; confirm full birth date"))
            elif not rec.get("dob"):
                if len(dates)==1:
                    rec["dob"]=dates[0]
                    notices.append(("warning","dob","MRZ gives a two-digit year; inferred century is plausible but must be confirmed"))
                else:notices.append(("warning","dob","MRZ birth-year century is ambiguous; enter the printed full birth date"))
        else:notices.append(("warning","dob","MRZ birth-date checksum failed; MRZ date not imported"))
        surname,given=_name_parts(first) if len(first)==44 else ("","")
        if len(first)!=44:
            notices.append(("warning","full_name","MRZ name line appears incomplete; use the full printed passport name"))
        for field,candidate in (("surname",surname),("given_name",given)):
            if not candidate:continue
            if rec.get(field) and not _same_text(rec[field],candidate):
                # Printed name may carry the part truncated by the 44-char MRZ.
                if not (not first.endswith("<") and _same_text(str(rec[field])[:len(candidate)],candidate)):
                    rec.pop(field,None)
                    notices.append(("warning",field,"Printed and MRZ names disagree; verify the spelling"))
            elif not rec.get(field):rec[field]=candidate
        if surname or given:
            if rec.get("full_name") and not (_same_text(rec["full_name"],_clean(given+" "+surname)) or _same_text(rec["full_name"],_clean(surname+" "+given))):
                notices.append(("warning","full_name","Printed full name and MRZ name differ; verify printed spelling before use"))
            notices.append(("warning","full_name","MRZ names are not checksum-protected and can be truncated/transliterated; compare with printed name"))
        sex={"M":"MALE","F":"FEMALE","X":"X"}.get(second[20])
        if sex:
            if rec.get("gender") and rec["gender"]!=sex:
                rec.pop("gender",None)
                notices.append(("warning","gender","Printed sex and MRZ disagree; confirm"))
            elif not rec.get("gender"):rec["gender"]=sex
        nationality=second[10:13].rstrip("<")
        if nationality and nationality.isalpha() and not rec.get("nationality"):
            rec["nationality"]="INDIA" if nationality=="IND" else nationality
        records.append(rec)
    if not records:
        if mrz_marker:
            notices.append(("warning","input","Passport MRZ could not be read as two complete TD3 lines; printed labels only"))
        if printed:records=[printed]
    safe=[]
    for rec in records:
        if not rec.get("full_name") and (rec.get("given_name") or rec.get("surname")):
            rec["full_name"]=_clean(str(rec.get("given_name",""))+" "+str(rec.get("surname","")))
        # Address-only page without a number cannot be safely retained as a row.
        if not rec.get("passport_number") and not any(rec.get(k) for k in ("full_name","dob","given_name","surname")):
            if rec.get("address_line_1"):
                notices.append(("error","passport_number","Address page lacks a readable current passport number; cannot assign to a passenger"))
            continue
        safe.append(rec)
    if safe:
        notices.append(("warning","input","Passport copy supplies identity/address only; check travel dates, residence, contacts, nominee and other missing portal fields"))
    elif not any(f=="passport_number" for _,f,_ in notices):
        notices.append(("warning","input","No identifiable passport details could be read; upload a clearer copy"))
    return True,safe,notices


def merge_passport_rows(rows, issue, placeholders=None):
    """Merge only exact current passport numbers with at least one passport page.

    A batch may contain multiple trips for one person. If nonempty source fields
    conflict, preserve the separate rows and leave the choice to the user.
    """
    from collections import defaultdict
    groups=defaultdict(list)
    placeholders=placeholders or {}
    for i,row in enumerate(rows):
        number=normalized_number(row.get("passport_number"))
        if number:groups[number].append(i)
    consumed=set()
    replacements={}
    def is_passport(row):
        return bool(re.search(r"(?i)(?:^|[·; ]+)Passport (?:MRZ|printed|OCR|copy)\b",str(row.get("source_sheet_name",""))))
    def meaningful(k,v):
        return _clean(v) and str(v) != str(placeholders.get(k,""))
    for number,indices in groups.items():
        if len(indices)<2 or not any(is_passport(rows[i]) for i in indices):continue
        group=[rows[i] for i in indices]
        # Do not replace corrected/explicitly supplied values. Placeholder
        # contact defaults can be improved by new source values.
        fields=set().union(*(r.keys() for r in group))-set(PROVENANCE)
        fields.discard("passport_number")
        conflicts=[]
        for k in fields:
            vals={_clean(r.get(k)).casefold() for r in group if meaningful(k,r.get(k))}
            if len(vals)>1:conflicts.append(k)
        if conflicts:
            for r in group:
                issue("warning","duplicate","Same exact passport number has conflicting fields; retain separate rows and review: "+", ".join(sorted(conflicts)),r)
            continue
        merged=dict(group[0])
        merged["passport_number"]=number
        for k in fields:
            vals=[r.get(k) for r in group if meaningful(k,r.get(k))]
            if vals:merged[k]=vals[0]
        for k in PROVENANCE:
            merged[k]="; ".join(dict.fromkeys(x for r in group for x in str(r.get(k,"")).split("; ") if x))
        replacements[indices[0]]=merged
        consumed.update(indices[1:])
        issue("info","duplicate","Matched passport pages/records by exact normalized current passport number; no positional matching used",merged)
    return [replacements.get(i,row) for i,row in enumerate(rows) if i not in consumed]
