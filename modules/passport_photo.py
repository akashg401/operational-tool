"""Bounded local recovery for full-open passport photographs.

MRZ text is localized from OCR word coordinates. Each recovered document and
birth date must satisfy the ICAO check digits; dates with ambiguous centuries
must be confirmed by the photographed printed four-digit date. No photo,
transcription or intermediate image is written to disk.
"""
import csv
import io
import os
import re
import subprocess
import time

from modules.passport_intake import _checksum, _dob_candidates, normalized_number


def _ocr(image, deadline, *, mrz=False, psm=6, boxes=False, whitelist=None):
    if deadline-time.monotonic()<1:
        return "" if not boxes else []
    data=io.BytesIO();image.save(data,format="PNG")
    args=["tesseract","stdin","stdout","-l","eng","--psm",str(psm)]
    if mrz:
        args+=["-c","tessedit_char_whitelist=ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789<"]
        if not boxes:args+=["-c","load_system_dawg=0","-c","load_freq_dawg=0"]
    if whitelist:args+=["-c","tessedit_char_whitelist="+whitelist]
    if boxes:args+=["tsv"]
    try:
        result=subprocess.run(args,input=data.getvalue(),stdout=subprocess.PIPE,stderr=subprocess.PIPE,
                              timeout=max(1,deadline-time.monotonic()),check=True,
                              env={**os.environ,"OMP_THREAD_LIMIT":"1"})
    except (subprocess.TimeoutExpired,subprocess.CalledProcessError,OSError):
        return [] if boxes else ""
    text=result.stdout.decode("utf-8",errors="replace")
    if not boxes:return text
    groups={}
    for word in csv.DictReader(io.StringIO(text),delimiter="\t"):
        s=(word.get("text") or "").strip()
        if s:
            groups.setdefault(tuple(word.get(k) for k in ("block_num","par_num","line_num")),[]).append(word)
    lines=[]
    for words in groups.values():
        words.sort(key=lambda w:int(w["left"]))
        s="".join(w["text"] for w in words)
        left=min(int(w["left"]) for w in words);right=max(int(w["left"])+int(w["width"]) for w in words)
        top=min(int(w["top"]) for w in words);bottom=max(int(w["top"])+int(w["height"]) for w in words)
        lines.append((s,left,top,right,bottom))
    return lines


def _contrast(image, scale=2, threshold=False):
    from PIL import Image,ImageFilter
    import numpy as np
    image=image.resize((image.width*scale,image.height*scale),Image.Resampling.LANCZOS)
    arr=np.asarray(image,dtype="int16")
    bg=np.asarray(image.filter(ImageFilter.GaussianBlur(12)),dtype="int16")
    return Image.fromarray(np.uint8(np.where(arr<bg-15,0,255) if threshold else np.clip((arr-bg)*4+200,0,255)))


def _core(line):
    line=re.sub(r"\s","",line.upper())
    found=set()
    # Ignore only a bounded prefix of stray OCR edge symbols; never insert,
    # replace or change a digit. Require exact, independently checked fields.
    for shift in range(min(4,max(0,len(line)-27))):
        v=line[shift:]
        if not re.fullmatch(r"[A-Z0-9<]{9}\d[A-Z0-9<]{3}\d{6}\d[MF<X]\d{6}\d",v[:28]):continue
        if not _checksum(v[:9],v[9]) or not _checksum(v[13:19],v[19]):continue
        num=normalized_number(v[:9].rstrip("<"))
        if num and re.fullmatch(r"[A-Z]{1,2}\d{6,7}",num):
            found.add((num,v[13:19],v[20],v[10:13]))
    return next(iter(found)) if len(found)==1 else None


def _name_candidates(lines, printed):
    """Extract only legible name parts; require a separator and corroboration
    for an incomplete/noisy name line. No character substitutions."""
    tokens=set(re.findall(r"(?<![A-Za-z])[A-Z]{2,}(?![A-Za-z])",printed))
    candidates={}
    for line in lines:
        line=re.sub(r"\s","",line.upper())
        if len(line)<15 or "<<" not in line[5:]:
            continue
        surn,given=line[5:].split("<<",1)
        if not re.fullmatch(r"[A-Z]+(?:<[A-Z]+)*",surn):
            continue
        # Complete trailing filler delimiter: name ended at that point.
        first=given.split("<<",1)[0].strip("<")
        if not first:continue
        parts=first.split("<")
        if not all(re.fullmatch(r"[A-Z]+",p) for p in parts):continue
        # Printed words corroborate the name and can delimit corrupted filler.
        verified=[]
        for part in parts:
            if part in tokens:verified.append(part)
            else:break
        if not verified and surn in tokens and parts:
            # Security-pattern interference may turn the trailing filler
            # glyphs into a long alphabetic run. Accept an exact, separately
            # printed given-name token only when the MRZ also begins with it
            # and the surname is independently present in the printed crop.
            prefixes=[t for t in tokens if len(t)>=4 and parts[0].startswith(t) and len(parts[0])-len(t)>=8]
            if len(prefixes)==1:verified=prefixes
        if verified and (line.startswith("P<") or surn in tokens):
            name=" ".join(verified+[" ".join(surn.split("<"))])
            candidates[name]=max(candidates.get(name,0),3+len(verified))
        if line.startswith("P<") and "<<" in given and all(len(p)>=2 for p in parts):
            name=" ".join(parts+[" ".join(surn.split("<"))])
            candidates[name]=max(candidates.get(name,0),2+sum(p in tokens for p in parts))
    if not candidates:return ""
    score=max(candidates.values());winners=[n for n,s in candidates.items() if s==score]
    return winners[0] if len(winners)==1 else ""


def recover_open_photo(image, deadline):
    """Return explicit, reviewable field-value text or empty on uncertain OCR.
    The normal parser remains the default for other document/image layouts."""
    from PIL import Image,ImageOps
    if image.height<image.width*1.20:return ""
    gray=ImageOps.grayscale(image)
    # Full open books may have visa stamps above the document page. Localize
    # the MRZ only within the lower 60%, rather than reading the whole book.
    offset=int(gray.height*.406)
    lower=ImageOps.autocontrast(gray.crop((0,offset,gray.width,gray.height)))
    scale=min(1.5,1800/max(lower.size))
    lower=lower.resize((round(lower.width*scale),round(lower.height*scale)),Image.Resampling.LANCZOS)
    lines=_ocr(lower,min(deadline,time.monotonic()+10),mrz=True,boxes=True)
    if not lines:
        lines=_ocr(lower,min(deadline,time.monotonic()+5),mrz=True,boxes=True,psm=11)
    pairs=[]
    for i,(s,x,y,r,b) in enumerate(lines):
        s=re.sub(r"\s","",s)
        # Positionally structured date/nationality and at least 28 symbols;
        # check digits will be validated after single-line recognition.
        if len(s)<28 or sum(c.isdigit() for c in s[:32])<13:
            continue
        for t,l,top,right,bottom in reversed(lines[max(0,i-3):i]):
            if len(t)>=20 and "<<" in t and 0<y-top<max(30,(b-y)*3):
                pairs.append(((t,l,top,right,bottom),(s,x,y,r,b)));break
    for first,second in pairs:
        def bounds(line):
            _,x,y,r,b=line;return x/scale,y/scale+offset,r/scale,b/scale+offset
        lx,y1,rx,b1=bounds(first); x2,y2,r2,b2=bounds(second)
        # The number line is usually the more accurately detected span.
        x=max(int(gray.width*.035),int(x2));r=min(int(gray.width*.94),int(r2));w=r-x
        if x2<gray.width*.035:
            x=int(gray.width*.06);r=int(gray.width*.88);w=r-x
        if w<gray.width*.45:continue
        pad=max(6,int(w*.012))
        def line_image(y,b):
            return gray.crop((max(0,x-pad),max(0,int(y)-pad),min(gray.width,r+pad),min(gray.height,int(b)+pad)))
        second_img=line_image(y2,min(b2,y2+w*.066))
        cores={c for row in [second[0]] if (c:=_core(row))}
        if not cores:
            cores={c for row in [_ocr(_contrast(second_img,3),min(deadline,time.monotonic()+6),mrz=True,psm=7)] if (c:=_core(row))}
        if not cores:
            cores={c for row in [_ocr(ImageOps.autocontrast(second_img.resize((second_img.width*2,second_img.height*2))),min(deadline,time.monotonic()+6),mrz=True,psm=7)] if (c:=_core(row))}
        if not cores:
            # Edge artifacts can distort the TSV line box. Re-read with
            # a slightly larger left/right margin and tightly bounded height.
            alternative=gray.crop((max(0,int(gray.width*.045)),max(0,int(y2)-8),min(gray.width,int(gray.width*.89)),min(gray.height,int(y2+w*.072)+8)))
            cores={c for row in [_ocr(_contrast(alternative,3),min(deadline,time.monotonic()+6),mrz=True,psm=7)] if (c:=_core(row))}
        identities={c[:3] for c in cores}
        if len(identities)!=1:continue
        number,dob6,sex=next(iter(identities))
        nationality_codes={c[3] for c in cores}
        nationality=next(iter(nationality_codes)) if len(nationality_codes)==1 else ""
        # Prioritize the printed birth date for ambiguous two-digit MRZ
        # years; keep these targeted crops small enough for free hosting.
        x0=max(0,int(x+w*.27));x1=min(gray.width,int(r+w*.04))
        def printed_region(lo,hi,right=x1):
            return gray.crop((x0,max(0,int(y1-w*lo)),right,max(1,int(y1-w*hi))))
        dates=_dob_candidates(dob6)
        date_text=_ocr(_contrast(printed_region(.30,.18),2),min(deadline,time.monotonic()+5),psm=11,whitelist="0123456789/.- ")
        if len(dates)>1 and not re.search(r"\d{2}/\d{2}/\d{4}",date_text):
            date_text+=" "+_ocr(_contrast(printed_region(.37,.19),2),min(deadline,time.monotonic()+5),psm=11,whitelist="0123456789/.- ")
        candidates=set(re.findall(r"(?<!\d)\d{2}[/. -]\d{2}[/. -]\d{4}(?!\d)",date_text))
        matches={v for v in dates if v in {re.sub(r"[. -]","/",c) for c in candidates}}
        dob=next(iter(matches)) if len(matches)==1 else dates[0] if len(dates)==1 else ""
        printed=_ocr(_contrast(printed_region(.43,.28,min(x1,int(x+w*.87))),2),min(deadline,time.monotonic()+5),psm=11)
        first_img=line_image(y1,b1)
        raw1=[first[0]]
        name=_name_candidates(raw1,printed)
        if not name:
            raw1.append(_ocr(_contrast(first_img,3),min(deadline,time.monotonic()+5),mrz=True,psm=7))
            name=_name_candidates(raw1,printed)
        if not name:
            printed+=" "+_ocr(_contrast(printed_region(.53,.26),2),min(deadline,time.monotonic()+5),psm=11)
            raw1.append(_ocr(_contrast(first_img,2,threshold=True),min(deadline,time.monotonic()+5),mrz=True,psm=7))
            name=_name_candidates(raw1,printed)
        fields=["Passport","Issuing State",f"Passport Number: {number}"]
        if dob:fields.append(f"Date of Birth: {dob}")
        if sex in ("M","F","X"):fields.append(f"Sex: {sex}")
        if name:fields.append(f"Full Name: {name}")
        if nationality=="IND":fields.append("Nationality: INDIAN")
        return "\n".join(fields)
    return ""
