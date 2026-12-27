"""Lookup of static, non-passenger PIN reference data.

A compiled public master is used only when its SHA256 matches the workbook.
Edits to the workbook automatically fall back to reading the updated data.
"""
from functools import lru_cache
from pathlib import Path
import gzip
import hashlib
import json
import re
from openpyxl import load_workbook


# Public postal reference additions, used only when workbook has no matching PIN.
# Sources: India Post Haryana/Telangana postal lists; Karnataka GST jurisdiction
# and CBSE school directory; Telangana government transport/RERA district records.
# https://www.indiapost.gov.in/sites/PostalCircles/Haryana/Lists/PostOffices/HR_Pincode_12Nov2020.pdf
# https://www.indiapost.gov.in/sites/PostalCircles/Telangana/Lists/PostOffices/TL_Pincode_12Nov2020.pdf
# https://transport.telangana.gov.in/html/rangareddy.html
# https://gst.karnataka.gov.in/JDNMAPPING/DGSTO-04.pdf
# https://saras.cbse.gov.in/saras/AffiliatedList/AfflicationDetails/830683
SUPPLEMENTAL_PINS = {
    "134116": {"city": "PANCHKULA", "district": "PANCHKULA", "state": "HARYANA", "country": "INDIA"},
    "500084": {"city": "HYDERABAD", "district": "RANGA REDDY", "state": "TELANGANA", "country": "INDIA"},
    "500089": {"city": "HYDERABAD", "district": "RANGA REDDY", "state": "TELANGANA", "country": "INDIA"},
    "560102": {"city": "BENGALURU", "district": "BENGALURU URBAN", "state": "KARNATAKA", "country": "INDIA"},
}


def _normalize_pin(value):
    digits=re.sub(r'\D','',str(value or '').strip())
    return digits[:6] if len(digits)>=6 else ''


def _text(value,default=''):
    return default if value is None else str(value).strip().upper()


def _hash(source):
    return hashlib.sha256(source.read_bytes()).hexdigest()


def _from_workbook(path):
    wb=load_workbook(path,read_only=True,data_only=True)
    try:
        rows=wb.active.iter_rows(values_only=True)
        headers=[str(c or '').strip().lower() for c in next(rows)]
        required=['pincode','statename','districtsname','city','country']
        missing=set(required)-set(headers)
        if missing: raise ValueError('Missing columns in PIN master: '+', '.join(sorted(missing)))
        p,s,d,c,n=[headers.index(x) for x in required]
        result={}
        for row in rows:
            pin=_normalize_pin(row[p])
            if pin:
                result[pin]={'city':_text(row[c]),'district':_text(row[d]),'state':_text(row[s]),'country':_text(row[n],'INDIA')}
        return result
    finally:
        wb.close()


def compile_master(path,output):
    path=Path(path)
    mapping=_from_workbook(path)
    with gzip.open(output,'wt',encoding='utf8') as stream:
        json.dump({'sha256':_hash(path),'pins':mapping},stream,separators=(',',':'),sort_keys=True)
    return len(mapping)


@lru_cache(maxsize=2)
def _load_reference(path,digest):
    # The cache is strictly static reference data, never uploaded passenger data.
    source=Path(path)
    compiled=source.with_suffix('.json.gz')
    if compiled.exists():
        try:
            with gzip.open(compiled,'rt',encoding='utf8') as stream: content=json.load(stream)
            if content.get('sha256')==digest: return content['pins']
        except (OSError,ValueError,KeyError): pass
    return _from_workbook(source)


class PinLookup:
    def __init__(self,pin_master_path):
        source=Path(pin_master_path).resolve()
        self.pin_map=_load_reference(str(source),_hash(source))

    @staticmethod
    def _normalize_pin(value): return _normalize_pin(value)

    def get_location(self,pincode):
        pincode=_normalize_pin(pincode)
        if not pincode:return {}
        return dict(self.pin_map.get(pincode,SUPPLEMENTAL_PINS.get(pincode,{'city':'','district':'','state':'','country':''})))


if __name__=='__main__':
    import argparse
    p=argparse.ArgumentParser(description='Compile the static PIN workbook for faster startup')
    p.add_argument('workbook',nargs='?',default='pin_master.xlsx')
    args=p.parse_args();source=Path(args.workbook);print('Compiled',compile_master(source,source.with_suffix('.json.gz')),'PINs')
