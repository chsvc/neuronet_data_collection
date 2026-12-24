"""Conservative extraction from explicitly dated regional bulletins."""
from datetime import date,timedelta
from decimal import Decimal
import io
import json
import re
import zipfile
from xml.etree import ElementTree as ET

from bs4 import BeautifulSoup
from pypdf import PdfReader

MONTHS='января февраля марта апреля мая июня июля августа сентября октября ноября декабря'.split()
MONTH='(?:'+'|'.join(MONTHS)+')'
RANGE=re.compile(r'(?<!\d)(\d{1,2})\s*('+MONTH+r')?\s*(?:по|[-–—])\s*(\d{1,2})\s+('+MONTH+r')\s*(20\d\d)',re.I)
NUMBER=re.compile(r'(?:зарегистрирован[а-я]*|зарегистрировал[аи]?)\s+([0-9][0-9 ,\.]*?)\s*(тыс(?:\.|яч[аиуы]?)?)?\s*(?:случа[яйеёв]*|заболевших)\s+(?:заболевани[яй]\s+)?(острыми респираторными [а-я ]{0,30}|острых респираторных [а-я ]{0,30}|гриппа и ОРВИ|ОРВИ(?: и гриппом)?)',re.I)
def norm(t):
    return ' '.join(t.replace('\xad','').split())
def visible(s):
    return norm(BeautifulSoup(s,'html.parser').get_text(' ',strip=True))
def paragraphs(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        doc=ET.fromstring(z.read('word/document.xml'))
    ns='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    return norm(' '.join(''.join(n.text or '' for n in p.iter(ns+'t')) for p in doc.iter(ns+'p')))
def as_number(s):
    return Decimal(s.replace(' ','').replace(',','.'))
def parse_range(m):
    year=int(m[5]); m2=MONTHS.index(m[4].lower())+1
    m1=MONTHS.index((m[2] or m[4]).lower())+1
    start=date(year-int(m1>m2),m1,int(m[1]));end=date(year,m2,int(m[3]))
    return start,end
def points(t,published,region):
    t=norm(t)
    for m in NUMBER.finditer(t):
        near=t[max(0,m.start()-250):m.start()]
        dates=list(RANGE.finditer(near))
        if not dates: continue
        d=dates[-1]
        if len(near)-d.end()>48:continue
        try: start,end=parse_range(d)
        except ValueError: continue
        if start.weekday()!=0 or end-start!=timedelta(days=6) or not 0<=(published-end).days<=24:continue
        context=near[d.start():]+t[m.start():m.end()]
        # A municipality can appear in the same report. Require a local scope marker.
        if region=='Свердловская область':
            prefix=near[max(0,d.start()-95):]
            if not ('Свердловской области' in prefix or 'в регионе' in prefix or 'в области' in prefix.lower()):continue
            if re.search('Екатеринбург|Серовском|городе|районе',prefix,re.I):continue
        raw=m[1].strip();val=as_number(raw)*(1000 if m[2] else 1)
        label=m[3].lower()
        if 'грипп' in label: name='Грипп и ОРВИ'
        elif 'вирусн' in label or 'орви' in label:name='ОРВИ'
        else:name='ОРИ'
        precision='опубликовано в тыс. случаев' if m[2] else 'случаи'
        yield start,end,'week',name,'cases',int(val),precision,context
        rate=re.match(r'\s*\(\s*(\d+(?:[,.]\d+)?)\s+случа[а-я]*\s+на\s+10\s+тыс',t[m.end():],re.I)
        if rate:
            yield start,end,'week',name,'per_10000',float(as_number(rate[1])),'опубликованный показатель',context+rate[0]
def moscow(data,year):
    for pg,page in enumerate(PdfReader(io.BytesIO(data)).pages,1):
        t=norm(page.extract_text() or '')
        pattern=(rf'В {year} году в Москве гриппом и (?:ОРВИ|ОРИ) заболело ([\d ]+) человек\s*\(показатель заболеваемости составил ([\d ,]+) на 100 000 населения\), в том числе гриппом\s*[—–-]\s*([\d ]+) человек\s*\(показатель заболеваемости\s*[—–-]\s*([\d ,]+) на 100 000 населения')
        m=re.search(pattern,t,re.I)
        if m:
            joint='Грипп и ОРВИ' if 'гриппом и ОРВИ' in m[0] else 'Грипп и ОРИ'
            for disease,unit,num in [(joint,'cases',m[1]),(joint,'per_100000',m[2]),('Грипп','cases',m[3]),('Грипп','per_100000',m[4])]:
                yield date(year,1,1),date(year,12,31),'year',disease,unit,float(as_number(num)),'отчётный год',f'PDF, стр. {pg}'
            return
    raise ValueError(f'Абзац годового доклада {year} не распознан')
