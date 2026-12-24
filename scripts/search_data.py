"""Authenticated official Wordstat and import of unchanged Google Explore CSVs."""
import calendar
import csv
import hashlib
import io
import json
import os
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urlparse,parse_qs

from storage import ROOT, CACHE, fetch, save, now

BASE='https://searchapi.api.cloud.yandex.net/v2/wordstat/'
JOBS=ROOT/'logs/search_jobs.json'

def period_end(start,grain):
    if grain=='week': return start+timedelta(days=6)
    if grain=='day': return start
    return start.replace(day=calendar.monthrange(start.year,start.month)[1])

def full_periods(a,b,grain):
    if grain=='week':
        return a+timedelta(days=(-a.weekday())%7), b-timedelta(days=(b.weekday()+1)%7)
    if grain!='month':raise ValueError('wordstat_period: week или month')
    first=a if a.day==1 else period_end(a,'month')+timedelta(days=1)
    last=b if b==period_end(b,'month') else b.replace(day=1)-timedelta(days=1)
    return first,last

def job_id(prefix,fields):
    return prefix+'_'+hashlib.sha256(json.dumps(fields,sort_keys=True,ensure_ascii=False).encode()).hexdigest()[:16]

def jobs():
    return json.loads(JOBS.read_text()) if JOBS.exists() else {}

def remember(key,meta):
    data=jobs();data[key]=meta
    temp=JOBS.with_suffix('.tmp')
    temp.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    temp.replace(JOBS)

def region_labels(nodes):
    labels={}
    for n in nodes:
        labels.setdefault(n['label'].strip().casefold(),set()).add(str(n['id']))
        for label,ids in region_labels(n.get('children',[])).items():
            labels.setdefault(label,set()).update(ids)
    return labels

def wordstat(cfg):
    key,folder=os.getenv('WORDSTAT_API_KEY'),os.getenv('YANDEX_FOLDER_ID')
    if not key or not folder: raise ValueError('Нужны WORDSTAT_API_KEY и YANDEX_FOLDER_ID')
    headers={'Authorization':'Api-Key '+key}
    tree=fetch('wordstat_regions','yandex_wordstat','json',BASE+'getRegionsTree',payload={'folderId':folder},headers=headers)
    if not tree.get('file'): raise ValueError(tree.get('reason','Не получено дерево регионов'))
    labels=region_labels(json.loads((ROOT/tree['file']).read_bytes())['regions'])
    a,b=full_periods(date.fromisoformat(cfg['start']),date.fromisoformat(cfg['end']),cfg['wordstat_period'])
    if a>b: raise ValueError('В окне нет полного периода')
    import logging,time
    for reg in cfg['regions']:
        ids=labels.get(reg.get('wordstat_label',reg['name']).casefold(),set())
        if len(ids)!=1:
            logging.warning('Wordstat: точная территория не подтверждена: %s',reg['name']);continue
        region_id=next(iter(ids))
        for query in cfg['queries']:
            payload=dict(regions=[region_id],phrase=query,fromDate=str(a)+'T00:00:00Z',toDate=str(b)+'T00:00:00Z',
                         devices=['DEVICE_ALL'],period={'week':'PERIOD_WEEKLY','month':'PERIOD_MONTHLY'}[cfg['wordstat_period']])
            k=job_id('yd',payload)
            meta=dict(region=reg['name'],query=query,grain=cfg['wordstat_period'],kind='wordstat',request=payload,url=BASE+'dynamics')
            remember(k,meta)
            r=fetch(k,'yandex_wordstat','json',meta['url'],payload={**payload,'folderId':folder},headers=headers)
            if not r.get('file'):
                reason=r.get('reason','ошибка')
                if any(c in reason for c in ('401','403','429','503')):raise ValueError(reason)
            time.sleep(1)

def google_csv(data,meta):
    rows=list(csv.reader(io.StringIO(data.decode('utf-8-sig',errors='strict'))))
    names={'week':'week','неделя':'week','month':'month','месяц':'month','day':'day','день':'day'}
    head=next(i for i,row in enumerate(rows) if len(row)>1 and row[0].strip().lower() in names)
    header=rows[head]
    queries=meta.get('queries') or [meta['query']]
    labels=[q+': ('+meta['header_region']+')' for q in queries]
    if [v.casefold() for v in header[1:]]!=[v.casefold() for v in labels]:
        raise ValueError('Заголовок CSV не соответствует запросам или региону')
    grain=names[header[0].strip().lower()]
    for idx,row in enumerate(rows[head+1:],head+2):
        if not row or not any(row):continue
        if len(row)!=len(header):raise ValueError('Неверное число полей CSV')
        d=row[0].strip()
        match=re.fullmatch(r'(\d{4}-\d{2}(?:-\d{2})?)(?:\s*[-–]\s*(\d{4}-\d{2}-\d{2}))?',d)
        if not match:raise ValueError('Не распознана дата '+d)
        start=date.fromisoformat(match[1]+'-01' if len(match[1])==7 else match[1])
        end=date.fromisoformat(match[2]) if match[2] else period_end(start,grain)
        for phrase,title,raw in zip(queries,header[1:],row[1:]):
            s=raw.strip()
            if s in ('<1','< 1',''): val=None
            elif s.isdigit() and 0<=int(s)<=100: val=int(s)
            else: raise ValueError('Неверный индекс '+s)
            yield start,end,grain,phrase,'index_0_100',val,'значение источника '+(s or '(пусто)'),f'CSV строка {idx}; {title}'


def import_google(cfg,manifest):
    mfile=Path(manifest).resolve(); regs={r['name']:r['google'] for r in cfg['regions']}
    for spec in json.loads(mfile.read_text(encoding='utf-8')):
        phrases=spec.get('queries') or [spec['query']];region=spec['region'];u=urlparse(spec['url']);q=parse_qs(u.query)
        if region not in regs or not set(phrases)<=set(cfg['queries']):raise ValueError('Неизвестный регион или запрос')
        if u.scheme!='https' or u.hostname not in ['trends.google.com','trends.google.ru'] or u.path.rstrip('/')!='/trends/explore' or q.get('geo')!=[regs[region]] or q.get('q')!=[','.join(phrases)]:
            raise ValueError('Проверьте ссылку Explore и параметры geo, q')
        if not spec.get('header_region','').strip():raise ValueError('Укажите название территории в заголовке CSV')
        exported=datetime.fromisoformat(spec['exported_at'])
        if exported.tzinfo is None:raise ValueError('Укажите часовой пояс времени выгрузки')
        data=(mfile.parent/spec['file']).read_bytes()
        meta={k:spec[k] for k in ('region','url','header_region','exported_at')}
        meta.update(kind='google',queries=phrases,query=' | '.join(phrases))
        observations=list(google_csv(data,meta))
        if not observations:raise ValueError('В файле нет наблюдений')
        k=job_id('gt',[meta['url'],hashlib.sha256(data).hexdigest()])
        save(k,'google_trends','csv',data,spec['url'],spec['exported_at']);remember(k,meta)
