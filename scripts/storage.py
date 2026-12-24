"""HTTP collection and immutable, content-addressed source snapshots."""
from pathlib import Path
from datetime import datetime, timezone
import hashlib
import json
import logging
import os
import time

import requests

ROOT = Path(__file__).resolve().parents[1]
META = ROOT / 'logs' / 'downloads.json'
CACHE = {}

def now():
    return datetime.now(timezone.utc).isoformat(timespec='seconds')

def digest(data):
    return hashlib.sha256(data).hexdigest()

def initialize():
    for folder in ('rosstat','emiss','rospotrebnadzor','additional_sources','google_trends','yandex_wordstat'):
        (ROOT / 'data/raw' / folder).mkdir(parents=True, exist_ok=True)
    for folder in ('documentation','data/extracted','logs'):
        (ROOT / folder).mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=ROOT / 'logs/collection.log', level=logging.INFO,
                        format='%(asctime)sZ %(levelname)s %(message)s')
    logging.Formatter.converter = time.gmtime
    if META.exists():
        CACHE.update(json.loads(META.read_text(encoding='utf-8')))

def checkpoint():
    tmp = META.with_suffix('.tmp')
    tmp.write_text(json.dumps(CACHE, ensure_ascii=False, indent=2),encoding='utf-8')
    os.replace(tmp,META)

def save(key,folder,ext,data,url,stamp=None):
    sha=digest(data)
    local=Path('data/raw') / folder / f'{key}_{sha[:12]}.{ext}'
    path=ROOT/local
    if path.exists() and digest(path.read_bytes()) != sha:
        raise ValueError(f'Поврежден оригинал {local}')
    if not path.exists():
        path.write_bytes(data)
    rec=dict(file=local.as_posix(),sha256=sha,bytes=len(data),time=stamp or now(),url=url,status='получено')
    previous=CACHE.get(key,{})
    if previous.get('file') and previous.get('file')!=rec['file']:
        history=ROOT / 'logs' / 'previous_snapshots.json'
        records=json.loads(history.read_text(encoding='utf-8')) if history.exists() else {}
        records[previous['file']]=previous
        temp=history.with_suffix('.tmp')
        temp.write_text(json.dumps(records,ensure_ascii=False,indent=2),encoding='utf-8')
        temp.replace(history)
    CACHE[key]=rec
    checkpoint()
    logging.info('SAVED %s %s %s',key,len(data),local)
    return rec

def fetch(key, folder, ext, url, *, params=None, payload=None, headers=None, offline=False, refresh=False):
    old=CACHE.get(key,{})
    if old.get('file') and (ROOT/old['file']).exists() and (offline or not refresh):
        data=(ROOT/old['file']).read_bytes()
        if digest(data)!=old['sha256']:
            raise ValueError(f'Контрольная сумма изменилась: {key}')
        return old
    if offline:
        return (dict(status='файл отсутствует',url=url) if old.get('file') else old) or dict(status='нет снимка',url=url)
    address=requests.Request('GET',url,params=params).prepare().url
    method='POST' if payload is not None else 'GET'
    try:
        for attempt in range(3):
            try:
                r=requests.request(method,url,params=params,json=payload,headers=headers,timeout=(8,35))
            except (requests.Timeout,requests.ConnectionError):
                if attempt==2 or method=='POST': raise
                time.sleep(2**attempt)
                continue
            if r.status_code not in (429,500,502,503,504) or attempt==2 or method=='POST':
                break
            wait=r.headers.get('Retry-After',str(2**attempt))
            if not wait.isdigit() or int(wait)>30: break
            time.sleep(int(wait))
        r.raise_for_status()
        data=r.content
        if not data: raise ValueError('пустой ответ')
        if ext=='json': r.json()
        if ext=='docx' and not data.startswith(b'PK'):raise ValueError('Файл не является DOCX')
        if ext=='jpg' and not data.startswith(b'\xff\xd8'):raise ValueError('Файл не является JPEG')
        if ext=='pdf' and not data.startswith(b'%PDF-'): raise ValueError('вместо PDF получен другой формат')
        if ext=='html' and b'<html' not in data[:6000].lower(): raise ValueError('нет HTML')
        return save(key,folder,ext,data,r.url)
    except (ValueError,requests.RequestException) as e:
        logging.warning('FAILED %s %s',key,str(e))
        if old.get('file'):
            return old
        rec=dict(status='ошибка',reason=str(e),url=address,attempted_at=now())
        CACHE[key]=rec
        checkpoint()
        return rec
