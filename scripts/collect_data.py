"""Rebuild the regional data release from sources or the bundled snapshots."""
import argparse
import calendar
import json
import logging
import re
from collections import defaultdict
from datetime import date,datetime,timedelta,timezone
from pathlib import Path
from urllib.parse import urlparse, parse_qs

import pandas as pd
from dotenv import load_dotenv
from openpyxl.styles import Alignment,Font,PatternFill
from openpyxl.utils import get_column_letter

from storage import ROOT,CACHE,fetch,initialize,digest
from extract import moscow,paragraphs,visible,points
from panel import make_panel
from search_data import google_csv,import_google,jobs,period_end,wordstat

COLS=['region','period_start','period_end','frequency','indicator','unit','value','precision','source_id','source_kind','source_url','source_file','locator']
REG=['ID источника','название источника','организация','название набора данных','ссылка на страницу источника','прямая ссылка на файл или API','регион','заболевание или поисковый запрос','дата начала периода','дата окончания периода','периодичность','единицы измерения','дата и время выгрузки','способ получения','название сохранённого файла','количество строк','статус выгрузки','ограничения','комментарий','SHA-256','дата проверки доступа']
D=ROOT/'documentation'
X=ROOT/'data/extracted'

def workbook(path,sheets):
    with pd.ExcelWriter(path,engine='openpyxl') as writer:
        for name,frame in sheets.items():
            frame.to_excel(writer,sheet_name=name,index=False)
            sh=writer.sheets[name];sh.freeze_panes='B2';sh.auto_filter.ref=sh.dimensions
            for cell in sh[1]:
                cell.font=Font(name='Calibri',size=11,color='FFFFFF',bold=True)
                cell.fill=PatternFill('solid',fgColor='164761')
                cell.alignment=Alignment(wrap_text=True,vertical='center')
            sh.row_dimensions[1].height=34
            for i,column in enumerate(frame,1):
                lengths=frame[column].dropna().astype(str).str.len()
                width=min(72,max(13,len(column)+2,int(lengths.quantile(.75))+2 if len(lengths) else 0))
                sh.column_dimensions[get_column_letter(i)].width=width

def csvfile(frame,path):
    frame.to_csv(path,index=False,encoding='utf-8-sig',float_format='%.10g')

def readj(path):return json.loads(Path(path).read_text(encoding='utf-8-sig'))

def observed(region,seq,key,kind,url,file):
    for start,end,grain,name,unit,value,precision,locator in seq:
        yield dict(zip(COLS,[region,str(start),str(end),grain,name,unit,value,precision,key,kind,url,file,locator]))

def iso(yr,w):
    return date.fromisocalendar(yr,w,1),date.fromisocalendar(yr,w,7)

def gis_records(data,reg):
    for item in data['data']:
        if not item['StrRegions'].startswith({'Республика Татарстан':'16','Московская область':'50'}.get(reg,'!')):continue
        pub=datetime.fromtimestamp(int(item['CreateTime'])/1e7,timezone.utc).date()
        if pub.year<2022:continue
        t=visible(item['FullText']);id=item['ID'];src='https://zpp.rospotrebnadzor.ru/news/regional/'+id
        if reg=='Республика Татарстан':
            for point in points(t,pub,reg):yield src,point
            if id=='481550' and 'За 5 неделю 2024 года' in t:
                m=re.search(r'Зарегистрировано ([\d ]+) случа[а-я]+ гриппа и ОРВИ',t)
                if m:yield src,(*iso(2024,5),'week','Грипп и ОРВИ','cases',int(m[1].replace(' ','')),'случаи','Выпуск '+id+', 5-я неделя')
        if reg=='Московская область' and id in ('435688','439261'):
            rate=re.search(r'показатель составил ([\d,]+) на 10 тыс',t)
            week=re.search(r'на прошедшей (\d+) неделе',t)
            if rate and week:yield src,(*iso(pub.year,int(week[1])),'week','Грипп и ОРВИ','per_10000',float(rate[1].replace(',','.')),'опубликованный показатель','Выпуск '+id+', эпидемиологическая сводка')

def extract_resource(spec,rec,bulletins):
    k,kind=spec['key'],spec['kind'];f=rec['file'];r=spec['region'];data=(ROOT/f).read_bytes()
    if kind=='moscow':yield from observed(r,moscow(data,int(k[-4:])),k,'официальный PDF',spec['url'],f)
    if kind=='doc':
        p=bulletins[k]
        yield from observed(r,points(paragraphs(data),date.fromisoformat(p['published']),r),k,'муниципальный бюллетень DOCX',p['page'],f)
    if kind=='serov':
        for article in json.loads(data):
            if 'Свердловской области' not in article['title']['rendered']:continue
            yield from observed(r,points(visible(article['content']['rendered']),date.fromisoformat(article['date'][:10]),r),k,'муниципальный архив JSON',article['link'],f)
    if kind=='gis':
        for url,point in gis_records(json.loads(data),r):
            yield from observed(r,[point],k,'официальная сводка / ГИС ЗПП',url,f)
    if kind=='figure':
        # Transcribed from Demoscope, Appendix 2 Fig. 3. Guard against changed images.
        if digest(data)!=FIGURE_SHA: raise ValueError('Изменилось изображение Вордстата, требуется повторная сверка')
        for region,count in [('Москва',123736),('Санкт-Петербург',46619),('Свердловская область',32325),('Краснодарский край',27472)]:
            yield from observed(region,[('2024-10-19','2024-11-19','custom','грипп','queries',count,'опубликованный счётчик','Приложение 2, рис. 3, строка '+region+', столбец «Число запросов»')],k,'Wordstat / вторичная публикация',spec['page'],f)

def run(args):
    initialize();load_dotenv(ROOT/'.env')
    cfg=readj(args.config);allowed={r['name'] for r in cfg['regions']}
    if date.fromisoformat(cfg['start'])>date.fromisoformat(cfg['end']):raise ValueError('Перепутаны границы периода')
    if args.wordstat:
        try:wordstat(cfg)
        except (ValueError,KeyError) as e:logging.warning('Wordstat: %s',e);print('Wordstat:',e)
    if args.import_trends:import_google(cfg,args.import_trends)
    catalog=readj(D/'resources.json');bulletins={a['key']:a for a in readj(D/'bulletin_catalog.json')}
    info={};med=[];search=[];issues=[]
    for spec in catalog:
        k=spec['key'];kind=spec['kind'];r=spec['region']
        rec=CACHE.get(k,{})
        if r not in allowed and r in KNOWN:continue
        if kind!='access' and k!='google_pilot':
            eligible=not args.only or k in args.only
            offline=args.offline or not eligible or (rec.get('status')=='ошибка' and not args.retry_missing)
            rec=fetch(k,spec['folder'],spec['ext'],spec['url'],offline=offline,refresh=args.refresh and eligible)
        info[k]=(spec,rec)
        if not rec.get('file') or kind in ('index','reference','access'):continue
        try:
            target=search if kind=='figure' else med
            target.extend(extract_resource(spec,rec,bulletins))
        except (KeyError,ValueError,IndexError) as e:
            issues.append({'source_id':k,'issue':str(e)})
    for p in sorted((D/'published_extracts').glob('*.json')):
        d=readj(p);k=d['key'];r=d['region']
        if r not in allowed:continue
        file=p.relative_to(ROOT).as_posix()
        spec=dict(key=k,org=d['organization'],region=r,title=d.get('title','Таблица заболеваемости' if k.startswith(('kras','petrostat')) else 'Недельная сводка'),kind='evidence',page=d['url'],url=d['url'],limit='Сохранена числовая выписка; статус прямого GET: '+str(d.get('direct_request',{}).get('status',d.get('direct_request',{}).get('error','нет проверки'))))
        rec=dict(file=file,sha256=digest(p.read_bytes()),time=d['recorded'],status='выписка',attempted_at=d.get('direct_request',{}).get('time',''))
        # Prefer the official original if a byte download succeeded.
        original=CACHE.get('original_'+k,{})
        if args.retry_missing and not args.offline and (not args.only or k in args.only):
            url=d['url'].split('#')[0]
            ext='pdf' if urlparse(url).path.lower().endswith('.pdf') else 'html'
            folder='rosstat' if d['organization'].startswith('Росстат') else 'rospotrebnadzor'
            original=fetch('original_'+k,folder,ext,url,refresh=args.refresh)
        if original.get('file'):
            rec={**original,'status':'получено + сверенная выписка'}
            spec['limit']='Оригинал и отдельная числовая выписка в documentation/published_extracts.'
        info[k]=(spec,rec)
        for row in d['rows']:
            med.extend(observed(r,[(*row,d['locator'])],k,'выписка из публикации',d['url'],file))
    # One normalization window per region and phrase. Prefer an exact match
    # to the configured collection window, then a smaller covering window.
    best_google={}
    selected_jobs=jobs()
    for key,job in selected_jobs.items():
        if job['kind']!='google' or not CACHE.get(key,{}).get('file'):continue
        dates=parse_qs(urlparse(job['url']).query).get('date',[''])[0].split()
        if len(dates)!=2 or dates[0]>cfg['start'] or dates[1]<cfg['end']:continue
        width=(date.fromisoformat(dates[1])-date.fromisoformat(dates[0])).days
        for phrase in job.get('queries',[job['query']]):
            rank=(-width,CACHE[key]['time'],key)
            pair=job['region'],phrase
            if pair not in best_google or rank>best_google[pair]:best_google[pair]=rank
    latest_by_url={}
    for key,job in sorted(jobs().items(),key=lambda x:CACHE.get(x[0],{}).get('time','')):
        if job['kind']=='google' and CACHE.get(key,{}).get('file'):latest_by_url[job['url']]=key
    latest_google=set(latest_by_url.values())
    for k,j in jobs().items():
        if j['kind']=='google' and k not in latest_google:continue
        if j['region'] not in allowed or not set(j.get('queries',[j['query']])).intersection(cfg['queries']):continue
        rec=CACHE.get(k,{})
        spec=dict(key=k,org='Google' if j['kind']=='google' else 'Яндекс',region=j['region'],title=j['query'],kind=j['kind'],page=j['url'],url=j['url'],limit='См. параметры конкретной выгрузки в logs/search_jobs.json.')
        info[k]=(spec,rec)
        if not rec.get('file'):continue
        data=(ROOT/rec['file']).read_bytes()
        if j['kind']=='google':
            rows=(row for row in google_csv(data,j) if best_google.get((j['region'],row[3]),(None,))[-1]==k)
        else:
            rows=[]
            for n,item in enumerate(json.loads(data)['results']):
                t=date.fromisoformat(item['date'][:10])
                rows.append((t,period_end(t,j['grain']),j['grain'],j['query'],'queries',int(item['count']),'число запросов','results['+str(n)+']'))
        search.extend(observed(j['region'],rows,k,j['kind'],j['url'],rec['file']))
    def scope(rows):
        return [r for r in rows if r['region'] in allowed and cfg['start']<=r['period_start']<=r['period_end']<=cfg['end']]
    med=scope(med);search=[r for r in scope(search) if r['indicator'] in cfg['queries']]
    keys=COLS[:6]
    groups=defaultdict(list)
    for row in med:groups[tuple(row[c] for c in keys)].append(row)
    med=[]
    for ids,rows in groups.items():
        if len({r['value'] for r in rows})>1:
            issues.append({'source_id':', '.join(r['source_id'] for r in rows),'issue':'Расхождение исключено: '+str(ids)});continue
        med.append(rows[0])
    frames=[]
    for name,rows in [('medical',med),('search_activity',search)]:
        df=pd.DataFrame(rows,columns=COLS).sort_values(['region','period_start','indicator','unit'])
        csvfile(df,X/(name+'.csv'));frames.append(df)
    workbook(X/'medical.xlsx',{'Наблюдения':frames[0]})
    csvfile(make_panel(*frames),X/'model_inputs.csv')
    for variant,kind in [('google_trends','google'),('wordstat_published','Wordstat / вторичная публикация')]:
        csvfile(frames[1][frames[1].source_kind==kind],X/(variant+'.csv'))
    allrows=pd.concat(frames,ignore_index=True); registry=[]
    for k,(sp,rc) in info.items():
        a=allrows.loc[allrows.source_id==k]
        def join(field):return ' | '.join(sorted(set(a[field].dropna().astype(str))))
        ref=sp.get('reference_scope',{})
        method={'evidence':'выписка из индексированного представления','figure':'GET JPG + сверка с подписью статьи','access':'проверка доступности','google':'импорт CSV Explore','wordstat':'REST POST JSON'}.get(sp['kind'],'Requests GET; '+sp.get('ext','').upper())
        if k=='google_pilot':method='экспорт CSV Explore, пробный график'
        registry.append([k,sp['org'].split(' / ')[0],sp['org'],sp['title'],sp['page'],sp['url'],join('region') or sp['region'],join('indicator') or ref.get('indicator','') or ('10 поисковых фраз в config.json' if k in ('wordstat','google') else ''),a.period_start.min() if len(a) else ref.get('start',''),a.period_end.max() if len(a) else ref.get('end',''),join('frequency') or ref.get('frequency',''),join('unit') or ref.get('unit',''),rc.get('time',''),method,rc.get('file',''),len(a),rc.get('status','нет снимка'),sp['limit'],rc.get('reason') or ('Вклад в итоговые таблицы после устранения повторных сообщений' if len(a) else 'Нет строк в итоговой выборке'),rc.get('sha256',''),rc.get('attempted_at','')])
    reg=pd.DataFrame(registry,columns=REG);csvfile(reg,D/'sources_registry.csv');workbook(D/'sources_registry.xlsx',{'Реестр':reg})
    csvfile(pd.DataFrame(issues,columns=['source_id','issue']),D/'extraction_issues.csv')
    logging.info('REBUILD medical=%d search=%d issues=%d',len(med),len(search),len(issues))
    print(f'Медицинских строк {len(med)}, поисковых {len(search)}, замечаний извлечения {len(issues)}')
    return frames

KNOWN={'Москва','Санкт-Петербург','Московская область','Свердловская область','Новосибирская область','Краснодарский край','Республика Татарстан'}
FIGURE_SHA='ec9924914ad803652085fc21c6095e5b80a9a3a12a243dc20dcb288d984fa299'
if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config',type=Path,default=ROOT/'config.json')
    opts=parser.add_mutually_exclusive_group()
    opts.add_argument('--offline',action='store_true',help='Только сохранённые снимки')
    opts.add_argument('--refresh',action='store_true',help='Повторить успешные прямые GET')
    parser.add_argument('--only',nargs='+',help='IDs для сетевого обновления; все снимки участвуют в сборке')
    parser.add_argument('--retry-missing',action='store_true',help='Ещё раз запросить файлы, для которых зафиксирована ошибка')
    parser.add_argument('--wordstat',action='store_true',help='Включить потенциально тарифицируемый официальный API')
    parser.add_argument('--import-trends',type=Path,help='JSON-описание собственных экспортов CSV')
    args=parser.parse_args()
    if args.offline and args.wordstat:parser.error('Для Wordstat нужен сетевой режим')
    run(args)
