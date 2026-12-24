"""Validate all snapshots, derived observations, provenance and temporal coverage."""
import argparse
import calendar
import io
import json
import re
import zipfile
from datetime import date,timedelta
from pathlib import Path
from xml.etree import ElementTree as ET

import pandas as pd
from PIL import Image
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from pypdf import PdfReader

from collect_data import COLS,REG,D,X,csvfile,readj,workbook
from storage import ROOT,digest,now

def inspect_file(p):
    data=p.read_bytes()
    if p.suffix=='.json':
        d=json.loads(data.decode('utf-8-sig'))
        rows=d.get('data',d.get('results',d.get('rows',[d]))) if isinstance(d,dict) else d
        return len(rows),max((len(v) if isinstance(v,(dict,list)) else 1 for v in rows),default=0),'записи JSON',sum(1 for v in rows if isinstance(v,dict) for x in v.values() if x is None)
    if p.suffix=='.docx':
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            if z.testzip():raise ValueError('Повреждён ZIP')
            root=ET.fromstring(z.read('word/document.xml'))
            return len(root.findall('.//{*}p')),None,'абзацы DOCX',None
    if p.suffix=='.pdf':return len(PdfReader(io.BytesIO(data)).pages),None,'страницы PDF',None
    if p.suffix=='.html':
        s=BeautifulSoup(data,'html.parser')
        if not s.html:raise ValueError('HTML не распознан')
        return len(s.find_all('table')),None,'таблицы HTML',None
    if p.suffix=='.jpg':
        with Image.open(io.BytesIO(data)) as im:
            w,h=im.size;im.verify()
        return h,w,'высота и ширина изображения',None
    if p.suffix=='.csv':
        import csv
        recs=list(csv.reader(io.StringIO(data.decode('utf-8-sig'))))
        h=next((i for i,r in enumerate(recs) if r and r[0] in ('Week','Неделя','Month','Месяц','День','Day')),0)
        return len(recs)-h-1,len(recs[h]),'строки и поля CSV',sum(v=='' for r in recs[h+1:] for v in r)
    raise ValueError('Неизвестный формат')

def starts(lo,hi,grain,weekday):
    day=lo;days=[]
    while day<=hi:
        if grain=='week' and day.weekday()==weekday and day+timedelta(days=6)<=hi:days.append(day)
        elif grain=='month' and day.day==1 and day.replace(day=calendar.monthrange(day.year,day.month)[1])<=hi:days.append(day)
        elif grain=='year' and (day.month,day.day)==(1,1) and date(day.year,12,31)<=hi:days.append(day)
        day+=timedelta(days=1)
    return set(map(str,days))

def main(cfg):
    lo,hi=map(date.fromisoformat,[cfg['start'],cfg['end']]);regions={r['name'] for r in cfg['regions']}
    reg=pd.read_csv(D/'sources_registry.csv',keep_default_na=False)
    m=pd.read_csv(X/'medical.csv');s=pd.read_csv(X/'search_activity.csv')
    errors=[];coverage=[];gaps=[];tables=[];files=[];checks=[]
    def check(label,failed):
        checks.append({'Проверка':label,'Ошибок':int(failed)})
        if failed:errors.append(f'{label}: {failed}')
    check('Схема реестра',list(reg.columns)!=REG)
    check('Повторы ID в реестре',reg[REG[0]].duplicated().sum())
    receipts=readj(ROOT/'logs/downloads.json')
    paths={v['file']:v['sha256'] for v in receipts.values() if v.get('file')}
    history=ROOT/'logs/previous_snapshots.json'
    if history.exists():paths.update({f:r['sha256'] for f,r in readj(history).items()})
    paths.update({row[REG[14]]:row['SHA-256'] for _,row in reg.iterrows() if row[REG[14]]})
    for file in (D/'published_extracts').glob('*.json'):
        ref=file.relative_to(ROOT).as_posix()
        paths.setdefault(ref,digest(file.read_bytes()))
    on_disk={p.relative_to(ROOT).as_posix() for p in (ROOT/'data/raw').rglob('*') if p.is_file()}
    check('Оригиналы без записи о происхождении',len(on_disk-set(paths)))
    for f,sha in sorted(paths.items()):
        p=ROOT/f
        try:
            if digest(p.read_bytes())!=sha:raise ValueError('SHA-256 расходится')
            n,c,unit,null=inspect_file(p);status='проверен'
        except Exception as e:
            status=str(e);n=c=null=None;unit='';errors.append(f+': '+status)
        files.append({'Файл':f,'Формат':p.suffix,'Размер, байт':p.stat().st_size if p.exists() else None,'Физические строки / высота':n,'Столбцы / ширина':c,'Что подсчитано':unit,'Пустые поля (JSON/CSV)':null,'SHA-256':sha,'Результат':status})
    for name,df in [('Медицина',m),('Поиск',s)]:
        check(name+' — схема',list(df.columns)!=COLS)
        key=COLS[:6]+(['source_kind'] if name=='Поиск' else [])
        dup=int(df.duplicated(key).sum())
        check(name+' — дубликаты ключа',dup);check(name+' — регион вне конфигурации',(~df.region.isin(regions)).sum())
        check(name+' — поле происхождения пусто',df[['source_id','source_kind','source_url','source_file','locator']].isna().sum().sum())
        check(name+' — источник неизвестен',(~df.source_id.isin(reg[REG[0]])).sum())
        check(name+' — файл вне реестра',(~df.source_file.isin(paths)).sum())
        check(name+' — символ замены кодировки',df.fillna('').astype(str).apply(lambda c:c.str.contains('\ufffd').sum()).sum())
        val=pd.to_numeric(df.value,errors='coerce')
        check(name+' — отрицательные, бесконечные или нечитаемые',((val<0)|val.isin([float('inf'),-float('inf')])|(val.isna()&df.value.notna())).sum())
        check(name+' — дробный счётчик',(val[df.unit.isin(['cases','queries'])].dropna()%1!=0).sum())
        check(name+' — неизвестные единицы',(~df.unit.isin(['cases','per_10000','per_100000'] if name=='Медицина' else ['queries','index_0_100'])).sum())
        check(name+' — индекс выше 100',((df.unit=='index_0_100')&(val>100)).sum())
        if name=='Поиск':check('Фразы вне конфигурации',(~df.indicator.isin(cfg['queries'])).sum())
        invalid=0
        for row in df.itertuples():
            try:
                a,b=map(date.fromisoformat,[row.period_start,row.period_end]);valid=lo<=a<=b<=hi
                if row.frequency=='week':valid&=(b-a).days==6 and a.weekday()==(6 if row.source_kind=='google' else 0)
                elif row.frequency=='month':valid&=a.day==1 and b==a.replace(day=calendar.monthrange(a.year,a.month)[1])
                elif row.frequency=='year':valid&=a==date(a.year,1,1) and b==date(a.year,12,31)
                elif row.frequency not in ('custom','day'):valid=False
                elif row.frequency=='day':valid&=a==b
                invalid+=int(not valid)
            except ValueError:invalid+=1
        check(name+' — даты, границы и календарь',invalid)
        tables.append({'Набор':name,'Строк':len(df),'Полей':len(df.columns),'Числовых значений':int(val.count()),'Пустых value':int(val.isna().sum()),'Пустых ячеек всего':int(df.isna().sum().sum()),'Дубликатов':dup,'Начало':df.period_start.min(),'Конец':df.period_end.max()})
        for (regn,ind,unit,fr),g in df.groupby(['region','indicator','unit','frequency']):
            if fr=='custom':continue
            expected=starts(lo,hi,fr,6 if (g.source_kind=='google').all() else 0)
            absent=expected-set(g.period_start)
            coverage.append({'Регион':regn,'Показатель':ind,'Единица':unit,'Частота':fr,'Начало фактически':g.period_start.min(),'Конец фактически':g.period_end.max(),'В полном окне':len(expected),'Получено периодов':g.period_start.nunique(),'С числом':int(g.value.notna().sum()),'Отсутствует периодов':len(absent)})
            gaps.extend({'Регион':regn,'Показатель':ind,'Единица':unit,'Частота':fr,'Начало отсутствующего периода':d} for d in sorted(absent))
    # Workbooks must open and agree with CSV, including missing cells.
    for path,df in [(X/'medical.xlsx',m),(D/'sources_registry.xlsx',reg)]:
        book=load_workbook(path,read_only=True);sh=book.active
        check(path.name+' — размер листа',(sh.max_row,sh.max_column)!=(len(df)+1,len(df.columns)));book.close()
        a=pd.read_excel(path).fillna('').astype(str);b=pd.read_csv(path.with_suffix('.csv')).fillna('').astype(str)
        check(path.name+' — данные Excel и CSV',not a.equals(b))
    counts=pd.concat([m,s]).source_id.value_counts();reported=reg.set_index(REG[0])[REG[15]]
    check('Реестр — число извлечённых строк расходится',int((reported!=counts.reindex(reported.index,fill_value=0)).sum()))
    model=pd.read_csv(X/'model_inputs.csv')
    if len(model):
        gap=(pd.to_datetime(model.period_start)-pd.to_datetime(model.search_end)).dt.days
        check('Панель — поиск не завершён перед прогнозом или слишком стар',(~gap.between(1,7)).sum())
    matrix=[]
    for r in sorted(regions):
        for phrase in cfg['queries']:
            for provider in ['google','wordstat']:
                grain='week' if provider=='google' else cfg['wordstat_period']
                g=s[(s.region==r)&(s.indicator==phrase)&(s.source_kind==provider)&(s.frequency==grain)]
                matrix.append({'Регион':r,'Запрос':phrase,'Источник':provider,'Частота проекта':grain,'Полных интервалов в окне':len(starts(lo,hi,grain,6 if provider=='google' else 0)),'Получено прямых значений':int(g.value.count())})
    stats={'checked_at_utc':now(),'registry_records':len(reg),'registry_source_names':reg[REG[1]].nunique(),'contributing_source_ids':int((reg[REG[15]]>0).sum()),'successful_downloads':int((reg[REG[16]]=='получено').sum()),'published_extracts':int((reg[REG[16]]=='выписка').sum()),'raw_files':len(on_disk),'numeric_medical':int(m.value.count()),'medical_rows':len(m),'search_rows':len(s),'numeric_search':int(s.value.count()),'regions_medical':m.region.nunique(),'regions_search':s.region.nunique(),'queries_observed':s.indicator.nunique(),'value_missing':int(m.value.isna().sum()+s.value.isna().sum()),'duplicates':sum(t['Дубликатов'] for t in tables),'panel_rows':len(model),'panel_weeks':int((model.frequency=='week').sum()),'panel_months':int((model.frequency=='month').sum()),'google':int((s.source_kind=='google').sum()),'wordstat_api':int((s.source_kind=='wordstat').sum()),'wordstat_published':int(s.source_kind.str.startswith('Wordstat /').sum()),'errors':errors}
    (D/'quality_summary.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),encoding='utf-8')
    sheets={'Итоги':pd.DataFrame(tables),'Проверки':pd.DataFrame(checks),'Покрытие рядов':pd.DataFrame(coverage),'Пробелы календаря':pd.DataFrame(gaps),'План поисковых рядов':pd.DataFrame(matrix),'Файлы':pd.DataFrame(files),'Пустые значения':pd.concat([m,s]).loc[lambda d:d.value.isna()],'Подготовка модели':pd.DataFrame([{'Строк':len(model),'Недельные цели':stats['panel_weeks'],'Месячные цели':stats['panel_months'],'Условие':'Конец поисковой недели строго раньше начала медицинского периода. Зазор 1–7 дней.'}])}
    workbook(D/'data_quality_report.xlsx',sheets)
    print(json.dumps(stats,ensure_ascii=False,indent=2));return bool(errors)

if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('--config',type=Path,default=ROOT/'config.json')
    raise SystemExit(int(main(readj(ap.parse_args().config))))
