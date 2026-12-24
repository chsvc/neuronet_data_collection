"""Align features by information available before each medical reporting period."""
import pandas as pd

def make_panel(medical,search):
    features=search[(search.source_kind=='google')&(search.frequency=='week')].copy()
    cols=['region','search_start','search_end','search_sources']
    targets=medical[medical.frequency.isin(['week','month']) & medical.value.notna()].copy()
    if features.empty or targets.empty:
        return pd.DataFrame(columns=list(targets.columns)+cols[1:])
    idx=['region','period_start','period_end']
    vals=features.pivot(index=idx,columns='indicator',values='value').add_prefix('gt_').reset_index()
    files=features.groupby(idx).source_id.agg(lambda s:' | '.join(sorted(set(s)))).rename('search_sources').reset_index()
    vals=vals.merge(files,on=idx,validate='one_to_one').rename(columns={'period_start':'search_start','period_end':'search_end'})
    vals['end']=pd.to_datetime(vals.search_end)
    targets['start']=pd.to_datetime(targets.period_start)
    result=pd.merge_asof(targets.sort_values('start'),vals.sort_values('end'),by='region',left_on='start',right_on='end',
                         direction='backward',allow_exact_matches=False,tolerance=pd.Timedelta(days=7))
    return result[result.end.notna()].drop(columns=['start','end']).sort_values(['region','period_start','indicator','unit'])
