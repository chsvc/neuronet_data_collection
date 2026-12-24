"""Prepare the official Explore links and a reusable CSV import manifest."""
import argparse
import json
from pathlib import Path
from urllib.parse import quote, urlencode

from storage import ROOT


def prepare(cfg, directory):
    groups = cfg.get('google_groups', [])
    selected = set(cfg['queries'])
    groups = [[q for q in group if q in selected] for group in groups]
    others = [q for q in cfg['queries'] if all(q not in group for group in groups)]
    groups.extend(others[i:i + 5] for i in range(0, len(others), 5))
    phrases = [q for group in groups for q in group]
    if len(phrases) != len(set(phrases)) or any(len(group) > 5 for group in groups):
        raise ValueError('Укажите уникальные запросы и группы по 1–5 фраз.')
    directory.mkdir(parents=True, exist_ok=True)
    records = []
    for region in cfg['regions']:
        for i, group in enumerate(filter(None, groups), 1):
            params = {'date': cfg['start']+' '+cfg['end'], 'geo': region['google'],
                      'q': ','.join(group), 'hl': 'ru'}
            url = 'https://trends.google.com/trends/explore?' + urlencode(params, quote_via=quote)
            records.append(dict(region=region['name'], header_region=region['google_header'], queries=group,
                                file=f"{region['google']}-{i}.csv", exported_at='', url=url))
    output = directory / 'manifest.json'
    with output.open('x', encoding='utf-8') as stream:
        json.dump(records, stream, ensure_ascii=False, indent=2)
    print(f'{len(records)} графиков. Запишите фактическое время сохранения каждого CSV в {output}.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('directory',type=Path)
    parser.add_argument('--config',type=Path,default=ROOT/'config.json')
    args=parser.parse_args()
    prepare(json.loads(args.config.read_text(encoding='utf-8')), args.directory)
