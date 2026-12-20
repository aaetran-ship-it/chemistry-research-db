"""Download 2016-2026 works for each faculty member from OpenAlex into data/raw/."""
import json, os, sys, time, urllib.request
sys.path.insert(0, os.path.dirname(__file__))
from members import M

RAW = os.path.join(os.path.dirname(__file__), '..', 'data', 'raw')
SEL = 'id,doi,title,publication_year,type,cited_by_count,primary_location,authorships'
YEARS = os.environ.get('YEARS', '2016-2026')
os.makedirs(RAW, exist_ok=True)

def get(url):
    for attempt in range(4):
        try:
            req = urllib.request.Request(url, headers={'User-Agent': 'chemistry-research-db'})
            return json.load(urllib.request.urlopen(req, timeout=120))
        except Exception as e:
            print('retry', e); time.sleep(5)
    raise RuntimeError(url)

for emp, rank, name, ids, note in M:
    for aid in ids:
        works, page = [], 1
        while True:
            d = get(f'https://api.openalex.org/works?filter=author.id:{aid},publication_year:{YEARS}'
                    f'&per_page=100&page={page}&select={SEL}')
            works += d['results']
            if len(d['results']) < 100: break
            page += 1
        json.dump(works, open(os.path.join(RAW, f'{aid}.json'), 'w'))
        print(name, aid, len(works))
