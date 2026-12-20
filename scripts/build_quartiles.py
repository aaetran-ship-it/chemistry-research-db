"""Build data/quartiles.json from one or more SCImago CSV exports (scimagojr YYYY.csv).
Usage: python scripts/build_quartiles.py "scimagojr 2025.csv" [more files...]"""
import csv, json, os, re, sys
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'data', 'quartiles.json')
Q = json.load(open(OUT)) if os.path.exists(OUT) else {}
for path in sys.argv[1:]:
    year = re.search(r'(20\d\d)', os.path.basename(path)).group(1)
    with open(path, encoding='utf-8-sig') as f:
        for row in csv.DictReader(f, delimiter=';'):
            q = row.get('SJR Best Quartile', '')
            if q not in ('Q1', 'Q2', 'Q3', 'Q4'): continue
            for issn in row['Issn'].split(','):
                issn = issn.strip().upper()
                if len(issn) == 8: Q.setdefault(issn, {})[year] = q
json.dump(Q, open(OUT, 'w'), sort_keys=True)
print(len(Q), 'ISSNs')
