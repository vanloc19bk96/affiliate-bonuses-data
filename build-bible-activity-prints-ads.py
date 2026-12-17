"""Build the Ads Launcher data file for Bible Activity Prints.

    python tools/build_ads_data.py            # write the JSON and refresh the copy inside ads-launcher.html
    python tools/build_ads_data.py --check    # validate only, write nothing
    python tools/build_ads_data.py --xlsx "D:/path/to/Bible Activity Book - Clean Keywords.xlsx"

Inputs
  keywords      sheet "Keywords" of "Bible Activity Book - Clean Keywords.xlsx"
                (Publisher Rocket, Amazon.com, 8 seed searches, 16 Dec 2026)
  negatives     tools/negatives.csv      (term, match, group, reason, applies_to)
  asin targets  tools/asin_targets.csv   (asin, title, audience, price, rating, reviews, bsr, tier, note)

Outputs
  tools/bible-activity-prints-ads.json   publish this file to the data repo (see tools/README.md)
  ads-launcher.html                      its <script type="application/json" id="ads-data"> block
                                         is replaced with the same data (offline fallback)

Mapping rules
  typo         = the Note column contains "Typo variant"
  rocket_pick  = the "Rocket Pick" column is "Best pick"
  searches     = a number, or the text "<100" exactly as Rocket reports it
  dropped      = phrases that say "large print": Bible Activity Prints makes regular print books,
                 so an ad on those searches would promise something the book is not.

Nothing is invented: every keyword row comes from the workbook, every negative and ASIN from the CSVs.
"""
import argparse
import csv
import json
import re
import sys
from datetime import date
from pathlib import Path

import openpyxl

TOOLS = Path(__file__).resolve().parent
ROOT = TOOLS.parent
HTML = ROOT / 'ads-launcher.html'
OUT_JSON = TOOLS / 'bible-activity-prints-ads.json'
NEGATIVES_CSV = TOOLS / 'negatives.csv'
ASINS_CSV = TOOLS / 'asin_targets.csv'
DEFAULT_XLSX_CANDIDATES = [
    Path('D:/Saas/bible-activity-prints/keyword-research/Bible Activity Book - Clean Keywords.xlsx'),
    ROOT.parent.parent / 'Bible Activity Book - Clean Keywords.xlsx',
]

AUDIENCES = ['Any', 'Kids', 'Preschool / toddler', 'Teens', 'Adults', 'Women', 'Men', 'Seniors']
MATCHES = ['negativePhrase', 'negativeExact']
TIERS = ['High', 'Medium', 'Low']
FORBIDDEN_CHARS = {'\u2014': 'em dash'}
ASIN_RE = re.compile(r'^B0[A-Z0-9]{8}$')
ISBN10_RE = re.compile(r'^\d{9}[\dX]$')
EMBED_RE = re.compile(r'(<script type="application/json" id="ads-data">)([\s\S]*?)(</script>)')


def fail(message):
    print('ERROR: ' + message, file=sys.stderr)
    sys.exit(1)


def isbn10_ok(code):
    if not ISBN10_RE.match(code):
        return False
    total = sum((10 - i) * (10 if ch == 'X' else int(ch)) for i, ch in enumerate(code))
    return total % 11 == 0


def clean_text(value):
    text = re.sub(r'\s+', ' ', str(value if value is not None else '')).strip()
    for ch, name in FORBIDDEN_CHARS.items():
        if ch in text:
            fail('found an %s in %r. Use a colon, comma or a new sentence instead.' % (name, text))
    return text


def find_xlsx(arg):
    if arg:
        path = Path(arg)
        if not path.exists():
            fail('workbook not found: %s' % path)
        return path
    for path in DEFAULT_XLSX_CANDIDATES:
        if path.exists():
            return path
    fail('Clean Keywords workbook not found. Pass --xlsx "<path>".')


def read_keywords(xlsx):
    wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
    if 'Keywords' not in wb.sheetnames:
        fail('sheet "Keywords" not found in %s' % xlsx)
    rows = list(wb['Keywords'].iter_rows(values_only=True))
    header_at = next((i for i, r in enumerate(rows) if r and any(str(v).strip().lower() == 'keyword' for v in r if v is not None)), None)
    if header_at is None:
        fail('no header row with a "Keyword" column')
    header = [str(v).strip().lower() if v is not None else '' for v in rows[header_at]]

    def col(*names):
        for name in names:
            for i, h in enumerate(header):
                if h == name or h.startswith(name):
                    return i
        fail('column not found: %s' % ' / '.join(names))

    c = {
        'id': col('#'), 'keyword': col('keyword'), 'group': col('category'), 'audience': col('audience'),
        'searches': col('est. amazon searches', 'searches'), 'competition': col('competitive score'),
        'competitors': col('number of competitors', 'competitors'), 'rocket': col('rocket pick'), 'note': col('note'),
    }
    keywords, dropped = [], []
    for r in rows[header_at + 1:]:
        if not r or r[c['keyword']] in (None, ''):
            continue
        kw = clean_text(r[c['keyword']]).lower()
        note = clean_text(r[c['note']])
        if 'large print' in kw:
            dropped.append(kw)
            continue
        audience = clean_text(r[c['audience']])
        if audience not in AUDIENCES:
            fail('keyword %r has unknown audience %r' % (kw, audience))
        searches = r[c['searches']]
        if isinstance(searches, str):
            searches = searches.strip()
            if searches != '<100':
                fail('keyword %r: searches must be a number or "<100", got %r' % (kw, searches))
        elif isinstance(searches, (int, float)):
            searches = int(searches)
        else:
            fail('keyword %r: searches missing' % kw)
        competition, competitors = r[c['competition']], r[c['competitors']]
        if not isinstance(competition, (int, float)) or not isinstance(competitors, (int, float)):
            fail('keyword %r: competition and competitors must be numbers' % kw)
        keywords.append({
            'id': int(r[c['id']]),
            'keyword': kw,
            'group': clean_text(r[c['group']]),
            'audience': audience,
            'searches': searches,
            'competition': int(competition),
            'competitors': int(competitors),
            'rocket_pick': clean_text(r[c['rocket']]).lower() == 'best pick',
            'typo': 'typo variant' in note.lower(),
            'note': note,
        })
    ids = [k['id'] for k in keywords]
    if len(ids) != len(set(ids)):
        fail('duplicate keyword ids in the workbook')
    return keywords, dropped


def read_csv(path, columns):
    if not path.exists():
        fail('%s not found' % path.name)
    with path.open(newline='', encoding='utf-8-sig') as f:
        reader = csv.DictReader(f)
        missing = [c for c in columns if c not in (reader.fieldnames or [])]
        if missing:
            fail('%s is missing columns: %s' % (path.name, ', '.join(missing)))
        return [row for row in reader if any((v or '').strip() for v in row.values())]


def read_negatives():
    out, seen = [], set()
    for n, row in enumerate(read_csv(NEGATIVES_CSV, ['term', 'match', 'group', 'reason', 'applies_to']), start=2):
        term = clean_text(row['term']).lower()
        match = clean_text(row['match'])
        applies = [clean_text(a) for a in (row['applies_to'] or '').split(';') if clean_text(a)]
        if not term:
            fail('negatives.csv line %d: empty term' % n)
        if match not in MATCHES:
            fail('negatives.csv line %d: match must be %s' % (n, ' or '.join(MATCHES)))
        if not applies or any(a not in AUDIENCES for a in applies):
            fail('negatives.csv line %d: applies_to must be audiences from %s, separated by ;' % (n, AUDIENCES))
        if not clean_text(row['reason']):
            fail('negatives.csv line %d: every negative needs a reason' % n)
        if (term, match) in seen:
            fail('negatives.csv line %d: duplicate %s %s' % (n, match, term))
        seen.add((term, match))
        out.append({'term': term, 'match': match, 'group': clean_text(row['group']),
                    'reason': clean_text(row['reason']), 'applies_to': applies})
    return out


def number_or_none(value, kind, where):
    value = (value or '').strip().replace('$', '').replace(',', '')
    if value == '':
        return None
    try:
        return kind(float(value))
    except ValueError:
        fail('%s: %r is not a number' % (where, value))


def read_asins():
    out = []
    for n, row in enumerate(read_csv(ASINS_CSV, ['asin', 'title', 'audience', 'price', 'rating', 'reviews', 'bsr', 'tier', 'note']), start=2):
        asin = clean_text(row['asin']).upper()
        where = 'asin_targets.csv line %d' % n
        if not (ASIN_RE.match(asin) or isbn10_ok(asin)):
            fail('%s: %r is not an ASIN (B0 + 8 characters) or a valid ISBN-10' % (where, asin))
        audience = clean_text(row['audience']) or 'Any'
        if audience not in AUDIENCES:
            fail('%s: unknown audience %r' % (where, audience))
        tier = clean_text(row['tier'])
        if tier not in TIERS:
            fail('%s: tier must be High, Medium or Low' % where)
        out.append({
            'asin': asin, 'title': clean_text(row['title']), 'audience': audience,
            'price': number_or_none(row['price'], float, where), 'rating': number_or_none(row['rating'], float, where),
            'reviews': number_or_none(row['reviews'], int, where), 'bsr': number_or_none(row['bsr'], int, where),
            'tier': tier, 'note': clean_text(row['note']),
        })
    return out


def write_text(path, text):
    # Python 3.8 compatible: Path.write_text has no newline argument before 3.10.
    with path.open('w', encoding='utf-8', newline='') as f:
        f.write(text)


def main():
    parser = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    parser.add_argument('--xlsx', help='path to Bible Activity Book - Clean Keywords.xlsx')
    parser.add_argument('--check', action='store_true', help='validate only, write nothing')
    args = parser.parse_args()

    xlsx = find_xlsx(args.xlsx)
    keywords, dropped = read_keywords(xlsx)
    negatives = read_negatives()
    asins = read_asins()
    data = {
        'name': 'Bible Activity Book: Amazon Ads Data',
        'market': 'Amazon.com',
        'built': date.today().isoformat(),
        'source': 'Keywords: Publisher Rocket, Amazon.com, 16 Dec 2026 (Bible Activity Book - Clean Keywords.xlsx). '
                  'Negatives: reviewed starter list (tools/negatives.csv), review before use. '
                  'ASIN targets: tools/asin_targets.csv.',
        'keywords': keywords,
        'negatives': negatives,
        'asin_targets': asins,
    }
    text = json.dumps(data, ensure_ascii=True, indent=1)
    if '\\u2014' in text:
        fail('em dash found in the output')

    print('Workbook: %s' % xlsx)
    print('Keywords kept: %d (rocket picks %d, typos %d)' % (
        len(keywords), sum(k['rocket_pick'] for k in keywords), sum(k['typo'] for k in keywords)))
    print('Dropped (large print, the app makes regular print books): %d' % len(dropped))
    for kw in dropped:
        print('  - ' + kw)
    print('Negatives: %d   ASIN targets: %d' % (len(negatives), len(asins)))
    if args.check:
        print('Check only: nothing written.')
        return

    write_text(OUT_JSON, text + '\n')
    print('Wrote %s' % OUT_JSON)

    if not HTML.exists():
        fail('%s not found, the embedded copy was not refreshed' % HTML)
    with HTML.open(encoding='utf-8', newline='') as f:
        html = f.read()
    if not EMBED_RE.search(html):
        fail('ads-launcher.html has no <script type="application/json" id="ads-data"> block')
    embedded = json.dumps(data, ensure_ascii=True, separators=(',', ':')).replace('</', '<\\/')
    html = EMBED_RE.sub(lambda m: m.group(1) + embedded + m.group(3), html, count=1)
    write_text(HTML, html)
    print('Refreshed the offline copy inside %s' % HTML.name)


if __name__ == '__main__':
    main()
