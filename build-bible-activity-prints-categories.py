#!/usr/bin/env python3
"""Builds the Category Finder dataset from the research workbook.

    python build-categories.py

Reads   ../../Bible Activity Book - KDP Categories.xlsx (never writes to it)
Writes  bible-activity-prints-category.json
Embeds  the same JSON into src/category-finder.html (the page works offline with it)

The workbook already holds the research: every shelf's Publisher Rocket numbers, its
KDP pick path, what a book needs to qualify ("Fit Requires") and the risk. This script
turns "Fit Requires" into rules the page can check, joins the 24 competitor books to
the shelves they use, and stops when something does not line up, so new research
can't reach buyers unreviewed:

  - a fit token the page does not know
  - a competitor shelf with no mapping below
  - two offered rows on the same Amazon shelf

ROUTE_VERIFIED: rows whose shelf is not selectable in KDP are reached through a
"General" or "Nonfiction" child that Publisher Rocket flags as ghost. Self-Publishing
School and the workbook notes say the book then shows on the parent shelf, but it is
not proven for these Bible shelves yet. Publish one real book on such a route, read its
Best Sellers Rank 72 hours later, and if the parent shelf is named there set this to
True and re-upload the JSON: every copy of the page then treats routes as normal picks.
"""
import json
import re
from collections import Counter
from pathlib import Path

import openpyxl

ROUTE_VERIFIED = False

HERE = Path(__file__).resolve().parent
WORKBOOK = HERE.parent.parent / 'Bible Activity Book - KDP Categories.xlsx'
OUT_JSON = HERE / 'bible-activity-prints-category.json'
SRC_HTML = HERE / 'src' / 'category-finder.html'

# Every token "Fit Requires" may use. The page computes each one from the book
# (activities, reader, season, use, theme). Keep this list in step with TOKEN_SOURCES
# in src/category-finder.html; the smoke test checks they match.
KNOWN_TOKENS = {
    'audience:kids', 'audience:teens', 'audience:adults',
    'word_search', 'word_games', 'crossword', 'cryptogram', 'any_puzzle', 'trivia', 'quizzes',
    'number', 'mazes', 'coloring_any', 'color_pattern', 'verses', 'stories',
    'devotional', 'prayer_journal', 'study_pages', 'journal',
    'season:easter', 'season:christmas', 'theme:jesus', 'theme:noah',
    'family', 'angle:funny', 'jokes', 'use:homeschool', 'bible_facts',
}

# Rows the research marks usable that Bible Activity Prints can never qualify for.
NEVER = {
    'BAP-041': 'Mandala and pattern coloring pages. Bible Activity Prints has no pattern coloring template, so the book would not qualify.',
}

# Extra requirements on top of the workbook's "Fit Requires", where its caution names content.
REQUIRE_EXTRA = {
    # "Use when the book teaches Bible facts (books of the Bible, people, places), not for a pure puzzle book."
    'BAP-010': [['bible_facts']],
}

# Competitor shelves (Competitors sheet, as Rocket shortens them) -> row id.
# None = a shelf outside this research on purpose (off-product for a Bible activity book).
SHELF_IDS = {
    'Children>Christianity>Bible>Reference & Interpretation': 'BAP-010',
    'Children>Christianity>Bible>Study': 'BAP-005',
    "Children's Ministry": 'BAP-009',
    'Children>Activity Books>Coloring Books': 'BAP-012',
    'Children>Friendship, Social Skills & School Life>School': None,
    'Education>STEM Education': None,
    'Education>Science & Technology': None,
    'Religious Studies>Science & Religion': 'BAP-056',
    'Children>Christianity>Easter': 'BAP-026',
    'Children>Holidays & Celebrations>Religious': 'BAP-024',
    'Children>Religions>Christianity': 'BAP-011',
    'Children>Christianity>Bible>Stories': 'BAP-028',
    'Children>Christianity>Devotional': 'BAP-022',
    'Children>Christianity>Jesus': 'BAP-027',
    'Crafts & Hobbies>Activity Books': 'BAP-004',
    'Christian Education>Children & Teens': 'BAP-006',
    'Children>Christianity>Prayer': 'BAP-025',
    'Teens>Religion & Spirituality>Christianity': 'BAP-017',
    'Christian Teens>Bible Stories': 'BAP-023',
    'Teen Hobbies & Games>Puzzles': 'BAP-015',
    'Puzzles & Games>Logic & Brain Teasers': 'BAP-008',
    'Puzzles & Games>Word Games': 'BAP-002',
    'Puzzles & Games>Word Search': 'BAP-001',
    'Christian>Bible Study & Reference': 'BAP-029',
    'Protestantism>Baptist': 'BAP-054',
    'Bible Study & Reference>Quotations': 'BAP-003',
    'Christian Living': 'BAP-030',
    'Christian Living>Music>Hymns': 'BAP-057',
    'Worship & Devotion>Hymns & Hymnals': 'BAP-057',
    'Coloring Books for Grown-Ups>Religious & Inspirational': 'BAP-016',
    'New Age & Spirituality>Inspirational': 'BAP-055',
    'Puzzles & Games>Trivia': 'BAP-014',
    'Puzzles & Games>Puzzles': 'BAP-013',
    'Religion & Spirituality': None,
    'Puzzles & Games>Crosswords': 'BAP-007',
    'Christian Living>Devotionals': 'BAP-031',
    'Puzzles & Games>Quizzes': 'BAP-018',
}

# Short shopper-facing names for the theme groups.
AUDIENCE_TOKEN = {'Kids': 'audience:kids', 'Teens': 'audience:teens', 'Adults': 'audience:adults'}


def text(value):
    return '' if value is None else str(value).strip()


# Bible Activity Prints has no Large print setting (removed from the app on purpose), so the
# page never says it, not even inside a competitor's title.
LARGE_PRINT = re.compile(r'\s*\b(jumbo\s+)?large[- ]print\b\s*', re.I)


def no_large_print(value):
    return re.sub(r'\s{2,}', ' ', LARGE_PRINT.sub(' ', value)).strip()


def num(value):
    return value if isinstance(value, (int, float)) and not isinstance(value, bool) else None


def pct(value):
    """'45%' -> 0.45, '<5%' -> 0.04 (shown as '<5%'), 'N/A' -> None."""
    t = text(value)
    m = re.match(r'^(<)?\s*(\d+(?:\.\d+)?)\s*%$', t)
    if not m:
        return None, None
    v = float(m.group(2)) / 100
    return (round(v - 0.01, 2) if m.group(1) else round(v, 2)), t


def parse_requires(expr, row_id, errors):
    """'(a or b) AND c' -> [['a', 'b'], ['c']]; 'Any Bible activity book' -> []."""
    expr = text(expr)
    if not expr or expr.lower().startswith('any bible activity book'):
        return []
    groups = []
    for part in re.split(r'\s+AND\s+', expr):
        tokens = [t.strip() for t in part.strip().strip('()').split(' or ')]
        for t in tokens:
            if t not in KNOWN_TOKENS:
                errors.append('%s: unknown fit token "%s"' % (row_id, t))
        groups.append(tokens)
    return groups


def lines(value):
    return [x.strip() for x in text(value).splitlines() if x.strip()]


def read_rows(ws, errors):
    head = [text(c) for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    rows = []
    for raw in ws.iter_rows(min_row=2, values_only=True):
        rec = dict(zip(head, raw))
        rid = text(rec.get('ID'))
        if not rid.startswith('BAP-'):
            continue
        path = text(rec['Category Path (KDP / Publisher Rocket)'])
        parts = path.split(' > ')
        pub, pub_label = pct(rec['Publisher %'])
        selectable = text(rec['Selectable in KDP?']).lower().startswith('yes')
        requires = parse_requires(rec['Fit Requires (book contents)'], rid, errors) + REQUIRE_EXTRA.get(rid, [])
        audience = text(rec['Audience'])
        has_audience = any(t.startswith('audience:') for g in requires for t in g)
        if audience in AUDIENCE_TOKEN and not has_audience:
            # A shelf for one reader only fits a book for that reader (Kids finder lesson:
            # a kids book on an adult shelf looks out of place, and the other way round).
            requires.append([AUDIENCE_TOKEN[audience]])
        risk = text(rec['Risk']) or 'ok'
        relevance = text(rec['Relevance'])
        caution = text(rec['Caution / Exclude Reason'])
        exclude_reason = ''
        if risk == 'excluded' or relevance == 'Avoid':
            risk, exclude_reason, caution = 'excluded', caution, ''
        if rid in NEVER:
            risk, exclude_reason, caution = 'excluded', NEVER[rid], ''
        node = text(rec['Amazon Browse Node ID'])
        rows.append(dict(
            id=rid,
            path=path,
            leaf=text(rec['Leaf Category']) or parts[-1],
            top=text(rec['Top-Level']),
            theme=text(rec['Theme Group']),
            audience=audience,
            relevance=relevance,
            sales_to_1=num(rec['SALES to #1']),
            sales_to_10=num(rec['SALES to #10']),
            publisher_pct=pub,
            publisher_label=pub_label,
            selectable=selectable,
            route=not selectable,
            pick_path=text(rec['KDP Pick Path (choose this in KDP)']) or path,
            other_paths=lines(rec['Other KDP Paths (same shelf)']),
            amazon_name=text(rec['Amazon Display Name']) or None,
            node_id=node or None,
            bestsellers_url=text(rec['Amazon Best Sellers URL']) or None,
            comp_using=num(rec['Competitors Using (of 24)']) or 0,
            comp_best_absr=num(rec['Best Competitor ABSR']),
            requires=requires,
            risk=risk,
            caution=caution,
            exclude_reason=exclude_reason,
            notes=no_large_print(re.sub(r'\s*\(Rocket shows 1 / 0\.\)\s*$', '', text(rec['Notes']))),
            competitors=[],
        ))
    return rows


def read_competitors(ws, by_id, errors):
    out = []
    for raw in ws.iter_rows(min_row=4, values_only=True):
        n, search, book, absr, shelves = (list(raw) + [None] * 5)[:5]
        if not isinstance(n, (int, float)):
            continue
        book = text(book)
        m = re.match(r'^(.*)\s+\(([^()]*)\)$', book)
        title, publisher = (m.group(1), m.group(2)) if m else (book, '')
        indie = 'KDP' in [p.strip() for p in publisher.split(',')]
        publisher = ', '.join(p.strip() for p in publisher.split(',') if p.strip() not in ('KDP', 'spiral'))
        ids = []
        for shelf in lines(shelves):
            if shelf not in SHELF_IDS:
                errors.append('Competitor shelf has no mapping in SHELF_IDS: ' + shelf)
                continue
            rid = SHELF_IDS[shelf]
            if rid and rid not in ids:
                ids.append(rid)
        comp = dict(n=int(n), search=text(search), title=no_large_print(title), publisher=publisher, indie=indie,
                    absr=num(absr), shelves=ids)
        out.append(comp)
        for rid in ids:
            if rid not in by_id:
                errors.append('SHELF_IDS points at a missing row: ' + rid)
            else:
                by_id[rid]['competitors'].append(int(n))
    return out


def build():
    wb = openpyxl.load_workbook(str(WORKBOOK), data_only=True, read_only=True)
    errors = []
    rows = read_rows(wb['Categories'], errors)
    by_id = {r['id']: r for r in rows}
    comps = read_competitors(wb['Competitors'], by_id, errors)

    for r in rows:
        if r['comp_using'] != len(r['competitors']):
            errors.append('%s: workbook says %s competitors use it, the Competitors sheet shows %s'
                          % (r['id'], r['comp_using'], len(r['competitors'])))
    live = [r for r in rows if r['risk'] != 'excluded']
    nodes = Counter(r['node_id'] for r in live if r['node_id'])
    dupes = [n for n, count in nodes.items() if count > 1]
    if dupes:
        errors.append('Two offered rows share an Amazon shelf: ' + ', '.join(dupes))
    if errors:
        raise SystemExit('Build stopped:\n  ' + '\n  '.join(sorted(set(errors))))
    return rows, comps


def main():
    rows, comps = build()
    data = dict(
        name='Bible Activity Prints: KDP Category Database',
        market='Amazon.com, Books (paperback & hardcover)',
        built='2026-12-16',
        source='Publisher Rocket Category Search (Books, US) + the categories of 24 top Bible activity, word search and puzzle books (Rocket Competition Analyzer)',
        competitors_scanned=len(comps),
        sales_unit='estimated sales per day',
        route_verified=ROUTE_VERIFIED,
        categories=rows,
        competitors=comps,
    )
    payload = json.dumps(data, ensure_ascii=False, separators=(',', ':'))
    OUT_JSON.write_text(payload, encoding='utf-8')

    if SRC_HTML.exists():
        html = SRC_HTML.read_text(encoding='utf-8')
        pattern = re.compile(r'(<script type="application/json" id="category-data">).*?(</script>)', re.S)
        if not pattern.search(html):
            raise SystemExit('Embed marker missing from src/category-finder.html')
        embedded = pattern.sub(lambda m: m.group(1) + payload.replace('</', '<\\/') + m.group(2), html, count=1)
        # Keep LF endings on Windows: protect.js finds the app script by "<script>\n".
        with open(str(SRC_HTML), 'w', encoding='utf-8', newline='\n') as handle:
            handle.write(embedded)

    kinds = Counter(r['risk'] + (' route' if r['route'] else '') for r in rows)
    print('Categories:', len(rows), dict(kinds))
    print('Competitors:', len(comps))


if __name__ == '__main__':
    main()
