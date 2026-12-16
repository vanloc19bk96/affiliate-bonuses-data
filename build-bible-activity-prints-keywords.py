"""Build the Bible Activity Prints Launchpad keyword dataset from the researched workbook.

    python build-keywords.py              # writes bible-activity-prints.json next to this file
    python build-keywords.py --check      # validate only, write nothing
    python build-keywords.py --show kept  # print every kept keyword with its tags

Source: sheet "Keywords" of "Bible Activity Book - Clean Keywords.xlsx" (two folders up):
Publisher Rocket, Amazon.com, 8 seed searches, 16 Dec 2026. The workbook already removed
brands, other products and red-competition phrases ("Removed" sheet).

This script is the second pass. KDP's keyword rules (kdp.amazon.com/help/topic/G201298500)
say a keyword must truthfully describe the book and must not be a misspelling, so:

  typo         dropped: the workbook's "Typo variant" rows (Amazon already corrects them)
  large print  dropped: Bible Activity Prints makes no large print books, so the claim would be false

Every other row is kept, whatever its search volume, and tagged with what it claims about
a book. launchpad.html only offers a keyword when every claim is true of the seller's book:

  audience   who the phrase names: any | preschool | kids | teens | adults | seniors
  reader     girls | boys | women | men | null
  ages       [min, max] years the phrase names (toddler, preschool, 3-5, 8-12, age 10), or null
  needs      AND-list of any-of groups of tokens the book must have:
               t:<content>   wordsearch, crossword, puzzle, trivia, coloring, comic, stories,
                             verses, characters, books, study, reading
               th:<season>   easter, christmas
               u:<use>       sundayschool, groups, family
  level      "easy" | "hard" | null (the book's level in Build a Book)
  hide       backend only, never the title: the phrase may be someone's existing title, or its
             results are another product (curriculum workbooks)
  kind       what the phrase calls the book: activity, puzzle, wordsearch, crossword, trivia,
             pages, or null
  best       Rocket rated searches AND competitive score green ("Best pick")
  opportunity  10 x searches / competitors x (1 - competition / 100); "<100" counts as 50

Upload the JSON (and this script) to github.com/vanloc19bk96/affiliate-bonuses-data (master)
as bible-activity-prints.json to update the live tool.
"""
import argparse
import json
import re
import sys
from collections import Counter
from datetime import date
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent
DEFAULT_XLSX = ROOT.parent.parent / 'Bible Activity Book - Clean Keywords.xlsx'
OUT_JSON = ROOT / 'bible-activity-prints.json'

SEARCH_FLOOR = 50
KEYWORD_CHAR_LIMIT = 50

CONTENT = {'wordsearch', 'crossword', 'puzzle', 'trivia', 'coloring', 'comic', 'stories', 'verses',
           'characters', 'books', 'study', 'reading'}
SEASONS = {'easter', 'christmas'}
USES = {'sundayschool', 'groups', 'family'}

AUDIENCE = {
    'Any': 'any', 'Kids': 'kids', 'Preschool / toddler': 'preschool', 'Teens': 'teens',
    'Adults': 'adults', 'Women': 'adults', 'Men': 'adults', 'Seniors': 'seniors',
}
# Phrases whose Amazon results name a reader the workbook's "Any" does not show.
AUDIENCE_OVERRIDE = {
    'christian school activity book': 'kids',   # results are $6, 111-page school workbooks for children
}

# Each match adds one any-of group to `needs`. Order does not matter.
NEED_RULES = [
    (r'word ?search(es)?|search ?words?|words search|word bible search|search word', ['t:wordsearch']),
    (r'cross ?words?', ['t:crossword']),
    (r'puzz?(le|el)s?', ['t:puzzle']),
    (r'trivia|\bquiz\b|questions?|\bfacts\b', ['t:trivia']),
    (r'colou?ring', ['t:coloring']),
    (r'\bcomic', ['t:comic']),
    (r'\bstor(y|ies)\b', ['t:stories']),
    (r'\bverses?\b|scripture|\bchapter\b', ['t:verses']),
    (r'\bcharacters\b', ['t:characters']),
    (r'books of the bible', ['t:books']),
    (r'\bstud(y|ies)\b', ['t:study']),
    (r'\breading\b', ['t:reading']),
    (r'easter', ['th:easter']),
    (r'christmas', ['th:christmas']),
    (r'\bholiday\b', ['th:easter', 'th:christmas']),
    (r'sunday', ['u:sundayschool']),
    (r'\bbulk\b', ['u:groups']),
    (r'\bfamily\b', ['u:family']),
]
NEED_RULES = [(re.compile(rx), tokens) for rx, tokens in NEED_RULES]

KIND_RULES = [
    ('wordsearch', r'word ?search|search ?words?|words search|word bible search|search word'),
    ('crossword', r'cross ?words?'),
    ('trivia', r'trivia|\bquiz\b'),
    ('pages', r'activity pages|booklets'),
    ('activity', r'activit'),
    ('puzzle', r'puzz'),
]
KIND_RULES = [(kind, re.compile(rx)) for kind, rx in KIND_RULES]

GROUP_ORDER = [
    'Core: bible activity book', 'Christian activity book', 'Bible topic angle', 'Kids activity book',
    'Adult activity book', 'Puzzle book', 'Word search', 'Crossword', 'Trivia and quiz', 'Sunday school',
    'Seasonal (Easter, Christmas)',
]
GROUP_LABEL = {
    'Core: bible activity book': 'Bible activity book', 'Christian activity book': 'Christian activity book',
    'Bible topic angle': 'Bible topics (stories, verses, study)', 'Kids activity book': 'For kids & teens',
    'Adult activity book': 'For adults & seniors', 'Puzzle book': 'Puzzle books', 'Word search': 'Word search',
    'Crossword': 'Crosswords', 'Trivia and quiz': 'Trivia & quiz', 'Sunday school': 'Sunday school',
    'Seasonal (Easter, Christmas)': 'Easter & Christmas',
}


def ages_of(kw, audience):
    m = re.search(r'\b(\d{1,2})\s*-\s*(\d{1,2})\b', kw)
    if m:
        return [int(m.group(1)), int(m.group(2))]
    m = re.search(r'\bages? (\d{1,2})\b', kw)
    if m:
        return [int(m.group(1)), int(m.group(1))]
    if re.search(r'toddler', kw):
        return [2, 4]
    if re.search(r'preschool|pre ?k\b', kw):
        return [3, 5]
    if audience == 'teens':
        return [13, 17]
    return None


def reader_of(kw, raw_audience):
    if raw_audience == 'Women' or re.search(r'\bwomen\b', kw):
        return 'women'
    if raw_audience == 'Men' or re.search(r'\bmen\b', kw):
        return 'men'
    if re.search(r'\bgirls?\b', kw):
        return 'girls'
    if re.search(r'\bboys?\b', kw):
        return 'boys'
    return None


def needs_of(kw):
    groups = []
    for rx, tokens in NEED_RULES:
        if rx.search(kw):
            g = tuple(sorted(tokens))
            if g not in groups:
                groups.append(g)
    return [list(g) for g in groups]


def kind_of(kw):
    return next((kind for kind, rx in KIND_RULES if rx.search(kw)), None)


def level_of(kw):
    if re.search(r'\beasy\b', kw):
        return 'easy'
    if re.search(r'\bhard\b', kw):
        return 'hard'
    return None


def opportunity_of(searches, competition, competitors):
    s = searches if searches is not None else SEARCH_FLOOR
    if not competitors:
        return 0.0
    return round(s * (1 - (competition or 0) / 100) / competitors * 10, 1)


def num(v):
    return v if isinstance(v, (int, float)) else None


def read_rows(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    ws = wb['Keywords']
    rows = list(ws.iter_rows(values_only=True))
    header = list(rows[2])
    expected = ['#', 'Keyword', 'Category', 'Audience', 'Est. Amazon Searches / Month', 'Competitive Score (1-100)',
                'Number of Competitors', 'Avg Price', 'Avg Monthly Earnings', 'Avg Pages', 'Rocket Pick', 'Note',
                'Found in seed search']
    if header[:len(expected)] != expected:
        sys.exit(f'Unexpected header in sheet "Keywords": {header}')
    return [r for r in rows[3:] if r and r[1]]


def build(xlsx):
    rows = read_rows(xlsx)
    dropped = Counter()
    examples = {}
    problems = []
    kept = []
    for (_n, raw, category, audience_raw, searches, comp, competitors, price, earnings, pages,
         pick, note, _seed) in rows:
        kw = ' '.join(str(raw).replace('’', "'").split()).lower()
        note = note or ''
        if note.startswith('Typo variant'):
            dropped['typo'] += 1
            examples.setdefault('typo', []).append(kw)
            continue
        if re.search(r'large print', kw):
            dropped['large print'] += 1
            examples.setdefault('large print', []).append(kw)
            continue
        if audience_raw not in AUDIENCE:
            problems.append(f'"{kw}": unknown audience {audience_raw!r}')
            continue
        if category not in GROUP_LABEL:
            problems.append(f'"{kw}": unknown category {category!r}')
            continue
        if isinstance(searches, (int, float)):
            s_val, s_label = int(searches), f'{int(searches):,}'
        elif str(searches).strip() == '<100':
            s_val, s_label = None, '<100'
        else:
            problems.append(f'"{kw}": unreadable searches {searches!r}')
            continue
        audience = AUDIENCE_OVERRIDE.get(kw, AUDIENCE[audience_raw])
        k = {
            'keyword': kw,
            'group': GROUP_LABEL[category],
            'searches': s_val,
            'searches_label': s_label,
            'competition': num(comp),
            'competitors': num(competitors),
            'avg_price': num(price),
            'avg_earnings': num(earnings),
            'avg_pages': num(pages),
            'best': pick == 'Best pick',
            'opportunity': opportunity_of(s_val, num(comp), num(competitors)),
            'length': len(kw),
            'audience': audience,
            'reader': reader_of(kw, audience_raw),
            'ages': ages_of(kw, audience),
            'needs': needs_of(kw),
            'level': level_of(kw),
            'hide': 'existing book title' in note or 'curriculum' in note,
            'kind': kind_of(kw),
            'note': note,
            '_order': (GROUP_ORDER.index(category), -(s_val or 0)),
        }
        if k['length'] > KEYWORD_CHAR_LIMIT:
            problems.append(f'"{kw}" is over {KEYWORD_CHAR_LIMIT} characters')
        for g in k['needs']:
            for t in g:
                kind, _, name = t.partition(':')
                if not ((kind == 't' and name in CONTENT) or (kind == 'th' and name in SEASONS) or (kind == 'u' and name in USES)):
                    problems.append(f'"{kw}": unknown token {t}')
        kept.append(k)

    seen = set()
    for k in kept:
        if k['keyword'] in seen:
            problems.append(f'"{k["keyword"]}" twice')
        seen.add(k['keyword'])

    kept.sort(key=lambda k: -(k['searches'] or 0))
    for i, k in enumerate(kept, start=1):
        k['id'] = i
        del k['_order']
    keywords = [dict(id=k.pop('id'), **k) for k in kept]
    groups = [GROUP_LABEL[g] for g in GROUP_ORDER if any(k['group'] == GROUP_LABEL[g] for k in keywords)]
    data = {
        'product': 'Bible Activity Prints - KDP Listing Launchpad',
        'source': 'Publisher Rocket keyword research, Amazon.com, 8 seed searches, 16 Dec 2026',
        'built': date.today().isoformat(),
        'total': len(keywords),
        'keyword_char_limit': KEYWORD_CHAR_LIMIT,
        'groups': groups,
        'keywords': keywords,
    }
    return data, dropped, examples, problems


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlsx', type=Path, default=DEFAULT_XLSX)
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--show', choices=['dropped', 'kept', 'none'], default='none')
    args = ap.parse_args()

    data, dropped, examples, problems = build(args.xlsx)
    kws = data['keywords']
    print(f'{data["total"]} keywords kept, {sum(dropped.values())} dropped')
    for reason, n in dropped.most_common():
        print(f'  dropped {n:4d}  {reason}')
    print('groups:')
    for g in data['groups']:
        print(f'  {sum(k["group"] == g for k in kws):4d}  {g}')
    print('audience:', dict(Counter(k['audience'] for k in kws)))
    print('reader:', dict(Counter(k['reader'] for k in kws)), ' kind:', dict(Counter(k['kind'] for k in kws)))
    print('with ages:', sum(k['ages'] is not None for k in kws),
          ' level:', dict(Counter(k['level'] for k in kws if k['level'])), ' best picks:', sum(k['best'] for k in kws))
    if args.show == 'dropped':
        for reason, items in examples.items():
            print(f'--- {reason}')
            for kw in items:
                print('   ', kw)
    elif args.show == 'kept':
        for k in kws:
            print(f'{k["keyword"]:<38} {k["searches_label"]:>6} c{str(k["competition"]):>3} {k["audience"]:<9} '
                  f'{str(k["reader"] or "-"):<6} {str(k["ages"] or "-"):<8} {str(k["kind"] or "-"):<10} {k["needs"]}'
                  f'{" HIDE" if k["hide"] else ""}{" L:" + k["level"] if k["level"] else ""}')
    for p in problems:
        print('PROBLEM:', p)
    if problems:
        sys.exit(1)
    if not args.check:
        OUT_JSON.write_text(json.dumps(data, ensure_ascii=False, separators=(',', ':')) + '\n', encoding='utf-8')
        print('wrote', OUT_JSON, f'({OUT_JSON.stat().st_size // 1024} KB)')


if __name__ == '__main__':
    main()
