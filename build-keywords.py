"""Build the Launch Pad keyword dataset from the Publisher Rocket workbook.

    python dev/build-keywords.py                 # writes dev/kids-activity-prints.json
    python dev/build-keywords.py --check         # validate only, write nothing
    python dev/build-keywords.py --xlsx other.xlsx

Source: sheet "All Keywords" of "Kids Activity Prints - Rocket Keywords.xlsx"
(52 seeds run through Publisher Rocket, Amazon.com). Only rows Rocket analysed
are used; the workbook already marks off-topic rows and the first exclusion list.

This script is the second, stricter pass. Amazon's KDP keyword rules
(kdp.amazon.com/en_US/help/topic/G201298500) say a keyword must describe the
book and must not be a spelling error, a spacing/punctuation variant, a brand
you don't own, or something the book is not. So a row is dropped when it is:

  typo        a misspelling ("coloeing", "kindergarden", "whith")
  brand       someone else's brand or series (Gakken, Zaner-Bloser, Dr Seuss...)
  format      a format KDP cannot print (stickers, wipe-clean, grooved, board book,
              spiral, paint-with-water, comes with a pen)
  bulk        a multi-pack or party-favour listing (bulk, bundle, set, favors)
  sensitive   a health or special-needs claim (ADHD, anxiety, intervention)
  language    another language, religion or region the app does not make
  off         content the Kids Activity Prints studio does not make (anime,
              jokes, money, trivia, readers/story books, textbooks...)
  variant     the same keyword again with different punctuation (kids' / kids)

Everything else is kept, whatever its search volume.

Each kept keyword gets the fields launchpad.html matches against the book:

  needs     AND-list of any-of groups. Each token is t:<page type>, th:<theme>
            or u:<use>. "christmas dot to dot" -> [["t:dots"], ["th:christmas"]].
            A keyword fits a book only when every group has a token the book has.
  ages      [min, max] years the keyword names (toddler, preschool, 2nd grade,
            ages 4-8...), or null when it names none.
  reader    "boys" | "girls" | null.
  kind      what the keyword calls the book: workbook, activity, coloring,
            journal, drawing, puzzle, games, book, or null.
  group     a readable family for the table filter.
  opportunity  10 x searches / competitors x (1 - competition / 100), 1 decimal.
            "<100" searches count as 50 (SEARCH_FLOOR in launchpad.html).

Upload the JSON to vanloc19bk96/affiliate-bonuses-data (master) as
kids-activity-prints.json to update the live tool.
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
DEFAULT_XLSX = Path(r'D:\warriorplus\Kids Activity Prints\Kids Activity Prints - Rocket Keywords.xlsx')
OUT_JSON = ROOT / 'kids-activity-prints.json'

SEARCH_FLOOR = 50
KEYWORD_CHAR_LIMIT = 50

# Page types: the "What's inside" chips in launchpad.html (same ids).
PAGE_TYPES = {
    'coloring', 'colornumber', 'lines', 'letters', 'numbers', 'cursive', 'math', 'phonics',
    'sightwords', 'reading', 'mazes', 'dots', 'wordsearch', 'sudoku', 'puzzles', 'drawing',
    'scissors', 'games', 'journal', 'feelings', 'science',
}
THEMES = {
    'christmas', 'halloween', 'easter', 'thanksgiving', 'valentines', 'winter', 'summer', 'fall',
    'school', 'dinosaurs', 'unicorns', 'princess', 'animals', 'ocean', 'vehicles', 'space',
    'sports', 'nature', 'birthday', 'fathersday',
}
USES = {'travel', 'homeschool', 'montessori', 'gift', 'classroom', 'party', 'family'}

# ---------------------------------------------------------------------------
# Exclusions. First match wins; the reason is printed in the build log.
# ---------------------------------------------------------------------------
EXCLUDE = [
    # Rocket cut the phrase short ("toddler coloring book with").
    ('fragment', r'\b(with|for|and|to|of|in|the|a|by|on|from)$'),
    ('typo',r'coloeing|kindergarden|\bwhith\b|\bprgram\b|\btodler|handwritting|\bfo\b|\b1 st\b|\b2 nd\b'
             r'|\bkinder\b|\bcolored book\b|\bmath stuff\b'),
    ('brand', r'gakken|scholastic|leapfrog|seuss|\bmlp\b|little pony|zaner|bloser|without tears|kindle'
              r'|modern kid press|math ?u ?see|math you see|emma bright|\bkyra\b|zimmi|\blynch\b|highlights'
              r'|brain quest|kumon|melissa|disney|bluey|paw patrol|pokemon|minecraft|mario|marvel|frozen'
              r'|spider ?man|star wars|lego|evan moor|school zone|usborne|big fun|k ?pop|crayola|mickey'
              r'|barbie|hello kitty|sesame|peppa|cocomelon|\bi spy\b|hidden pictures|waldo|mad libs'),
    ('format', r'board book|spiral|\bwipe\b|dry erase|erasable|\berase\b|velcro|magnetic|invisible ink'
               r'|groove|indented|sensory|stickers?\b|marker|\bpens?\b|with tool|\btools?\b|paint'
               r'|watercolou?r|hardcover|pocket size|\bmini\b|jumbo|large letter|large print|no mess'
               r'|mess free|reusable|\bkits?\b|flash ?cards|math cards|\bpad\b'),
    ('bulk', r'\bbulk\b|bundle|\bsets?\b|\bpack\b|favou?rs?\b|return gifts|organi[sz]er'),
    ('sensitive', r'adhd|anxiety|autism|intervention|remedial|special needs|therap|dyslexi'),
    ('language', r'espanol|spanish|yiddish|japan|texas|french|ramadan|bible|christian|deployment'
                 r'|wedding|baby shower'),
    ('off', r'anime|manga|comics?\b|video games?|would you rather|\bmoney\b|trivia|license plates?'
            r'|restaurants?|\bhair\b|\bfood\b|velvet|ninja|\bai\b|with kids in it|textbook|manipulatives'
            r'|read ?alouds?|\breaders?\b|story ?books?|books? (that|using|to read)|books? use|high school'
            r'|\b7th\b|tweens?|teens?|adults?|seniors?|calligraphy|extreme|thousand|\b1000\b|complicated'
            r'|difficult|magazines?|characters|\bjokes?\b|quotes|curriculum|program|common core|\bname\b'
            r'|\bhonors?\b'),
]
EXCLUDE = [(reason, re.compile(rx)) for reason, rx in EXCLUDE]

# ---------------------------------------------------------------------------
# Page-type rules: each match adds one any-of group to `needs`.
# ---------------------------------------------------------------------------
WRITING = ['letters', 'numbers', 'cursive', 'lines']
PUZZLY = ['puzzles', 'mazes', 'dots', 'wordsearch', 'sudoku']
TYPE_RULES = [
    (r'colou?r(ing)? by numbers?|paint by numbers?', ['colornumber']),
    (r'colou?r(ing|ed|s)?\b(?! by number)', ['coloring', 'colornumber']),
    (r'\bart\b', ['coloring', 'colornumber', 'drawing']),
    (r'\btrac(e|es|ing)\b', WRITING),
    (r'line tracing|tracing lines|pre ?writing|pen control|pencil control', ['lines']),
    (r'\b(alphabets?|abcs?|letters?|uppercase|lowercase)\b', ['letters', 'phonics']),
    (r'number tracing|tracing numbers|numbers? trac', ['numbers']),
    # Handwriting means letters and words; number tracing alone doesn't make a handwriting book.
    (r'hand ?writ\w*|penmanship|\bwriting\b|\bwrite\b|lettering', ['letters', 'cursive', 'lines', 'journal']),
    (r'\bcursive\b', ['cursive']),
    (r'\bmath\w*|\bmaths\b|counting|\bcount\b', ['math', 'numbers']),
    (r'addition|subtraction|multipl\w*|division|divide|fractions?|times tables?', ['math']),
    (r'(?<!by )\bnumbers?\b(?! tracing)', ['numbers', 'math']),
    (r'phonic\w*|phonemic|phonological|phonograms?|\bcvce?\b|blending|beginning sounds|letter sounds|rhym\w*',
     ['phonics']),
    (r'sight words?', ['sightwords']),
    (r'comprehension', ['reading']),
    (r'\bread(ing)?\b', ['reading', 'phonics', 'sightwords']),
    (r'grammar|sentences?|\bela\b|english|vocabulary', ['reading', 'phonics', 'sightwords']),
    (r'spelling', ['phonics', 'reading', 'sightwords']),
    (r'\bmazes?\b|labyrinth', ['mazes']),
    (r'dot (to|by) dots?|connect the dots?|\bdots\b', ['dots']),
    (r'word ?search(es)?|word find', ['wordsearch']),
    (r'sudoku', ['sudoku']),
    (r'how to draw|drawing book|learn (to )?draw|draw\w* (book|guide|instruction)|step by step drawing', ['drawing']),
    (r'\bdraw\w*|sketch\w*', ['drawing', 'journal']),
    (r'scissors?|cutting|cut and paste|cut out', ['scissors']),
    (r'bingo', ['games']),
    (r'scavenger hunts?|treasure hunt', ['games']),
    (r'journals?|diary|notebooks?', ['journal']),
    (r'feelings|emotions?|social emotional', ['feelings']),
    (r'science|life cycles?|habitats?|five senses|5 senses', ['science']),
    (r'\bshapes?\b', ['math', 'lines', 'scissors', 'dots']),
    (r'\bgames?\b', PUZZLY + ['games']),
    (r'puzzles?|brain|logic|matching|spot the|find the|odd one|critical thinking', PUZZLY),
    (r'patterns?', ['puzzles', 'lines', 'math']),
    (r'fine motor', ['lines', 'scissors', 'mazes', 'dots', 'coloring']),
]
TYPE_RULES = [(re.compile(rx), [f't:{t}' for t in types]) for rx, types in TYPE_RULES]

THEME_RULES = [
    (r'christmas|santa|xmas|festive', ['th:christmas']),
    (r'stocking stuff\w*', ['th:christmas', 'u:gift']),
    (r'\bholiday', ['th:christmas', 'th:halloween', 'th:easter', 'th:thanksgiving', 'th:valentines', 'th:winter']),
    (r'winter', ['th:winter', 'th:christmas']),
    (r'halloween|spooky|ghosts?\b', ['th:halloween']),
    (r'pumpkins?', ['th:halloween', 'th:fall']),
    (r'easter', ['th:easter']),
    (r'thanksgiving', ['th:thanksgiving']),
    (r'valentine', ['th:valentines']),
    (r'summer', ['th:summer']),
    (r'\bfall\b|autumn', ['th:fall']),
    (r'back to school', ['th:school']),
    (r'dinosaurs?|\bdino\b|t rex', ['th:dinosaurs']),
    (r'unicorns?|fairy|fairies|magical', ['th:unicorns']),
    (r'princess', ['th:princess']),
    (r'trucks?|\bcars\b|classic cars|vehicles?|construction|trains?\b|ships?\b|tractors?', ['th:vehicles']),
    (r'ocean|\bsea\b|underwater|sharks?', ['th:ocean', 'th:animals']),
    (r'\bfarm|\bzoo\b|animals?|\bcats?\b|\bdogs?\b|\bfox\b|\bbugs?\b|insects?|\bpets?\b', ['th:animals']),
    (r'\bspace\b|planets?|astronaut|rockets?|\bsky\b', ['th:space']),
    (r'sports?|soccer|football|basketball', ['th:sports']),
    (r'nature|outdoors?|outside|camping|\bcamp\b|garden\w*|flowers?', ['th:nature']),
    (r'birthday', ['th:birthday', 'u:gift', 'u:party']),
    (r"father'?s day", ['th:fathersday']),
]
THEME_RULES = [(re.compile(rx), tokens) for rx, tokens in THEME_RULES]

USE_RULES = [
    (r'\btravel\w*|road ?trips?|roadtrips?|\bplane\b|airplane|\bcar\b|vacation|\bto go\b|on the go', ['u:travel']),
    (r'home ?school\w*|at home', ['u:homeschool']),
    (r'montessori', ['u:montessori']),
    (r'\bgifts?\b', ['u:gift']),
    (r'classroom|teachers?', ['u:classroom']),
    (r'\bparty\b', ['u:party']),
    (r'famil(y|ies)', ['u:family']),
]
USE_RULES = [(re.compile(rx), tokens) for rx, tokens in USE_RULES]

# Ages named by words. Ranges are inclusive years.
AGE_WORDS = [
    # "Getting ready for <grade>" phrases name the age just before that grade
    # (a child going into 2nd grade is 7), and "pre kindergarten" is pre-K, not
    # kindergarten. When one of these matches, it alone decides.
    (r'going into (1st|first) grade|get ready for (1st|first) grade|preparing for (1st|first) grade', (6, 6)),
    (r'going into (2nd|second) grade|get ready for (2nd|second) grade|preparing for (2nd|second) grade', (7, 7)),
    (r'kindergarten prep|prepar\w* for kindergarten|get ready for kindergarten|entering kindergarten|going to kindergarten', (4, 5)),
    (r'prepare for pre ?k|get ready for pre ?k|entering pre ?k|going to pre ?k', (3, 4)),
    (r'pre ?kindergarten', (3, 5)),
    (r'\bbaby\b', (0, 2)),
    (r'toddler', (2, 3)),
    (r'preschool\w*|\bpre ?k\b|\bprek\b|pre school|nursery', (3, 5)),
    (r'kindergart\w*', (5, 6)),
    (r'(1st|first) grade\w*|grade (1|one)\b|1st graders?', (6, 7)),
    (r'(2nd|second) grade\w*|grade (2|two)\b', (7, 8)),
    (r'(3rd|third) grade\w*|grade (3|three)\b', (8, 9)),
    (r'(4th|fourth) grade\w*|grade (4|four)\b', (9, 10)),
    (r'(5th|fifth) grade\w*|grade (5|five)\b', (10, 11)),
    (r'elementary', (5, 11)),
    (r'older kids', (8, 12)),
    (r'under 5', (2, 4)),
    (r'five year old', (5, 5)),
]
AGE_WORDS = [(re.compile(rx), rng) for rx, rng in AGE_WORDS]
TRANSITION_RULES = 5   # the first five AGE_WORDS decide alone (see above)
# Skills taught at a known age, used only when the keyword names no age itself.
SKILL_AGES = [
    (re.compile(r'multipl\w*|times tables?'), (8, 10)),
    (re.compile(r'division|divide|long division'), (8, 11)),
    (re.compile(r'fractions?'), (7, 10)),
    (re.compile(r'\bcursive\b'), (7, 12)),
]
AGE_RANGE_RX = re.compile(r'\b(\d{1,2})\s*-\s*(\d{1,2})\b')
GRADE_RANGE_RX = re.compile(r'\bgrades?\s*(\d)\s*-\s*(\d)\b')
AGE_UP_RX = re.compile(r'\b(\d{1,2})\s*(years)?\s*and up\b')
AGE_ONE_RX = re.compile(r'\b(\d{1,2})\s*years?\s*olds?\b|\bages? (\d{1,2})\b(?!\s*-)')

KIND_RULES = [
    ('coloring', r'colou?ring books?|colou?r by numbers?'),
    ('journal', r'journals?|diary|notebooks?'),
    ('drawing', r'drawing books?|how to draw|drawing guide|draw\w* instruction'),
    ('workbook', r'workbooks?|work book|worksheets?|copybooks?|\bpractice\b'),
    ('activity', r'activity|activities'),
    ('puzzle', r'puzzles?|puzzle books?|brain games'),
    ('games', r'\bgames?\b|bingo|scavenger'),
    ('book', r'\bbooks?\b'),
]
KIND_RULES = [(kind, re.compile(rx)) for kind, rx in KIND_RULES]

# Readable families for the table filter, checked in order.
GROUPS = [
    ('Seasonal & themed', lambda k: any(t.startswith('th:') for g in k['needs'] for t in g)),
    ('Travel & road trip', lambda k: any('u:travel' in g for g in k['needs'])),
    ('Coloring', lambda k: has_type(k, 'coloring', 'colornumber')),
    ('Tracing & handwriting', lambda k: has_type(k, 'lines', 'letters', 'numbers', 'cursive') and not has_type(k, 'math')),
    ('Math', lambda k: has_type(k, 'math')),
    ('Reading & phonics', lambda k: has_type(k, 'phonics', 'sightwords', 'reading')),
    ('Puzzles', lambda k: has_type(k, 'mazes', 'dots', 'wordsearch', 'sudoku', 'puzzles')),
    ('Drawing', lambda k: has_type(k, 'drawing')),
    ('Scissor skills', lambda k: has_type(k, 'scissors')),
    ('Games & hunts', lambda k: has_type(k, 'games')),
    ('Journals & feelings', lambda k: has_type(k, 'journal', 'feelings')),
    ('Science & nature', lambda k: has_type(k, 'science')),
    ('Workbooks by age & grade', lambda k: k['ages'] is not None),
    ('Activity books', lambda k: True),
]


def has_type(k, *types):
    want = {f't:{t}' for t in types}
    return any(want & set(g) for g in k['needs'])


def norm_display(raw):
    """Clean spelling for display: real apostrophes, single spaces."""
    text = str(raw).replace('\ufffd', "'").replace('\u2019', "'").replace('`', "'")
    text = re.sub(r"(?<=\w)'(?=s\b)", "'", text)
    return ' '.join(text.split()).lower()


def variant_key(text):
    """Keywords equal under this key are punctuation/spacing variants of each other."""
    t = re.sub(r"['\u2019`]", '', text)
    t = t.replace('-', ' ')
    return ' '.join(t.split())


def match_text(kw):
    """Text the tag rules read: no apostrophes, hyphens between letters as spaces
    ("pre-k" -> "pre k"), number ranges ("4-8") kept."""
    t = re.sub(r"['’`]", '', kw)
    return re.sub(r'(?<=[a-z])-|-(?=[a-z])', ' ', t)


def needs_of(kw):
    kw = match_text(kw)
    groups = []
    for rules in (TYPE_RULES, THEME_RULES, USE_RULES):
        for rx, tokens in rules:
            if rx.search(kw):
                groups.append(tuple(sorted(set(tokens))))
    # A group that contains another group is implied by it: drop it.
    unique = sorted(set(groups), key=len)
    kept = []
    for g in unique:
        if not any(set(k) <= set(g) for k in kept):
            kept.append(g)
    return [list(g) for g in kept]


def ages_of(kw):
    kw = match_text(kw)
    grades = GRADE_RANGE_RX.search(kw)   # "grade 3-4" names grades, not ages: a child in grade g is g+5 to g+6
    if grades:
        return [int(grades.group(1)) + 5, int(grades.group(2)) + 6]
    numeric = []
    for a, b in AGE_RANGE_RX.findall(kw):
        a, b = int(a), int(b)
        if 0 <= a < b <= 14:
            numeric.append((a, b))
    for a, _ in AGE_UP_RX.findall(kw):
        if 1 <= int(a) <= 12:
            numeric.append((int(a), 12))
    for m in AGE_ONE_RX.finditer(kw):
        n = int(m.group(1) or m.group(2))
        if 1 <= n <= 12:
            numeric.append((n, n))
    if numeric:
        return [min(a for a, _ in numeric), max(b for _, b in numeric)]
    # "going into 1st grade" also matches "1st grade": a "getting ready for"
    # phrase names the age before that grade, so it alone decides.
    for rx, rng in AGE_WORDS[:TRANSITION_RULES]:
        if rx.search(kw):
            return list(rng)
    hits = [rng for rx, rng in AGE_WORDS[TRANSITION_RULES:] if rx.search(kw)]
    if not hits:
        hits = [rng for rx, rng in SKILL_AGES if rx.search(kw)]
    if not hits:
        return None
    return [min(a for a, _ in hits), max(b for _, b in hits)]


def reader_of(kw):
    boys = re.search(r'\bboys?\b', kw)
    girls = re.search(r'\bgirls?\b', kw)
    if boys and not girls:
        return 'boys'
    if girls and not boys:
        return 'girls'
    return None


def kind_of(kw):
    for kind, rx in KIND_RULES:
        if rx.search(kw):
            return kind
    return None


def opportunity_of(searches, competition, competitors):
    s = searches if searches is not None else SEARCH_FLOOR
    if not competitors:
        return 0.0
    return round(s * (1 - (competition or 0) / 100) / competitors * 10, 1)


def read_rows(xlsx):
    wb = openpyxl.load_workbook(xlsx, read_only=True, data_only=True)
    ws = wb['All Keywords']
    rows = ws.iter_rows(values_only=True)
    header = list(next(rows))
    expected = ['Keyword', 'Seed(s)', 'Avg Pages', 'Competitors', 'Avg Price ($)', 'Avg Monthly Earnings ($)',
                'Est. Amazon Searches/Month', 'Competitive Score', 'Status']
    if header[:len(expected)] != expected:
        sys.exit(f'Unexpected header in sheet "All Keywords": {header}')
    return [r for r in rows if r and r[0] and r[8] == 'Analyzed']


def build(xlsx):
    rows = read_rows(xlsx)
    dropped = Counter()
    dropped_examples = {}
    problems = []
    by_key = {}

    for raw, seeds, pages, competitors, price, earnings, searches, comp, _status in rows:
        kw = norm_display(raw)
        reason = next((r for r, rx in EXCLUDE if rx.search(kw)), None)
        if reason:
            dropped[reason] += 1
            dropped_examples.setdefault(reason, []).append(kw)
            continue
        if comp is None or competitors is None:
            dropped['no data'] += 1
            continue
        if isinstance(searches, (int, float)):
            searches_val, label = int(searches), f'{int(searches):,}'
        elif str(searches).strip() == '<100':
            searches_val, label = None, '<100'
        else:
            problems.append(f'"{kw}": unreadable searches {searches!r}')
            continue
        entry = {
            'keyword': kw,
            'searches': searches_val,
            'searches_label': label,
            'competition': int(comp),
            'competitors': int(competitors),
            'avg_price': price,
            'avg_earnings': earnings,
            'avg_pages': pages,
            'seeds': seeds,
        }
        key = variant_key(kw)
        if key in by_key:
            dropped['variant'] += 1
            dropped_examples.setdefault('variant', []).append(kw)
            # Keep the plainer spelling (no apostrophe), and the higher search figure.
            old = by_key[key]
            plain = kw if "'" not in kw and "-" not in kw else old['keyword']
            best = entry if (entry['searches'] or 0) > (old['searches'] or 0) else old
            best = dict(best, keyword=plain)
            by_key[key] = best
            continue
        by_key[key] = entry

    keywords = []
    for i, e in enumerate(sorted(by_key.values(), key=lambda e: -(e['searches'] or 0)), start=1):
        kw = e['keyword']
        k = {
            'id': i,
            'keyword': kw,
            'group': '',
            'searches': e['searches'],
            'searches_label': e['searches_label'],
            'competition': e['competition'],
            'competitors': e['competitors'],
            'avg_price': e['avg_price'],
            'opportunity': opportunity_of(e['searches'], e['competition'], e['competitors']),
            'length': len(kw),
            'needs': needs_of(kw),
            'ages': ages_of(kw),
            'reader': reader_of(kw),
            'kind': kind_of(kw),
        }
        k['group'] = next(name for name, test in GROUPS if test(k))
        if k['length'] > KEYWORD_CHAR_LIMIT:
            problems.append(f'"{kw}" is over {KEYWORD_CHAR_LIMIT} characters')
        for g in k['needs']:
            for t in g:
                kind, _, name = t.partition(':')
                if (kind, name) not in {('t', x) for x in PAGE_TYPES} | {('th', x) for x in THEMES} | {('u', x) for x in USES}:
                    problems.append(f'"{kw}": unknown token {t}')
        keywords.append(k)

    data = {
        'product': 'Kids Activity Prints - KDP Listing Launchpad',
        'source': 'Publisher Rocket keyword research, Amazon.com, 52 seeds',
        'built': date.today().isoformat(),
        'total': len(keywords),
        'keyword_char_limit': KEYWORD_CHAR_LIMIT,
        'groups': [name for name, _ in GROUPS if any(k['group'] == name for k in keywords)],
        'keywords': keywords,
    }
    return data, dropped, dropped_examples, problems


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
    print('with ages:', sum(k['ages'] is not None for k in kws),
          ' with needs:', sum(bool(k['needs']) for k in kws),
          ' reader:', Counter(k['reader'] for k in kws),
          ' kind:', Counter(k['kind'] for k in kws))
    if args.show == 'dropped':
        for reason, items in examples.items():
            print(f'--- {reason}')
            for kw in items:
                print('   ', kw)
    elif args.show == 'kept':
        for k in kws:
            print(f'{k["keyword"]:<45} {k["searches_label"]:>7} {str(k["ages"]):<9} {k["kind"] or "-":<9} '
                  f'{k["group"]:<24} {k["needs"]}')
    for p in problems:
        print('PROBLEM:', p)
    if problems:
        sys.exit(1)
    if not args.check:
        OUT_JSON.write_text(json.dumps(data, ensure_ascii=False, separators=(',', ':')) + '\n', encoding='utf-8')
        print('wrote', OUT_JSON, f'({OUT_JSON.stat().st_size // 1024} KB)')


if __name__ == '__main__':
    main()
