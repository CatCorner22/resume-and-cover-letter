#!/usr/bin/env python3
"""Check each document or record against itself: do its own numbers fit together?

Usage:
    python3 -I check_arithmetic.py FILE [FILE ...] [--today YYYY-MM-DD] [--years-confirmed N ...]
    (each file .docx, .md, or .txt: a record, a resume, or a letter)
    --years-confirmed N: the applicant confirmed a count of N years against the full work
    history. A count of N years that exceeds the file's dated roles (for example, because the
    file compresses early roles) then reads CHECK, not FAIL. Any other count still reads FAIL.

Rules: drafting-rules §10.04 and §10.06; SKILL.md, Start, step 2.

Findings:
  FAIL   a percentage, a multiple, or a difference that its own endpoints contradict
         ("from 41 to 29 (a 40% drop)": 41 to 29 is a 29% drop); a count of years that
         is longer than every dated role in the file put together; a role that ends
         before it starts or ends in the future.
  CHECK  a count of years that the dates allow but do not prove (the file's roles may
         not all be the kind of work the count names); a count of years in a file that
         holds no role with a month and a year at each end of its dates; more than 1 role
         marked "Present".

A FAIL means the record disagrees with itself. Treat it as 2 records that disagree
(§10.06): ask the applicant which value is true, and print neither until the applicant
answers. Never correct the figure yourself.

The script reads sentences that state 2 endpoints and a change. It cannot check a
percentage whose endpoints the file does not state.

Exit code: 0 when no finding exists, 1 otherwise.
"""
import argparse, datetime, os, re, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_consistency import read_doc, roles, numbers_to_digits, split_sentences, MONTH_RE  # noqa: E402

NUM = r'\$?(\d{1,3}(?:,\d{3})+|\d+(?:\.\d+)?)(?:⟦[^⟧]*⟧)?\s*(%|percent\b|million\b|billion\b|thousand\b|[KkMB]\b)?'
UNIT_WORDS = r'(?:\s+(?!to\b)[A-Za-z][\w-]*){0,5}?'
ENDPOINTS = re.compile(rf'(?i)(?:\bfrom\s+(?:about\s+|roughly\s+)?{NUM}{UNIT_WORDS}\s+(?:down\s+|up\s+)?to\s+'
                       rf'(?:about\s+|roughly\s+|just\s+|only\s+)?{NUM}'
                       # "9 business days -> 6 business days"
                       rf'|{NUM}{UNIT_WORDS}\s*(?:->|→|=>|➔)\s*{NUM}'
                       # "the backlog of 480 property files to 120"
                       rf'|\b(?:of|at)\s+{NUM}{UNIT_WORDS}\s+(?:down\s+|up\s+)?to\s+(?:about\s+|just\s+|only\s+)?{NUM}'
                       # "64 in 2024. 46 in 2025."
                       rf'|{NUM}{UNIT_WORDS}\s+in\s+(?:FY\s*)?(?:19|20)\d\d[.;,]?\s+(?:and\s+|then\s+)?{NUM}{UNIT_WORDS}\s+in\s+(?:FY\s*)?(?:19|20)\d\d)')
SHARE = re.compile(rf'(?i)(?<![\w.])(\d+(?:\.\d+)?)\s*(?:%|percent\b)[^.;()]{{0,40}}\(\s*(\d[\d,]*)\s+(?:out\s+)?of\s+(\d[\d,]*)'
                   rf'|(?<![\w.])(\d[\d,]*)\s+(?:out\s+)?of\s+(\d[\d,]*)[^.;()]{{0,40}}\(\s*(\d+(?:\.\d+)?)\s*(?:%|percent\b)')
TOTAL = re.compile(r'(?i)\b(?:a\s+)?(?:total|sum|headcount)\s+of\s+(\d[\d,]*)|\b(\d[\d,]*)\s+(?:in\s+total|in\s+all|altogether|combined)\b')
COUNT = re.compile(r'(?<![\w.$%-])(\d{1,4})(?![\w.%,]*\d|\s*(?:%|percent))')
PERCENT = re.compile(r'(?i)(?<![\w.])(\d+(?:\.\d+)?)\s*(?:%|percent\b)(?!\s*(?:to|of the)\b)')
POINTS = re.compile(r'(?i)(?<![\w.])(\d+(?:\.\d+)?)[- ](?:percentage[- ])?points?\b')
MULTIPLE = {'doubled': 2, 'tripled': 3, 'quadrupled': 4, 'halved': 0.5}
YEARS = re.compile(r"(?i)(?<![\w.$])(\d{1,2})(?:⟦[^⟧]*⟧)?\+?\s*(?:-| )?years?(?:'|’)?\s+(?:of\b|in\b|as\b|experience\b|"
                   r"supervis\w+|manag\w+|leading\b|leadership\b|career\b)")
SCALE = {'million': 1e6, 'm': 1e6, 'billion': 1e9, 'b': 1e9, 'thousand': 1e3, 'k': 1e3}


def value(num, scale):
    return float(num.replace(',', '')) * SCALE.get((scale or '').lower(), 1)


def clean(text):
    return re.sub(r'⟦[^⟧]*⟧', '', text)


def check_sentence(sent, add):
    text = numbers_to_digits(sent)
    for m in ENDPOINTS.finditer(text):
        g = [x for x in m.groups()]
        a, sa, b, sb = next(g[i:i + 4] for i in range(0, len(g), 4) if g[i] is not None)
        if (sa or sb) and not (sa and sb) and (sa or sb).lower() in ('%', 'percent'):
            sa = sb = sa or sb          # "from 80 to 92%"
        if sb and not sa and (sb or '').lower() in SCALE:
            sa = sb                     # "from 1.2 to 1.5 million"
        x, y = value(a, sa), value(b, sb)
        if x == 0 or x == y:
            continue
        rel = abs(y - x) / x * 100
        diff = abs(y - x)
        both_percent = (sa or '').lower() in ('%', 'percent')
        before = text[:m.start()]
        rest = before + ' ' * (m.end() - m.start()) + text[m.end():]
        shown = clean(m.group(0))
        for pm in PERCENT.finditer(rest):
            z = float(pm.group(1))
            ok = abs(z - rel) <= 1.0 or (both_percent and abs(z - diff) <= 0.5)
            # the same change measured from the larger end ("29 is 71% of 41") is a different claim
            if not ok:
                # A percentage in another clause may measure another thing: "cut requests by 80%,
                # exceptions from 18.6% to 5.5%". Only a percentage in the same clause is a FAIL.
                gap = text[pm.end():m.start()] if pm.end() <= m.start() else text[m.end():pm.start()]
                gap = clean(gap)
                if pm.start() >= m.end():   # "from 41 per week to 29 per week, a 40% drop"
                    same = bool(re.fullmatch(r'\s*(?:[A-Za-z][\w-]*\s*){0,3}[\s,(:–—-]*'
                                             r'(?:an?|or|which is|that is|down|up)?\s*', gap))
                else:                       # "by 40%, from 41 to 29"
                    same = bool(re.fullmatch(r'[\s,(:–—-]*', gap))
                same = same or not re.search(r'[,;]|\band\b|\bwhile\b|\bbut\b', gap)
                if pm.start() >= m.end() and re.fullmatch(r'[^,]{0,25}[.;,]\s*(?:an?\s+|or\s+)?(?:down|up|a drop of|a rise of|'
                                                           r'a cut of|an increase of|a reduction of)?\s*', gap, re.I):
                    same = True     # "... 46 in 2025. Down 40%" and "...; 40% faster"
                if same:
                    add('FAIL', f'"{clean(sent).strip()}" says {pm.group(1)}%, but {shown} is a change of '
                                f'{rel:.0f}%' + (f' ({diff:g} points)' if both_percent else '') +
                                '. The record disagrees with itself: ask the applicant which figures are true, '
                                'and print none of them until then.')
                else:
                    add('CHECK', f'"{clean(sent).strip()}" gives {pm.group(1)}% and {shown} (a change of '
                                 f'{rel:.0f}%). Confirm that they measure different things.')
        for pm in POINTS.finditer(rest):
            z = float(pm.group(1))
            if both_percent and abs(z - diff) > 0.5:
                add('FAIL', f'"{clean(sent).strip()}" says {pm.group(1)} points, but {shown} is a change of '
                            f'{diff:g} points. Ask the applicant which figures are true.')
        for word, mult in MULTIPLE.items():
            if re.search(rf'(?i)\b{word}\b', rest) and abs(y / x - mult) > 0.1 * mult:
                add('FAIL', f'"{clean(sent).strip()}" says "{word}", but {shown} is a factor of {y / x:.2g}. '
                            'Ask the applicant which figures are true.')


def check_paragraph(p, add):
    text = numbers_to_digits(p)
    for m in SHARE.finditer(text):
        z, x, y = (m.group(1), m.group(2), m.group(3)) if m.group(1) else (m.group(6), m.group(4), m.group(5))
        z, x, y = float(z), float(x.replace(',', '')), float(y.replace(',', ''))
        if y and abs(x / y * 100 - z) > 1.0:
            add('FAIL', f'"{clean(p).strip()}" says {z:g}%, but {x:g} of {y:g} is {x / y * 100:.0f}%. '
                        'The record disagrees with itself: ask the applicant which figures are true.')
    for m in TOTAL.finditer(text):
        total = float((m.group(1) or m.group(2)).replace(',', ''))
        before = re.split(r'[.;:](?:\s|$)', text[:m.start()])[-1]
        before = re.sub(r'(?:19|20)\d\d', ' ', before)
        parts = [float(x) for x in COUNT.findall(before)]
        if len(parts) >= 2 and sum(parts) != total and re.search(r',|\band\b|\+', before):
            add('FAIL', f'"{clean(p).strip()}" says a total of {total:g}, but {" + ".join(f"{x:g}" for x in parts)} = '
                        f'{sum(parts):g}. Ask the applicant which figures are true.')


def months_between(a, b):
    return (b[0] - a[0]) * 12 + (b[1] - a[1])


def check_file(path, today, add, years_confirmed=()):
    paras, _ = read_doc(path)
    paras = [p for p in paras if p]
    for p in paras:
        check_paragraph(p, add)
        # "64 in 2024. 46 in 2025. Down 40%" states its endpoints and its change in 3 sentences
        if re.search(r'(?:19|20)\d\d[.;]\s+\S.*(?:19|20)\d\d[.;]\s', p) or re.search(r'->|→|=>', p):
            check_sentence(p, add)
            continue
        for sent in split_sentences(p):
            check_sentence(sent, add)
    rr = roles(paras)
    now = (today.year, today.month)
    present = 0
    for names, start, end, raw in rr:
        if end is None:
            present += 1
        elif months_between(start, end) < 0:
            add('FAIL', f'a role ends before it starts: "{raw}".')
        elif months_between(now, end) > 0:
            add('FAIL', f'a role ends in the future: "{raw}". If the role continues, write "Present".')
        if months_between(start, now) < 0:
            add('FAIL', f'a role starts in the future: "{raw}".')
    if present > 1:
        add('CHECK', f'{present} roles are marked "Present". Confirm that the applicant holds each today.')
    if rr:
        first = min(r[1] for r in rr)
        last = max((now if r[2] is None else r[2]) for r in rr)
        span = months_between(first, last) + 1
        for p in paras:
            for m in YEARS.finditer(numbers_to_digits(p)):
                n = int(m.group(1))
                claim = clean(m.group(0)).strip()
                if n * 12 > span and n in years_confirmed:
                    add('CHECK', f'"{claim}": the dated roles in this file cover {span // 12} years and {span % 12} '
                                 f'months in all. The applicant confirmed {n} years against the full work history '
                                 f'(--years-confirmed {n}). Keep a note of that confirmation in the report.')
                elif n * 12 > span:
                    add('FAIL', f'"{claim}": the dated roles in this file cover {span // 12} years and {span % 12} '
                                f'months in all. A count of years must not exceed the dates or round up '
                                '(§10.04). Ask the applicant for the missing dates, or lower the count. If the '
                                'file compresses early roles and the full work history supports the count, the '
                                f'applicant confirms it, and the check runs again with --years-confirmed {n}.')
                else:
                    add('CHECK', f'"{claim}": the dated roles cover {span // 12} years and {span % 12} months in '
                                 'all, so the count is possible. Confirm with the applicant which roles it '
                                 'counts; a count computed from dates is a number the applicant must confirm.')
    else:
        for p in paras:
            for m in YEARS.finditer(numbers_to_digits(p)):
                add('CHECK', f'"{clean(m.group(0)).strip()}": this file holds no role with a month and a year at '
                             'each end of its dates, so the count was not compared with dates. Confirm the count '
                             'with the applicant against the full work history.')


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('files', nargs='+')
    ap.add_argument('--today', help='the date to read "Present" as (default: today), YYYY-MM-DD')
    ap.add_argument('--years-confirmed', type=int, action='append', default=[], metavar='N',
                    help='a count of years that the applicant confirmed against the full work history')
    a = ap.parse_args()
    today = datetime.date.fromisoformat(a.today) if a.today else datetime.date.today()
    total = {'FAIL': 0, 'CHECK': 0}
    for path in a.files:
        found = []
        try:
            check_file(path, today, lambda level, msg: found.append((level, msg)), set(a.years_confirmed))
        except (OSError, KeyError, ValueError) as e:
            print(f'{path}: NOT RUN: could not read the file ({e}).')
            total['FAIL'] += 1
            continue
        seen = []
        for f in found:
            if f not in seen:
                seen.append(f)
        seen.sort(key=lambda f: f[0] != 'FAIL')
        print(f'{path}:')
        for i, (level, msg) in enumerate(seen, 1):
            print(f'{i}. [{level}] {msg}')
            total[level] += 1
    print(f'{total["FAIL"]} to fix, {total["CHECK"]} to check. The script checks only a change stated with both '
          'endpoints; check every other computed figure by hand.')
    return 1 if total['FAIL'] or total['CHECK'] else 0


if __name__ == '__main__':
    sys.exit(main())
