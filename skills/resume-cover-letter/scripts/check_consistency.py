#!/usr/bin/env python3
"""Compare a cover letter with a resume before either goes out.

Usage:
    python3 -I check_consistency.py LETTER RESUME [--employer NAME] [--title "ROLE TITLE"]
        [--posting FILE] [--profile FILE] [--internal]
    (each file .docx, .md, or .txt; a .docx is read as if every tracked change were accepted)
    --profile: the applicant's LinkedIn profile, pasted into a text file; its titles, role dates,
    and credentials are compared with the resume.
    --internal: the target employer is the applicant's current employer. A figure in a
    sentence that names the employer then counts as the applicant's own, so 2 values for
    it read as a CONFLICT, not a CHECK.

Rules: references/plain-language.md §5; drafting-rules §60.08 and §75.06.

Findings:
  CONFLICT  the 2 documents give 2 values for 1 thing: an email address, a telephone
            number, a LinkedIn link, a city, or a figure with the same unit
            ("13 staff" and "12 staff").
  CHECK     a name written 2 ways or possibly misspelled; a title in the letter that
            the resume words differently or does not hold; a figure, year, or month
            and year in the letter that the resume does not hold; a credential that
            only the letter names; the applicant's name written differently; the
            target employer missing from the letter.
  INFO      contact details that 1 document omits (correct when a recruiter told the
            applicant to remove them); titles that seem to belong to other people.

The script compares strings. It cannot tell whether 2 sentences describe the same
achievement with verbs of different size, or whether a role's tense is right. Read
both documents side by side for those (plain-language.md §5).

Exit code: 0 when no CONFLICT or CHECK finding exists, 1 otherwise.
"""
import argparse, difflib, os, re, sys, zipfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_io import open_docx

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

STATES = {
    'AL': 'Alabama', 'AK': 'Alaska', 'AZ': 'Arizona', 'AR': 'Arkansas', 'CA': 'California', 'CO': 'Colorado',
    'CT': 'Connecticut', 'DE': 'Delaware', 'FL': 'Florida', 'GA': 'Georgia', 'HI': 'Hawaii', 'ID': 'Idaho',
    'IL': 'Illinois', 'IN': 'Indiana', 'IA': 'Iowa', 'KS': 'Kansas', 'KY': 'Kentucky', 'LA': 'Louisiana',
    'ME': 'Maine', 'MD': 'Maryland', 'MA': 'Massachusetts', 'MI': 'Michigan', 'MN': 'Minnesota',
    'MS': 'Mississippi', 'MO': 'Missouri', 'MT': 'Montana', 'NE': 'Nebraska', 'NV': 'Nevada',
    'NH': 'New Hampshire', 'NJ': 'New Jersey', 'NM': 'New Mexico', 'NY': 'New York', 'NC': 'North Carolina',
    'ND': 'North Dakota', 'OH': 'Ohio', 'OK': 'Oklahoma', 'OR': 'Oregon', 'PA': 'Pennsylvania',
    'RI': 'Rhode Island', 'SC': 'South Carolina', 'SD': 'South Dakota', 'TN': 'Tennessee', 'TX': 'Texas',
    'UT': 'Utah', 'VT': 'Vermont', 'VA': 'Virginia', 'WA': 'Washington', 'WV': 'West Virginia',
    'WI': 'Wisconsin', 'WY': 'Wyoming', 'DC': 'District of Columbia',
}
STATE_NAMES = {v.lower(): k for k, v in STATES.items()}
MONTHS = {m: i for i, ms in enumerate(
    [('jan', 'january'), ('feb', 'february'), ('mar', 'march'), ('apr', 'april'), ('may',), ('jun', 'june'),
     ('jul', 'july'), ('aug', 'august'), ('sep', 'sept', 'september'), ('oct', 'october'), ('nov', 'november'),
     ('dec', 'december')], 1) for m in ms}
MONTH_RE = (r'\b(Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|'
            r'Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?,?\s+((?:19|20)\d\d)\b')
EMAIL = re.compile(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+')
PHONE = re.compile(r'(?:\+?1[\s.-]?)?\(?\b\d{3}\)?[\s.-]?\d{3}[\s.-]\d{4}\b')
LINKEDIN = re.compile(r'(?:https?://)?(?:www\.)?linkedin\.com/[\w/%.-]+', re.I)
URL = re.compile(r'(?:https?://|www\.)\S+', re.I)
TITLE_WORDS = (r'Director|Manager|Controller|Comptroller|Officer|Counsel|Analyst|Specialist|Coordinator|Assistant|'
               r'Associate|President|Treasurer|Executive|Administrator|Chief|Attorney|Accountant|Auditor|'
               r'Consultant|Engineer|Supervisor|Dean|Provost|Chancellor|Secretary|Partner|Founder|Principal|'
               r'Buyer|Paralegal|Advisor|Adviser|Fellow|Intern|Professor|Instructor|Lead|Head')
TITLE_RE = re.compile(rf"\b(?:(?:[A-Z][\w&'’.-]*|of|and|for|the|&)\s+){{0,5}}(?:{TITLE_WORDS})\b"
                      rf"(?:\s+(?:of|for|and|&)\s+(?:the\s+)?(?:[A-Z][\w&'’.-]*\s*){{1,4}})?")
STARTERS = {'As', 'My', 'The', 'In', 'I', 'While', 'When', 'At', 'For', 'From', 'Since', 'After', 'Before',
            'During', 'Dear', 'Re', 'Re:', 'Our', 'Your', 'This', 'That', 'Then', 'Now', 'Today', 'Before',
            'and', 'of', 'for', 'the', '&'}
GENERIC_TITLES = {'hiring manager', 'hiring committee', 'search committee', 'recruiter', 'search consultant'}
OTHERS = {'the', 'a', 'an', 'our', 'my', 'their', 'his', 'her', 'its', 'your'}
CREDENTIALS = [
    ('JD', r'\bJ\.?D\.?(?=\W|$)|\bJuris Doctor\b'), ('MBA', r'\bM\.?B\.?A\.?(?=\W|$)'),
    ('CPA', r'\bC\.?P\.?A\.?(?=\W|$)'), ('PhD', r'\bPh\.?D\.?(?=\W|$)'), ('CPPB', r'\bCPPB\b'),
    ('CPPO', r'\bCPPO\b'), ('CPSM', r'\bCPSM\b'), ('PMP', r'\bPMP\b'), ('SHRM', r'\bSHRM-S?CP\b'),
    ('Lean Six Sigma', r'\bLean Six Sigma\b'), ('Six Sigma belt', r'\b(?:Green|Black|Yellow) Belt\b'),
    ('cum laude', r'\b(?:summa |magna )?cum laude\b'), ('law license', r'\blicensed to practice law\b|\bbar admission\b|\bbar license\b'),
]
CLOSINGS = re.compile(r'^(?:sincerely|respectfully|best regards|kind regards|regards|warm regards|with appreciation|'
                      r'thank you)\b', re.I)
STOP = {'of', 'the', 'a', 'an', 'and', 'in', 'to', 'for', 'on', 'at', 'by', 'with', 'from', 'than', 'over', 'per',
        'more', 'plus', 'about', 'up', 'nearly', 'almost', 'or', 'into', 'across', 'within', 'each', 'new', 'total'}


# ---------------------------------------------------------------- reading
def read_doc(path):
    """Return (paragraphs, bold segments). A .docx is read as if every tracked change were accepted."""
    if not path.lower().endswith('.docx'):
        with open(path, encoding='utf-8') as f:
            text = f.read()
        bold = [b.strip() for b in re.findall(r'\*\*([^*\n]+)\*\*', text)]
        paras = [re.sub(r'[*_#`]|^\s*>+\s?|^\s*[-+]\s+', '', line).strip() for line in text.splitlines()]
        return paras, bold
    root = ET.fromstring(open_docx(path).read('word/document.xml'))
    parent = {c: p for p in root.iter() for c in p}

    def gone(el):
        while el is not None:
            if el.tag in (W + 'del', W + 'moveFrom'):
                return True
            el = parent.get(el)
        return False

    def is_bold(r):
        rpr = r.find(W + 'rPr')
        b = rpr.find(W + 'b') if rpr is not None else None
        return b is not None and b.get(W + 'val', 'true') not in ('0', 'false', 'off')

    paras, bold = [], []
    for p in root.iter(W + 'p'):
        text, seg = [], []
        for r in p.iter(W + 'r'):
            if gone(r):
                continue
            t = ''.join(x.text or '' if x.tag == W + 't' else ' ' for x in r
                        if x.tag in (W + 't', W + 'tab', W + 'br'))
            if not t:
                continue
            text.append(t)
            if is_bold(r):
                seg.append(t)
            elif seg:
                bold.append(''.join(seg).strip()); seg = []
        if seg:
            bold.append(''.join(seg).strip())
        paras.append(''.join(text).strip())
    return paras, [b for b in bold if b]


def read_bullets(path):
    """For each paragraph that read_doc(path) returns, True when the paragraph is a list item."""
    if not path.lower().endswith('.docx'):
        with open(path, encoding='utf-8') as f:
            return [bool(re.match(r'\s*(?:[-+*•·▪◦‣]\s+|\d+[.)]\s+)', line)) for line in f.read().splitlines()]
    archive = open_docx(path)
    root = ET.fromstring(archive.read('word/document.xml'))
    list_styles = set()
    if 'word/styles.xml' in archive.namelist():
        for style in ET.fromstring(archive.read('word/styles.xml')).iter(W + 'style'):
            ppr, name = style.find(W + 'pPr'), style.find(W + 'name')
            if (ppr is not None and ppr.find(W + 'numPr') is not None) or \
                    (name is not None and 'list' in (name.get(W + 'val') or '').lower()):
                list_styles.add(style.get(W + 'styleId'))
    out = []
    for p in root.iter(W + 'p'):
        ppr = p.find(W + 'pPr')
        numbered = ppr is not None and ppr.find(W + 'numPr') is not None
        style = ppr.find(W + 'pStyle') if ppr is not None else None
        text = ''.join(t.text or '' for t in p.iter(W + 't'))
        out.append(numbered or (style is not None and style.get(W + 'val') in list_styles)
                   or bool(re.match(r'\s*[•·▪◦‣*–—-]\s', text)))
    return out


def letter_body(paras):
    """The paragraphs after the salutation and before the closing; all paragraphs if neither is found."""
    start = next((i + 1 for i, p in enumerate(paras) if re.match(r'^(?:Dear|To)\b', p)), 0)
    end = next((i for i, p in enumerate(paras) if i >= start and CLOSINGS.match(p)), len(paras))
    return paras[start:end]


def strip_contacts(text):
    for rx in (EMAIL, LINKEDIN, URL, PHONE):
        text = rx.sub(' ', text)
    return text


# ---------------------------------------------------------------- extraction
def contacts(paras):
    text = ' '.join(paras)
    head = ' '.join(paras[:6] + paras[-8:])
    emails = {e.lower().rstrip('.') for e in EMAIL.findall(text)}
    phones = {re.sub(r'\D', '', p)[-10:] for p in PHONE.findall(strip_contacts_keep_phone(text))}
    links = {re.sub(r'^(?:https?://)?(?:www\.)?', '', u.lower()).rstrip('/.') for u in LINKEDIN.findall(text)}
    places = {}
    for city, state in re.findall(r'\b([A-Z][a-z]+(?:\s[A-Z][a-z]+){0,2}),\s*([A-Z]{2}|[A-Z][a-z]+(?:\s[A-Z][a-z]+)?)\b',
                                  head):
        code = state if state in STATES else STATE_NAMES.get(state.lower())
        if code:
            places.setdefault((city.lower(), code), set()).add(f'{city}, {state}')
    return emails, phones, links, places


def strip_contacts_keep_phone(text):
    for rx in (EMAIL, LINKEDIN, URL):
        text = rx.sub(' ', text)
    return text


ONES = {'one': 1, 'two': 2, 'three': 3, 'four': 4, 'five': 5, 'six': 6, 'seven': 7, 'eight': 8, 'nine': 9}
TEENS = {'ten': 10, 'eleven': 11, 'twelve': 12, 'thirteen': 13, 'fourteen': 14, 'fifteen': 15, 'sixteen': 16,
         'seventeen': 17, 'eighteen': 18, 'nineteen': 19}
TENS = {'twenty': 20, 'thirty': 30, 'forty': 40, 'fifty': 50, 'sixty': 60, 'seventy': 70, 'eighty': 80,
        'ninety': 90}
_NUMW = (r'(?:(?:' + '|'.join(TENS) + r')(?:[- ](?:' + '|'.join(ONES) + r'))?|' + '|'.join(TEENS) + '|'
         + '|'.join(k for k in ONES if k != 'one') + ')')
_SCALES = {'hundred': 1e2, 'thousand': 1e3, 'million': 1e6, 'billion': 1e9}
_FRACTION = (r'(?:(?:a |one[- ])?half(?: of)? an? |an? half[- ]|(?:a |one[- ])?quarter(?: of)? an? |'
             r'three[- ]quarters of an? )')
WORD_AMOUNT = re.compile(
    rf'\b(?:(?P<frac>{_FRACTION})|(?P<num>{_NUMW}|an?|one)[- ](?:(?P<hund>hundred)[- ])?)'
    r'(?P<scale>hundred|thousand|million|billion)\b(?P<dol>\s+dollars\b)?', re.I)
WORD_NUMBER = re.compile(rf'\b{_NUMW}\b(?![- ](?:hundred|thousand|million|billion)\b)', re.I)
HEAD_NOUNS = {'team', 'staff', 'group', 'department', 'crew', 'unit', 'workforce', 'caseload', 'portfolio',
              'budget', 'division', 'office', 'class', 'cohort', 'panel', 'board', 'committee', 'fleet'}
QUALIFIERS = {'more than': 'floor', 'over': 'floor', 'above': 'floor', 'at least': 'floor', 'exceeding': 'floor',
              'nearly': 'ceiling', 'almost': 'ceiling', 'up to': 'ceiling', 'under': 'ceiling',
              'about': 'near', 'approximately': 'near', 'roughly': 'near', 'around': 'near'}
TIME_UNITS = {'year', 'month', 'week', 'day', 'hour', 'minute', 'percent', 'dollars', 'time', 'page'}
PEOPLE_UNITS = {'team', 'staff', 'crew', 'people', 'person', 'employee', 'report', 'member', 'direct',
                'accountant', 'analyst', 'clerk', 'teacher', 'nurse', 'engineer', 'associate', 'technician'}
PEOPLE_VERB = re.compile(r'(?i)\b(?:supervis\w+|manag\w+|le[ad]d?\b|leading|overs[ae]\w+|direct(?:ed|s|ing)?\b|team of)')
CRED_QUALIFIER = re.compile(r'(?i)\b(?:candidate|eligible|in progress|pursuing|expected|lapsed|expired|inactive|'
                            r'not yet|studying|sitting|scheduled|booked|toward|towards|passed \d of \d|coursework)\b')
JOB_NUMBER = re.compile(r'\b[A-Z]{2,6}-?\d{2,}(?:-\d+)*\b|\b(?:Job|Req(?:uisition)?|Reference|Ref|Posting|Vacancy)\.?'
                        r'\s*(?:No\.?|Number|ID|#)?:?\s*#?(\d{3,}[\w-]*)')
QUAL_RE = re.compile(r'(?i)\b(' + '|'.join(QUALIFIERS) + r')\s+\$?$')
CONTENT_STOP = {'that', 'this', 'with', 'from', 'have', 'been', 'were', 'which', 'their', 'more', 'than', 'over',
                'into', 'through', 'across', 'year', 'years', 'each', 'about', 'million', 'thousand', 'dollars'}


def _word_value(word):
    """The value of a number written in words: "twelve", "twenty-five"."""
    parts = re.split(r'[- ]', word.lower())
    return sum(ONES.get(x, 0) + TEENS.get(x, 0) + TENS.get(x, 0) for x in parts)


def numbers_to_digits(text):
    """Rewrite a number or an amount in words as digits, keeping the original words in a marker
    that figures() reads: "twelve analysts" becomes "12⟦twelve⟧ analysts"."""
    def amount(m):
        scale = _SCALES[m.group('scale').lower()]
        if m.group('frac'):
            f = m.group('frac').lower()
            mult = 0.75 if 'three' in f else 0.25 if 'quarter' in f else 0.5
        else:
            n = m.group('num').lower()
            mult = 1 if n in ('a', 'an', 'one') else _word_value(n)
            if m.group('hund'):
                mult *= 100
        value = int(mult * scale)
        return ('$' if m.group('dol') else '') + f'{value}⟦{m.group(0)}⟧'
    text = WORD_AMOUNT.sub(amount, text)
    return WORD_NUMBER.sub(lambda m: f'{_word_value(m.group(0))}⟦{m.group(0)}⟧', text)


def content_words(sentence):
    return {re.sub(r'(?:ed|ing|s)$', '', w) for w in re.findall(r'[a-z]{4,}', sentence.lower())
            if w not in CONTENT_STOP}


def sentence_at(text, start, end):
    left = max((m.end() for m in re.finditer(r'[.!?]\s+(?=[A-Z])', text[:start])), default=0)
    nxt = re.search(r'[.!?](?:\s+(?=[A-Z])|\s*$)', text[end:])
    return text[left:end + (nxt.start() if nxt else len(text) - end)]


def figures(paras):
    """Each figure as a dict: value, unit, raw text, shown text, next word, qualifier, sentence."""
    out = []
    for p in paras:
        text = strip_contacts(p)
        text = re.sub(MONTH_RE, ' ', text)                  # month and year
        text = re.sub(r'\b(?:19|20)\d\d\b', ' ', text)      # bare years are checked separately
        text = re.sub(r'(?i)\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)\w*\.?\s+\d{1,2}\b', ' ', text)
        text = numbers_to_digits(text)
        for m in re.finditer(r'(?<![\w.$])(\$?)(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d+))?(?:\s*(%|percent\b|million\b|'
                             r'billion\b|thousand\b|[KkMB]\b))?(?:⟦([^⟧]*)⟧)?', text):
            cur, whole, dec, scale, words = m.groups()
            try:
                value = float(whole.replace(',', '') + ('.' + dec if dec else ''))
            except ValueError:
                continue
            scale_l = (scale or '').lower()
            value *= {'million': 1e6, 'm': 1e6, 'billion': 1e9, 'b': 1e9, 'thousand': 1e3, 'k': 1e3}.get(scale_l, 1)
            nxt = re.match(r"\+?\s*([A-Za-z][A-Za-z-]*)(?:\s+([A-Za-z][A-Za-z-]*))?", text[m.end():m.end() + 60])
            w1 = nxt.group(1).lower() if nxt else ''
            w2 = (nxt.group(2) or '').lower() if nxt else ''
            before = text[max(0, m.start() - 40):m.start()]
            head = re.search(r'\b([A-Za-z]+)\s+of\s+(?:(?:about|nearly|almost|over|more than|at least)\s+)?$', before)
            head = head.group(1).lower() if head and head.group(1).lower() in HEAD_NOUNS else ''
            raw = (words or m.group(0)).strip()
            raw = re.sub(r'⟦[^⟧]*⟧', '', raw)
            tail = re.split(r'[.;:!?)](?:\s|$)', text[m.end():m.end() + 40])[0]
            shown = ' '.join((raw + tail).split()[:5 + len(raw.split()) - 1]).rstrip('.,;:')
            follow = w1
            if scale_l in ('%', 'percent'):
                unit = 'percent'
            elif cur:
                unit = 'dollars'
            elif head:
                unit, follow = head, ''
                shown = f'{head} of ' + (shown if w1 and w1 not in STOP else raw)
            else:
                unit = '' if w1 in STOP else w1   # only the word right after the figure counts as its unit
                unit = re.sub(r'ies$', 'y', unit)
                unit = re.sub(r'(?<=[^s])s$', '', unit) if len(unit) > 3 else unit
                follow = w2
            q = QUAL_RE.search(before + cur)
            sent = re.sub(r'⟦[^⟧]*⟧', '', sentence_at(text, m.start(), m.end()))
            out.append({'value': round(value, 4), 'unit': unit, 'raw': raw,
                        'shown': re.sub(r'⟦[^⟧]*⟧', '', shown), 'next': follow,
                        'qual': QUALIFIERS[q.group(1).lower()] if q else '', 'sentence': sent,
                        'words': content_words(sent)})
    return out


def fits(letter_fig, resume_value):
    """True when the letter's figure agrees with the resume's value, allowing for an honest
    qualifier: "more than 300" fits 310; "nearly 100" fits 96; "about 50" fits 48."""
    v, r, q = letter_fig['value'], resume_value, letter_fig['qual']
    if v == r:
        return True
    if q == 'floor':
        return v < r <= v * 1.25
    if q == 'ceiling':
        return v * 0.9 <= r < v
    if q == 'near':
        return abs(v - r) <= 0.1 * max(v, 1)
    return False


_SEP = r'\s*(?:-|–|—|to|through)\s*'
_NUMERIC_MY = r'(?<![\w/])(0?[1-9]|1[0-2])/(?:(?:0?[1-9]|[12]\d|3[01])/)?((?:19|20)\d\d)\b'   # 05/2019, 05/01/2019
_ENDPOINT = '(?:' + MONTH_RE + '|' + _NUMERIC_MY + ')'            # groups: month in words, year, month in digits, year
_ROLE_RANGE = re.compile(_ENDPOINT + _SEP + '(?:' + _ENDPOINT + r'|(Present|Current|Now)\b)', re.I)


def _role_range(paragraph):
    """A role's date range. Each end states its month in words ("May 2019") or in digits ("05/2019",
    "05/01/2019"); the 2 ends need not use the same form."""
    return _ROLE_RANGE.search(paragraph)


def _endpoint(m, first):
    """(year, month) from the 4 groups of 1 end of a role range, starting at group number first."""
    word, word_year, digits, digits_year = m.group(first, first + 1, first + 2, first + 3)
    return (int(word_year), MONTHS[word.lower().rstrip('.')]) if word else (int(digits_year), int(digits))


def roles(paras):
    """Each role in the resume with a month-and-year range: (names on its lines, start, end, text).
    start and end are (year, month); end is None for "Present"."""
    out = []
    for i, p in enumerate(paras):
        m = _role_range(p)
        if not m:
            continue
        start = _endpoint(m, 1)
        end = None if m.group(9) else _endpoint(m, 5)
        lines = [p[:m.start()] + ' ' + p[m.end():]]
        if i and not _role_range(paras[i - 1]) and len(paras[i - 1].split()) <= 14:
            lines.append(paras[i - 1])
        if i + 1 < len(paras) and not _role_range(paras[i + 1]) and len(paras[i + 1].split()) <= 14:
            lines.append(paras[i + 1])
        names = set()
        for line in lines:
            for seg in re.split(r'\s*[,|•·\t–—]\s*|\s{2,}', line):
                seg = seg.strip(' .;:()')
                if len(seg) >= 4 and seg[0].isupper() and seg not in STATES and seg.lower() not in STATE_NAMES \
                        and not re.fullmatch(r'[\d\s-]+', seg):
                    names.add(seg)
        out.append((names, start, end, m.group(0)))
    return out


def years(paras):
    return {y for p in paras for y in re.findall(r'\b((?:19|20)\d\d)\b', strip_contacts(p))}


def month_years(paras):
    out = {}
    for p in paras:
        for mon, yr in re.findall(MONTH_RE, p):
            out.setdefault((MONTHS[mon.lower().rstrip('.')], yr), set()).add(f'{mon} {yr}')
    return out


def proper_names(paras):
    """Capitalized sequences of 2 to 6 words, and single capitalized words of 4 letters or more."""
    multi, single = [], []
    for p in paras:
        if not re.search(r'[a-z]', p):      # an all-capitals heading
            continue
        for m in re.finditer(r"\b[A-Z][\w'’.&-]*(?:\s+(?:of|and|&|for|the|de)?\s*[A-Z][\w'’.&-]*){1,5}", p):
            words = m.group(0).split()
            while words and words[0] in STARTERS:
                words = words[1:]
            if len(words) >= 2:
                multi.append(' '.join(words).rstrip('.,;:'))
        for m in re.finditer(r"\b[A-Za-z][a-z]*[A-Z][\w]*\b|\b[A-Z][a-z]{3,}\b|\b[A-Z]{4,}\b", p):
            single.append(m.group(0))
    return multi, single


def key_of(name):
    k = name.lower().replace('&', ' and ')
    k = re.sub(r'\b(?:the|inc|llc|llp|corp|corporation|co|ltd)\b', ' ', k)
    k = re.sub(r"['’]s\b", '', k)
    return re.sub(r'[^a-z0-9]+', ' ', k).strip()


def credentials(paras):
    text = ' '.join(paras)
    return {name for name, rx in CREDENTIALS if re.search(rx, text, re.I if name in ('law license', 'cum laude') else 0)}


ORG_WORDS = {'Office', 'Department', 'Division', 'College', 'School', 'Board', 'Committee', 'Council', 'Bureau',
             'Center', 'Centre', 'University', 'Institute', 'Association', 'Society'}


def split_sentences(p):
    out, start = [], 0
    for m in re.finditer(r'[.!?]["”’)]*\s+(?=["“(]?[A-Z0-9])', p):
        if re.search(r'(?:\b(?:Mr|Ms|Mrs|Dr|Jr|Sr|St|No|Inc|Co|Corp|Ltd|vs)|\b[A-Z]|\bU\.S)\.$', p[:m.start() + 1]):
            continue
        out.append(p[start:m.start() + 1]); start = m.end()
    out.append(p[start:])
    return [s for s in out if s.strip()]


def title_phrases(paras):
    out = []
    for p in paras:
        for s in split_sentences(p):
            for m in TITLE_RE.finditer(s):
                phrase = m.group(0)
                other = False
                if re.search(r"['’]s\s", phrase):           # "UT's Chief Financial Officer"
                    phrase, other = re.split(r"['’]s\s", phrase)[-1], True
                words = phrase.split()
                while words and words[0] in STARTERS:
                    words = words[1:]
                if not words or words[0] in ORG_WORDS:
                    continue
                phrase = ' '.join(words).rstrip('.,;:')
                before = s[:m.start()].split()[-1:] if s[:m.start()].split() else []
                other = other or (bool(before) and before[0].lower() in OTHERS)
                other = other or bool(re.match(r"['’]s\b", s[m.end():]))  # "the Controller's office"
                out.append((phrase, other, s.strip()[:90]))
    return out


# ---------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('letter'); ap.add_argument('resume')
    ap.add_argument('--employer', help='the target employer, expected only in the letter')
    ap.add_argument('--title', help='the posting\'s job title, expected only in the letter')
    ap.add_argument('--posting', help='the posting as a text or Word file: its job number and the person it names '
                                      'are compared with the letter')
    ap.add_argument('--profile', help='the applicant\'s pasted LinkedIn profile (.txt, .md, or .docx)')
    ap.add_argument('--internal', action='store_true',
                    help='the target employer is the applicant\'s current employer: a sentence that names it '
                         'describes the applicant\'s own work there')
    a = ap.parse_args()
    try:
        lp, lbold = read_doc(a.letter)
        rp, rbold = read_doc(a.resume)
    except ValueError as error:
        print(f'[NOT RUN] {error}')
        return 1
    lp = [p for p in lp if p]; rp = [p for p in rp if p]
    body = letter_body(lp)
    findings = []

    def add(level, msg):
        findings.append((level, msg))

    # contact details
    le, lph, lli, lpl = contacts(lp)
    re_, rph, rli, rpl = contacts(rp)
    for label, l, r in (('email address', le, re_), ('telephone number', lph, rph), ('LinkedIn link', lli, rli)):
        if l and r and l != r:
            add('CONFLICT', f'{label}: the letter shows {sorted(l)}; the resume shows {sorted(r)}.')
        elif l and not r:
            add('INFO', f'{label}: only the letter shows one ({sorted(l)}). Correct if a recruiter told you to remove it.')
        elif r and not l:
            add('INFO', f'{label}: only the resume shows one ({sorted(r)}). Correct if a recruiter told you to remove it.')
    lcities = {c for c, _ in lpl}; rcities = {c for c, _ in rpl}
    if lcities and rcities and not (lcities & rcities):
        add('CONFLICT', f'city: the letter shows {sorted(sum((sorted(v) for v in lpl.values()), []))}; '
                        f'the resume shows {sorted(sum((sorted(v) for v in rpl.values()), []))}.')
    for key in set(lpl) & set(rpl):
        forms = lpl[key] | rpl[key]
        if len(forms) > 1:
            add('CHECK', f'place written 2 ways: {sorted(forms)}. Pick 1 form.')

    # the applicant's name
    name = next((p for p in rp[:3] if 1 < len(p.split()) <= 5 and not re.search(r'[\d@|]', p)), None)
    if name and name not in ' '.join(lp):
        last = name.split()[-1]
        seen = [p for p in lp if last in p and len(p) < 60]
        add('CHECK', f'the letter never shows your name exactly as the resume does ("{name}")'
                     + (f'; it shows {seen[:3]}' if seen else '') + '.')

    # the target employer
    if a.employer:
        forms = set(re.findall(re.escape(a.employer), ' '.join(lp), re.I))
        if not forms:
            add('CHECK', f'the letter never names the employer "{a.employer}".')
        elif len(forms) > 1:
            add('CHECK', f'the letter writes the employer {len(forms)} ways: {sorted(forms)}.')

    # figures
    lf, rf = figures(body), figures(rp)
    r_values = {f['value'] for f in rf}
    r_by_value, r_by_unit = {}, {}
    for f in rf:
        r_by_value.setdefault(f['value'], []).append(f)
        if f['unit']:
            r_by_unit.setdefault(f['unit'], []).append(f)
    employer_low = (a.employer or '').lower()
    done = set()
    for f in lf:
        v, u, raw, shown = f['value'], f['unit'], f['raw'], f['shown']
        if (v, u, raw) in done:
            continue
        done.add((v, u, raw))
        # RT-9: a figure in a sentence about the target employer is the employer's figure
        about_employer = bool(employer_low) and employer_low in f['sentence'].lower() and not a.internal
        strong = u in ('dollars', 'percent') or u in HEAD_NOUNS
        same_unit = r_by_unit.get(u, []) if u else []
        if same_unit and any(fits(f, x['value']) for x in same_unit):
            exact = [x for x in same_unit if x['value'] == v]
            raws = {x['raw'].replace(' ', '') for x in exact}
            if exact and raw.replace(' ', '') not in raws and (u in ('dollars', 'percent') or v >= 1000):
                add('CHECK', f'the same figure written 2 ways: letter "{raw}"; resume {sorted({x["raw"] for x in exact})}.')
            continue
        if not strong and any(fits(f, x) for x in r_values):
            continue        # the resume holds the value; a weak unit word is not enough to doubt it
        if same_unit:
            same = [x for x in same_unit if (u in HEAD_NOUNS) or (x['next'] == f['next'] and (f['next'] or not strong))
                    or len(x['words'] & f['words']) >= 2]
            if not same and u not in TIME_UNITS and len({x['value'] for x in same_unit}) == 1:
                same = same_unit    # the resume gives this unit 1 value, and the letter gives another
            differs = any(x['value'] != v for x in (same or same_unit))
            if differs and (same or same_unit) and not about_employer:
                shown_resume = same or same_unit
                add('CONFLICT', f'the letter says "{shown}"; the resume says {sorted({x["shown"] for x in shown_resume})}. '
                                'Make them agree, or confirm they describe different things.')
            elif same and not about_employer:
                add('CONFLICT', f'the letter says "{shown}"; the resume says {sorted({x["shown"] for x in same})}. '
                                'Make them agree, or confirm they describe different things.')
            else:
                add('CHECK', f'the letter says "{shown}"; the resume says {sorted({x["shown"] for x in same_unit})}. '
                             'Confirm that the figures fit together.'
                             + (' The sentence names the target employer, so the figure might be the employer\'s.'
                                if about_employer else ''))
        elif u in PEOPLE_UNITS and [x for x in rf if x['unit'] in PEOPLE_UNITS and PEOPLE_VERB.search(x['sentence'])] \
                and PEOPLE_VERB.search(f['sentence']) and not about_employer:
            other = [x for x in rf if x['unit'] in PEOPLE_UNITS and PEOPLE_VERB.search(x['sentence'])]
            add('CONFLICT', f'the letter says "{shown}"; the resume says {sorted({x["shown"] for x in other})}. '
                            'Both count the people the applicant supervises. Make them agree, or confirm they '
                            'describe different things.')
        elif any(fits(f, x) for x in r_values):
            continue
        elif v > 3 or strong:
            add('CHECK', f'figure in the letter that the resume does not hold: "{shown}". Confirm it, and consider '
                         'adding it to the resume.')

    # years and months
    ly, ry = years(body), years(rp)
    for y in sorted(ly - ry):
        add('CONFLICT', f'the letter mentions {y}; the resume never does. Make the dates agree, or confirm they describe different things.')
    lm, rm = month_years(body), month_years(rp)
    for k in sorted(set(lm) - set(rm)):
        add('CONFLICT', f'the letter says {sorted(lm[k])[0]}; the resume never shows that month and year.')

    # a month and year tied to an employer (RT-2): compare with that role's dates in the resume
    rroles = roles(rp)
    seen_dates = set()
    for p in body:
        for sent in split_sentences(p):
            low = sent.lower()
            for mm in re.finditer(MONTH_RE, sent):
                when = (int(mm.group(2)), MONTHS[mm.group(1).lower().rstrip('.')])
                mine = [(n, r) for r in rroles for n in r[0] if n.lower() in low]
                if not mine:
                    cue = re.search(r'(?i)\bI\s+(?:have\s+\w+\s+)?(?:joined|started|began)\b[^.]{0,30}$', sent[:mm.start()])
                    if cue and rroles and not any(r[1] == when for r in rroles) and mm.group(0) not in seen_dates:
                        seen_dates.add(mm.group(0))
                        add('CONFLICT', f'the letter says the applicant started in {mm.group(0)}; no role in the resume '
                                        f'starts then (the roles start: {sorted({r[3] for r in rroles})}). Make them agree.')
                    continue
                starts_cue = re.search(r'(?i)\b(?:since|joined|started|began|beginning|hired)\b[^.]{0,40}$',
                                       sent[:mm.start()])
                inside = any(r[1] <= when and (r[2] is None or when <= r[2]) for _, r in mine)
                is_start = any(r[1] == when for _, r in mine)
                if (starts_cue and not is_start) or not inside:
                    name, role = sorted(mine, key=lambda x: -len(x[0]))[0]
                    key = (mm.group(0), name)
                    if key not in seen_dates:
                        seen_dates.add(key)
                        add('CONFLICT', f'the letter says {mm.group(0)} for {name}; the resume gives {name} the '
                                        f'dates "{role[3]}". Make them agree.')

    # titles
    rtitles = [t for t in rbold if t != name and re.search(r'[a-z]', t)]
    rtitles += [p for p in rp if TITLE_RE.search(p) and len(p.split()) <= 12]
    re_line = ' '.join(p for p in lp if p.lower().startswith('re:'))
    seen_titles = set()
    for phrase, other, ctx in title_phrases(body):
        low = phrase.lower()
        if low in seen_titles or low in GENERIC_TITLES:
            continue
        seen_titles.add(low)
        if (a.title and low in a.title.lower()) or (a.title and a.title.lower() in low) or low in re_line.lower():
            continue
        if a.employer and a.employer.lower() in low:
            continue
        if any(phrase in t for t in rtitles):
            continue
        ci = [t for t in rtitles if low in t.lower()]
        if ci:
            add('CHECK', f'title capitalized differently: letter "{phrase}"; resume "{ci[0]}".')
            continue
        best = max(rtitles, key=lambda t: difflib.SequenceMatcher(None, low, t.lower()).ratio(), default='')
        same_words = best and set(key_of(phrase).split()) <= set(key_of(best).split())
        if best and (same_words or difflib.SequenceMatcher(None, low, best.lower()).ratio() >= 0.8):
            add('CONFLICT', f'title worded differently: letter "{phrase}"; resume "{best}". Use the resume\'s exact title.')
        elif other:
            add('INFO', f'title of another person? "{phrase}" ("{ctx}").')
        else:
            add('CONFLICT', f'title in the letter that the resume does not hold: "{phrase}" ("{ctx}").')

    # names written 2 ways, and possible misspellings
    lmulti, lsingle = proper_names(lp)
    rmulti, rsingle = proper_names(rp)
    groups = {}
    for n in lmulti + rmulti:
        n = re.sub(r"['’]s$", '', n)
        if n:
            groups.setdefault(key_of(n), set()).add(n)
    for k, forms in groups.items():
        if k and len(forms) > 1:
            add('CHECK', f'name written 2 ways: {sorted(forms)}. Pick 1 form.')
    by_lower = {}
    for t in lsingle + rsingle:
        by_lower.setdefault(t.lower(), set()).add(t)
    for low, forms in by_lower.items():
        if len(forms) < 2 or len(low) < 4:
            continue
        odd = [f for f in forms if not (f == f.capitalize() or f == f.lower())]
        if odd:
            add('CHECK', f'capitalization differs: {sorted(forms)}.')
    singles = sorted({re.sub(r"['’]s$", '', t) for t in lsingle + rsingle if len(t) >= 5 and not t.isupper()})
    flagged = set()
    for i, x in enumerate(singles):
        for y in singles[i + 1:]:
            if x.lower() == y.lower() or x.rstrip('s') == y.rstrip('s') or \
                    x.lower().startswith(y.lower()) or y.lower().startswith(x.lower()):
                continue
            sm = difflib.SequenceMatcher(None, x.lower(), y.lower())
            if sm.real_quick_ratio() >= 0.88 and sm.quick_ratio() >= 0.88 and sm.ratio() >= 0.88:
                pair = tuple(sorted((x, y)))
                if pair not in flagged:
                    flagged.add(pair)
                    add('CHECK', f'possible misspelling: "{x}" and "{y}".')

    # credentials
    lc, rc = credentials(lp), credentials(rp)
    for c in sorted(lc - rc):
        add('CHECK', f'the letter names "{c}"; the resume does not. The resume should hold every credential the letter names.')

    for cname, rx in CREDENTIALS:
        if cname not in lc or cname not in rc:
            continue
        flags = re.I if cname in ('law license', 'cum laude') else 0
        l_hits = [x for p_ in lp for x in split_sentences(p_) if re.search(rx, x, flags)]
        r_hits = [p_ for p_ in rp if re.search(rx, p_, flags)]
        if r_hits and all(CRED_QUALIFIER.search(x) for x in r_hits) and any(not CRED_QUALIFIER.search(x) for x in l_hits):
            add('CONFLICT', f'the letter claims "{cname}" without a qualifier; the resume says "{r_hits[0][:80]}". '
                            'A candidate or a lapsed holder does not hold the credential. Make them agree.')

    if a.profile:
        try:
            if not a.profile.lower().endswith(('.txt', '.md', '.docx')):
                raise ValueError('profile must be a .txt, .md, or .docx file')
            pp = [p for p in read_doc(a.profile)[0] if p]
        except Exception as error:
            add('NOT RUN', f'could not read the LinkedIn profile: {error}.')
            pp = []
        if pp:
            profile_roles, resume_roles = roles(pp), roles(rp)
            for profile_role in profile_roles:
                profile_employers = {key_of(n) for n in profile_role[0] if not TITLE_RE.search(n)}
                shared = []
                for resume_role in resume_roles:
                    resume_employers = {key_of(n) for n in resume_role[0] if not TITLE_RE.search(n)}
                    common = profile_employers & resume_employers
                    if common:
                        shared.append(resume_role)
                for resume_role in shared:
                    if (profile_role[1], profile_role[2]) != (resume_role[1], resume_role[2]):
                        add('CONFLICT', f'profile vs resume: role dates for {sorted(profile_role[0])} are '
                                        f'"{profile_role[3]}" in the profile and "{resume_role[3]}" in the resume.')

            profile_titles = title_phrases(pp)
            for phrase, _, _ in profile_titles:
                low = phrase.casefold()
                if any(low == title.casefold() for title in rtitles):
                    continue
                best = max(rtitles, key=lambda title: difflib.SequenceMatcher(None, low, title.casefold()).ratio(),
                           default='')
                ratio = difflib.SequenceMatcher(None, low, best.casefold()).ratio() if best else 0
                if best and ratio >= 0.8:
                    add('CONFLICT', f'profile vs resume: title "{phrase}" in the profile; the resume says '
                                    f'"{best}". Make them agree.')
                else:
                    add('CHECK', f'profile vs resume: the profile lists title "{phrase}" and the resume does not; '
                                 'the resume can leave that role out; confirm that it should.')

            profile_credentials, resume_credentials = credentials(pp), credentials(rp)
            for credential in sorted(profile_credentials ^ resume_credentials):
                side = 'profile' if credential in profile_credentials else 'resume'
                add('CHECK', f'profile vs resume: {side} lists "{credential}" and the other does not.')
            for credential, rx in CREDENTIALS:
                if credential not in profile_credentials or credential not in resume_credentials:
                    continue
                flags = re.I if credential in ('law license', 'cum laude') else 0
                p_hits = [p for p in pp if re.search(rx, p, flags)]
                r_hits = [p for p in rp if re.search(rx, p, flags)]
                p_qualified = bool(p_hits) and all(CRED_QUALIFIER.search(p) for p in p_hits)
                r_qualified = bool(r_hits) and all(CRED_QUALIFIER.search(p) for p in r_hits)
                if p_qualified != r_qualified:
                    add('CONFLICT', f'profile vs resume: "{credential}" has different status wording.')

    # the posting: job number and the person named
    if a.posting:
        pp = [p_ for p_ in read_doc(a.posting)[0] if p_]
        ptext, ltext = ' '.join(pp), ' '.join(lp)
        def job_numbers(t):
            return {(m.group(1) or m.group(0)) for m in JOB_NUMBER.finditer(t)}
        pj, lj = job_numbers(ptext), job_numbers(ltext)
        if pj and lj and not (pj & lj):
            add('CONFLICT', f'job number: the letter shows {sorted(lj)}; the posting shows {sorted(pj)}.')
        elif pj and not lj:
            add('CHECK', f'the posting gives a job number {sorted(pj)}; the letter shows none.')
        p_names = set(re.findall(r"\b[A-Z][a-z]+(?:\s+[A-Z]\.)?\s+[A-Z][a-z]+(?:-[A-Z][a-z]+)?\b", ptext))
        for sal in re.finditer(r'(?m)\bDear\s+(?:(?:Mr|Ms|Mrs|Mx|Dr|Prof)\.?\s+)?([A-Z][\w.\'’-]*(?:\s+[A-Z][\w\'’-]*)*)', ltext):
            who = sal.group(1).strip()
            last = who.split()[-1]
            if last in ('Hiring', 'Manager', 'Team', 'Committee', 'Members', 'Search', 'Recruiter', 'Director'):
                continue
            lasts = {n.split()[-1] for n in p_names}
            if last in lasts or last in ptext:
                continue
            near = difflib.get_close_matches(last, sorted(lasts), n=1, cutoff=0.75)
            if near:
                add('CONFLICT', f'addressee: the letter says "{last}"; the posting says "{near[0]}".')
            else:
                add('CHECK', f'the letter is addressed to "{who}"; the posting does not name that person. '
                             'Confirm the name and its spelling against a source.')

    # report
    order = {'CONFLICT': 0, 'NOT RUN': 0, 'CHECK': 1, 'INFO': 2}
    findings.sort(key=lambda f: order[f[0]])
    print(f'Letter: {a.letter}\nResume: {a.resume}')
    for i, (level, msg) in enumerate(findings, 1):
        print(f'{i}. [{level}] {msg}')
    counts = {k: sum(1 for f in findings if f[0] == k) for k in (*order, 'NOT RUN')}
    print(f'{counts["CONFLICT"]} conflicts, {counts["CHECK"]} to check, {counts["INFO"]} for information, '
          f'{counts["NOT RUN"]} not run. '
          'Then read both documents side by side: the size of each verb, dates of departure, tense, and the lead '
          'example (plain-language.md §5).')
    return 1 if counts['CONFLICT'] or counts['CHECK'] or counts['NOT RUN'] else 0


if __name__ == '__main__':
    sys.exit(main())
