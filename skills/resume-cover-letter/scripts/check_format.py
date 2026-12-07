#!/usr/bin/env python3
"""The nitpick audit: check the format of each Word file, then compare the files with each other.

Usage:
    python3 -I check_format.py FILE.docx [FILE.docx ...] [--name "Applicant Name"] [--employer NAME]
                               [--country US] [--dict PATH] [--no-render] [--min-margin 0.75]
                               [--margin-floor NAME=INCHES ...]

Rules: references/plain-language.md §6. Run it on the cover letter and the resume together, so
that the cross-file checks run.

Each file:
  typeface of every run of text (from the run, its styles, the document defaults, and the theme);
  sizes; color, highlight, shading, strikethrough, underlining, hidden and white text;
  tracked changes, format changes, and comments; placeholders;
  file properties (author, title, subject, keywords, company, template);
  page size and margins; the number of lines on the last page (needs LibreOffice and pdftotext);
  double spaces, sentence spacing, a space before punctuation, a missing space after a comma;
  repeated words; straight and curly quotation marks; dashes and date-range separators;
  month styles; state-name styles; "%" and "percent"; numbers written as words; telephone formats;
  bullet characters, bullet indents, and bullet end punctuation; section-heading case; justified text;
  runs of empty paragraphs; links whose visible text differs from their target; the employer's name
  (with --employer); spelling, when a dictionary is installed.
  U.S. personal-data labels and a Social Security number pattern (skipped with --country other than US).
  --min-margin sets the margin floor in inches for every file (0.75). --margin-floor NAME=INCHES sets it for
  1 file; the gate passes 0.5 for a federal resume (OPM's own advice) and leaves the letter at 0.75.
Across files:
  typeface, body size, page size, margins, sentence spacing, quotation marks, month style, state
  style, telephone format, percent style, and date-range style.

Levels: FAIL (fix before sending), CHECK (decide), INFO (for the record).
The audit reads the fonts that the file names; it cannot know which fonts the reader's computer has.

Exit code: 0 when no FAIL or CHECK finding exists, 1 otherwise.
"""
import argparse, collections, os, re, shutil, subprocess, sys, tempfile, zipfile
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_io import open_docx

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PR = '{http://schemas.openxmlformats.org/package/2006/relationships}'
DC = '{http://purl.org/dc/elements/1.1/}'
CP = '{http://schemas.openxmlformats.org/package/2006/metadata/core-properties}'
EP = '{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}'

SECTION_WORDS = {
    'summary', 'professional summary', 'profile', 'professional profile', 'experience', 'professional experience',
    'work experience', 'employment', 'employment history', 'education', 'skills', 'core competencies',
    'technical skills', 'certifications', 'licenses', 'licenses and certifications', 'certifications and licenses',
    'select accomplishments', 'selected accomplishments', 'career highlights', 'key achievements', 'awards',
    'honors', 'awards and honors', 'publications', 'presentations', 'volunteer', 'volunteer experience',
    'professional affiliations', 'affiliations', 'memberships', 'references', 'projects', 'training',
    'languages', 'leadership', 'bar admissions', 'professional development', 'community service',
}
FULL_MONTHS = ['January', 'February', 'March', 'April', 'August', 'September', 'October', 'November', 'December']
NEUTRAL_MONTHS = ['May', 'June', 'July']
ABBR_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'Aug', 'Sep', 'Sept', 'Oct', 'Nov', 'Dec']
ANY_MONTH = r'(?:' + '|'.join(FULL_MONTHS + NEUTRAL_MONTHS + ABBR_MONTHS + ['Jun', 'Jul']) + r')\.?'
YEARISH = rf'(?:{ANY_MONTH}\s+)?(?:19|20)\d\d'
DATE_VALUE = rf'(?:0[1-9]|1[0-2])/(?:19|20)\d\d|{ANY_MONTH}\s+(?:19|20)\d\d|' \
             rf'(?:Spring|Summer|Fall|Autumn|Winter)\s+(?:19|20)\d\d|(?:19|20)\d\d'
DATE_RANGE = re.compile(rf'(?<!\w)({DATE_VALUE})\s*(?:–|—|-|\bto\b)\s*'
                        rf'({DATE_VALUE}|Present|Current|Now|Today)\b', re.I)


def date_format(value):
    if re.fullmatch(r'(?:0[1-9]|1[0-2])/(?:19|20)\d\d', value, re.I):
        return 'MM/YYYY'
    if re.fullmatch(r'(?:Spring|Summer|Fall|Autumn|Winter)\s+(?:19|20)\d\d', value, re.I):
        return 'season + year'
    month = re.fullmatch(rf'({ANY_MONTH})\s+(?:19|20)\d\d', value, re.I)
    if month:
        return 'full month name + year' if month.group(1).rstrip('.').casefold() in {
            item.casefold() for item in FULL_MONTHS + NEUTRAL_MONTHS
        } else 'abbreviated month + year'
    if re.fullmatch(r'(?:19|20)\d\d', value):
        return 'year only'
    return None
STATE_CODES = ('AL AK AZ AR CA CO CT DE FL GA HI ID IL IN IA KS KY LA ME MD MA MI MN MS MO MT NE NV NH NJ NM NY '
               'NC ND OH OK OR PA RI SC SD TN TX UT VT VA WA WV WI WY DC').split()
STATE_FULL = ['Alabama', 'Alaska', 'Arizona', 'Arkansas', 'California', 'Colorado', 'Connecticut', 'Delaware',
              'Florida', 'Georgia', 'Hawaii', 'Idaho', 'Illinois', 'Indiana', 'Iowa', 'Kansas', 'Kentucky',
              'Louisiana', 'Maine', 'Maryland', 'Massachusetts', 'Michigan', 'Minnesota', 'Mississippi', 'Missouri',
              'Montana', 'Nebraska', 'Nevada', 'New Hampshire', 'New Jersey', 'New Mexico', 'New York',
              'North Carolina', 'North Dakota', 'Ohio', 'Oklahoma', 'Oregon', 'Pennsylvania', 'Rhode Island',
              'South Carolina', 'South Dakota', 'Tennessee', 'Texas', 'Utah', 'Vermont', 'Virginia', 'Washington',
              'West Virginia', 'Wisconsin', 'Wyoming']
STATE_AP = ['Ala', 'Ariz', 'Ark', 'Calif', 'Colo', 'Conn', 'Del', 'Fla', 'Ga', 'Ill', 'Ind', 'Kan', 'Ky', 'La', 'Md',
            'Mass', 'Mich', 'Minn', 'Miss', 'Mo', 'Mont', 'Neb', 'Nev', 'N.H', 'N.J', 'N.M', 'N.Y', 'N.C', 'N.D',
            'Okla', 'Ore', 'Pa', 'R.I', 'S.C', 'S.D', 'Tenn', 'Vt', 'Va', 'Wash', 'W.Va', 'Wis', 'Wyo']
PHONE = re.compile(r'(?:\+?1[\s.-]?)?\(?\b\d{3}\)?[\s.-]?\d{3}[\s.-]\d{4}\b')
ABBR_BEFORE = re.compile(r'(?:\b(?:Mr|Ms|Mrs|Dr|Jr|Sr|St|No|Inc|Co|Corp|Ltd|vs|etc|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|'
                         r'Sept|Oct|Nov|Dec)|\b[A-Z]|\be\.g|\bi\.e|\bU\.S|\ba\.m|\bp\.m)$')
BAD_AUTHORS = {'claude', 'python-docx', 'docx', 'un-named', 'unnamed', 'author', 'user', 'microsoft office user',
               'administrator', 'admin', 'owner', 'openpyxl', 'apache poi', 'pandoc'}
PLACEHOLDER = re.compile(r'\[[^\]\n]{1,400}\]|\bTBD\b|\bX{3,}\b|lorem ipsum|\{\{|\bInsert (?:name|company|title|date|'
                         r'employer)\b|\b(?:Company Name|Hiring Manager Name|Your Name|Job Title Here)\b', re.I)
SPELLED = re.compile(r'\b(?:two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|thirteen|fourteen|fifteen|'
                     r'sixteen|seventeen|eighteen|nineteen|twenty|thirty|forty|fifty|sixty|seventy|eighty|ninety|'
                     r'hundred|thousand)\b', re.I)
PERSONAL_DATA_SSN = re.compile(
    r'\b\d{3}-\d{2}-\d{4}\b|\b(?:SSN|social security (?:number|no\.?)|passport (?:number|no\.?))\s*[:#]',
    re.I,
)
PERSONAL_DATA_LABELS = [
    ('date of birth', r'\bdate of birth\b'),
    ('DOB', r'\bDOB\b'),
    ('born on', r'\bborn on\b'),
    # "Age: 45", or "Age 45" at the start of a line or after a separator; never "students age 5 to 12"
    ('age', r'\bage\s*:|(?:^|[\n|•·;,]\s*)age\s+\d{2}\b(?!\s*(?:[-–]|to\b|and\b|days?\b|months?\b|weeks?\b))'),
    ('marital status', r'\bmarital status\b'),
    ('gender', r'\bgender\s*:'),
    ('sex', r'\bsex\s*:'),
    ('nationality', r'\bnationality\s*:'),
    ('religion', r'\breligion\s*:'),
    ('number of children', r'\bnumber of children\b'),
    ('children', r'\bchildren\s*:'),
    ('references available on request', r'\breferences available (?:on|upon) request\b'),
    ('salary history', r'\bsalary history\b'),
]


def rprops(rpr):
    d = {}
    if rpr is None:
        return d
    f = rpr.find(W + 'rFonts')
    if f is not None:
        theme = f.get(W + 'asciiTheme') or f.get(W + 'hAnsiTheme')
        name = f.get(W + 'ascii') or f.get(W + 'hAnsi')
        if theme:
            d['font'] = ('theme', theme)
        elif name:
            d['font'] = name
    s = rpr.find(W + 'sz')
    if s is not None and (s.get(W + 'val') or '').isdigit():
        d['sz'] = int(s.get(W + 'val'))
    c = rpr.find(W + 'color')
    if c is not None:
        d['color'] = c.get(W + 'val')
    for tag in ('b', 'i', 'strike', 'dstrike', 'vanish', 'caps'):
        e = rpr.find(W + tag)
        if e is not None:
            d[tag] = e.get(W + 'val', 'true') not in ('0', 'false', 'off')
    u = rpr.find(W + 'u')
    if u is not None:
        d['u'] = u.get(W + 'val', 'single') != 'none'
    h = rpr.find(W + 'highlight')
    if h is not None:
        d['highlight'] = h.get(W + 'val') not in (None, 'none')
    sh = rpr.find(W + 'shd')
    if sh is not None and (sh.get(W + 'fill') or 'auto').lower() not in ('auto', 'ffffff'):
        d['shade'] = sh.get(W + 'fill')
    rs = rpr.find(W + 'rStyle')
    if rs is not None:
        d['rStyle'] = rs.get(W + 'val')
    return d


class Doc:
    def __init__(self, path):
        self.path, self.name = path, os.path.basename(path)
        self.z = open_docx(path)
        self.names = set(self.z.namelist())
        self.xml = self.z.read('word/document.xml').decode('utf-8', 'replace')
        self.root = ET.fromstring(self.z.read('word/document.xml'))
        self.parent = {c: p for p in self.root.iter() for c in p}
        self.theme = self._theme()
        self.styles, self.defaults, self.default_p = self._styles()
        self._cache = {}
        self.rels = self._rels()
        self.paras = self._paras()

    def read_xml(self, name):
        return ET.fromstring(self.z.read(name)) if name in self.names else None

    def _theme(self):
        out = {}
        for n in sorted(self.names):
            if re.match(r'word/theme/theme\d*\.xml$', n):
                t = self.read_xml(n)
                for kind in ('minor', 'major'):
                    el = t.find(f'.//{A}{kind}Font/{A}latin')
                    if el is not None and el.get('typeface'):
                        out[kind] = el.get('typeface')
                break
        return out

    def _styles(self):
        styles, defaults, default_p = {}, {}, None
        sr = self.read_xml('word/styles.xml')
        if sr is None:
            return styles, defaults, default_p
        dd = sr.find(W + 'docDefaults')
        if dd is not None:
            rd = dd.find(W + 'rPrDefault')
            if rd is not None:
                defaults = rprops(rd.find(W + 'rPr'))
        for st in sr.findall(W + 'style'):
            sid = st.get(W + 'styleId')
            based = st.find(W + 'basedOn')
            ppr = st.find(W + 'pPr')
            jc = ppr.find(W + 'jc') if ppr is not None else None
            nm = st.find(W + 'name')
            styles[sid] = {'type': st.get(W + 'type'), 'based': based.get(W + 'val') if based is not None else None,
                           'r': rprops(st.find(W + 'rPr')), 'jc': jc.get(W + 'val') if jc is not None else None,
                           'num': ppr is not None and ppr.find(W + 'numPr') is not None,
                           'name': nm.get(W + 'val') if nm is not None else sid}
            if st.get(W + 'type') == 'paragraph' and st.get(W + 'default') in ('1', 'true'):
                default_p = sid
        return styles, defaults, default_p

    def style_chain(self, sid, key):
        """Merge a style's properties with those of the styles it is based on."""
        start = sid
        if (start, key) in self._cache:
            return self._cache[(start, key)]
        seen, chain = set(), []
        while sid and sid in self.styles and sid not in seen:
            seen.add(sid); chain.append(self.styles[sid]); sid = self.styles[sid]['based']
        if key == 'r':
            out = {}
            for st in reversed(chain):
                out.update(st['r'])
        else:
            out = next((st[key] for st in chain if st[key]), None)
        self._cache[(start, key)] = out
        return out

    def _rels(self):
        out = {}
        rr = self.read_xml('word/_rels/document.xml.rels')
        if rr is not None:
            for rel in rr.findall(PR + 'Relationship'):
                out[rel.get('Id')] = rel.get('Target')
        return out

    def ancestor(self, el, tags):
        el = self.parent.get(el)
        while el is not None:
            if el.tag in tags:
                return el
            el = self.parent.get(el)
        return None

    def _paras(self):
        out, self.word_marks = [], []
        for i, p in enumerate(self.root.iter(W + 'p'), 1):
            ppr = p.find(W + 'pPr')
            ps = ppr.find(W + 'pStyle') if ppr is not None else None
            sid = ps.get(W + 'val') if ps is not None else self.default_p
            base = dict(self.defaults); base.update(self.style_chain(sid, 'r'))
            runs, text = [], []
            flag, word = False, []
            for el in p.iter():  # Word's own spelling marks, in document order
                if el.tag == W + 'proofErr':
                    kind = el.get(W + 'type')
                    if kind == 'spellStart':
                        flag, word = True, []
                    elif kind == 'spellEnd' and flag:
                        if ''.join(word).strip():
                            self.word_marks.append((i, ''.join(word).strip()))
                        flag = False
                elif flag and el.tag == W + 't' and self.ancestor(el, (W + 'del', W + 'moveFrom')) is None:
                    word.append(el.text or '')
            for r in p.iter(W + 'r'):
                if self.ancestor(r, (W + 'del', W + 'moveFrom')) is not None:
                    continue
                t = ''.join(x.text or '' for x in r if x.tag == W + 't')
                tabs = ''.join(' ' for x in r if x.tag in (W + 'tab', W + 'br'))
                text.append(t + tabs)
                if not t:
                    continue
                d = dict(base)
                own = rprops(r.find(W + 'rPr'))
                if own.get('rStyle'):
                    d.update(self.style_chain(own['rStyle'], 'r'))
                d.update(own)
                font = d.get('font')
                if isinstance(font, tuple):
                    kind = 'major' if font[1].startswith('major') else 'minor'
                    font = self.theme.get(kind) or f'theme {kind} font'
                d['font'] = font or 'Times New Roman (Word default)'
                d['sz'] = d.get('sz', 20)
                d['link'] = (self.ancestor(r, (W + 'hyperlink',)) is not None
                             or 'hyperlink' in (own.get('rStyle') or '').lower())
                runs.append((t, d))
            numpr = ppr.find(W + 'numPr') if ppr is not None else None
            jc = ppr.find(W + 'jc') if ppr is not None else None
            ind = ppr.find(W + 'ind') if ppr is not None else None
            out.append({
                'i': i, 'el': p, 'text': ''.join(text), 'runs': runs, 'style': sid,
                'bullet': numpr is not None or bool(self.style_chain(sid, 'num')),
                'numpr': numpr, 'jc': jc.get(W + 'val') if jc is not None else self.style_chain(sid, 'jc'),
                'ind': (ind.get(W + 'left') or ind.get(W + 'start')) if ind is not None else None,
                'graphic': p.find(f'.//{W}drawing') is not None,
            })
        return out

    def numbering(self):
        """Map (numId, ilvl) to (numFmt, lvlText, indent)."""
        nr = self.read_xml('word/numbering.xml')
        out = {}
        if nr is None:
            return out
        abstract = {}
        for an in nr.findall(W + 'abstractNum'):
            lv = {}
            for l in an.findall(W + 'lvl'):
                fmt, txt, ind = l.find(W + 'numFmt'), l.find(W + 'lvlText'), l.find(f'{W}pPr/{W}ind')
                lv[l.get(W + 'ilvl')] = (fmt.get(W + 'val') if fmt is not None else None,
                                         txt.get(W + 'val') if txt is not None else None,
                                         (ind.get(W + 'left') or ind.get(W + 'start')) if ind is not None else None)
            abstract[an.get(W + 'abstractNumId')] = lv
        for n in nr.findall(W + 'num'):
            aid = n.find(W + 'abstractNumId')
            if aid is not None:
                for ilvl, v in abstract.get(aid.get(W + 'val'), {}).items():
                    out[(n.get(W + 'numId'), ilvl)] = v
        return out


def near_white(color):
    """True for a color too pale to read on white paper (relative luminance above 0.8)."""
    if not re.fullmatch(r'[0-9a-f]{6}', color or ''):
        return False
    r, g, b = (int(color[i:i + 2], 16) / 255 for i in (0, 2, 4))
    lin = lambda c: c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b) > 0.8


OTHER_EMPLOYER = re.compile(
    r"(?:position|role|opening|opportunity|vacancy|team|career)\s+(?:at|with)\s+(?:the\s+)?"
    r"([A-Z][\w&'’.-]*(?:\s+(?:of|and|&|[A-Z][\w&'’.-]*)){0,4})"
    r"|\b(?:join(?:ing)?|work(?:ing)?\s+(?:at|for)|contribut(?:e|ing)\s+to|appl(?:y|ying)\s+to)\s+(?:the\s+)?"
    r"([A-Z][\w&'’.-]*(?:\s+(?:of|and|&|[A-Z][\w&'’.-]*)){0,4})")


def other_employers(text, employer):
    """Names that the text treats as the employer applied to, other than the target employer."""
    out = []
    emp = employer.lower()
    for m in OTHER_EMPLOYER.finditer(text):
        name = (m.group(1) or m.group(2)).rstrip(".,;:'’")
        low = name.lower()
        if emp in low or low in emp or any(w in emp.split() for w in low.split() if len(w) > 3):
            continue
        if name not in out:
            out.append(name)
    return out


def classify_phone(p):
    core = re.sub(r'^\+?1[\s.-]?', '', p)
    style = ('(ddd) ddd-dddd' if core.startswith('(') else
             'ddd-ddd-dddd' if re.match(r'\d{3}-\d{3}-\d{4}$', core) else
             'ddd.ddd.dddd' if re.match(r'\d{3}\.\d{3}\.\d{4}$', core) else 'ddd ddd dddd')
    return ('+1 ' if p.strip().startswith(('+', '1')) and len(re.sub(r'\D', '', p)) == 11 else '') + style


def load_dict(path):
    cands = [path] if path else ['/usr/share/hunspell/en_US.dic', '/usr/share/myspell/en_US.dic',
                                 '/usr/share/myspell/dicts/en_US.dic', '/usr/share/dict/words']
    for c in cands:
        if c and os.path.exists(c):
            with open(c, encoding='utf-8', errors='ignore') as f:
                lines = f.read().splitlines()
            if c.endswith('.dic') and lines and lines[0].strip().isdigit():
                lines = lines[1:]
            return {l.split('/')[0].strip().lower() for l in lines if l.strip()}, c
    return None, None


ALLOW = {'under', 'invoice', 'invoices', 'invoicing', 'email', 'emails', 'online', 'website', 'websites', 'workflow',
         'workflows', 'onboarding', 'offboarding', 'stakeholder', 'stakeholders', 'vendor', 'vendors', 'procurement',
         'dashboard', 'dashboards', 'spreadsheet', 'spreadsheets', 'webinar', 'webinars', 'catalog', 'teammate',
         'teammates', 'cybersecurity', 'healthcare', 'nonprofit', 'nonprofits', 'interdepartmental', 'subcontractor',
         'subcontractors', 'reengineered', 'reengineering', 'upskilled', 'benchmarking', 'sourcing', 'outsourcing',
         'scalable', 'scalability', 'laude', 'magna', 'summa', 'juris', 'week', 'weeks', 'audit', 'audits', 'login',
         'username', 'enterprise', 'analytics', 'automation', 'automated', 'reconciliation', 'reconciliations',
         # common words that some installed dictionaries omit
         'into', 'onto', 'under', 'after', 'only', 'with', 'from', 'that', 'this', 'which', 'over', 'within',
         'without', 'about', 'before', 'between', 'through', 'during', 'across', 'against', 'among', 'around',
         'behind', 'below', 'beside', 'beyond', 'despite', 'inside', 'near', 'outside', 'past', 'since', 'than',
         'toward', 'towards', 'upon', 'while', 'whose', 'whom', 'what', 'when', 'where', 'each', 'every', 'both',
         'either', 'neither', 'some', 'many', 'much', 'more', 'most', 'other', 'another', 'also', 'just', 'very',
         'well', 'even', 'still', 'again', 'already', 'always', 'never', 'often', 'once', 'then', 'there', 'here',
         'these', 'those', 'their', 'them', 'they', 'your', 'yours', 'ours', 'theirs', 'mine', 'have', 'been',
         'were', 'will', 'would', 'could', 'should', 'must', 'might', 'shall'}
SUFFIXES = [("'s", ''), ('s', ''), ('es', ''), ('ies', 'y'), ('ed', ''), ('ed', 'e'), ('ied', 'y'), ('ing', ''),
            ('ing', 'e'), ('ly', ''), ('er', ''), ('ers', ''), ('ment', ''), ('ments', ''), ('ness', ''),
            ('ation', 'e'), ('ations', 'e'), ('ation', ''), ('al', ''), ('ally', ''), ('ity', 'e'), ('ize', ''),
            ('ized', ''), ('ization', ''), ('able', ''), ('ability', ''), ('ive', 'e'), ('ives', 'e')]
PREFIXES = ['re', 'un', 'pre', 'co', 'non', 'over', 'under', 'sub', 'multi', 'inter', 'cross', 'self', 'mis', 'de']


def known(w, D):
    w = w.lower().replace('’', "'")
    if w in D:
        return True
    for suf, rep in SUFFIXES:
        if w.endswith(suf) and len(w) - len(suf) >= 3 and (w[:-len(suf)] + rep) in D:
            return True
    if w.endswith(("'s",)) and w[:-2] in D:
        return True
    for pre in PREFIXES:
        if w.startswith(pre) and len(w) - len(pre) >= 4 and known(w[len(pre):], D):
            return True
    if len(w) > 4 and w[-1] == w[-2] == 's':
        return False
    return False


def audit(doc, args, add, info):
    paras = doc.paras
    texts = [p['text'] for p in paras]
    alltext = '\n'.join(texts)
    style = {}

    # ---- personal data that a U.S. resume leaves off
    if args.country.upper() == 'US':
        if PERSONAL_DATA_SSN.search(alltext):
            add('FAIL', doc.name, 'Social Security number pattern. Remove it: no U.S. resume or letter needs it.')
        for label, pattern in PERSONAL_DATA_LABELS:
            if re.search(pattern, alltext, re.I):
                if label == 'references available on request':
                    message = 'Leave this line off; give references when asked (Harvard FAS resume guide).'
                else:
                    message = 'Leave this off for a U.S. employer unless the employer asks for it ' \
                              '(Harvard FAS resume guide; EEOC, Prohibited Employment Policies/Practices, ' \
                              'pre-employment inquiries).'
                add('CHECK', doc.name, f'{label}: {message}')
    else:
        info(doc.name, 'Personal-data screen skipped: norms differ outside the US')

    # ---- typeface and size
    fonts, sizes = collections.Counter(), collections.Counter()
    examples = collections.defaultdict(list)
    for p in paras:
        for t, d in p['runs']:
            fonts[d['font']] += len(t); sizes[d['sz']] += len(t)
            if len(examples[d['font']]) < 3:
                examples[d['font']].append(f'¶{p["i"]} "{t.strip()[:40]}"')
            if len(examples[('sz', d['sz'])]) < 3:
                examples[('sz', d['sz'])].append(f'¶{p["i"]} "{t.strip()[:40]}"')
    main_font = fonts.most_common(1)[0][0] if fonts else None
    body_sz = sizes.most_common(1)[0][0] if sizes else None
    style['font'], style['size'] = main_font, body_sz
    if len(fonts) > 1:
        minority = '; '.join(f'{f} ({n} characters: {", ".join(examples[f])})' for f, n in fonts.most_common()[1:])
        add('FAIL', doc.name, f'2 or more typefaces. Main: {main_font} ({fonts[main_font]} characters). Also: '
                              f'{minority}. Set every run to {main_font}.')
    for sz, n in sorted(sizes.items()):
        if sz < 20:
            add('FAIL', doc.name, f'text below 10 point ({sz / 2:g} pt): {", ".join(examples[("sz", sz)])}.')
    other_sizes = [f'{sz / 2:g} pt: {", ".join(examples[("sz", sz)][:2])}' for sz in sorted(sizes) if sz != body_sz]
    if other_sizes:
        info(doc.name, f'body text {body_sz / 2:g} pt; other sizes: ' + '; '.join(other_sizes) +
             '. Expected for the name and headings only.')
    for p in paras:
        body_runs = [(t, d) for t, d in p['runs'] if t.strip()]
        if len(p['text'].split()) > 12 and body_runs and any(d['sz'] != body_sz for _, d in body_runs):
            add('CHECK', doc.name, f'¶{p["i"]}: body text in a size other than {body_sz / 2:g} pt: "{p["text"][:50]}".')

    # ---- color and emphasis
    for p in paras:
        for t, d in p['runs']:
            if not t.strip():
                continue
            where = f'¶{p["i"]} "{t.strip()[:40]}"'
            color = (d.get('color') or 'auto').lower()
            if d.get('vanish'):
                add('FAIL', doc.name, f'hidden text: {where}. A parser reads hidden text; delete it.')
            if color == 'ffffff' or near_white(color):
                add('FAIL', doc.name, f'white or near-white text (#{color}): {where}. A parser reads it, and a '
                                      'recruiter sees it out of context.')
            elif color not in ('auto', '000000') and not d['link']:
                add('CHECK', doc.name, f'colored text (#{color}): {where}.')
            if d.get('highlight'):
                add('FAIL', doc.name, f'highlighted text: {where}.')
            if d.get('shade'):
                add('CHECK', doc.name, f'shaded text (#{d["shade"]}): {where}.')
            if d.get('strike') or d.get('dstrike'):
                add('FAIL', doc.name, f'strikethrough text: {where}.')
            if d.get('u') and not d['link']:
                add('CHECK', doc.name, f'underlined text that is not a link: {where}.')

    # ---- leftovers
    marks = {k: len(re.findall(rf'<w:{k}[ >]', doc.xml)) for k in
             ('ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'sectPrChange')}
    marks = {k: v for k, v in marks.items() if v}
    if marks:
        add('FAIL', doc.name, 'tracked changes remain (' + ', '.join(f'{v} {k}' for k, v in marks.items()) +
            '). Accept or reject every change before sending.')
    if 'word/comments.xml' in doc.names:
        n = len(doc.read_xml('word/comments.xml').findall(W + 'comment'))
        if n:
            add('FAIL', doc.name, f'{n} comments remain. Delete them before sending.')
    for p in paras:
        for m in PLACEHOLDER.finditer(p['text']):
            add('FAIL', doc.name, f'¶{p["i"]}: placeholder "{m.group(0)}".')

    # ---- file properties
    props = {}
    core = doc.read_xml('docProps/core.xml')
    if core is not None:
        for tag, ns in (('creator', DC), ('lastModifiedBy', CP), ('title', DC), ('subject', DC),
                        ('keywords', CP), ('description', DC), ('category', CP)):
            el = core.find(ns + tag)
            if el is not None and (el.text or '').strip():
                props[tag] = el.text.strip()
    app = doc.read_xml('docProps/app.xml')
    if app is not None:
        for tag in ('Company', 'Manager', 'Template', 'Application'):
            el = app.find(EP + tag)
            if el is not None and (el.text or '').strip():
                props[tag] = el.text.strip()
    if props:
        info(doc.name, 'file properties: ' + '; '.join(f'{k} = "{v}"' for k, v in props.items()))
    for k in ('creator', 'lastModifiedBy'):
        v = props.get(k)
        if v and (v.lower() in BAD_AUTHORS or 'docx' in v.lower()):
            add('CHECK', doc.name, f'the {k} property shows "{v}". Set it to your name or clear it '
                                   '(Word: File > Info > Properties).')
        elif v and args.name and args.name.lower() not in v.lower() and v.lower() not in args.name.lower():
            add('CHECK', doc.name, f'the {k} property shows "{v}", not "{args.name}".')
    if props.get('Company') and (not args.name or args.name.lower() not in props['Company'].lower()):
        add('CHECK', doc.name, f'the Company property shows "{props["Company"]}". A reader can see it in the file\'s '
                               'properties; clear it unless you mean it.')
    if props.get('Template') and not re.match(r'^Normal(?:\.dotm)?$', props['Template'], re.I):
        add('CHECK', doc.name, f'the Template property shows "{props["Template"]}".')
    for k in ('title', 'subject', 'keywords', 'description', 'category'):
        v = props.get(k)
        if not v or not args.employer or args.employer.lower() in v.lower():
            continue
        rest = v.replace(args.name, ' ') if args.name else v
        names = [w for w in re.findall(r'\b[A-Z][\w&.-]+', rest)
                 if w.lower() not in ('resume', 'cover', 'letter', 'cv', 'curriculum', 'vitae', 'draft', 'final')]
        if names:
            add('CHECK', doc.name, f'the {k} property shows "{v}". It names {", ".join(names)} but not '
                                   f'{args.employer}; a property left from another application names the wrong employer.')

    # ---- page
    sects = [s for s in doc.root.iter(W + 'sectPr')]
    pages = set()
    for s in sects:
        sz, mar = s.find(W + 'pgSz'), s.find(W + 'pgMar')
        if sz is not None:
            wd, ht = int(sz.get(W + 'w') or 0), int(sz.get(W + 'h') or 0)
            paper = ('US Letter' if {wd, ht} == {12240, 15840} else 'A4' if {wd, ht} == {11906, 16838}
                     else f'{wd / 1440:.2f} x {ht / 1440:.2f} in')
            pages.add(paper)
        if mar is not None:
            m = {k: int(mar.get(W + k) or 0) for k in ('top', 'right', 'bottom', 'left')}
            style['margins'] = tuple(round(v / 1440, 2) for v in m.values())
            floor = args.margin_floor.get(doc.name, args.min_margin)
            small = [f'{k} {v / 1440:.2f} in' for k, v in m.items() if v < round(floor * 1440)]
            if small:
                add('CHECK', doc.name, f'margin below {floor:g} inch: ' + ', '.join(small) +
                    '. Cut words instead.')
    style['paper'] = ', '.join(sorted(pages)) or 'unknown'
    if args.country.upper() == 'US' and 'A4' in pages:
        add('CHECK', doc.name, 'A4 paper. A United States employer prints on US Letter; set the page size to Letter.')
    if len(pages) > 1:
        add('CHECK', doc.name, f'2 or more page sizes: {sorted(pages)}.')

    # ---- spaces and punctuation
    one = two = 0
    for p in paras:
        t = p['text']
        for m in re.finditer(r'(\S)( {2,})(?=\S)', t):
            before = t[:m.start() + 1]
            if re.search(r'[.!?:]["”’)]?$', before):
                if len(m.group(2)) == 2 and not ABBR_BEFORE.search(before[:-1]):
                    two += 1
                continue
            add('FAIL', doc.name, f'¶{p["i"]}: double space between words: "...{t[max(0, m.start() - 20):m.end() + 20]}...".')
        for m in re.finditer(r'([.!?])["”’)]? (?=["“(]?[A-Z0-9])', t):
            if not ABBR_BEFORE.search(t[:m.start()]):
                one += 1
        for m in re.finditer(r'\w( +)[,;.!?](?=\s|$)', t):
            add('CHECK', doc.name, f'¶{p["i"]}: space before punctuation: "...{t[max(0, m.start() - 15):m.end() + 10]}...".')
        for m in re.finditer(r'[,;](?=[A-Za-z])', t):
            add('CHECK', doc.name, f'¶{p["i"]}: no space after a comma or semicolon: "...{t[max(0, m.start() - 15):m.end() + 10]}...".')
        for m in re.finditer(r'\b(\w+)\s+\1\b', t, re.I):
            if m.group(1).lower() not in ('that', 'had', 'is', 'do'):
                add('FAIL', doc.name, f'¶{p["i"]}: repeated word "{m.group(0)}".')
    style['sentence spacing'] = ('1 space' if one and not two else '2 spaces' if two and not one
                                 else 'mixed' if one and two else 'none found')
    if one and two:
        add('CHECK', doc.name, f'sentence spacing is mixed: {one} sentences end with 1 space and {two} with 2. Pick 1.')

    # ---- separators such as the middle dot, the vertical bar, and the bullet inside a line
    for p in paras:
        t = p['text']
        for m in re.finditer(r'(?<=\S)(\s?)([\u00b7|\u2022])(\s?)(?=\S)', t):
            if bool(m.group(1)) != bool(m.group(3)):
                add('CHECK', doc.name, f'¶{p["i"]}: uneven space around "{m.group(2)}": '
                                       f'"...{t[max(0, m.start() - 12):m.end() + 12]}...". Put 1 space on each side.')

    # ---- quotation marks and apostrophes
    straight = len(re.findall(r"[\"']", alltext)); curly = len(re.findall(r'[‘’“”]', alltext))
    style['quotes'] = 'curly' if curly and not straight else 'straight' if straight and not curly else (
        'mixed' if curly and straight else 'none')
    if straight and curly:
        add('CHECK', doc.name, f'{straight} straight and {curly} curly quotation marks or apostrophes. Use 1 style.')

    # ---- dashes and date ranges
    spaced = [p['i'] for p in paras if re.search(r'\w \- \w', p['text'])]
    if spaced:
        add('CHECK', doc.name, f'a spaced hyphen used as a dash in ¶{", ¶".join(map(str, spaced[:6]))}. '
                               'Use an en dash for a range or an em dash for a break.')
    seps, currents = collections.Counter(), collections.Counter()
    for p in paras:
        for m in re.finditer(rf'({YEARISH})(\s*)(–|—|-|to)(\s*)({YEARISH}|Present|present|Current|current|'
                             rf'Now|now|Today|today)\b', p['text']):
            sep = m.group(3)
            seps[('spaced ' if m.group(2) or m.group(4) else 'closed ') +
                 {'–': 'en dash', '—': 'em dash', '-': 'hyphen'}.get(sep, '"to"')] += 1
            if not re.match(r'(?:19|20)\d\d$', m.group(5).split()[-1]):
                currents[m.group(5)] += 1
    style['ranges'] = ', '.join(sorted(seps)) or 'none'
    if len(seps) > 1:
        add('CHECK', doc.name, 'date ranges use 2 or more styles: ' +
            '; '.join(f'{k} ({v})' for k, v in seps.most_common()) + '. Pick 1.')
    if any('hyphen' in k for k in seps):
        add('CHECK', doc.name, 'a hyphen marks a date range. Use an en dash (–).')
    if len(currents) > 1:
        add('CHECK', doc.name, f'the current role is marked 2 ways: {sorted(currents)}. Pick 1.')

    date_ranges = [m for p in paras for m in DATE_RANGE.finditer(p['text'])]
    if len(date_ranges) >= 2:
        formats = collections.defaultdict(list)
        for match in date_ranges:
            for endpoint in match.groups():
                kind = date_format(endpoint)
                if kind and endpoint not in formats[kind]:
                    formats[kind].append(endpoint)
        if len(formats) > 1:
            examples = '; '.join(f'{kind}: {", ".join(values[:2])}' for kind, values in formats.items())
            add('CHECK', doc.name, f'dates use {len(formats)} formats; use 1 throughout '
                                   f'(parsers can miscount experience when formats mix): {examples}.')

    # ---- months
    mstyles = collections.Counter()
    for p in paras:
        for m in re.finditer(rf'\b({ANY_MONTH})(,?)\s+(?:19|20)\d\d\b', p['text']):
            mon = m.group(1)
            if m.group(2):
                add('CHECK', doc.name, f'¶{p["i"]}: a comma between month and year ("{m.group(0)}"). Write "{mon} {m.group(0)[-4:]}".')
            base = mon.rstrip('.')
            if base in FULL_MONTHS:
                mstyles['full names'] += 1
            elif base in ABBR_MONTHS or base in ('Jun', 'Jul'):
                mstyles['abbreviated with a period' if mon.endswith('.') else 'abbreviated'] += 1
        for m in re.finditer(r'\b(?:0?[1-9]|1[0-2])/(?:19|20)\d\d\b', p['text']):
            mstyles['numbers'] += 1
    style['months'] = ', '.join(sorted(mstyles)) or 'none'
    if len(mstyles) > 1:
        add('CHECK', doc.name, 'months are written 2 or more ways: ' +
            '; '.join(f'{k} ({v})' for k, v in mstyles.most_common()) + '. Pick 1.')

    # ---- places, percent, numbers, telephone
    sstyles = collections.Counter()
    for p in paras:
        t = p['text']
        # a state after a comma, not the start of a longer name such as "Ohio State University"
        sstyles['2-letter codes'] += len(re.findall(r',\s*(?:' + '|'.join(STATE_CODES) + r')\b(?![a-z])(?!\s+[A-Z][a-z])', t))
        sstyles['full names'] += len(re.findall(r',\s*(?:' + '|'.join(STATE_FULL) + r')\b(?!\s+[A-Z][a-z])', t))
        sstyles['AP abbreviations'] += len(re.findall(r',\s*(?:' + '|'.join(re.escape(s) for s in STATE_AP) + r')\.', t))
    sstyles = +sstyles
    style['states'] = ', '.join(sorted(sstyles)) or 'none'
    if len(sstyles) > 1:
        add('CHECK', doc.name, 'state names are written 2 or more ways: ' +
            '; '.join(f'{k} ({v})' for k, v in sstyles.most_common()) + '. Pick 1.')
    pc, pw = alltext.count('%'), len(re.findall(r'\bpercent\b', alltext, re.I))
    style['percent'] = '%' if pc and not pw else 'percent' if pw and not pc else 'mixed' if pc and pw else 'none'
    if pc and pw:
        add('CHECK', doc.name, f'"%" appears {pc} times and "percent" {pw} times. Pick 1.')
    spelled = sorted({m.group(0).lower() for m in SPELLED.finditer(re.sub(r'\bSix Sigma\b', ' ', alltext))})
    if spelled:
        add('CHECK', doc.name, f'numbers written as words: {", ".join(spelled)}. The house rules call for digits.')
    phones = collections.Counter(classify_phone(m.group(0)) for m in PHONE.finditer(alltext))
    style['phone'] = ', '.join(sorted(phones)) or 'none'
    if len(phones) > 1:
        add('CHECK', doc.name, f'telephone numbers in 2 or more formats: {sorted(phones)}.')

    # ---- bullets
    num = doc.numbering()
    bullets = [p for p in paras if p['bullet'] and p['text'].strip()]
    manual = [p for p in paras if re.match(r'^\s*[•·▪◦‣*–—-]\s', p['text'])]
    chars, indents = collections.Counter(), collections.Counter()
    for p in bullets:
        npr = p['numpr']
        if npr is not None:
            nid = npr.find(W + 'numId'); lvl = npr.find(W + 'ilvl')
            fmt, txt, ind = num.get((nid.get(W + 'val') if nid is not None else None,
                                     lvl.get(W + 'val') if lvl is not None else '0'), (None, None, None))
            if fmt == 'bullet':
                chars[f'list bullet "{txt}"'] += 1
            indents[p['ind'] or ind or 'style default'] += 1
    for p in manual:
        chars[f'typed "{p["text"].strip()[0]}"'] += 1
    if len(chars) > 1:
        add('CHECK', doc.name, f'2 or more bullet characters: {sorted(chars)}. Use 1.')
    if len(indents) > 1:
        add('CHECK', doc.name, f'bullets have 2 or more indents: {sorted(indents)} (twentieths of a point).')
    ends = collections.Counter('period' if re.search(r'[.!?]["”)]?$', p['text'].strip()) else 'none'
                               for p in bullets + manual)
    if len(ends) > 1:
        add('CHECK', doc.name, f'{ends["period"]} bullets end with a period and {ends["none"]} do not. Pick 1 style.')

    # ---- section headings
    hstyles = collections.Counter()
    for p in paras:
        t = p['text'].strip().rstrip(':')
        if t.lower() in SECTION_WORDS:
            hstyles['ALL CAPITALS' if t.isupper() else 'Title Case' if all(
                w[0].isupper() for w in t.split() if w.lower() not in ('and', 'of', 'the')) else 'Sentence case'] += 1
    if len(hstyles) > 1:
        add('CHECK', doc.name, f'section headings use 2 or more cases: {dict(hstyles)}. Pick 1.')

    # ---- alignment and empty lines
    just = [p['i'] for p in paras if p['jc'] in ('both', 'distribute') and len(p['text'].split()) > 10]
    if just:
        add('CHECK', doc.name, f'justified text in ¶{", ¶".join(map(str, just[:6]))}. Use ragged right: justified '
                               'text leaves uneven gaps between words.')
    run_start, empties = None, 0
    for p in paras + [{'i': None, 'text': 'x', 'graphic': False}]:
        if not p['text'].strip() and not p['graphic']:
            empties += 1; run_start = run_start or p['i']
        else:
            if empties >= 2:
                add('CHECK', doc.name, f'{empties} empty paragraphs in a row from ¶{run_start}. Use paragraph spacing '
                                       'instead of empty lines.')
            empties, run_start = 0, None

    # ---- links
    for h in doc.root.iter(W + 'hyperlink'):
        rid = h.get(R + 'id')
        target = doc.rels.get(rid, '') if rid else ''
        shown = ''.join(t.text or '' for t in h.iter(W + 't')).strip()
        if not target or not shown:
            continue
        if target.lower().startswith('mailto:'):
            tmail = target[7:].split('?')[0].lower()
            smail = re.findall(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+', shown)
            if smail and smail[0].lower() != tmail:
                add('FAIL', doc.name, f'the link shows "{shown}" but opens "{target}".')
        elif re.match(r'^(?:https?://)?[\w-]+(?:\.[\w-]+)+(?:/\S*)?$', shown):
            norm = lambda u: re.sub(r'^(?:https?://)?(?:www\.)?', '', u.lower()).rstrip('/')
            if norm(shown) != norm(target):
                add('FAIL', doc.name, f'the link shows "{shown}" but opens "{target}".')

    # ---- employer name
    if args.employer:
        forms = collections.Counter(m.group(0) for m in re.finditer(re.escape(args.employer), alltext, re.I))
        if len(forms) > 1:
            add('CHECK', doc.name, f'the employer\'s name is written 2 or more ways: {dict(forms)}.')

    # ---- a letter that names another employer as the one applied to (left from an earlier application)
    if args.employer and any(re.match(r'^Dear\b', p['text'].strip()) for p in paras):
        for name in other_employers(alltext, args.employer):
            add('FAIL', doc.name, f'the letter treats "{name}" as the employer applied to; the target employer is '
                                  f'"{args.employer}". Remove what is left of another application, or explain.')

    # ---- spelling: Word's own marks first, then the dictionary
    if doc.word_marks:
        add('CHECK', doc.name, 'Word marked these words as misspelled when the file was last saved: ' +
            ', '.join(f'"{w}" (¶{i})' for i, w in doc.word_marks[:30]) +
            '. Correct each misspelling. A correct name or product will show a red underline on the reader\'s screen '
            'too; to prevent that, select it and turn on "Do not check spelling or grammar" (Review > Language > '
            'Set Proofing Language), or send a PDF.')
    D, dpath = args.dictionary
    if D is None:
        add('NOT RUN', doc.name, 'spelling: no dictionary found. Install hunspell-en-us or pass --dict PATH, '
                                 'or check the spelling in Word and say so in the report.')
    else:
        unknown = collections.Counter()
        for p in paras:
            if not re.search(r'[a-z]', p['text']):
                continue
            t = re.sub(r'[\w.+-]+@[\w-]+(?:\.[\w-]+)+|(?:https?://|www\.)\S+|\b[\w-]+\.(?:com|org|net|edu|gov)\S*',
                       ' ', p['text'])
            for k, m in enumerate(re.finditer(r"[A-Za-z][A-Za-z'’-]*[A-Za-z]", t)):
                w = m.group(0)
                if any(c.isupper() for c in w[1:]) or len(w) <= 3:
                    continue
                if w[0].isupper() and not ((k == 0 and p['bullet']) or re.search(r'[.!?]\s*$', t[:m.start()])):
                    continue  # a proper noun, or a heading or label word
                parts = [x for x in w.lower().replace('’', "'").split('-') if len(x) > 3]
                if not all(x in ALLOW or known(x, D) for x in parts) and w not in {x for _, x in doc.word_marks}:
                    unknown[w] += 1
        if unknown:
            add('CHECK', doc.name, f'words that the dictionary ({os.path.basename(dpath)}) does not know: '
                                   + ', '.join(sorted(unknown)[:40]) + '. Most are likely correct; check each spelling.')

    # ---- rendering: page count and the last page
    confirmed = args.pages_confirmed.get(doc.name)
    if confirmed:
        style['pages'] = confirmed
        info(doc.name, f'page count: {confirmed}, as counted by a person in Word. The last page was not measured.')
    elif args.no_render:
        add('NOT RUN', doc.name, 'page count and last page: skipped with --no-render. Open the file in Word, count '
                                 'the pages, and pass --pages-confirmed NAME=N.')
    else:
        soffice, pdftotext, pdfinfo = (shutil.which('soffice') or shutil.which('libreoffice'),
                                       shutil.which('pdftotext'), shutil.which('pdfinfo'))
        if soffice and pdftotext and pdfinfo:
            with tempfile.TemporaryDirectory() as d:
                try:
                    subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', d, doc.path],
                                   capture_output=True, timeout=180)
                    pdf = os.path.join(d, os.path.splitext(doc.name)[0] + '.pdf')
                    n = int(re.search(r'Pages:\s+(\d+)', subprocess.run([pdfinfo, pdf], capture_output=True,
                                                                         text=True).stdout).group(1))
                    style['pages'] = n
                    if n > 1:
                        last = subprocess.run([pdftotext, '-f', str(n), '-l', str(n), '-layout', pdf, '-'],
                                              capture_output=True, text=True).stdout
                        lines = [l for l in last.splitlines() if l.strip()]
                        if len(lines) < 6:
                            add('CHECK', doc.name, f'the last page (page {n}) holds only {len(lines)} lines. Cut a few '
                                                   'lines to end on the page before, or fill the page.')
                except Exception as e:  # rendering is a bonus, not a requirement
                    add('NOT RUN', doc.name, f'page count and last page: rendering failed ({type(e).__name__}). '
                                             'Open the file in Word, count the pages, and pass --pages-confirmed NAME=N.')
        else:
            add('NOT RUN', doc.name, 'page count and last page: needs LibreOffice, pdfinfo, and pdftotext. Open '
                                     'the file in Word, count the pages, and pass --pages-confirmed NAME=N.')
    return style


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('files', nargs='+')
    ap.add_argument('--name', help='the applicant\'s name, to check the author property')
    ap.add_argument('--employer', help='the target employer, to check its spelling and the file properties')
    ap.add_argument('--country', default='US', help='the employer\'s country; US expects US Letter paper')
    ap.add_argument('--dict', help='a word list or hunspell .dic file for the spelling check')
    ap.add_argument('--no-render', action='store_true', help='skip the LibreOffice rendering checks')
    ap.add_argument('--min-margin', type=float, default=0.75,
                    help='the margin floor in inches (0.5 for a federal resume, as OPM advises)')
    ap.add_argument('--margin-floor', action='append', default=[], metavar='NAME=INCHES',
                    help='the margin floor for 1 file, for example --margin-floor resume.docx=0.5')
    ap.add_argument('--pages-confirmed', action='append', default=[], metavar='NAME=N',
                    help='a page count that a person read in Word, for a file this machine cannot render')
    args = ap.parse_args()
    try:
        args.pages_confirmed = {os.path.basename(k): int(v) for k, v in
                                (x.rsplit('=', 1) for x in args.pages_confirmed)}
    except ValueError:
        ap.error('--pages-confirmed takes NAME=N, for example --pages-confirmed resume.docx=2')
    try:
        args.margin_floor = {os.path.basename(k): float(v) for k, v in
                             (x.rsplit('=', 1) for x in args.margin_floor)}
    except ValueError:
        ap.error('--margin-floor takes NAME=INCHES, for example --margin-floor resume.docx=0.5')
    args.dictionary = load_dict(args.dict)
    findings, infos, styles = [], [], {}

    def add(level, name, msg):
        findings.append((level, name, msg))

    def info(name, msg):
        infos.append((name, msg))

    for f in args.files:
        if not f.lower().endswith('.docx'):
            name = os.path.basename(f)
            try:
                with open(f, encoding='utf-8') as fh:
                    lines = fh.read().splitlines()
            except (OSError, UnicodeDecodeError) as e:
                add('NOT RUN', name, f'could not read the file ({type(e).__name__}).')
                continue
            for n, line in enumerate(lines, 1):
                for m in PLACEHOLDER.finditer(re.sub(r'\[([^\]]*)\]\([^)]*\)', r'\1', line)):
                    add('FAIL', name, f'line {n}: placeholder "{m.group(0)}".')
            add('NOT RUN', name, 'format audit: this file is not a .docx file, so only the placeholder check ran. '
                                 'Build the Word file and audit that file.')
            continue
        try:
            doc = Doc(f)
        except ValueError as error:
            add('NOT RUN', os.path.basename(f), str(error))
            continue
        styles[doc.name] = audit(doc, args, add, info)

    if len(styles) > 1:
        names = list(styles)
        for key, level, label in (('font', 'FAIL', 'typeface'), ('size', 'CHECK', 'body size'),
                                  ('paper', 'CHECK', 'paper size'), ('margins', 'CHECK', 'margins (inches)'),
                                  ('sentence spacing', 'CHECK', 'sentence spacing'), ('quotes', 'CHECK', 'quotation marks'),
                                  ('months', 'CHECK', 'month style'), ('states', 'CHECK', 'state style'),
                                  ('phone', 'CHECK', 'telephone format'), ('percent', 'CHECK', 'percent style'),
                                  ('ranges', 'CHECK', 'date-range style')):
            vals = {n: styles[n].get(key) for n in names}
            present = {n: v for n, v in vals.items() if v not in (None, 'none', 'none found', 'unknown', '')}
            if len(set(map(str, present.values()))) > 1:
                shown = '; '.join(f'{n}: {v / 2:g} pt' if key == 'size' else f'{n}: {v}' for n, v in present.items())
                add(level, 'both files', f'the files differ in {label}: {shown}. Use 1 {label} in both.')

    for name, st in styles.items():
        body = f'{st["size"] / 2:g}' if st.get('size') else '?'
        print(f'{name}: typeface {st.get("font")}; body {body} pt; paper '
              f'{st.get("paper")}; {st.get("pages", "?")} pages; sentence spacing {st.get("sentence spacing")}; '
              f'quotation marks {st.get("quotes")}')
    order = {'FAIL': 0, 'NOT RUN': 1, 'CHECK': 2}
    findings.sort(key=lambda x: order[x[0]])
    for i, (level, name, msg) in enumerate(findings, 1):
        print(f'{i}. [{level}] {name}: {msg}')
    for name, msg in infos:
        print(f'[INFO] {name}: {msg}')
    fails = sum(1 for f in findings if f[0] == 'FAIL')
    notrun = sum(1 for f in findings if f[0] == 'NOT RUN')
    checks = len(findings) - fails - notrun
    print(f'{fails} to fix, {notrun} not run, {checks} to check. A check that did not run blocks issue until a '
          f'person does it by hand and the report says so. Then look at page 1 and the last page of each file, the addressee\'s '
          f'name, the signature, the date, and the file names (plain-language.md §6).')
    return 1 if findings else 0


if __name__ == '__main__':
    sys.exit(main())
