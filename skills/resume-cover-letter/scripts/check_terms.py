#!/usr/bin/env python3
"""Report posting terms found on the resume, in records, via a term map, or nowhere.

Usage:
    python3 -I check_terms.py --posting POSTING --resume RESUME.docx
        [--records RECORD ...] [--terms TERMS.txt] [--term-map MAP]
        [--acronyms] [--sections] [--by-priority]

A term counts once, and only on a role title, a skills line, a bullet, or a certification line.
The words of a multi-word term have to sit together on that line. A school line, an employer
line, a summary, an interests line, and a line that denies the term do not count. Repeats do
not raise anything. The report names the line and prints no score and no percentage.
"""
import argparse
import collections
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_consistency import read_bullets, read_doc

STOP = set('a an and are as at be been being by can could did do does for from had has have he her hers him '
           'his how i if in into is it its may might more most must no not of on or our ours she should so than '
           'that the their theirs them then there these they this those through to under up us was we were what '
           'when where which who will with would you your yours'.split())
GENERIC = set('experience experiences ability abilities work works team teams skill skills strong strongly '
              'role roles candidate candidates'.split())
TOKEN = re.compile(r"[A-Za-z][A-Za-z0-9&'/-]*")

BUILTIN_ACRONYMS = {
    'CLM': 'Contract Lifecycle Management',
    'SOP': 'Standard Operating Procedure',
    'FP&A': 'Financial Planning and Analysis',
    'KPI': 'Key Performance Indicator',
    'SRM': 'Supplier Relationship Management',
    'ERP': 'Enterprise Resource Planning',
    'RFP': 'Request for Proposal',
    'RFQ': 'Request for Quotation',
    'SLA': 'Service Level Agreement',
    'NDA': 'Non-Disclosure Agreement',
}

STANDARD_SECTIONS = (
    ('Summary or Profile', ('summary', 'professional summary', 'executive summary', 'profile', 'professional profile')),
    ('Experience', ('experience', 'work experience', 'professional experience', 'employment', 'employment history')),
    ('Education', ('education', 'academic background')),
    ('Skills or Competencies', ('skills', 'core competencies', 'technical skills', 'competencies')),
)

# A requirement is covered only from these lines. Other lines are reported, not counted.
COUNTED_FIELDS = {'role title', 'skills', 'bullet', 'certification'}
SECTIONS = (
    ('experience', ('experience', 'work experience', 'professional experience', 'employment',
                    'employment history', 'work history')),
    ('education', ('education', 'academic background', 'academics')),
    ('skills', ('skills', 'core competencies', 'technical skills', 'competencies', 'skills and tools')),
    ('summary', ('summary', 'professional summary', 'executive summary', 'profile', 'professional profile')),
    ('projects', ('projects', 'selected projects')),
    ('interests', ('interests', 'hobbies', 'activities', 'personal', 'personal interests')),
    ('certifications', ('certifications', 'certificates', 'licenses', 'licences', 'credentials')),
    ('volunteer', ('volunteer', 'volunteering', 'community')),
    ('awards', ('awards', 'honors', 'honours')),
)
DENIAL = re.compile(
    r"\b(?:no|not|without|never|neither|nor|cannot|can't|don't|didn't|doesn't|lacks|lacking)\b",
    re.I)


def heading_section(line):
    text = re.sub(r'^#+\s*', '', line).strip().rstrip(':').casefold()
    if not text or len(text.split()) > 6:
        return None
    for name, variants in SECTIONS:
        if text in variants:
            return name
    return None


def line_denies(text, match):
    return bool(DENIAL.search(text[max(0, match.start() - 48):match.start()]))


def classify_lines(paragraphs, bullets):
    """Tag each non-empty line. A role heading is a title, and the next line is the employer."""
    section = 'contact'
    prev = 'heading'
    tagged = []
    for index, raw in enumerate(paragraphs):
        text = raw.strip()
        if not text:
            continue
        is_bullet = bool(bullets[index]) if index < len(bullets) else False
        found = None if is_bullet else heading_section(text)
        if found:
            section = found
            prev = 'heading'
            continue
        if section in ('experience', 'projects', 'volunteer'):
            if is_bullet or prev == 'org':
                field, prev = 'bullet', 'bullet'
            elif prev in ('heading', 'bullet'):
                field, prev = 'role title', 'role'
            else:
                field, prev = 'employer', 'org'
        elif is_bullet and section == 'skills':
            field, prev = 'skills', 'other'
        elif is_bullet and section == 'certifications':
            field, prev = 'certification', 'other'
        elif is_bullet and section == 'education':
            field, prev = 'education', 'other'
        elif is_bullet and section == 'interests':
            field, prev = 'interests', 'other'
        elif is_bullet and section == 'awards':
            field, prev = 'awards', 'other'
        elif is_bullet:
            field, prev = 'bullet', 'bullet'
        elif section == 'skills':
            field, prev = 'skills', 'other'
        elif section == 'education':
            field, prev = 'education', 'other'
        elif section == 'summary':
            field, prev = 'summary', 'other'
        elif section == 'certifications':
            field, prev = 'certification', 'other'
        elif section == 'interests':
            field, prev = 'interests', 'other'
        elif section == 'awards':
            field, prev = 'awards', 'other'
        elif section in ('projects', 'volunteer'):
            field, prev = 'bullet', 'bullet'
        else:
            field, prev = 'contact', 'other'
        tagged.append((text, field))
    return tagged


def locate(pattern, tagged):
    """Return (counted field, or None) and a short reason when the only hits do not count."""
    counted = None
    blocked = None
    for text, field in tagged:
        match = pattern.search(text)
        if not match:
            continue
        if line_denies(text, match):
            blocked = blocked or 'denied on that line'
            continue
        if field in COUNTED_FIELDS:
            counted = counted or field
            continue
        blocked = blocked or {
            'employer': 'employer line',
            'education': 'education line',
            'summary': 'summary',
            'interests': 'interests line',
            'awards': 'awards line',
            'contact': 'contact line',
        }.get(field, field)
    return counted, blocked


def aligned_bullets(path, paragraphs):
    flags = read_bullets(path)
    if len(flags) == len(paragraphs):
        return flags
    return [bool(re.match(r'\s*(?:[-+*•·▪◦‣]\s+|\d+[.)]\s+)', line)) for line in paragraphs]


def read_text(path):
    return '\n'.join(read_doc(path)[0])


def match_pattern(term):
    parts = re.split(r'[\s-]+', term.strip())
    if not parts or any(not p for p in parts):
        return re.compile(r'(?!)')
    stem = r'[-\s]+'.join(re.escape(part) for part in parts[:-1])
    last = re.escape(parts[-1])
    return re.compile(r'(?<!\w)' + (stem + r'[-\s]+' if stem else '') + last +
                      r'(?:es|s)?(?!\w)', re.I)


def extract_terms(posting):
    counts = collections.Counter()
    for line in posting.splitlines():
        tokens = [match.group(0).lower() for match in TOKEN.finditer(line)]
        for size in (1, 2):
            for i in range(len(tokens) - size + 1):
                gram = tokens[i:i + size]
                if all(word not in STOP and word not in GENERIC for word in gram):
                    counts[' '.join(gram)] += 1
    for line in posting.splitlines()[1:]:
        for match in re.finditer(r"\b[A-Z][A-Za-z0-9&/-]*(?:\s+(?:[A-Z][A-Za-z0-9&/-]*|of|and|for|the|in|to|on)){1,3}\b",
                                 line):
            counts[match.group(0)] += 1
    candidates = [(term, count) for term, count in counts.items()
                  if count >= (1 if ' ' in term and any(c.isupper() for c in term) else 2)]
    candidates.sort(key=lambda item: (-item[1], item[0].casefold()))
    kept, seen = [], set()
    for term, _ in candidates:
        if term.casefold() not in seen:
            kept.append(term)
            seen.add(term.casefold())
        if len(kept) == 30:
            break
    bigrams = [term for term in kept if len(term.split()) > 1]
    return [term for term in kept if not (len(term.split()) == 1 and
                                          any(re.search(rf'(?<!\w){re.escape(term)}(?!\w)', bigram,
                                                        re.I) for bigram in bigrams))]


def load_term_map(path):
    """Load JSON {"posting term": ["applicant term", ...]} or a Markdown pipe table."""
    if not path:
        return {}
    raw = open(path, encoding='utf-8').read()
    if path.lower().endswith('.json'):
        data = json.loads(raw)
        return {k.strip(): ([v] if isinstance(v, str) else list(v)) for k, v in data.items() if k.strip()}
    mapping = {}
    for line in raw.splitlines():
        if '|' not in line or re.match(r'^\s*\|?\s*[-:]+\s*\|', line):
            continue
        cells = [c.strip().strip('"\'`*') for c in line.strip().strip('|').split('|')]
        if len(cells) >= 2 and cells[0].casefold() not in ('posting term', 'term', 'requirement'):
            alts = [a.strip() for a in re.split(r'[;,]', cells[1]) if a.strip()]
            if cells[0] and alts:
                mapping[cells[0]] = alts
    return mapping


def split_priority_sections(posting):
    req_lines, pref_lines = [], []
    bucket = 'other'
    for line in posting.splitlines():
        low = line.strip().casefold()
        if re.match(r'^(?:#+\s*)?(?:required|minimum\s+qualifications|requirements|must\s+have|essential)\b', low):
            bucket = 'req'
            continue
        if re.match(r'^(?:#+\s*)?(?:preferred|desired|nice\s+to\s+have|bonus|preferred\s+qualifications)\b', low):
            bucket = 'pref'
            continue
        if bucket == 'req':
            req_lines.append(line)
        elif bucket == 'pref':
            pref_lines.append(line)
    return '\n'.join(req_lines), '\n'.join(pref_lines)


def check_acronyms(posting, resume):
    pairs = dict(BUILTIN_ACRONYMS)
    for m in re.finditer(r'\b([A-Z][A-Za-z]+(?:[ \t]+(?:[A-Z][A-Za-z]+|of|and|for)){1,5})[ \t]*\(([A-Z&]{2,8})s?\)', posting):
        pairs[m.group(2)] = m.group(1)
    notes = []
    for acr, full in sorted(pairs.items()):
        acr_re = re.compile(rf'(?<!\w){re.escape(acr)}s?(?!\w)')
        full_re = match_pattern(full)
        in_post = bool(acr_re.search(posting) or full_re.search(posting))
        if not in_post:
            continue
        has_acr = bool(acr_re.search(resume))
        has_full = bool(full_re.search(resume))
        if has_acr and not has_full:
            notes.append(f'"{acr}" appears without "{full}"')
        elif has_full and not has_acr:
            notes.append(f'"{full}" appears without "{acr}"')
    return notes


def check_resume_sections(resume):
    headings = {re.sub(r'^#+\s*', '', ln).strip().rstrip(':').casefold()
                for ln in resume.splitlines() if 0 < len(ln.strip().split()) <= 5}
    missing = []
    for label, variants in STANDARD_SECTIONS:
        if not any(v in headings for v in variants):
            missing.append(label)
    return missing


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--posting', required=True)
    ap.add_argument('--resume', required=True)
    ap.add_argument('--records', nargs='*', default=[])
    ap.add_argument('--terms')
    ap.add_argument('--term-map', help='JSON or Markdown term map linking posting wording to applicant wording')
    ap.add_argument('--acronyms', action='store_true',
                    help='check whether posting acronyms appear with both full form and abbreviation on the resume')
    ap.add_argument('--sections', action='store_true',
                    help='check whether standard section headings appear on the resume')
    ap.add_argument('--by-priority', action='store_true',
                    help='note which missing terms sit under a Required heading vs a Preferred heading')
    args = ap.parse_args()
    try:
        posting = read_text(args.posting)
        resume = read_text(args.resume)
        paragraphs, _bold = read_doc(args.resume)
        tagged = classify_lines(paragraphs, aligned_bullets(args.resume, paragraphs))
        records = [(path, read_text(path)) for path in args.records]
        term_map = load_term_map(args.term_map)
        if args.terms:
            with open(args.terms, encoding='utf-8') as handle:
                terms = list(dict.fromkeys(line.strip() for line in handle
                                           if line.strip() and not line.lstrip().startswith('#')))
        else:
            terms = extract_terms(posting)
    except Exception as error:
        print(f'Could not read input: {error}', file=sys.stderr)
        return 2

    on_resume, via_map, in_records, not_counted, neither = [], [], [], [], []
    norm_map = {k.casefold(): v for k, v in term_map.items()}
    for term in terms:
        pattern = match_pattern(term)
        field, blocked = locate(pattern, tagged)
        if field:
            on_resume.append(f'{term} [{field}]')
            continue
        alts = norm_map.get(term.casefold(), [])
        resume_alt = None
        alt_field = None
        for alt in alts:
            alt_field, alt_blocked = locate(match_pattern(alt), tagged)
            if alt_field:
                resume_alt = alt
                break
            blocked = blocked or (f'"{alt}" on an uncounted line ({alt_blocked})' if alt_blocked else None)
        if resume_alt:
            via_map.append(f'{term} -> resume has "{resume_alt}" [{alt_field}]')
            continue
        found = [os.path.basename(path) for path, text in records if pattern.search(text)]
        if not found and alts:
            for alt in alts:
                alt_pat = match_pattern(alt)
                found = [f'{os.path.basename(path)} via "{alt}"' for path, text in records if alt_pat.search(text)]
                if found:
                    break
        if blocked:
            note = f'{term} ({blocked})'
            if found:
                note += f'; also in the records ({", ".join(found)})'
            not_counted.append(note)
        elif found:
            in_records.append(f'{term} ({", ".join(found)})')
        else:
            neither.append(term)

    if on_resume:
        print(f'[CHECK] Terms on the resume ({len(on_resume)}): {", ".join(on_resume)}')
    if via_map:
        print(f'[CHECK] Equivalent wording on the resume via term map ({len(via_map)}): {"; ".join(via_map)}: '
              'adopt the posting term only when the applicant sorted the requirement as done')
    if in_records:
        print(f'[CHECK] Terms in the records but not on the resume ({len(in_records)}): {", ".join(in_records)}: '
              'use each only if the applicant confirms it is true and relevant')
    if not_counted:
        print(f'[CHECK] Terms on the resume but not counted ({len(not_counted)}): {"; ".join(not_counted)}: '
              'a school line, an employer name, a summary, an interests line, and a denial do not cover a requirement')
    if neither:
        print(f'[CHECK] Terms in neither ({len(neither)}): {", ".join(neither)}: '
              'do not add these; prepare an interview answer instead')

    if args.by_priority and neither:
        req_txt, pref_txt = split_priority_sections(posting)
        req_miss = [t for t in neither if req_txt and match_pattern(t).search(req_txt)]
        pref_miss = [t for t in neither if pref_txt and match_pattern(t).search(pref_txt)]
        if req_miss:
            print(f'[CHECK] Missing terms under Required ({len(req_miss)}): {", ".join(req_miss)}')
        if pref_miss:
            print(f'[CHECK] Missing terms under Preferred ({len(pref_miss)}): {", ".join(pref_miss)}')

    if args.acronyms:
        acr_hits = check_acronyms(posting, resume)
        if acr_hits:
            print(f'[CHECK] Acronym pairing ({len(acr_hits)}): {"; ".join(acr_hits)}: spell out on first mention '
                  'so parsers match both forms')

    if args.sections:
        missing_secs = check_resume_sections(resume)
        if missing_secs:
            print(f'[CHECK] Standard section headings not seen ({len(missing_secs)}): {", ".join(missing_secs)}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
