#!/usr/bin/env python3
"""Check resume dates and role details against federal resume guidance.

Usage:
    python3 -I check_federal.py RESUME.docx

Sources: OPM, Applicant Guidance on the Two-Page Resume Limit (effective 2025-09-27), and OPM,
Agency Guidance on the Two-Page Limit on Resume Length (read 2026-12-06): for each job, title and
employer (with series and grade for a federal position), start and end dates with month and year
(OPM's example: 05/2019 – 08/2022), and hours worked per week; for education, school, completion
date, degree type, and cumulative GPA. USAJOBS Help Center, "How do I write a resume for a federal
job?": plain language, few acronyms.

A role's dates are read from a role line: a line that holds a date range and is not a bullet and not
a sentence. A line that ends in an abbreviation ("Washington, D.C.") is not a sentence. The script
does not read 2 kinds of date range as a role's dates, and it reports each kind in 1 CHECK, so that
none passes unseen: a range inside a bullet or a sentence ("from 2019 to 2021"), and a range under
a heading such as Certifications, Licenses, Training, or Awards. When the file holds no role line,
the date and hours checks did not run, and the script says NOT RUN.
A date with no month fails. A date that states its month in words ("March 2015") meets the
month-and-year requirement; it draws 1 CHECK that shows OPM's example form. So does another number
form ("5/2019", "05/01/2019", "05/19").
Each role states its hours per week, in any common wording ("40 hours per week", "40+ hrs/week",
"Hours per week: 40", "40-hour week"). The hours are counted role by role. A role runs from its
first line to the next role's first line. Its first line is its date line, or the title line above
a line that holds dates and nothing else; when a date line follows a bullet, a sentence, a heading,
or a bare hours statement, the file puts dates above titles, and each role starts at its date line.
A date range in the Education section needs no hours.
Limits. The last role's lines run to the end of the file (the lines of an education or
certifications section excepted), so an hours statement in a later section counts for the last
role. A section runs from its heading to the next short line with no digit; when a role follows a
section with no heading above it, the script reads that role as part of the section. A date range
in the Education section with a year and no month fails, as a role's would.
Exit code: 0 when no FAIL or NOT RUN finding appears, 1 otherwise.
"""
import argparse, os, re, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from check_consistency import read_doc, read_bullets


MONTH = r'(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|June?|July?|Aug(?:ust)?|' \
        r'Sept?(?:ember)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)'
DAY = r'(?:0?[1-9]|[12]\d|3[01])'
NUMERIC = rf'\d{{1,2}}/(?:{DAY}/)?(?:\d{{4}}|\d{{2}})'          # 05/2019, 5/2019, 05/01/2019, 05/19
WORDED = rf'{MONTH}\.?,?\s+(?:{DAY},?\s+)?\d{{4}}'             # May 2019, May 1, 2019
DATE = rf'(?:{NUMERIC}|{WORDED}|(?:19|20)\d{{2}}|Present|Current|Now)'
RANGE = re.compile(rf'(?<![\w/])(?P<start>{DATE})\s*(?:–|—|-|\bto\b|\bthrough\b|\bthru\b|\buntil\b)\s*'
                   rf'(?P<end>{DATE})(?![\w/])', re.I)
NUMERIC_DATE = re.compile(r'^(?:0[1-9]|1[0-2])/\d{4}$')
YEAR_ALONE = re.compile(r'(?:19|20)\d{2}')
OPEN_END = ('present', 'current', 'now')
_COUNT = r'\d{1,2}(?:\.\d)?\+?(?:\s*(?:–|—|-|to)\s*\d{1,2}(?:\.\d)?\+?)?'
_UNIT = r'(?:hours?|hrs?\.?)'
_PER = r'(?:(?:per|a|each)\s+|/\s*)'
_WEEK = r'(?:week|wk)'
HOURS = re.compile(rf'\b{_COUNT}\s*-?\s*{_UNIT}\s*{_PER}?(?:work\s*)?{_WEEK}\b'        # 40 hours per week, 40-hour week
                   rf'|\b{_COUNT}\s*{_UNIT}\s+weekly\b'                              # 40 hours weekly
                   rf'|\b{_UNIT}\s*(?:worked\s+)?{_PER}{_WEEK}\s*[:=-]?\s*{_COUNT}'  # Hours per week: 40, Hrs/wk: 40
                   rf'|\b{_UNIT}\s*[:=]\s*{_COUNT}\s*{_PER}{_WEEK}\b'                # Hours: 40 per week
                   rf'|\bweekly\s+{_UNIT}\s*[:=-]?\s*{_COUNT}', re.I)                # Weekly hours: 40
ABBREVIATION = re.compile(r'(?:[A-Za-z]\.)+[A-Za-z]?|[A-Z]|(?:Inc|Co|Corp|Ltd|LLC|LLP|PLC|Dept|Div|Univ|Assn|Assoc|'
                          r'Ave|St|Rd|Blvd|Jr|Sr|No|Mgmt|Admin|Govt|Hq|Ctr|Bros|Mfg|Intl|Natl|Svcs?|Ft|Mt|hrs?|wk|'
                          r'approx|etc|est)', re.I)
PREPOSITION = re.compile(r'\b(?:from|between|during|since|in|over|throughout|across)\s+$', re.I)
_OTHER = r'(?:certifications?|licen[sc]es?|licensure|training|awards?|honou?rs?|publications?|affiliations?|memberships?)'
OTHER_SECTION = re.compile(rf'(?:(?:professional|technical)\s+)?{_OTHER}(?:\s+(?:and|&)\s+{_OTHER})?\s*:?', re.I)
HEADING = re.compile(r'(?:(?:work|professional|relevant|related|federal|employment|career|additional|other|military|'
                     r'volunteer)\s+)*(?:experience|employment|history|background)(?:\s+history)?\s*:?$', re.I)
OPM = '(OPM, Applicant Guidance on the Two-Page Resume Limit, effective 2025-09-27)'


def section_indexes(paragraphs, heading):
    """The lines of each section whose heading line (4 words or fewer) passes heading(). A section runs from its
    heading to the next short line with no digit. It can end early; and when no such line follows, it runs on
    over a role that comes next with no heading above it."""
    sections = set()
    for index, paragraph in enumerate(paragraphs):
        if len(paragraph.split()) > 4 or not heading(paragraph):
            continue
        end = next((next_index for next_index in range(index + 1, len(paragraphs))
                    if paragraphs[next_index].strip() and len(paragraphs[next_index].split()) <= 4 and
                    not re.search(r'\d', paragraphs[next_index])), len(paragraphs))
        sections.update(range(index, end))
    return sections


def sentence(text):
    """True when the line ends as a sentence does: in a period, a question mark, or an exclamation mark that does
    not belong to an abbreviation ("Washington, D.C.", "Acme Inc.")."""
    m = re.search(r'(\S*?)([.!?])["”’)\]]*$', text.strip())
    if not m:
        return False
    return m.group(2) != '.' or not ABBREVIATION.fullmatch(m.group(1).lstrip('("“‘['))


def role_line(paragraph, bullet, match):
    """True when the date range that match holds is a role's dates: the line is not a bullet and not a sentence,
    and the range does not follow a preposition in running text ("... experience from 2015 to 2022")."""
    if bullet or sentence(paragraph):
        return False
    before = paragraph[:match.start()]
    lead = PREPOSITION.search(before)
    return not (lead and len(before[:lead.start()].split()) >= 4)


def analyze(paragraphs, bullets=None):
    bullets = list(bullets) if bullets else [False] * len(paragraphs)
    bullets += [False] * (len(paragraphs) - len(bullets))
    findings = []
    education_indexes = section_indexes(paragraphs, lambda text: re.match(r'^\s*education\b', text, re.I))
    other_indexes = section_indexes(paragraphs, lambda text: OTHER_SECTION.fullmatch(text.strip()))
    ranges, loose, outside = [], [], []  # ranges on role lines; inside a bullet or a sentence; under Certifications
    for index, paragraph in enumerate(paragraphs):
        for match in RANGE.finditer(paragraph):
            if index in other_indexes:
                outside.append((index, match))
            elif role_line(paragraph, bullets[index], match):
                ranges.append((index, match))
            else:
                loose.append((index, match))
    worded, other = [], []
    for _, match in ranges:
        ends = [x for x in (match.group('start'), match.group('end')) if x.casefold() not in OPEN_END]
        if any(YEAR_ALONE.fullmatch(x) for x in ends):
            findings.append(('FAIL', f'date range "{match.group(0)}" gives a year with no month; OPM asks for start '
                             f'and end dates with month and year, for example 05/2019 – 08/2022 {OPM}.'))
        elif any(re.search(r'[A-Za-z]', x) for x in ends):
            worded.append(match.group(0))
        elif not all(NUMERIC_DATE.fullmatch(x) for x in ends):
            other.append((match.group(0), any(re.fullmatch(r'\d{1,2}/(?:\d{1,2}/)?\d{2}', x) for x in ends)))
    if worded:
        findings.append(('CHECK', f'{len(worded)} date ranges state the month in words (for example "{worded[0]}"). '
                         'That meets OPM\'s month-and-year requirement; OPM\'s own example form is 05/2019 – 08/2022. '
                         'Use 1 form throughout.'))
    if other:
        short_year = ' A reader can misread a 2-digit year.' if any(flag for _, flag in other) else ''
        findings.append(('CHECK', f'{len(other)} date ranges use another number form (for example "{other[0][0]}"). '
                         'OPM\'s own example form is 05/2019 – 08/2022: a 2-digit month and a 4-digit year.'
                         f'{short_year} Use 1 form throughout.'))
    if loose:
        index, match = loose[0]
        findings.append(('CHECK', f'{len(loose)} date ranges sit inside a bullet or a sentence (for example '
                         f'"{match.group(0)}" in "{paragraphs[index].strip()[:70]}"). The check did not read them as '
                         'a role\'s dates. If one gives a role\'s dates, put it on the role\'s own line with month '
                         'and year.'))

    if outside:
        index, match = outside[0]
        findings.append(('CHECK', f'{len(outside)} date ranges sit under a heading such as Certifications, Training, '
                         f'or Awards (for example "{match.group(0)}" in "{paragraphs[index].strip()[:70]}"). The '
                         'check did not read them as a role\'s dates. If one gives a role\'s dates, move that role '
                         'under a work-experience heading.'))

    # hours per week, role by role
    by_line = {}
    for index, match in ranges:
        if index not in education_indexes:
            by_line.setdefault(index, match)
    role_lines = sorted(by_line)
    if not role_lines:
        findings.append(('NOT RUN', 'no role line with a date range was found, so the checks of role dates and of '
                         'hours per week did not run. Put each role\'s dates on the role\'s own line, not in a '
                         f'bullet or a sentence, for example "Contract Specialist | 05/2019 – 08/2022" {OPM}.'))

    def wordless(text):
        return not re.search(r'[A-Za-z]{2,}', text)

    def dates_alone(index):
        """True when the line holds dates (and perhaps an hours statement) and no other word."""
        return wordless(HOURS.sub(' ', RANGE.sub(' ', paragraphs[index])))

    def no_title(index):
        """True when the line cannot be the title line of the role whose dates sit on the next line."""
        text = paragraphs[index].strip()
        return (not text or bullets[index] or index in by_line or sentence(text) or bool(HEADING.match(text))
                or wordless(HOURS.sub(' ', text)))

    # A date line that follows a line that cannot be a title shows that this file puts dates above titles.
    dates_above = any(dates_alone(index) and (index == 0 or no_title(index - 1)) for index in role_lines)

    def first_line(index):
        """The role's first line: its date line, or the title line above a line that holds dates alone."""
        if dates_above or index == 0 or not dates_alone(index) or no_title(index - 1):
            return index
        return index - 1

    def label(start, index):
        text = re.sub(r'\s*[|•·,;:–—-]\s*$', '', RANGE.sub('', paragraphs[start]).strip(' |•·,;:–—-'))
        after = index + 1
        if wordless(text) and after < len(paragraphs) and after not in by_line and not bullets[after]:
            text = paragraphs[after].strip()
        return text or 'role'

    starts = [first_line(index) for index in role_lines]
    missing = []
    for k, index in enumerate(role_lines):
        end = starts[k + 1] if k + 1 < len(starts) else len(paragraphs)
        block = [paragraphs[i] for i in range(starts[k], end)
                 if i == index or (i not in education_indexes and i not in other_indexes)]
        if not any(HOURS.search(line) for line in block):
            missing.append(f'{label(starts[k], index)} ({by_line[index].group(0)})')
    if missing:
        stated = len(role_lines) - len(missing)
        findings.append(('FAIL', f'{stated} hours-per-week statements for {len(role_lines)} roles; no hours for: '
                         f'{"; ".join(missing)}. OPM asks each role entry to state the hours worked per week, in any '
                         f'wording such as "40 hours per week" or "Hours per week: 40" {OPM}.'))
    has_education = any(len(paragraph.split()) <= 4 and
                        re.match(r'^\s*education\b', paragraph, re.I) for paragraph in paragraphs)
    if has_education and not any(re.search(r'\bGPA\b', paragraph, re.I) for paragraph in paragraphs):
        findings.append(('CHECK', 'OPM lists cumulative GPA; include it or confirm the posting does not ask for it '
                         f'{OPM}.'))
    findings.append(('CHECK', 'Each federal role shows its series and grade (for example GS-0343-12); education '
                     f'shows school, completion date, and degree type {OPM}.'))
    return findings


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('resume')
    args = ap.parse_args()
    try:
        paragraphs = read_doc(args.resume)[0]
        bullets = read_bullets(args.resume)
    except Exception as error:
        print(f'[NOT RUN] Could not read the resume: {error}.')
        return 1
    findings = analyze(paragraphs, bullets)
    for level, message in findings:
        print(f'[{level}] {message}')
    return 1 if any(level in ('FAIL', 'NOT RUN') for level, _ in findings) else 0


if __name__ == '__main__':
    sys.exit(main())
