#!/usr/bin/env python3
"""Validate a reusable applicant dossier and block confidential or barred items from drafts.

Usage:
    python3 -I check_dossier.py DOSSIER.json [--check-docs LETTER.docx RESUME.docx ...]
        [--today YYYY-MM-DD] [--years-confirmed N ...]

Dossier JSON shape:
  {
    "applicant": "Jane Doe",
    "preferences": {
      "must_keep": ["github.com/janedoe"],
      "never_print": ["GPA 3.1"],
      "confidential_items": ["Project Redwing", "$4,200,000 settlement"],
      "dealbreakers": ["TS/SCI"],
      "notice_period_days": 14,
      "writing_style_notes": ["Direct sentences under 22 words"]
    },
    "roles": [
      {"title": "Purchasing Manager", "org": "Harlan Freight", "dates": "April 2021 – Present",
       "location": "Tulsa, OK", "hours": "40 hours per week", "bullets": ["Saved $310,000 in 2 years."]}
    ],
    "evidence": [
      {"theme": "Contract savings", "claim": "Saved $310,000 in 2 years.", "record": "2023 review"}
    ]
  }

Checks:
1. Schema validity of the dossier and required fields on each role and evidence item.
2. Self-consistency of the dossier's numbers and dates via check_arithmetic.py.
3. With --check-docs: every item in confidential_items and never_print is absent from every document
   ([FAIL] if found), and every item in must_keep appears in at least 1 checked document ([CHECK] if absent).

Exit code: 0 when no FAIL or NOT RUN appears, 1 when any FAIL or NOT RUN appears, 2 on usage error.
"""
import argparse
import json
import os
import re
import subprocess
import sys
import tempfile
import unicodedata

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from check_consistency import read_doc

TOP_KEYS = {'applicant', 'preferences', 'roles', 'evidence', 'education', 'certifications'}
PREF_KEYS = {'must_keep', 'never_print', 'confidential_items', 'dealbreakers', 'notice_period_days',
             'writing_style_notes', 'page', 'max_resume_pages', 'max_letter_pages'}
ROLE_KEYS = {'title', 'org', 'dates', 'location', 'hours', 'series_grade', 'bullets', 'record'}
EVIDENCE_KEYS = {'theme', 'event', 'action', 'result', 'claim', 'record', 'reviewer'}


def read_any_text(path):
    if path.lower().endswith('.docx'):
        return '\n'.join(read_doc(path)[0])
    with open(path, encoding='utf-8') as handle:
        return handle.read()


def parse_markdown_dossier(raw):
    prefs = {'must_keep': [], 'never_print': [], 'confidential_items': [], 'dealbreakers': []}
    section = None
    body_lines = []
    for line in raw.splitlines():
        head = re.match(r'^#{1,3}\s+(.+?)\s*$', line)
        if head:
            label = head.group(1).strip().casefold()
            if 'confidential' in label:
                section = 'confidential_items'
            elif 'never print' in label or 'barred' in label:
                section = 'never_print'
            elif 'must keep' in label:
                section = 'must_keep'
            elif 'dealbreaker' in label:
                section = 'dealbreakers'
            else:
                section = 'body'
                body_lines.append(line)
            continue
        item = re.match(r'^\s*[-*]\s+(.+?)\s*$', line)
        if section in prefs and item:
            prefs[section].append(item.group(1))
        else:
            body_lines.append(line)
    return {'preferences': prefs, '_raw_body': '\n'.join(body_lines)}


def validate_json_dossier(data):
    findings = []
    if not isinstance(data, dict):
        return [('FAIL', 'dossier root must be a JSON object.')], ''
    for key in data:
        if key not in TOP_KEYS:
            findings.append(('FAIL', f'dossier: unknown top-level field "{key}".'))
    prefs = data.get('preferences') or {}
    if not isinstance(prefs, dict):
        findings.append(('FAIL', 'dossier: "preferences" must be an object.'))
    else:
        for key in prefs:
            if key not in PREF_KEYS:
                findings.append(('FAIL', f'dossier.preferences: unknown field "{key}".'))
    lines = []
    if data.get('applicant'):
        lines.append(str(data['applicant']))
    lines.append('Experience')
    for idx, role in enumerate(data.get('roles') or [], 1):
        if not isinstance(role, dict):
            findings.append(('FAIL', f'dossier.roles[{idx}]: must be an object.'))
            continue
        for key in role:
            if key not in ROLE_KEYS:
                findings.append(('FAIL', f'dossier.roles[{idx}]: unknown field "{key}".'))
        for req in ('title', 'org', 'dates'):
            if not role.get(req):
                findings.append(('FAIL', f'dossier.roles[{idx}]: missing required field "{req}".'))
        if role.get('title') and role.get('dates'):
            lines.append(f'{role["title"]}, {role.get("org", "")} | {role["dates"]}')
        for bullet in role.get('bullets') or []:
            lines.append(f'- {bullet}')
    for idx, ev in enumerate(data.get('evidence') or [], 1):
        if not isinstance(ev, dict):
            findings.append(('FAIL', f'dossier.evidence[{idx}]: must be an object.'))
            continue
        for key in ev:
            if key not in EVIDENCE_KEYS:
                findings.append(('FAIL', f'dossier.evidence[{idx}]: unknown field "{key}".'))
        if not ev.get('record'):
            findings.append(('CHECK', f'dossier.evidence[{idx}]: name the source record for each evidence item.'))
        for field in ('claim', 'result', 'action'):
            if ev.get(field):
                lines.append(f'- {ev[field]}')
    return findings, '\n'.join(lines) + '\n'


_FORMAT_CHARS = re.compile(r'[\u200b-\u200f\u202a-\u202e\u2060\ufeff\u00ad]')


def fold_match(text):
    """Make a confidential phrase comparable across hyphens, odd spaces, and format characters."""
    text = unicodedata.normalize('NFKC', text or '')
    text = _FORMAT_CHARS.sub(' ', text)
    text = text.replace('\u00a0', ' ')
    text = re.sub(r'[-_\u2010-\u2015]', ' ', text)
    return re.sub(r'\s+', ' ', text)


def contains_item(text, phrase):
    clean = fold_match(phrase).strip()
    if not clean:
        return False
    hay = fold_match(text)
    pattern = r'\s+'.join(re.escape(part) for part in clean.split())
    left = r'(?<!\w)' if clean[0].isalnum() else ''
    right = r'(?!\w)' if clean[-1].isalnum() else ''
    return bool(re.search(left + pattern + right, hay, re.I))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('dossier')
    ap.add_argument('--check-docs', nargs='*', default=[])
    ap.add_argument('--today')
    ap.add_argument('--years-confirmed', type=int, action='append', default=[])
    args = ap.parse_args()

    try:
        with open(args.dossier, encoding='utf-8') as handle:
            raw = handle.read()
        if args.dossier.lower().endswith('.json'):
            data = json.loads(raw)
            findings, body_text = validate_json_dossier(data)
        else:
            data = parse_markdown_dossier(raw)
            findings, body_text = [], data['_raw_body']
    except Exception as error:
        print(f'[NOT RUN] could not read dossier {os.path.basename(args.dossier)}: {error}')
        return 1

    with tempfile.NamedTemporaryFile('w', suffix='.md', delete=False, encoding='utf-8') as tmp:
        tmp.write(body_text)
        tmp_path = tmp.name
    try:
        cmd = [sys.executable, '-I', os.path.join(HERE, 'check_arithmetic.py'), tmp_path]
        if args.today:
            cmd += ['--today', args.today]
        for yrs in args.years_confirmed:
            cmd += ['--years-confirmed', str(yrs)]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        for line in (proc.stdout + proc.stderr).splitlines():
            m = re.match(r'^\[(FAIL|CHECK|NOT RUN)\]\s*(.*)', line)
            if m:
                findings.append((m.group(1), f'dossier arithmetic: {m.group(2)}'))
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    prefs = (data.get('preferences') or {}) if isinstance(data, dict) else {}
    docs_text = []
    for doc_path in args.check_docs:
        try:
            docs_text.append((os.path.basename(doc_path), read_any_text(doc_path)))
        except Exception as error:
            findings.append(('NOT RUN', f'{os.path.basename(doc_path)}: could not read file ({error})'))

    for doc_name, text in docs_text:
        for secret in prefs.get('confidential_items') or []:
            if contains_item(text, secret):
                findings.append(('FAIL', f'{doc_name}: holds confidential dossier item "{secret}". Remove the '
                                         'name or figure before issuing any file.'))
        for barred in prefs.get('never_print') or []:
            if contains_item(text, barred):
                findings.append(('FAIL', f'{doc_name}: holds barred dossier item "{barred}" (never_print).'))

    if docs_text:
        combined = '\n'.join(t for _, t in docs_text)
        for required in prefs.get('must_keep') or []:
            if not contains_item(combined, required):
                findings.append(('CHECK', f'must_keep item "{required}" from the dossier does not appear in the '
                                          'checked documents.'))

    for level, msg in findings:
        print(f'[{level}] {msg}')
    if not findings:
        print('[PASS] Dossier schema, arithmetic, and confidentiality checks passed.')
    return 1 if any(lv in ('FAIL', 'NOT RUN') for lv, _ in findings) else 0


if __name__ == '__main__':
    sys.exit(main())
