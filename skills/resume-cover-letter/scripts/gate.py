#!/usr/bin/env python3
"""Issue gate: run every check on the built Word files and print 1 report with 1 verdict.

Usage:
    python3 -I gate.py --letter LETTER.docx --resume RESUME.docx --employer "EMPLOYER"
        [--title "POSTING TITLE"] [--name "APPLICANT NAME"] [--records FILE ...]
        [--posting FILE] [--previous-letter FILE] [--previous-resume FILE] [--additions-confirmed]
        --letter-max-pages N --resume-max-pages N   (N from references/house-rules.md §1) [--pages-confirmed NAME=N ...]
        [--years-confirmed N ...] [--letter-pdf FILE] [--resume-pdf FILE] [--emit-pdf DIR] [--no-contact]
        [--pdf-confirmed NAME] [--federal] [--announcement-limit N] [--terms FILE] [--term-map FILE]
        [--dossier FILE] [--ai-policy-decided] [--profile FILE] [--internal]
        [--images-dir DIR]
        [--dict PATH] [--today YYYY-MM-DD]
    Give only --letter or only --resume when the application has 1 document; the gate
    then reports the comparison as "not applicable" and says so.

Checks, in order:
  1. Arithmetic       check_arithmetic.py on each record and each document
  2. Agreement        check_consistency.py on the letter and the resume
  3. Format           check_format.py on both files together
  4. Parse safety     check_ats.py on each file, with the page limit
  5. Language         check_language.py on each file
  6. Edit             with --previous-letter or --previous-resume: each sentence added, and each new
                      figure, date, name, or absolute word inside a kept sentence, since the version
                      the applicant last read
  7. PDF read-back    check_pdf.py on each Word file (converted to PDF) or on the exact PDF given
                      with --letter-pdf or --resume-pdf: words lost, merged, or only in the PDF; line order;
                      text a reader cannot see; fonts; the PDF's page count, size, and properties; writes an
                      image of every page to a work folder. --emit-pdf DIR keeps the PDF that was checked.
  8. Federal          check_federal.py on the resume when --federal is set
  9. Terms            check_terms.py when --posting and --resume are given (with --term-map when set)
 10. Posting safety   check_posting.py when --posting is given (AI-addressed text, AI bans, FTC scam
                      questions, automated-decision notices, and knock-out triggers)
 11. Dossier          check_dossier.py when --dossier is given (confidential and barred items)

Verdict:
  NOT READY                 at least 1 FAIL, CONFLICT, or NOT RUN. Do not give the files
                            to the applicant as final, and do not call them checked.
  MACHINE CHECKS PASSED     no FAIL, CONFLICT, or NOT RUN. The machine did not trace
                            claims to records. The files are not final.

A named attestation (--pdf-confirmed, --pages-confirmed, --years-confirmed,
--additions-confirmed, --ai-policy-decided) is printed and does not clear a FAIL,
CONFLICT, or NOT RUN. A check that could not run counts as NOT RUN and blocks.
The gate never reports a check as run on a file it did not read: it lists each file
with a SHA-256 prefix.

Exit code: 0 for MACHINE CHECKS PASSED, 1 for NOT READY, 2 for a usage error.
"""
import argparse, hashlib, os, re, subprocess, sys, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
BLOCK = ('FAIL', 'CONFLICT', 'NOT RUN')
BY_HAND = [
    'Employer research: each fact about the employer traced to a source (§20.04)',
    'Posting instructions: each submission instruction met, or listed as unmet (§20.06)',
    'Every claim traced to a record; none computed, rounded up, or inferred (§10.03, §10.04)',
    'Asked about confidential clients, matters, figures, and projects; none appears in either document',
    'Portal autofill checked: every field the portal filled from the resume was compared with the resume and '
    'corrected, or the fields were typed by hand',
    'Edit pass 1, structure (§75.01)', 'Edit pass 2, voice (§75.01)', 'Edit pass 3, proof (§75.01)',
    'Edit pass 4, polish (§75.01)', 'Side-by-side read: verb size, tense, dates of departure (§60.08)',
    'Looked at every page image that check 7 lists: layout, line breaks, nothing cut off or overlapping',
    'LinkedIn profile titles and dates match the resume, or the applicant has no profile',
    'Pre-send checklist in working-templates.md (§75.05)',
    'The applicant read every line and can explain each one in an interview (§75.04)',
    'The applicant has read both files and confirmed each statement (§75.04)',
]


def sha(path):
    try:
        with open(path, 'rb') as f:
            return hashlib.sha256(f.read()).hexdigest()[:12]
    except OSError:
        return 'unreadable'


def run(script, args):
    """Return (status, output). status is 'ran' or 'not run'."""
    path = os.path.join(HERE, script)
    if not os.path.exists(path):
        return 'not run', f'{script} is missing from the scripts folder.'
    try:
        p = subprocess.run([sys.executable, '-I', path, *args], capture_output=True, text=True, timeout=600)
    except (OSError, subprocess.TimeoutExpired) as e:
        return 'not run', f'{script} did not finish ({type(e).__name__}).'
    out = p.stdout + (('\n' + p.stderr) if p.stderr.strip() else '')
    if 'Traceback (most recent call last)' in out or p.returncode not in (0, 1):
        last = [l for l in out.strip().splitlines() if l.strip()][-1:] or ['no output']
        return 'not run', f'{script} stopped with an error: {last[0][:200]}'
    return 'ran', out


def parse(out, default_level=None):
    """Findings as (level, text) from a script's report."""
    found = []
    for line in out.splitlines():
        m = re.match(r'^(?:\d+\.\s+)?\[(FAIL|CONFLICT|NOT RUN|CHECK)\]\s*(.*)', line)
        if m:
            found.append((m.group(1), m.group(2).strip()))
        elif re.search(r':\s*NOT RUN:', line):
            found.append(('NOT RUN', line.strip()))
        elif default_level and re.match(r'^\S+:\d+: \[', line):
            found.append((default_level, line.strip()))
    return found


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--letter'); ap.add_argument('--resume')
    ap.add_argument('--employer', required=True); ap.add_argument('--title'); ap.add_argument('--name')
    ap.add_argument('--records', nargs='*', default=[])
    ap.add_argument('--posting', help='the posting as a text or Word file; its job number, addressee, AI rules, '
                                      'and knock-out triggers are checked')
    ap.add_argument('--previous-letter', help='the version the applicant last read, after an edit of tone or length')
    ap.add_argument('--previous-resume', help='the version the applicant last read, after an edit of tone or length')
    ap.add_argument('--additions-confirmed', action='store_true',
                    help='record that the applicant read each added sentence; it does not clear a FAIL')
    ap.add_argument('--letter-max-pages', type=int)
    ap.add_argument('--resume-max-pages', type=int)
    ap.add_argument('--pages-confirmed', action='append', default=[], metavar='NAME=N')
    ap.add_argument('--years-confirmed', type=int, action='append', default=[], metavar='N',
                    help='record that the applicant attested a count of N years; it does not clear an arithmetic FAIL')
    ap.add_argument('--profile', help='the applicant\'s pasted LinkedIn profile (.txt, .md, or .docx)')
    ap.add_argument('--terms', help='a file with 1 posting term per line for check_terms.py')
    ap.add_argument('--term-map', help='a JSON or Markdown term map linking posting wording to applicant wording')
    ap.add_argument('--dossier', help='a JSON or Markdown dossier holding confidential_items, never_print, and must_keep')
    ap.add_argument('--ai-policy-decided', action='store_true',
                    help='record that the applicant decided how to treat an AI restriction; it does not clear a FAIL')
    ap.add_argument('--federal', action='store_true', help='run the federal resume content checks')
    ap.add_argument('--letter-pdf', help='the exact cover-letter PDF to upload')
    ap.add_argument('--resume-pdf', help='the exact resume PDF to upload')
    ap.add_argument('--no-contact', action='store_true',
                    help='a recruiter told the applicant to remove contact details; skip the contact checks')
    ap.add_argument('--announcement-limit', type=int, metavar='N',
                    help='with --federal: the resume page limit that the announcement itself states, when it '
                         'is not 2 (an agency outside Title 5); quote the line in the posting record')
    ap.add_argument('--emit-pdf', metavar='DIR',
                    help='keep the PDF that the gate made from each Word file and checked; send it only after '
                         'a MACHINE CHECKS PASSED verdict, and only if the employer accepts PDF')
    ap.add_argument('--pdf-confirmed', metavar='NAME',
                    help='name the person who read a PDF by hand; it does not clear a NOT RUN')
    ap.add_argument('--internal', action='store_true',
                    help='the target employer is the applicant\'s current employer (an internal application)')
    ap.add_argument('--images-dir', help='folder for the page images (default: a new work folder)')
    ap.add_argument('--dict'); ap.add_argument('--today')
    a = ap.parse_args()
    docs = [(k, p) for k, p in (('letter', a.letter), ('resume', a.resume)) if p]
    if not docs:
        ap.error('give --letter, --resume, or both')
    confirmed = {}
    for x in a.pages_confirmed:
        try:
            k, v = x.rsplit('=', 1); confirmed[os.path.basename(k)] = int(v)
        except ValueError:
            ap.error('--pages-confirmed takes NAME=N')

    checks, findings = [], []          # checks: (name, status, note); findings: (level, check, text)

    def record(name, status, out, level=None, on=''):
        got = parse(out, level) if status == 'ran' else [('NOT RUN', out)]
        for lv, text in got:
            findings.append((lv, name, text))
        n = {lv: sum(1 for g in got if g[0] == lv) for lv in ('FAIL', 'CONFLICT', 'NOT RUN', 'CHECK')}
        note = ', '.join(f'{v} {k}' for k, v in n.items() if v) or 'clean'
        checks.append((name, status, f'{note}{"; on " + on if on else ""}'))

    print('ISSUE GATE')
    print(f'Employer: {a.employer}' + (f'; posting title: {a.title}' if a.title else ''))
    print('Files read:')
    for kind, p in docs:
        print(f'  {kind}: {p} (sha256 {sha(p)})')
    for p in a.records:
        print(f'  record: {p} (sha256 {sha(p)})')
    if a.dossier:
        print(f'  dossier: {a.dossier} (sha256 {sha(a.dossier)})')

    for kind, p in docs:
        if not p.lower().endswith('.docx'):
            findings.append(('NOT RUN', 'Files', f'the {kind} ({os.path.basename(p)}) is not a .docx file. The gate '
                                                 'checks the built Word file, not its source text.'))
        elif not os.path.exists(p):
            findings.append(('NOT RUN', 'Files', f'the {kind} ({p}) does not exist.'))

    today = ['--today', a.today] if a.today else []
    years = [x for n in a.years_confirmed for x in ('--years-confirmed', str(n))]
    st, out = run('check_arithmetic.py', [p for _, p in docs] + a.records + today + years)
    record('1. Arithmetic', st, out, on=f'{len(docs)} documents, {len(a.records)} records')
    if not a.records and not a.dossier:
        findings.append(('NOT RUN', '1. Arithmetic', 'no record was given (--records), so no record was checked '
                                                     'against itself. Pass each record the draft relies on.'))

    if len(docs) == 2:
        args = [a.letter, a.resume, '--employer', a.employer] + (['--title', a.title] if a.title else [])
        args += ['--posting', a.posting] if a.posting else []
        args += ['--profile', a.profile] if a.profile else []
        args += ['--internal'] if a.internal else []
        st, out = run('check_consistency.py', args)
        record('2. Agreement', st, out)
        if not a.posting:
            findings.append(('CHECK', '2. Agreement', 'no posting was given (--posting), so the job number and the '
                             'addressee were not compared with it. Compare them by hand.'))
    else:
        checks.append(('2. Agreement', 'not applicable', f'1 document only ({docs[0][0]}); say so in the report'))
        if a.profile and a.resume:
            st, out = run('check_consistency.py', [a.profile, a.resume, '--employer', a.employer, '--profile', a.profile])
            if st == 'ran':
                out = '\n'.join(line for line in out.splitlines() if 'profile vs resume' in line or 'NOT RUN' in line)
            record('2. LinkedIn profile', st, out)

    args = [p for _, p in docs] + ['--employer', a.employer]
    args += ['--name', a.name] if a.name else []
    args += ['--dict', a.dict] if a.dict else []
    if a.federal and a.resume:
        args += ['--margin-floor', f'{os.path.basename(a.resume)}=0.5']
    for k, v in confirmed.items():
        args += ['--pages-confirmed', f'{k}={v}']
    st, out = run('check_format.py', args)
    record('3. Format', st, out)

    for kind, p in docs:
        limit = a.letter_max_pages if kind == 'letter' else a.resume_max_pages
        if not limit:
            findings.append(('NOT RUN', '4. Parse safety', f'no page limit was given for the {kind} '
                                                           f'(--{kind}-max-pages N, from house-rules.md §1).'))
        args = [p] + (['--max-pages', str(limit)] if limit else [])
        if os.path.basename(p) in confirmed:
            args += ['--pages-confirmed', str(confirmed[os.path.basename(p)])]
        args += ['--no-contact'] if a.no_contact else []
        st, out = run('check_ats.py', args)
        out = re.sub(r'(?m)^\[FAIL\] ', f'[FAIL] {os.path.basename(p)}: ', out)
        out = re.sub(r'(?m)^\[NOT RUN\] ', f'[NOT RUN] {os.path.basename(p)}: ', out)
        record(f'4. Parse safety ({kind}, limit {limit} pages)', st, out)

    for kind, p in docs:
        st, out = run('check_language.py', ['--gate', p])
        record(f'5. Language ({kind})', st, out)

    sys.path.insert(0, HERE)
    from check_consistency import read_doc, split_sentences, numbers_to_digits, MONTH_RE
    absolute_words = {'every', 'all', 'always', 'never', 'each', 'only', 'entire', 'entirely', 'daily',
                      'sole', 'solely', 'completely'}
    scale_names = {'%': '%', 'percent': '%', 'thousand': ' thousand', 'k': ' thousand', 'million': ' million',
                   'm': ' million', 'billion': ' billion', 'b': ' billion'}

    def paragraphs(path):
        return [p_ for p_ in read_doc(path)[0] if p_]

    def sentences(path):
        return [x.strip() for p_ in paragraphs(path) for x in split_sentences(p_) if len(x.split()) >= 4]

    def norm(x):
        return re.sub(r'\W+', ' ', x).lower().strip()

    def figures(x):
        t = re.sub(r'⟦[^⟧]*⟧', '', numbers_to_digits(x))
        found = set()
        for m in re.finditer(r'(\$)?(?<![\w.])(\d[\d,]*(?:\.\d+)?)\s*(%|percent\b|thousand\b|million\b|billion\b|'
                             r'[KkMmBb]\b)?', t):
            found.add((m.group(1) or '') + m.group(2).replace(',', '') + scale_names.get((m.group(3) or '').lower(), ''))
        return found

    def months(x):
        return {f'{m.group(1)[:3].lower()} {m.group(2)}' for m in re.finditer(MONTH_RE, x)}

    def names(x):
        return [m.group(0).rstrip('.') for m in re.finditer(r"\b[A-Z][A-Za-z'’&.-]*", x) if m.start() > 0
                and m.group(0) != 'I']

    for kind, new, old in (('letter', a.letter, a.previous_letter), ('resume', a.resume, a.previous_resume)):
        if not (new and old):
            continue
        try:
            old_text = ' '.join(paragraphs(old))
            old_figures, old_months = figures(old_text), months(old_text)
            old_tokens = set(norm(old_text).split())
            old_sentences = [set(norm(x).split()) for x in sentences(old)]
            new_counts = {w: norm(' '.join(paragraphs(new))).split().count(w) for w in absolute_words}
            old_counts = {w: norm(old_text).split().count(w) for w in absolute_words}
            added, grown = [], []
            for x in sentences(new):
                w = set(norm(x).split())
                best = max(old_sentences, key=lambda o: len(w & o), default=set())
                if not w or len(w & best) < 0.6 * len(w):
                    added.append(x)
                    continue
                fresh = [f for f in sorted(figures(x)) if f not in old_figures]
                fresh += [m for m in sorted(months(x)) if m not in old_months]
                fresh += [n for n in names(x) if not set(norm(n).split()) <= old_tokens]
                fresh += [v for v in sorted(w & absolute_words) if v not in best and new_counts[v] > old_counts[v]]
                fresh = list(dict.fromkeys(fresh))
                if fresh:
                    grown.append((x, fresh))
        except Exception as e:
            findings.append(('NOT RUN', '6. Edit', f'could not compare the {kind} with its previous version: {e}'))
            continue
        checks.append((f'6. Edit ({kind})', 'ran', f'{len(added)} sentences added, {len(grown)} kept sentences with '
                                                   f'a new fact, since {os.path.basename(old)}'))
        level = 'FAIL'
        attested = (' Attestation recorded (--additions-confirmed); it does not clear this FAIL.'
                    if a.additions_confirmed else '')
        for x in added:
            findings.append((level, f'6. Edit ({kind})',
                             f'sentence added since the version the applicant last read: "{x[:200]}". An edit of tone '
                             'or length adds no sentence. Remove it, or replace the previous file with the version '
                             f'the applicant confirmed.{attested}'))
        for x, fresh in grown:
            listed = ', '.join('"' + f + '"' for f in fresh)
            findings.append((level, f'6. Edit ({kind})',
                             f'new in a sentence kept from the version the applicant last read: {listed}, in '
                             f'"{x[:200]}". An edit of tone or length adds no figure, date, name, or absolute word. '
                             f'Remove it, or replace the previous file with the version the applicant confirmed.{attested}'))

    images_base = a.images_dir or tempfile.mkdtemp(prefix='gate-page-images-')
    emitted = []
    for kind, p in docs:
        pdf = a.letter_pdf if kind == 'letter' else a.resume_pdf
        pdf_args = [pdf, '--docx', p] if pdf else [p]
        pdf_args += ['--name', a.name] if a.name else []
        pdf_args += ['--no-contact'] if a.no_contact else []
        pdf_args += ['--employer', a.employer]
        pdf_args += ['--federal', '--max-mb', '5'] if a.federal else []
        limit = a.letter_max_pages if kind == 'letter' else a.resume_max_pages
        pdf_args += ['--max-pages', str(limit)] if pdf and limit else []
        pdf_args += ['--count-confirmed'] if os.path.basename(p) in confirmed else []
        if a.emit_pdf and not pdf:
            emitted.append(os.path.join(a.emit_pdf, os.path.splitext(os.path.basename(p))[0] + '.pdf'))
            pdf_args += ['--save-pdf', emitted[-1]]
        pdf_args += ['--images', os.path.join(images_base, os.path.splitext(os.path.basename(p))[0] + '_pages')]
        st, out = run('check_pdf.py', pdf_args)
        if a.pdf_confirmed:
            out += (f'\n[INFO] Attestation: {a.pdf_confirmed} was named with --pdf-confirmed. '
                    'The attestation does not clear a NOT RUN or a FAIL.')
        out = re.sub(r'(?m)^\[(FAIL|NOT RUN|CHECK)\] ', lambda m: f'[{m.group(1)}] {os.path.basename(p)}: ', out)
        image_paths = next((line.removeprefix('Page images: ').strip() for line in out.splitlines()
                            if line.startswith('Page images: ')), '')
        record(f'7. PDF read-back ({kind})', st, out, on=('page images: ' + image_paths) if image_paths else '')

    if a.federal:
        if a.resume:
            st, out = run('check_federal.py', [a.resume])
            record('8. Federal', st, out)
        else:
            record('8. Federal', 'not run', '--federal needs a --resume file.')
        if a.announcement_limit:
            findings.append(('CHECK', '8. Federal', f'the announcement states a resume limit of {a.announcement_limit} '
                             'pages (--announcement-limit). Quote that line in the posting record: the 2-page limit '
                             'covers every Title 5 announcement, and a longer resume there makes the applicant '
                             'ineligible.'))
            if a.resume_max_pages and a.resume_max_pages > a.announcement_limit:
                findings.append(('FAIL', '8. Federal', f'--resume-max-pages is {a.resume_max_pages}; the announcement '
                                 f'states {a.announcement_limit}.'))
        elif a.resume_max_pages and a.resume_max_pages > 2:
            findings.append(('FAIL', '8. Federal', 'OPM limits a federal resume to 2 pages, and USAJOBS enforces '
                             f'the limit; --resume-max-pages is {a.resume_max_pages}. If the announcement itself '
                             'states a longer limit, pass it with --announcement-limit N.'))
    elif a.announcement_limit:
        findings.append(('CHECK', '8. Federal', '--announcement-limit has no effect without --federal. Add --federal '
                         'for a federal application, or remove --announcement-limit.'))

    if a.posting and a.resume:
        terms_args = ['--posting', a.posting, '--resume', a.resume]
        terms_args += ['--records', *a.records] if a.records else []
        terms_args += ['--terms', a.terms] if a.terms else []
        terms_args += ['--term-map', a.term_map, '--acronyms'] if a.term_map else []
        st, out = run('check_terms.py', terms_args)
        record('9. Terms', st, out, level='CHECK')

    if a.posting:
        post_args = ['--posting', a.posting]
        post_args += ['--dossier', a.dossier] if a.dossier else []
        post_args += ['--ai-policy-decided'] if a.ai_policy_decided else []
        st, out = run('check_posting.py', post_args)
        record('10. Posting safety', st, out)

    if a.dossier:
        dos_args = [a.dossier, '--check-docs', *[p for _, p in docs]] + today + years
        st, out = run('check_dossier.py', dos_args)
        record('11. Dossier', st, out)

    order = {'FAIL': 0, 'CONFLICT': 0, 'NOT RUN': 1, 'CHECK': 2}
    seen, unique = set(), []
    for f in sorted(findings, key=lambda f: order[f[0]]):
        key = (f[0], re.sub(r'\W+', ' ', f[2])[:140])
        if key not in seen:
            seen.add(key); unique.append(f)
    blockers = [f for f in unique if f[0] in BLOCK]
    decide = [f for f in unique if f[0] == 'CHECK']

    print('\nChecks:')
    for name, status, note in checks:
        print(f'  {name}: {status.upper()} ({note})')
    for path in emitted:
        if os.path.isfile(path) and blockers:
            print(f'  PDF checked: {path} (sha256 {sha(path)}). Do not send it: the verdict below is NOT READY.')
        elif os.path.isfile(path):
            print(f'  PDF checked: {path} (sha256 {sha(path)}). When the employer accepts PDF, send this file: '
                  'it is the file the checks read.')
    print(f'\nBlocking findings ({len(blockers)}):')
    for i, (lv, name, text) in enumerate(blockers, 1):
        print(f'  B{i}. [{lv}] {name}: {text}')
    if not blockers:
        print('  none')
    print(f'\nTo decide with the applicant ({len(decide)}):')
    for i, (lv, name, text) in enumerate(decide, 1):
        print(f'  C{i}. {name}: {text[:300]}')
    if not decide:
        print('  none')
    print('\nNot covered: the gate does not compare a claim in the documents with the records. A false claim that '
          'both documents repeat passes every check above. Only the claim trace by hand finds it.')
    print('\nDone by hand (the gate cannot see these; mark each "ran", "partly ran", "tried and failed", or '
          '"not tried", and never leave a line blank):')
    by_hand = list(BY_HAND)
    if a.federal:
        by_hand.insert(4, 'Federal essay answers: the applicant wrote each answer alone, or chose not to answer; '
                          'the skill handled no part of an answer (§77.04)')
    if any(not (a.letter_pdf if kind == 'letter' else a.resume_pdf) for kind, _ in docs):
        by_hand.insert(-3, 'Counted the pages in Word for each file sent as a .docx: this machine\'s count comes '
                           'from LibreOffice')
    for line in by_hand:
        print(f'  [          ] {line}')
    print('\nAttestations (a name here does not clear a FAIL, a CONFLICT, or a NOT RUN):')
    notes = []
    if a.pdf_confirmed:
        notes.append(f'--pdf-confirmed {a.pdf_confirmed}')
    if a.pages_confirmed:
        notes.append('--pages-confirmed ' + ', '.join(a.pages_confirmed))
    if a.years_confirmed:
        notes.append('--years-confirmed ' + ', '.join(str(n) for n in a.years_confirmed))
    if a.additions_confirmed:
        notes.append('--additions-confirmed')
    if a.ai_policy_decided:
        notes.append('--ai-policy-decided')
    if notes:
        for note in notes:
            print(f'  {note}')
    else:
        print('  none')
    if blockers:
        print(f'\nVERDICT: NOT READY. {len(blockers)} blocking findings. Fix each finding a script can check. '
              'A named attestation does not clear a FAIL, CONFLICT, or NOT RUN. Do not call the files final or checked.')
        return 1
    print(f'\nVERDICT: MACHINE CHECKS PASSED. {len(decide)} items to decide. The machine did not trace claims '
          'to records. The files are not final. A false claim that both documents repeat can pass. Do not call '
          'the files ready to submit. The files are final only when the applicant has read every line and '
          'confirmed each statement, and every "Done by hand" line reads "ran".')
    return 0


if __name__ == '__main__':
    sys.exit(main())
