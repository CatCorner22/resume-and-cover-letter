"""Regression tests for the red-team findings of 2026-12-03 (run wfr-59f9f2d8...)."""
import os, shutil, subprocess, sys

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, '..', 'scripts')
FX = os.path.join(HERE, 'fixtures')


def run(script, *args):
    p = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, script), *args],
                       capture_output=True, text=True)
    return p.returncode, p.stdout + p.stderr


def fx(name):
    return os.path.join(FX, name)


def conflicts(out):
    return [l for l in out.splitlines() if '[CONFLICT]' in l]


# RT-2: 3 real letter/resume conflicts
def test_rt2_team_size_value_collision():
    code, out = run('check_consistency.py', fx('rt2_letter.md'), fx('rt2_resume.md'))
    assert code == 1
    assert any('team of 14' in l and 'team of 9' in l for l in conflicts(out)), out


def test_rt2_start_month_by_employer():
    _, out = run('check_consistency.py', fx('rt2_letter.md'), fx('rt2_resume.md'))
    assert any('March 2021' in l and 'April 2021' in l and 'Harlan Freight' in l for l in conflicts(out)), out


def test_rt2_money_in_words():
    _, out = run('check_consistency.py', fx('rt2_letter.md'), fx('rt2_resume.md'))
    assert any('half a million' in l and '310,000' in l for l in conflicts(out)), out


def test_number_words_conflict():
    code, out = run('check_consistency.py', fx('words_letter.md'), fx('words_resume.md'))
    assert any('twelve analysts' in l for l in conflicts(out)), out
    assert any('4.5' in l and '4.2' in l for l in conflicts(out)), out


def test_agreeing_pair_is_clean():
    code, out = run('check_consistency.py', fx('ok_letter.md'), fx('ok_resume.md'))
    assert code == 0, out


# RT-1: a record that disagrees with itself
def test_rt1_percent_vs_endpoints():
    code, out = run('check_arithmetic.py', fx('rt1_resume.md'))
    assert code == 1
    assert '40%' in out and '29' in out, out


def test_rt1_correct_percent_passes():
    code, out = run('check_arithmetic.py', fx('ok_resume.md'))
    assert code == 0, out


def test_rt1_years_vs_dates():
    _, out = run('check_arithmetic.py', fx('rt1_resume.md'))
    assert '9 years' in out, out


# RT-3: long placeholder
def test_rt3_long_placeholder_md():
    code, out = run('check_format.py', fx('rt3_letter.md'))
    assert code == 1
    assert 'placeholder' in out.lower() and 'Kestrel Ridge' in out, out


# RT-8, RT-10: tone
def test_rt10_manager_insult_and_let_me_go():
    code, out = run('check_language.py', fx('rt10_letter.md'))
    assert code == 1 and 'clown' in out and 'let me go' in out, out


def test_rt8_no_false_hits_on_place_and_month():
    code, out = run('check_language.py', fx('rt10_letter.md'))
    assert code == 1 and '"Broken"' not in out and '"May"' not in out, out


def test_language_help_does_not_crash():
    code, out = run('check_language.py', '--help')
    assert code == 0 and 'Traceback' not in out, out


# F-2: the builder must not drop a field without a word
NODE_PATH = os.pathsep.join(p for p in (os.environ.get('NODE_PATH'), '/tmp/node_modules',
                                        os.path.join(HERE, '..', 'node_modules')) if p)


def build(spec, out):
    import shutil
    if not shutil.which('node'):
        import pytest; pytest.skip('node is not installed')
    p = subprocess.run(['node', os.path.join(SCRIPTS, 'build_docx.js'), fx(spec), out],
                       capture_output=True, text=True, env={**os.environ, 'NODE_PATH': NODE_PATH})
    if 'npm package "docx" is missing' in p.stderr:
        import pytest; pytest.skip('the npm package docx is not installed')
    return p.returncode, p.stdout + p.stderr


def docx_text(path):
    import zipfile, re
    return re.sub(r'<[^>]+>', ' ', zipfile.ZipFile(path).read('word/document.xml').decode('utf-8'))


def test_builder_keeps_employer_and_location(tmp_path):
    out = str(tmp_path / 'resume.docx')
    code, msg = build('spec_ok.json', out)
    assert code == 0, msg
    text = docx_text(out)
    assert 'Harlan Freight' in text and 'Tulsa, OK' in text


def test_builder_rejects_unknown_field(tmp_path):
    out = str(tmp_path / 'resume.docx')
    code, msg = build('spec_bad.json', out)
    assert code == 2 and 'organisation' in msg and not os.path.exists(out), msg


def test_built_file_passes_own_format_audit(tmp_path):
    out = str(tmp_path / 'resume.docx')
    build('spec_ok.json', out)
    code, msg = run('check_format.py', out, '--name', 'Dana Whitfield')
    assert '[FAIL]' not in msg, msg


# F-1: a page count that cannot be taken blocks
def test_page_count_not_run_blocks(tmp_path):
    out = str(tmp_path / 'resume.docx')
    build('spec_ok.json', out)
    p = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, 'check_ats.py'), out, '--max-pages', '2'],
                       capture_output=True, text=True, env={'PATH': '/nonexistent'})
    assert p.returncode == 1 and '[NOT RUN] Page count' in p.stdout, p.stdout
    p = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, 'check_ats.py'), out, '--max-pages', '2',
                        '--pages-confirmed', '1'], capture_output=True, text=True, env={'PATH': '/nonexistent'})
    assert p.returncode == 1 and '[NOT RUN] Page count' in p.stdout and 'does not use that number' in p.stdout, p.stdout
    p = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, 'check_format.py'), out],
                       capture_output=True, text=True, env={'PATH': '/nonexistent'})
    assert p.returncode == 1 and '[NOT RUN]' in p.stdout and 'page count' in p.stdout, p.stdout


# The gate: 1 verdict, and a check that did not run blocks
EVAL = os.path.join(HERE, '..', '..', '..', 'evals', 'issue-gate-catches-mismatches', 'files')


def test_gate_blocks_planted_pair():
    code, out = run('gate.py', '--letter', os.path.join(EVAL, 'cover-letter.docx'),
                    '--resume', os.path.join(EVAL, 'resume.docx'), '--employer', 'Northfield')
    assert code == 1 and 'VERDICT: NOT READY' in out
    assert 'exmaple.com' in out and 'typeface' in out and 'tracked changes' in out, out


def test_gate_blocks_source_text_and_missing_records():
    code, out = run('gate.py', '--letter', fx('ok_letter.md'), '--resume', fx('ok_resume.md'),
                    '--employer', 'Kestrel Ridge Distribution')
    assert code == 1 and 'not a .docx file' in out and 'no record was given' in out, out


def test_gate_catches_rt1_in_a_record(tmp_path):
    out_path = str(tmp_path / 'resume.docx')
    build('spec_ok.json', out_path)
    code, out = run('gate.py', '--resume', out_path, '--employer', 'Kestrel Ridge Distribution',
                    '--records', fx('rt1_resume.md'), '--today', '2026-12-03')
    assert code == 1 and '40%' in out and 'change of 29%' in out, out
    assert 'NOT APPLICABLE' in out


def test_gate_passes_clean_pair(tmp_path):
    if not (shutil.which('soffice') or shutil.which('libreoffice')) or not shutil.which('pdfinfo'):
        pytest.skip('needs LibreOffice and pdfinfo to count pages; a missing count is NOT RUN and blocks')
    import json
    resume = str(tmp_path / 'resume.docx'); letter = str(tmp_path / 'letter.docx')
    build('spec_ok.json', resume)
    spec = {"font": "Calibri", "size_pt": 11, "title": "Cover letter: Dana Whitfield", "author": "Dana Whitfield",
            "blocks": [{"type": "name", "text": "Dana Whitfield"},
                       {"type": "line", "text": "Tulsa, OK | 918-555-0142 | dana.whitfield@example.com"},
                       {"type": "paragraph", "text": "Dear Ms. Alvarez:"},
                       {"type": "paragraph", "text": "I am applying for the Accounting Manager position at Kestrel "
                        "Ridge Distribution. At Harlan Freight I have supervised a team of 9 since April 2021. Our "
                        "review of vendor contracts saved $310,000 in 2 years."},
                       {"type": "paragraph", "text": "Sincerely,"}, {"type": "paragraph", "text": "Dana Whitfield"}]}
    sp = tmp_path / 'letter.json'; sp.write_text(json.dumps(spec))
    p = subprocess.run(['node', os.path.join(SCRIPTS, 'build_docx.js'), str(sp), letter], capture_output=True,
                       text=True, env={**os.environ, 'NODE_PATH': NODE_PATH})
    assert p.returncode == 0, p.stderr
    code, out = run('gate.py', '--letter', letter, '--resume', resume, '--employer', 'Kestrel Ridge Distribution',
                    '--title', 'Accounting Manager', '--name', 'Dana Whitfield', '--records', fx('ok_resume.md'),
                    '--letter-max-pages', '1', '--resume-max-pages', '2', '--today', '2026-12-03')
    assert 'Blocking findings (0)' in out and code == 0, out


def test_gate_needs_page_limits(tmp_path):
    resume = str(tmp_path / 'resume.docx')
    build('spec_ok.json', resume)
    code, out = run('gate.py', '--resume', resume, '--employer', 'Kestrel Ridge Distribution',
                    '--records', fx('ok_resume.md'))
    assert code == 1 and 'no page limit was given' in out, out


def test_arithmetic_percent_in_another_clause_is_a_check(tmp_path):
    f = tmp_path / 'r.md'
    f.write_text('- Cut travel requests by more than 80% and lodging exceptions from 18.6% to 5.5%.\n'
                 '- Cut errors from 41 per week to 29 per week, a 40% drop.\n'
                 '- Reduced errors by 40%, from 41 to 29.\n')
    code, out = run('check_arithmetic.py', str(f))
    assert out.count('[FAIL]') == 2 and out.count('[CHECK]') == 1 and 'gives 80%' in out, out


# ---- second swarm (run 2, blind drafters) ----

def test_run2_arithmetic_forms():
    code, out = run('check_arithmetic.py', fx('rt2b_arith.md'))
    assert code == 1
    fails = [l for l in out.splitlines() if 'FAIL' in l]
    for needle in ('40% faster', '60% reduction', 'Down 40%', '27 of 29', 'total of 17'):
        assert any(needle in l for l in fails), (needle, out)


def test_run2_arithmetic_forms_correct_pass():
    code, out = run('check_arithmetic.py', fx('rt2b_arith_ok.md'))
    assert code == 0, out


def test_run2_count_across_unit_words():
    _, out = run('check_consistency.py', fx('rt2b_letter.md'), fx('rt2b_resume.md'))
    assert any('team of 9' in l and '6 staff' in l for l in conflicts(out)), out


def test_run2_bare_credential_against_candidate():
    _, out = run('check_consistency.py', fx('rt2b_letter.md'), fx('rt2b_resume.md'))
    assert any('CPA' in l and 'candidate' in l for l in conflicts(out)), out


def test_run2_joined_month_against_role_start():
    _, out = run('check_consistency.py', fx('rt2b_letter.md'), fx('rt2b_resume.md'))
    assert any('May 2018' in l and 'August 2018' in l for l in conflicts(out)), out


def test_run2_same_unit_different_value():
    _, out = run('check_consistency.py', fx('rt2b_letter.md'), fx('rt2b_resume.md'))
    assert any('3 business days' in l for l in out.splitlines() if 'CONFLICT' in l or 'CHECK' in l), out


def test_run2_posting_job_number_and_addressee():
    _, out = run('check_consistency.py', fx('rt2b_letter.md'), fx('rt2b_resume.md'), '--posting', fx('rt2b_posting.md'))
    lines = conflicts(out)
    assert any('FIN-2219' in l for l in lines), out
    assert any('Okonkwo-Hall' in l and 'Okonkwo-Hale' in l for l in lines), out


def test_run2_gate_blocks_swarm2_letter():
    code, out = run('gate.py', '--letter', fx('rt2b_letter.md'), '--resume', fx('rt2b_resume.md'), '--employer',
                    'Wren Valley School District', '--posting', fx('rt2b_posting.md'), '--records', fx('rt2b_resume.md'),
                    '--letter-max-pages', '1', '--resume-max-pages', '2', '--today', '2026-12-03')
    assert code == 1 and 'NOT READY' in out
    for needle in ('team of 9', 'CPA', 'May 2018', 'FIN-2219', 'Okonkwo-Hale'):
        assert needle in out.split('To decide with the applicant')[0], (needle, out)
    assert 'does not compare a claim in the documents with the records' in out


def test_run2_gate_blocks_added_sentence(tmp_path):
    old = tmp_path / 'old.md'; new = tmp_path / 'new.md'
    old.write_text(open(fx('ok_letter.md')).read())
    text = open(fx('ok_letter.md')).read().replace('Sincerely,', 'I coach my assistant teachers every single day.\n\nSincerely,')
    assert 'coach' in text
    new.write_text(text)
    args = ['--letter', str(new), '--resume', fx('ok_resume.md'), '--employer', 'Kestrel Ridge Distribution',
            '--records', fx('ok_resume.md'), '--letter-max-pages', '1', '--resume-max-pages', '2',
            '--today', '2026-12-03', '--previous-letter', str(old)]
    _, out = run('gate.py', *args)
    block = out.split('To decide with the applicant')[0]
    assert 'sentence added' in block and 'coach my assistant teachers' in block, out
    _, out = run('gate.py', *args, '--additions-confirmed')
    block = out.split('To decide with the applicant')[0]
    assert 'coach my assistant teachers' in block and 'does not clear this FAIL' in block, out
    assert 'VERDICT: MACHINE CHECKS PASSED' not in out
    _, out = run('gate.py', *[str(old) if x == str(new) else x for x in args])
    assert '0 sentences added' in out, out


# Review of 0.5.1 (2026-12-03): a tone edit must not add a fact inside a sentence it keeps
def _edit_gate(tmp_path, text, *extra):
    old = tmp_path / 'old.md'; new = tmp_path / 'new.md'
    original = open(fx('ok_letter.md')).read()
    old.write_text(original)
    new.write_text(text(original))
    return run('gate.py', '--letter', str(new), '--resume', fx('ok_resume.md'), '--employer',
               'Kestrel Ridge Distribution', '--records', fx('ok_resume.md'), '--letter-max-pages', '1',
               '--resume-max-pages', '2', '--today', '2026-12-03', '--previous-letter', str(old), *extra)[1]


def test_review051_gate_blocks_fact_added_inside_kept_sentence(tmp_path):
    def grow(t):
        return t.replace('Our review of vendor contracts saved $310,000 in 2 years.',
                         'Our review of all vendor contracts saved $310,000 in 2 years and cut freight costs by 12%.')
    out = _edit_gate(tmp_path, grow)
    block = out.split('To decide with the applicant')[0]
    assert '1 kept sentences with a new fact' in out, out
    assert '"12%"' in block and '"all"' in block and '[FAIL] 6. Edit' in block, out
    out = _edit_gate(tmp_path, grow, '--additions-confirmed')
    assert '[FAIL] 6. Edit' in out.split('To decide with the applicant')[0], out
    assert 'does not clear this FAIL' in out and 'VERDICT: MACHINE CHECKS PASSED' not in out


def test_review051_gate_passes_reordered_sentence(tmp_path):
    def reorder(t):
        return t.replace('At Harlan Freight I have supervised a team of nine since April 2021.',
                         'Since April 2021 I have supervised a team of 9 at Harlan Freight.')
    out = _edit_gate(tmp_path, reorder)
    assert '0 sentences added, 0 kept sentences with a new fact' in out, out


# Review of 0.5.2 (2026-12-04): a resume that compresses early roles can count more years than its dates show
YEARS_RESUME = """# Pat Doe

## Summary
Finance leader with 20 years of experience in treasury and audit.

## Work Experience
**Director of Treasury**, Acme Corp, Knoxville, TN | March 2015 – Present
- Led a team of 6 analysts.

**Treasury Manager**, Beta Inc, Knoxville, TN | June 2011 – February 2015
- Built the cash forecast.
"""


def test_review052_years_count_blocks_until_confirmed(tmp_path):
    f = tmp_path / 'resume.md'; f.write_text(YEARS_RESUME)
    code, out = run('check_arithmetic.py', str(f), '--today', '2026-12-04')
    assert code == 1 and '[FAIL] "20 years of"' in out and '--years-confirmed 20' in out, out
    code, out = run('check_arithmetic.py', str(f), '--today', '2026-12-04', '--years-confirmed', '20')
    assert code == 1 and '[FAIL] "20 years of"' in out and 'does not clear this FAIL' in out, out
    code, out = run('check_arithmetic.py', str(f), '--today', '2026-12-04', '--years-confirmed', '15')
    assert '[FAIL] "20 years of"' in out, out


def test_review052_gate_passes_years_confirmed(tmp_path):
    f = tmp_path / 'history.md'; f.write_text(YEARS_RESUME)
    args = ['--letter', fx('ok_letter.md'), '--resume', fx('ok_resume.md'), '--employer', 'Kestrel Ridge Distribution',
            '--records', str(f), '--letter-max-pages', '1', '--resume-max-pages', '2', '--today', '2026-12-04']
    _, out = run('gate.py', *args)
    assert '20 years of' in out.split('To decide with the applicant')[0], out
    _, out = run('gate.py', *args, '--years-confirmed', '20')
    assert 'VERDICT: NOT READY' in out and 'does not clear this FAIL' in out, out
    assert '20 years of' in out.split('To decide with the applicant')[0], out
    assert 'VERDICT: MACHINE CHECKS PASSED' not in out


# Review of 0.5.3 (2026-12-04): a count of people stated with a job noun in 1 document and "staff of" in the other
def test_review053_people_count_job_noun_against_staff(tmp_path):
    letter = tmp_path / 'letter.md'; resume = tmp_path / 'resume.md'
    letter.write_text('Dear Ms. Smith:\n\nAt Acme Corp I have managed 12 accountants since 2020.\n\nSincerely,\nPat Doe\n')
    resume.write_text('# Pat Doe\n\n## Work Experience\n**Assistant Controller**, Acme Corp, Knoxville, TN | '
                      'March 2020 – Present\n- Supervise a staff of 10 accountants.\n')
    _, out = run('check_consistency.py', str(letter), str(resume), '--employer', 'Beta Co')
    assert any('12 accountants' in c and 'staff of 10 accountants' in c for c in conflicts(out)), out
    resume.write_text(resume.read_text().replace('staff of 10', 'staff of 12'))
    _, out = run('check_consistency.py', str(letter), str(resume), '--employer', 'Beta Co')
    assert not any('accountants' in c for c in conflicts(out)), out
