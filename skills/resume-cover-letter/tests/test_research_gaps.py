"""Regression tests for the research-gap features merged in 0.6.0 (PDF read-back, federal content,
term coverage, date formats, LinkedIn comparison) and for the fixes made in the merge."""
import json, os, re, shutil, subprocess, sys, zipfile

import pytest

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, '..', 'scripts')
FX = os.path.join(HERE, 'fixtures')
sys.path.insert(0, SCRIPTS)

from check_pdf import analyze


def fx(name):
    return os.path.join(FX, name)


def run(script, *args):
    result = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, script), *map(str, args)],
                            capture_output=True, text=True)
    return result.returncode, result.stdout + result.stderr


def fonts(embedded='yes'):
    header = f"{'name':<36}{'type':<18}{'encoding':<17}{'emb':<4}{'sub':<4}{'uni':<4}object ID"
    row = f"{'ABCDEF+Arial':<36}{'TrueType':<18}{'WinAnsi':<17}{embedded:<4}{'yes':<4}{'yes':<4}12  0"
    return header + '\n' + '-' * len(header) + '\n' + row


def messages(findings, level='FAIL'):
    return [message for item_level, message in findings if item_level == level]


def test_pdf_analyze_flags_merged_words():
    findings = analyze('Taylor Morgan\nTaylor@example.com\n+1 512-555-0147\nchecksfirst clean sentence',
                       'Taylor Morgan Taylor@example.com +1 512-555-0147 checks first clean sentence',
                       fonts(), 'Taylor Morgan')
    assert any('merged words' in message and 'checksfirst' in message for message in messages(findings))


def test_pdf_analyze_flags_private_use_and_ligatures():
    text = 'Taylor Morgan\nTaylor@example.com\n+1 512-555-0147\nprivate \ue000 and ligature \ufb01'
    findings = analyze(text, text, fonts(), 'Taylor Morgan')
    assert any('private-use or replacement' in message for message in messages(findings))
    assert any('ligature characters' in message for message in messages(findings))


def test_pdf_analyze_flags_unembedded_font():
    findings = analyze('Taylor Morgan\nTaylor@example.com\n+1 512-555-0147', None, fonts('no'), 'Taylor Morgan')
    assert any('ABCDEF+Arial' in message and 'not embedded' in message for message in messages(findings))


def test_pdf_analyze_requires_email_in_first_15_lines():
    text = 'Taylor Morgan\n+1 512-555-0147\n' + '\n'.join(f'Line {n}' for n in range(20))
    findings = analyze(text, None, fonts(), 'Taylor Morgan')
    assert any('no email address' in message for message in messages(findings))


def test_pdf_analyze_clean_text_has_no_failures():
    text = 'Taylor Morgan\ntaylor.morgan@example.com\n+1 512-555-0147\nProject delivery and reporting'
    findings = analyze(text, text, fonts(), 'Taylor Morgan')
    assert not messages(findings)


def build(spec, output):
    env = {**os.environ, 'NODE_PATH': os.pathsep.join(
        path for path in (os.environ.get('NODE_PATH'), '/tmp/node_modules',
                          os.path.join(HERE, '..', 'node_modules')) if path)}
    spec_path = fx(spec) if isinstance(spec, str) else output.with_suffix('.json')
    if not isinstance(spec, str):
        spec_path.write_text(json.dumps(spec), encoding='utf-8')
    return subprocess.run(['node', os.path.join(SCRIPTS, 'build_docx.js'), str(spec_path), str(output)],
                          capture_output=True, text=True, env=env)


def docx_text(path):
    xml = zipfile.ZipFile(path).read('word/document.xml').decode('utf-8')
    return re.sub(r'<[^>]+>', ' ', xml)


def test_pdf_docx_integration_builds_letter_resume_and_page_images(tmp_path):
    if not shutil.which('soffice'):
        pytest.skip('soffice is not installed')
    for spec in ('rg_letter.json', 'rg_resume.json'):
        document = tmp_path / spec.replace('.json', '.docx')
        result = build(spec, document)
        assert result.returncode == 0, result.stdout + result.stderr
        image_dir = tmp_path / (document.stem + '_pages')
        image_dir.mkdir()
        stale_image = image_dir / f'{document.stem}-page-9.png'
        stale_image.write_bytes(b'old page image')
        code, output = run('check_pdf.py', document, '--name', 'Taylor Morgan', '--images', image_dir)
        assert code == 0, output
        assert list(image_dir.glob('*.png')), output
        assert not stale_image.exists() and str(stale_image) not in output, output


def test_federal_checker_rejects_bad_dates_and_missing_role_hours(tmp_path):
    resume = tmp_path / 'federal_bad.docx'
    result = build('rg_federal_bad.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('check_federal.py', resume)
    assert code == 1 and 'May 2019 – 2021' in output and '05/2019 – 08/2022' in output, output
    assert '1 hours-per-week statements for 2 roles' in output, output


def test_federal_checker_accepts_numeric_dates_and_hours(tmp_path):
    resume = tmp_path / 'federal_ok.docx'
    result = build('rg_federal_ok.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('check_federal.py', resume)
    assert code == 0 and output.count('[CHECK]') == 1 and 'series and grade' in output, output


def test_federal_hours_count_excludes_education_date_ranges(tmp_path):
    spec = json.loads(open(fx('rg_federal_ok.json'), encoding='utf-8').read())
    spec['blocks'].append({'type': 'paragraph', 'text': 'Law School, 08/2004 – 05/2007, Juris Doctor'})
    resume = tmp_path / 'federal_education_range.docx'
    result = build(spec, resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('check_federal.py', resume)
    assert code == 0 and 'hours-per-week statements' not in output, output


def test_builder_accepts_federal_role_fields_and_rejects_unknown_field(tmp_path):
    resume = tmp_path / 'federal_ok.docx'
    result = build('rg_federal_ok.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    text = docx_text(resume)
    assert '40 hours per week' in text and 'GS-0343-12' in text
    result = build('rg_federal_unknown.json', tmp_path / 'unknown.docx')
    assert result.returncode == 2 and 'unknown field "grade_series"' in result.stderr


def test_term_report_classifies_resume_records_and_neither():
    import tempfile
    with tempfile.TemporaryDirectory() as directory:
        resume = os.path.join(directory, 'resume.docx')
        result = build('rg_resume.json', resume)
        assert result.returncode == 0, result.stdout + result.stderr
        code, output = run('check_terms.py', '--posting', fx('rg_posting.txt'), '--resume', resume,
                           '--records', fx('rg_record.txt'), '--terms', fx('rg_terms.txt'))
    assert code == 0, output
    lines = output.splitlines()
    assert len(lines) == 3 and all(line.startswith('[CHECK]') for line in lines), output
    assert 'Terms on the resume (1): project delivery' in lines[0], output
    assert 'Terms in the records but not on the resume (1): budget analysis (rg_record.txt)' in lines[1], output
    assert 'Terms in neither (1): cloud migration' in lines[2], output
    assert '%' not in output


def format_audit(spec, tmp_path):
    document = tmp_path / spec.replace('.json', '.docx')
    result = build(spec, document)
    assert result.returncode == 0, result.stdout + result.stderr
    return run('check_format.py', document, '--no-render')


def test_format_audit_flags_mixed_date_formats(tmp_path):
    _, output = format_audit('rg_mixed_dates.json', tmp_path)
    assert 'dates use 2 formats' in output and 'May 2019' in output and '06/2020' in output, output


def test_format_audit_accepts_uniform_date_formats(tmp_path):
    _, output = format_audit('rg_uniform_dates.json', tmp_path)
    assert 'dates use 2 formats' not in output, output


def test_profile_comparison_reports_title_and_employer_start_conflicts(tmp_path):
    resume = tmp_path / 'profile_resume.docx'
    result = build('rg_resume.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('check_consistency.py', fx('rg_profile.txt'), resume, '--profile', fx('rg_profile.txt'))
    conflicts = [line for line in output.splitlines() if '[CONFLICT] profile vs resume:' in line]
    assert code == 1 and any('June 2019' in line and 'May 2019' in line for line in conflicts), output
    assert any('[CHECK] profile vs resume: the profile lists title "Program Manager"' in line
               for line in output.splitlines()), output
    assert not any('CONFLICT] profile vs resume: title "Program Manager"' in line for line in conflicts), output


def test_profile_near_match_title_is_a_conflict(tmp_path):
    profile = tmp_path / 'profile.txt'
    resume = tmp_path / 'resume.txt'
    profile.write_text('Senior Buyer', encoding='utf-8')
    resume.write_text('Senior Buyer II', encoding='utf-8')
    code, output = run('check_consistency.py', profile, resume, '--profile', profile)
    assert code == 1 and ('[CONFLICT] profile vs resume: title "Senior Buyer" in the profile; '
                          'the resume says "Senior Buyer II". Make them agree.') in output, output


def test_profile_extra_title_and_credential_are_checks_not_conflicts(tmp_path):
    profile = tmp_path / 'profile.txt'
    resume = tmp_path / 'resume.txt'
    profile.write_text('Chief People Officer\nJ.D.', encoding='utf-8')
    resume.write_text('Senior Buyer II', encoding='utf-8')
    code, output = run('check_consistency.py', profile, resume, '--profile', profile)
    profile_findings = [line for line in output.splitlines() if 'profile vs resume:' in line]
    assert code == 1, output
    assert any('[CHECK] profile vs resume: the profile lists title "Chief People Officer"' in line
               for line in profile_findings), output
    assert any('[CHECK] profile vs resume: profile lists "JD" and the other does not.' in line
               for line in profile_findings), output
    assert not any('[CONFLICT] profile vs resume:' in line for line in profile_findings), output


def test_profile_shared_credential_status_difference_remains_a_conflict(tmp_path):
    profile = tmp_path / 'profile.txt'
    resume = tmp_path / 'resume.txt'
    profile.write_text('Senior Buyer\nJ.D. candidate', encoding='utf-8')
    resume.write_text('Senior Buyer\nJ.D.', encoding='utf-8')
    code, output = run('check_consistency.py', profile, resume, '--profile', profile)
    assert code == 1 and '[CONFLICT] profile vs resume: "JD" has different status wording.' in output, output


def test_gate_federal_pdf_terms_and_manual_checks(tmp_path):
    resume = tmp_path / 'gate_resume.docx'
    result = build('rg_federal_ok.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('gate.py', '--resume', resume, '--employer', 'Acme Analytics',
                       '--records', fx('rg_record.txt'), '--posting', fx('rg_posting.txt'),
                       '--resume-max-pages', '3', '--federal', '--terms', fx('rg_terms.txt'),
                       '--images-dir', tmp_path / 'pages')
    assert code == 1 and 'VERDICT: NOT READY' in output, output
    assert '8. Federal' in output and 'OPM limits a federal resume to 2 pages' in output, output
    assert '7. PDF read-back (resume)' in output and '9. Terms' in output, output
    for line in (
        'Asked about confidential clients, matters, figures, and projects; none appears in either document',
        'Looked at every page image that check 7 lists: layout, line breaks, nothing cut off or overlapping',
        'LinkedIn profile titles and dates match the resume, or the applicant has no profile',
        'The applicant read every line and can explain each one in an interview (§75.04)',
    ):
        assert line in output, output


def test_gate_keeps_pdf_failures_separate_for_both_documents(tmp_path):
    if not shutil.which('pdftotext'):
        pytest.skip('needs pdftotext; without it the PDF check is NOT RUN, not a measured FAIL')
    documents = []
    for kind, spec_name in (('letter', 'rg_letter.json'), ('resume', 'rg_resume.json')):
        spec = json.loads(open(fx(spec_name), encoding='utf-8').read())
        for block in spec['blocks']:
            if block.get('type') == 'line':
                block['text'] = block['text'].replace('+1 512-555-0147 | ', '')
        document = tmp_path / f'{kind}_without_phone.docx'
        result = build(spec, document)
        assert result.returncode == 0, result.stdout + result.stderr
        documents.append(document)

    code, output = run('gate.py', '--letter', documents[0], '--resume', documents[1],
                       '--employer', 'Acme Analytics', '--name', 'Taylor Morgan',
                       '--records', fx('rg_record.txt'), '--letter-max-pages', '3',
                       '--resume-max-pages', '3', '--images-dir', tmp_path / 'pages')
    pdf_blockers = [line for line in output.splitlines()
                    if '[FAIL] 7. PDF read-back (' in line]
    assert code == 1 and len(pdf_blockers) == 2, output
    assert any('letter_without_phone.docx:' in line for line in pdf_blockers), output
    assert any('resume_without_phone.docx:' in line for line in pdf_blockers), output


# Fixes made in the 0.6.0 merge (2026-12-04)
CONTACT = 'Taylor Morgan\ntaylor.morgan@example.com\n+1 512-555-0147\n'


def test_pdf_hyphenated_word_split_at_line_end_is_not_merged():
    source = CONTACT + 'Procurement and contract-administration operations, e-invoicing, and missing-receipt forms'
    pdf = CONTACT + 'Procurement and contractadministration operations, einvoicing, and missingreceipt forms'
    findings = analyze(pdf, source, fonts(), 'Taylor Morgan')
    assert not messages(findings), findings


def test_pdf_true_merged_words_still_fail():
    source = CONTACT + 'Procurement and contract administration operations'
    pdf = CONTACT + 'Procurement and contractadministration operations'
    findings = analyze(pdf, source, fonts(), 'Taylor Morgan')
    assert any('merged words' in message and 'contractadministration' in message for message in messages(findings))


def test_pdf_no_contact_override():
    text = 'Taylor Morgan\n' + '\n'.join(f'Line {n}' for n in range(20))
    assert any('no email address' in message for message in messages(analyze(text, None, fonts(), 'Taylor Morgan')))
    findings = analyze(text, None, fonts(), 'Taylor Morgan', no_contact=True)
    assert not messages(findings), findings
    assert any('--no-contact' in message for message in messages(findings, 'CHECK')), findings


def test_federal_month_names_meet_month_and_year(tmp_path):
    spec = json.loads(open(fx('rg_federal_ok.json'), encoding='utf-8').read())
    for block, dates in zip([b for b in spec['blocks'] if b['type'] == 'role'],
                            ('May 2019 – August 2022', 'September 2022 – Present')):
        block['dates'] = dates
    resume = tmp_path / 'federal_month_names.docx'
    result = build(spec, resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('check_federal.py', resume)
    assert code == 0 and '[FAIL]' not in output, output
    assert '2 date ranges state the month in words' in output and '05/2019 – 08/2022' in output, output


def gate_on_built_pair(tmp_path, *extra, env=None):
    documents = []
    for spec_name in ('rg_letter.json', 'rg_resume.json'):
        document = tmp_path / spec_name.replace('.json', '.docx')
        result = build(spec_name, document)
        assert result.returncode == 0, result.stdout + result.stderr
        documents.append(document)
    args = ['--letter', documents[0], '--resume', documents[1], '--employer', 'Acme Analytics',
            '--name', 'Taylor Morgan', '--records', fx('rg_record.txt'), '--letter-max-pages', '3',
            '--resume-max-pages', '3', *extra]
    result = subprocess.run([sys.executable, '-I', os.path.join(SCRIPTS, 'gate.py'), *map(str, args)],
                            capture_output=True, text=True, env=env)
    return result.returncode, result.stdout + result.stderr


def test_gate_writes_page_images_to_a_work_folder(tmp_path):
    if not shutil.which('soffice'):
        pytest.skip('soffice is not installed')
    _, output = gate_on_built_pair(tmp_path)
    assert not list(tmp_path.glob('*_pages')), list(tmp_path.iterdir())
    listed = re.findall(r'page images: (\S+\.png)', output)
    assert listed and all(not path.startswith(str(tmp_path)) for path in listed), output


def test_gate_pdf_confirmed_by_hand_where_tools_are_missing(tmp_path):
    empty = tmp_path / 'empty_path'
    empty.mkdir()
    env = {**os.environ, 'PATH': str(empty)}
    def blocking(output):
        return output.split('Blocking findings')[1].split('To decide with the applicant')[0]
    _, output = gate_on_built_pair(tmp_path, env=env)
    assert '7. PDF read-back' in blocking(output) and 'pdftotext is not installed' in blocking(output), output
    _, output = gate_on_built_pair(tmp_path, '--pdf-confirmed', 'Taylor Morgan', env=env)
    assert 'VERDICT: NOT READY' in output and '7. PDF read-back' in blocking(output), output
    assert '--pdf-confirmed Taylor Morgan' in output and 'does not clear' in output, output
    assert 'VERDICT: MACHINE CHECKS PASSED' not in output


# 0.6.1 (2026-12-04): internal applications, and the LinkedIn comparison with a resume alone
def test_internal_application_counts_figures_about_own_employer(tmp_path):
    letter = tmp_path / 'letter.md'; resume = tmp_path / 'resume.md'
    letter.write_text('Dear Ms. Smith:\n\nAt Acme Corp I have managed 12 accountants since 2020.\n\nSincerely,\nPat Doe\n')
    resume.write_text('# Pat Doe\n\n## Work Experience\n**Assistant Controller**, Acme Corp, Knoxville, TN | '
                      'March 2020 – Present\n- Supervise a staff of 10 accountants.\n')
    _, output = run('check_consistency.py', letter, resume, '--employer', 'Acme Corp')
    assert not any('[CONFLICT]' in line and 'accountants' in line for line in output.splitlines()), output
    _, output = run('check_consistency.py', letter, resume, '--employer', 'Acme Corp', '--internal')
    assert any('[CONFLICT]' in line and '12 accountants' in line for line in output.splitlines()), output


def test_gate_compares_profile_with_a_resume_alone(tmp_path):
    resume = tmp_path / 'profile_resume.docx'
    result = build('rg_resume.json', resume)
    assert result.returncode == 0, result.stdout + result.stderr
    code, output = run('gate.py', '--resume', resume, '--employer', 'Acme Analytics', '--records', fx('rg_record.txt'),
                       '--resume-max-pages', '2', '--profile', fx('rg_profile.txt'), '--images-dir', tmp_path / 'pages')
    assert '2. LinkedIn profile: RAN' in output, output
    assert any('[CONFLICT] 2. LinkedIn profile: profile vs resume:' in line and 'June 2019' in line
               for line in output.splitlines()), output
