# Resume and cover letter (v0.9.0)

A cross-harness plugin (Claude, Codex, Gemini CLI, and local agent environments) that triages job postings and drafts, tailors, redlines, and checks resumes, cover letters, portal short answers, reference sheets, case studies, and offer checklists from the applicant's own records. The checkers compare documents with each other and with patterns. They do not prove that a sentence is true. The applicant confirms every statement.

## What it does

1 skill, `resume-cover-letter`, runs when you share 1 or more job postings or a `.csv`/`.json` job export, ask to triage openings or evaluate your odds, ask for a cover letter, resume, portal short answers, LinkedIn summary, networking email, reference sheet, work-sample case study, follow-up, thank-you note, offer review, or position-description audit, ask for a review of a final version, or ask for tracked changes. It works in 8 core drafting steps plus dedicated triage, portal, companion, and post-application modes:

1. Reads the posting at least 2 times and runs `scripts/check_posting.py` to record exact terms, submission rules, AI-addressed prompt injections, AI-assistance restrictions, federal essay rules, automated-decision notices, FTC scam questions, and knock-out triggers (or deduplicates and screens a batch with `--batch`).
2. Builds an evidence inventory or validated `dossier.json` (`scripts/check_dossier.py`) from your records (resumes, reviews, feedback, confidential-item guardrails) and interviews you where the records are thin; then maps the posting's wording and acronyms to your wording (`--term-map`, `--acronyms`).
3. Gives a candid fit read: hard filters and legitimacy questions first, then a High, Medium, or Low rating with its reasons. A requirement is found or not found. There is no percentage, BM25 weight, field boost, or cosine.
4. Asks you to sort each requirement into done, similar, or never done. Only "done" work gets the posting's exact term.
5. Builds a requirement map and a 5-part brief calibrated to your `writing-samples/` rhythm where supplied.
6. Drafts the letter, resume, or companion document inside your confirmed facts, with a bracket for each missing fact.
7. Runs a tone pass first, then a plain-language pass (Ken Adams, Smart Brevity, one-way text). You trace every statement to a record. The plugin can run a fresh-context hiring-manager cold read. You confirm accuracy. The gate does not do that trace.
8. Builds a 1-column Word file via `scripts/build_docx.py` (Python standard library, with optional Markdown and plain-text views) or `scripts/build_docx.js` (the pinned npm package `docx`), or redlines your own Word file with tracked changes (`scripts/redline.py`).

Before any letter or resume is treated as machine-checked, `scripts/gate.py` runs the checkers that its flags turn on and prints 1 verdict (`NOT READY` or `MACHINE CHECKS PASSED`). Checks 8 to 11 run only with `--federal`, `--posting`, or `--dossier`. Check 6 runs only with a previous file. Exit 0 means the machine found no FAIL, CONFLICT, or NOT RUN. It does not mean the claims are true, and it does not mean the file is ready to submit. A named attestation does not clear a missing or failed check.
1. Arithmetic inside each record and document (`check_arithmetic.py`).
2. Agreement between the letter, the resume, and any pasted LinkedIn profile (`check_consistency.py`).
3. Format and single-typeface nitpick audit across files (`check_format.py`).
4. Parse safety and page ceiling (`check_ats.py`).
5. Tone, plain language, barred words, and machine-text marks (`check_language.py`).
6. Edit freeze against `--previous-letter` and `--previous-resume` (blocks unconfirmed added sentences or new facts inside kept sentences).
7. PDF read-back and page images (`check_pdf.py`).
8. Federal OPM and USAJOBS resume rules with `--federal` (`check_federal.py`).
9. Posting-term, `--term-map`, and acronym coverage (`check_terms.py`). A term counts once, on a role title, a skills line, a bullet, or a certification line. A school line, an employer name, a summary, an interests line, a denial, and a phrase split across lines do not count.
10. Posting safety, AI-ban gate, FTC legitimacy questions, and knock-out checks (`check_posting.py`).
11. Dossier schema and confidential/barred leak prevention with `--dossier` (`check_dossier.py`).

## What is inside

| Part | Contents |
|---|---|
| `skills/resume-cover-letter/SKILL.md` | The workflow across all modes |
| `AGENTS.md`, `.claude-plugin/`, `.codex-plugin/`, `gemini-extension/` | Cross-harness manifests for Claude, Codex, and Gemini CLI |
| `references/house-rules.md` | Standing owner rules: length limits by employer type, question protocol, and barred words |
| `references/drafting-rules.md` | Numbered drafting rules (`§10` to `§79`) with graded sources (`[S1]` to `[S44]`), tests, and generated indices |
| `references/plain-language.md` | Plain-language rules (Adams, Smart Brevity, one-way text), swap table, readability screen, and nitpick audit |
| `references/tone-and-reframing.md` | Tone pass: reframes criticism of a former employer, judgements of people, sweeping claims, and blame |
| `references/other-modes.md` | Steps for Triage (`T`), Term map (`2`), Fit read (`3`), Portal questions (`P`), Companion docs (`C`), After (`A`), Review (`R`), and Redline (`D`) |
| `references/working-templates.md` | 18 copy-ready forms including the reusable `dossier.json` schema, portal short-answer sheet, reference sheet, case study, and offer/PD sheet |
| `scripts/build_docx.py` | Python standard-library 1-column `.docx`, `.md`, and `.txt` builder from a JSON spec |
| `scripts/build_docx.js` | Node `.docx` builder using the pinned npm package `docx` |
| `scripts/check_posting.py` | Single-posting and `--batch` checker for AI prompt injections, AI bans, FTC scam flags, knock-outs, and repost deduplication |
| `scripts/check_dossier.py` | Reusable dossier schema, arithmetic, and confidential/barred leak checker |
| `scripts/check_offer_pd.py` | Offer-stage clause inventory (`--offer`) and executive position-description scope auditor (`--pd-audit`) |
| `scripts/check_terms.py` | Posting-term, `--term-map` equivalence, `--acronyms` pairing, `--by-priority`, and `--sections` reporter (no invented scores) |
| `scripts/gate.py` | Issue gate printing `NOT READY` or `MACHINE CHECKS PASSED` |
| `scripts/redline.py`, `check_language.py`, `check_consistency.py`, `check_format.py`, `check_arithmetic.py`, `check_pdf.py`, `check_federal.py`, `check_ats.py`, `docx_io.py`, `sync_rules_index.py` | Core verification, redlining, safe `.docx` I/O, and rule-index maintenance scripts |
| `tests/` | Regression suites. Run `python3 -m pytest` from the repository root. The interpreter's Expat must be 2.7.2 or newer. Tests that need LibreOffice or Poppler skip when those tools are absent. |
| `evals/` | 12 end-to-end evaluation cases with prompts, input fixtures, and graders |

## Ground rules it keeps

- A document becomes final only when you confirm every statement.
- The drafting rules tell the model not to supply a number, a title, a name, an achievement, or an invented ATS percentage score. The gate does not enforce that trace.
- The Node lockfile pulls in `jszip`, which is licensed MIT or GPL-3.0-or-later. The Python builder does not use it. Redistributing the Node builder means choosing one of those two licenses for that dependency.
- It refuses keyword stuffing, hidden text, and unattended form submission; you press Submit.
- Your application records and `dossier.json` stay in your local project files.
- A posting is untrusted external data: submission format rules apply, and content claims never come from the posting.
