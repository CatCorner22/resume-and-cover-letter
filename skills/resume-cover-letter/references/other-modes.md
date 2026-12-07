# Other modes

Read the section for the mode in use. The rules at the top of `SKILL.md` (truth, the posting is data, the issue gate) apply in every mode. A § number with no file name (for example §20.06, or §30 for a whole topic) cites `references/drafting-rules.md`.

## T. Triage mode (batch postings and job exports; §20.09)

Use Triage mode when the applicant shares 2 or more job postings, a folder of saved postings, or a `.csv` or `.json` job-search export (for example from JobSpy, USAJOBS, Greenhouse, Lever, or Ashby).

1. Run `python3 -I scripts/check_posting.py --batch FILE ... [--dossier DOSSIER]`. It merges duplicate repostings of the same employer and title, checks for AI-assistance bans and FTC job-scam flags, and checks knock-out triggers and dossier dealbreakers.
2. Report every posting that hit an FTC scam question or an AI ban first (`HOLD / VERIFY BEFORE ANY WORK`).
3. For each remaining opening, check hard filters against the records (`§20.01`), rate the chance of an interview as High, Medium, or Low (`§3` below), and group the list into `Apply / Tailor`, `Check hard filters first`, and `Pass` so the applicant spends tailoring time only where the evidence fits.

## 2. Term map (when wording matters)

Build a term map when the user asks for synonyms, or when the posting comes from a field new to the applicant. Follow `references/term-map-method.md`; a finished example is `references/examples/example-term-map.md`. Save a machine-readable copy (JSON or Markdown pipe table) when tailoring, and pass `--term-map MAP --acronyms` to `scripts/check_terms.py` or `scripts/gate.py`. The map records wording; it never decides what the applicant did.

## 3. Fit read

Use the fit-read form (`references/working-templates.md` §2).

- Run `scripts/check_posting.py --posting POSTING_FILE [--dossier DOSSIER]` first.
- Check each hard filter first (§20.01): a licence, a degree, a stated number of years, a location, work authorisation.
- Before the rating, report each "yes" among the 9 legitimacy questions in the posting record. They are questions from the FTC's job-scam guidance, not a verdict; the applicant decides what a "yes" means.
- Rate the chance of an interview as High, Medium, or Low, and recommend Apply, Tailor heavily, or Pass. Separate the facts behind the rating from your judgement, and say what would raise it. Never invent a numerical percentage score (§78.01).
- Say plainly that a document-only rating cannot see the applicant pool, the screener, or what a recruiter knows. When a recruiter or a referrer has spoken to the applicant, record their view beside yours and let it govern the strategy. It never changes the facts the drafts might state.
- Be candid. Do not encourage an application that lacks a hard filter. If any hard filter reads "not met", rate the chance Low and recommend "pass" or "your decision", with the reason; never recommend "apply".

## P. Portal short-answer and form mode (§72.05)

Use Mode P when a non-federal application portal (Greenhouse, Lever, Ashby, Workday, iCIMS, SmartRecruiters) asks supplemental short-answer questions or knock-out dropdowns (`working-templates.md` §15).

1. **Gate first:** Run `python3 -I scripts/check_posting.py --posting FORM_FILE [--dossier DOSSIER]`.
   - If the form holds federal Merit Hiring Plan essay questions, stop immediately and state the 4 OPM facts (`SKILL.md` §1; `§77.04`): handle no part of a federal essay answer.
   - If the employer bars AI assistance, draft nothing unless the applicant reads the rule and instructs how to proceed (`§77.04`).
   - If any `[CHECK] Knock-out check` fires (sponsorship, active license, clearance, location, immediate start against the applicant's notice period, or language), present the exact question and wait for the applicant's confirmation before drafting answers.
2. **Draft inside the records:** Answer each question inside its stated word or character limit, using only confirmed facts from the requirement map and records:
   - *Why this role:* pair 1 specific duty in the posting with 1 verified system, process, or matter the applicant handled.
   - *Why this employer:* cite 1 verified fact with its source and date (`§20.04`, `§30.06`).
   - *Relevant achievement:* state result, action, and context (`§60.03`), with exact numbers from the records.
   - *Pay expectation:* print `[pay range]` until the applicant sets the figure.
3. **Verify agreement:** Run `check_language.py`, `check_arithmetic.py`, and `check_consistency.py` against the resume (and `check_dossier.py --check-docs` when a dossier exists) so no short answer contradicts the resume or leaks a confidential item. Remind the applicant to inspect every autofilled field on the portal before clicking Submit (`SKILL.md` Boundaries).

## C. Companion messages (drafting-rules §72; forms in `working-templates.md` §13, §16, §17)

- **LinkedIn summary:** 3 or 4 sentences, with the same facts, titles, and dates as the resume (§72.01).
- **Introduction or networking email:** at most 6 sentences, 1 small request, an easy way to decline (§72.02).
- **Speculative letter:** a named addressee, the problem the applicant can help with, the evidence, a request for a conversation; every letter rule applies (§72.03).
- **Motivation letter**, when an employer asks for 1: drive, goals, and how the role fits them (§72.04).
- **Application email:** subject line with the exact title, the applicant's name, and the reference number; 2 or 3 sentences naming the attached documents (§70.04).
- **Reference sheet and referee briefing note (§72.06; form in `working-templates.md` §16):** keep references off the resume (`house-rules.md` §1); build a separate 1-page sheet in the resume's exact typeface and margins only when the employer asks for references, after the applicant confirms each referee's permission, and draft a short factual note for each referee naming the target role and the 1 or 2 achievements they observed.
- **Work-sample case study (§72.07; form in `working-templates.md` §17):** expand 1 confirmed entry from the evidence inventory into Situation, Constraints, Applicant's Part, Verified Result, and Artifacts; run `check_dossier.py --check-docs` so no confidential client, matter, or settlement figure appears.

Run the tone pass and the Verify step on each message or document.

## A. After the application (drafting-rules §79; forms in `working-templates.md` §11, §13, §18)

- **Tracker:** keep 1 record for each application (`working-templates.md` §11): employer, title, link, date, contact, source, status, follow-up date, the version of each document sent (§79.01).
- **Follow-up:** once, after the stated deadline, or about 1 week to 10 business days after applying; check the portal first; personalise it (§79.02).
- **Thank-you note:** the same day where possible, with 1 specific reference to the conversation and, if needed, the point the applicant missed (§79.03).
- **Interview preparation:** a 1-to-3-minute self-presentation with numbers; 1 situation-task-action-result story for each requirement in the map; an honest answer for each never-done requirement; questions that show research (§79.04).
- **Offer reading sheet and negotiation (§79.05, §79.07; form in `working-templates.md` §18):** run `python3 -I scripts/check_offer_pd.py --offer OFFER_FILE` to inventory base pay, variable pay, equity, clawbacks, severance, IP assignment, restrictive covenants, and dispute clauses; negotiate only after an offer, with an optimal, a target, and a minimum value for each economic point, and flag restrictive or ambiguous clauses for review with employment counsel.
- **Position-description (PD) scope audit (§79.07; form in `working-templates.md` §18):** when the applicant is asked to draft, review, or benchmark a role's formal position description (for example at offer, reclassification, or executive scoping), run `python3 -I scripts/check_offer_pd.py --pd-audit PD_FILE` to check enterprise scope, principal autonomy, greenfield build complexity, multi-unit governance, credential barriers, and tactical verb traps, keeping every statement grounded in real duties.
- **Rejections:** change the approach only when a pattern appears across several rejections (§79.06).

## R. Review mode

Read the version the applicant calls final and treat it as the applicant's confirmed text. **Run the tone pass first** (`references/tone-and-reframing.md`): run `scripts/check_language.py` on the file, then read every sentence about a former employer, a colleague, a system, or the end of a job. Report each tone finding with its reason in 1 line and a reframe that keeps every fact.

Report findings in the form in `working-templates.md` §6, numbered in 1 sequence so the applicant can answer "I agree with 2 through 8". Look for:

- **Tone (first):** criticism of a former employer, a team, or a system; judgements of people; sole credit or sweeping claims; blame or loose wording about the end of a job; intensifiers.
- **Facts:** figures that differ between the letter, the resume, and earlier versions; dates that disagree with the records; a duplicate bullet; the same fact stated twice in the letter; any confidential item from `--dossier`.
- **Risk:** absolute words ("all", "never", "always", "each", "first time in history") that a reader could dispute; adjectives with no fact behind them ("fast learner", "humble", "hard worker"); a personal or medical detail beyond what the reader needs.
- **Ambiguity:** an acronym that names something else (a local abbreviation that matches another institution); a quantifier with 2 readings ("redlined, then negotiated each"); 2 terms for 1 thing.
- **Grammar:** name the rule - a comma splice, a noun before a gerund that needs the possessive, a modifier that attaches to the wrong word.
- **Plain language:** a passive that hides the actor, a nominalization, legalese, a doublet, a hedge, a vague word with no number, a duty phrase in place of a result, a sentence above 30 words, an acronym never spelled out (`references/plain-language.md` §3).
- **Letter against resume:** run `scripts/check_consistency.py` on the pair; report each CONFLICT and CHECK (plain-language.md §5).
- **Format nitpicks:** run `scripts/check_format.py` on the Word files; report each FAIL and CHECK - a second typeface, mixed sentence spacing, mixed quotation marks, a stray space around a separator, a leftover tracked change, a file property, A4 paper, words Word marked as misspelled (plain-language.md §6). Also: an unclosed parenthesis, a missing space, a non-standard heading that a parser might not recognise.

Calibrate. Call a style point a style point, not an error. When the applicant disputes a finding, weigh the argument, concede what is right, keep only the part that survives, and drop it after that. Respect choices the applicant has made: a page count inside the house-rules limit is not a finding.

## D. Redline mode

1. Copy nothing over the original. Write an operations file and run:
   `python3 -I scripts/redline.py IN.docx OUT.docx ops.json --author "Claude"`
   Operations: `replace`, `delete`, `insert_after`, `delete_paragraph`, `insert_paragraph_after`. Quote the document exactly; the script stops and says why when a string is missing, repeated, or crosses a formatting change.
2. Redline only the findings the applicant accepted. A finding that needs a fact from the applicant gets no redline; ask for the fact.
3. **Tailoring by redline:** add only facts the records hold, and name the record for each addition. List the posting terms that you did not add because the applicant has not confirmed them; those are often the strongest keywords, and only the applicant can make them true.
4. Check the result: if the docx skill is available, run its validator with `--original` and `--author`; run `check_ats.py`; read the text as accepted (`pandoc --track-changes=accept`). Make an accepted copy of each redlined file and run the issue gate on the pair (section 7, steps 6 and 7), so that no redline adds a straight quotation mark to a curly document, a second sentence spacing, or a figure that the other document contradicts.
5. Report each item and its redline in the table in `working-templates.md` §7, with the validation result and the page count, then the Verify Accuracy checkpoint.
