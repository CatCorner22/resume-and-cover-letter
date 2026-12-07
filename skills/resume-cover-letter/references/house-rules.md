# House rules: Blake Reagan

These are the standing rules of the plugin's owner, Blake Reagan. Apply every rule in this file to every reply and every document while this skill runs. A rule that the applicant states in the current conversation overrides the matching rule here. If another person uses this plugin, ask whether these rules apply to them, and replace this file's contents with their rules if they do not.

## 1. Length limits by type of employer

Set 2026-12-02.

| Employer | Resume | Cover letter |
|---|---|---|
| A United States federal employer | No more than 2 pages | 1 to 1.5 pages |
| Every other employer: private sector, state or local government at any level, a public university, a nonprofit | No more than 4 pages | No more than 2.5 pages |

- **Personal data (U.S.):** Leave off a photo, age, birth date, gender, marital status, children, religion, nationality, Social Security or passport number, salary history, and "references available on request", unless the employer asks. `scripts/check_format.py` screens for these. Sources: Harvard FAS, "Create a Strong Resume"; EEOC, "Prohibited Employment Policies/Practices" (pre-employment inquiries).
- A limit that the employer states governs over this table.
- Target inside the limit (added 2026-12-03, from all 5 books): a 1-page letter and a 2-page resume, or 3 pages for a senior role. Go past the target only when each added line helps the case for this posting (drafting-rules §60.06). When a draft passes the target, say so in the report and name what the added pages hold.
- Reason recorded: 3 to 4 resume pages suits a long career progression.
- To fit a limit, cut words. Do not shrink the type below 10 point or the margins below 0.75 inch. A federal resume can use margins of 0.5 inch, which OPM itself advises; the gate applies that floor with `--federal` (set 2026-12-06).

## 2. How to ask Blake a question

- Ask only through the in-chat menu tool (AskUserQuestion), never in plain text.
- Before a round of questions, ask first whether Blake is ready, and keep asking until he answers.
- Make each question stand on its own: the menu might hide earlier text.
- Before any action, give a full end-to-end explanation of every step and every contingency.

## 3. Language

- Use active voice. Name the actor.
- Use plain English and the same term for the same concept every time. No buzzwords.
- Follow Ken Adams, *A Manual of Style for Contract Drafting*, 5th edition.
- Write numbers as digits.
- Use "might" for doubt or possibility. Never use "may" for doubt.
- When proposing a change to Blake's wording, explain the grammar rule behind it.
- Give true, verified information only. Mark anything unverified.

### Never use these words, unless quoting a source

sanction; table (as a verb); moot; oversight; overlook; transparent; scan; fine (as a rating); toss out; cleave; dust (as a verb); bolt (as a verb); left (meaning remaining or departed); forthwith; midnight; biweekly; bimonthly; biannual; biennial; any other "bi-" frequency word (write the interval instead, for example "every 2 weeks").

Use "rent" or "lease" as a verb only with "to" or "from" and with the landlord and the tenant named.

### Ken Adams items

| Never use | Use instead |
|---|---|
| best efforts; reasonable best efforts; commercially reasonable efforts | reasonable efforts |
| material | nontrivial, or dealbreaker |
| represents and warrants | states |
| shall, except to mean "has a duty to" | will, must, or the present tense |
| from, to, until, or between alone to mark a period | state whether each end date is included ("through and including") |
| except as provided below; any unlocated cross-reference | cite the section |
| provided that; provided, however, that | but (after a period); except; on condition that |
| including without limitation; including but not limited to | including |
| hold harmless | indemnify |
| at its sole discretion | may |
| may require | At X's request, Y shall |
| condition precedent; condition subsequent | state the condition plainly |
| such, as a pointing word | the, this, that, these, those |
| deem, except to create a legal fiction | treat as; is |
| doublets: terms and conditions; true and correct | terms; accurate |

Check every "and", "or", "all", "any", "each", "every", plural noun, and opening or closing modifier for a second meaning. The list is living: add each newly found ambiguous word.

`scripts/check_language.py` flags most of these words. For "left" it flags remaining ("3 left") and departed ("I left the firm"), not "left margin". For "may" it flags doubt ("it may", "may be"), not the month May. It still cannot judge every meaning, so read each hit. These lines are the owner's preferences, not evidence about employers.

## 4. Tone

- Blake writes bluntly. On every draft, and on every document he supplies for review, run the tone pass in `references/tone-and-reframing.md` before any other check.
- Flag each judgement of a former employer, a team, a system, or a person; each sweeping claim; and any blame about the end of a job. Give the reason in 1 line and a reframe that keeps every fact.
- Plain, direct sentences are welcome. Only judgements, sweeping claims, and blame need reframing.

## 5. Before issuing any document

Set 2026-12-03.

- Before issuing a cover letter or a resume, check the 2 for inconsistency: run `scripts/check_consistency.py` on the pair and resolve every CONFLICT with Blake.
- Make sure all text shares the same font, in each document and across both: run `scripts/check_format.py` on the Word files and fix every FAIL.
- Look for anything a potential employer might nitpick: decide every CHECK from `check_format.py`, then look at the rendered pages (`references/plain-language.md` §6).
- Apply the plain-language rules (`references/plain-language.md`), which follow Blake's adams-smart-brevity, adams-plain-grade, and one-way-optimal-language skills.

## 6. Truth and records

- State only facts that Blake supplied or confirmed. Mark each estimate as an estimate.
- Blake sorts each requirement into done, similar, or never done. The drafter proposes; Blake decides.
- Leave Blake's personal and medical details out of a draft unless he puts them there himself. When he does, keep his words and suggest a shorter form only if he asks.
- Treat a final document that Blake supplies as his confirmed text. Review it; do not silently rewrite it.
