# Plain language, letter-to-resume agreement, and the nitpick audit

This file holds 3 sets of rules that apply to every cover letter, resume, and companion message:

- §1 to §4: plain-language rules for each document and each sentence, and the readability screen.
- §5: the comparison of the letter with the resume.
- §6: the audit of format details that an employer might pick at.

§7 gives the report form. `scripts/check_language.py` flags most §3 problems, `scripts/check_consistency.py` runs §5, and `scripts/check_format.py` runs §6. Each script flags; a person decides. Read every hit. In this file, §1 to §8 cite this file's own sections; a § number with 2 parts (for example §40.11) cites `references/drafting-rules.md`.

Contents: §1 Why these rules apply · §2 Document rules · §3 Sentence rules · §4 Readability screen · §5 The letter and the resume must agree · §6 The nitpick audit · §7 Report · §8 Sources and grades

## 1. Why these rules apply

- **A letter and a resume are one-way text.** The reader cannot ask what a sentence means. A reader who must guess either guesses against the applicant or moves to the next applicant. Rules built for one-way text fit them (one-way-optimal-language).
- **The reader is a professional reading fast.** So the professional register applies: Ken Adams's rules for each sentence and Smart Brevity's order for each document (adams-smart-brevity). The 5th-grade target of adams-plain-grade does not apply to a hiring manager; its measures serve here only as a screen (§4).
- **Clarity is evidence.** A letter that reads cleanly shows the attention to detail that a letter cannot prove by assertion (drafting-rules §40.10).

## 2. Document rules (Smart Brevity)

| Rule | What to do | Where else |
|---|---|---|
| D1 Point first | The letter's first 2 sentences name the role and the value. The resume's top third carries the case. | drafting-rules §30.03, §60.01 |
| D2 Why it matters next | The sentence after the point ties it to the employer's problem. | §20.02 |
| D3 One idea per paragraph | 5 sentences or fewer in each letter paragraph. | §30.02 |
| D4 Built for a fast read | Short paragraphs; bullets in the resume; bold only for the name, headings, and job titles. No bold, italics, underlining, or capitals for emphasis inside a sentence. | MSCD 3.27 to 3.33, 1.64, 16.29 (via one-way-optimal-language) |
| D5 Stop when the point is made | No summary close. Cut each sentence that is not new, needed, or actionable. | §30.07 |
| D6 One fact, one form | State each fact once in each document. Where the letter and the resume both state a fact, use the same words and the same figure (§5). | MSCD 1.56 (via one-way-optimal-language R30) |

## 3. Sentence rules (Adams and one-way text)

| Rule | Test | Fix | Basis |
|---|---|---|---|
| S1 Active voice; name the actor | A form of "be" or "get" plus a past participle: "was promoted", "were reduced", "has been cut". | Name the actor and make it the subject: "I cut the backlog"; "The Board promoted me to Director" or "Earned promotion to Director". A resume bullet that starts with a past-tense verb ("Cut the backlog by 40%") is an active clause with the subject "I" understood; it is not a passive. A state ("I am licensed in Tennessee") is not an action and can stay. | MSCD 3.14 to 3.15 (via one-way-optimal-language R2) |
| S2 Subject next to its verb | A definition, list, or qualifier between the subject and its verb; a gap of more than about 8 words. | Give the insert its own sentence. | one-way-optimal-language S1 (moderate research evidence) |
| S3 One idea per sentence | A letter sentence above 30 words; a resume bullet above 2 lines. | Split it. Aim for 20 words or fewer in a letter sentence. | House (no study supports a specific cap) |
| S4 One term for one thing | 2 names for 1 employer, system, office, or title ("UT", "the University", "University of Tennessee"); 1 word for 2 things. | Pick 1 form and use it in both documents. Spell out an acronym at its first use in each document, because a reader might read only 1 of them. | MSCD 1.57 to 1.60 (via one-way-optimal-language R4) |
| S5 Common words | A word from the first column of the swap table (§3.1). | Use the plain word. | Word frequency and length drive reading time (one-way-optimal-language S6, strong research evidence) |
| S6 No legalese or archaisms | "herein", "pursuant to", "aforementioned", "enclosed please find", "per your request". | The plain form in §3.1. | Adams (adams-smart-brevity §2) |
| S7 No doublets or triplets | "each and every", "any and all", "first and foremost", "full and complete". | Keep 1 word. | Adams |
| S8 Verbs, not nominalizations | "made a decision", "conducted an analysis", "provided assistance", "the implementation of". | "decided", "analyzed", "helped", "implemented". | MSCD 17.7 to 17.10 (via one-way-optimal-language) |
| S9 No fake subjects | "There are", "It is important that", "It should be noted". | Name the real subject and give it the verb. | one-way-optimal-language (same family as the passive) |
| S10 Results, not duties | "responsible for", "duties included", "tasked with", "involved in", "helped with", "exposure to". | State what the applicant did and what changed (drafting-rules §60.03). | House |
| S11 No hedges or filler | "I believe", "I feel", "I think", "just", "actually", "quite". | Cut it; let the fact carry the claim. | Smart Brevity: cut what is not needed |
| S12 A number or a name for each vague word | "various", "numerous", "several", "significant", "a number of", "etc." | Give the count, the figure, or the names (drafting-rules §10.03). | one-way-optimal-language vagueness method |
| S13 One reading only | "and/or"; a slash between words; a pronoun that could point 2 ways; "such" as a pointing word; "only" in the wrong place; "respectively". | "X or Y or both"; "or", "and", or "or both"; repeat the noun; "the" or "that"; put "only" directly before the words it limits; 1 sentence per pair. | MSCD 11.90 to 11.100, 13.927 to 13.928, 7.16 to 7.22, 13.649 to 13.652, 13.739 to 13.748 (via one-way-optimal-language R7, R9, R16, R21, R28) |
| S14 Possibility | "may" for doubt or possibility. | "might". | MSCD 3.231; house rules |
| S15 Time | In prose, "from", "to", "until", or "between" alone for a period. | State whether each end is included: "2015 through 2026". On a resume date line, a range in the form "May 2022 – September 2026" is the convention and reads as including both months; use 1 separator throughout (§6). | MSCD 10.22 to 10.38 (via one-way-optimal-language R13) and house rules; House for the resume date line |
| S16 Numbers | A number in words; a figure with no unit; "approximately". | Digits (house rules); a unit for each figure; "about" for an estimate; 1 form for percentages, "%" or "percent". | MSCD 14.1 to 14.21 (via one-way-optimal-language R14); house rules |
| S17 Commas | A long opener with no comma; a meaning that turns on a comma; "which" with no comma for a clause that narrows. | A comma after an introductory clause; build the sentence so its meaning survives without the comma; "that", with no comma, for a clause that narrows the noun. Use the serial comma in both documents or in neither. | MSCD 12.33 to 12.87 (via one-way-optimal-language S2, R11) |
| S18 Contractions | "I'm", "don't", "I've". | For a legal, government, or higher-education employer, write the full form. In every case, use 1 style in both documents. | MSCD 17.37 for contracts; House for letters |

### 3.1 Swap table

| Instead of | Write |
|---|---|
| utilize; utilization | use |
| commence | start |
| endeavor | try |
| prior to | before |
| subsequent to | after |
| in order to; in an effort to; for the purpose of | to |
| in the event that | if |
| due to the fact that; owing to the fact that | because |
| despite the fact that | although |
| approximately | about |
| assist; assistance | help |
| sufficient | enough |
| regarding; with regard to; with respect to | about |
| at this point in time; at the present time | now |
| a number of | the count |
| is able to; has the ability to | can |
| whether or not (when "or not" adds nothing) | whether |
| successfully completed | completed |
| end result; past experience; future plans | result; experience; plans |
| on a daily basis; on a regular basis | every day; the interval |
| enclosed please find; attached please find | I have attached |
| per your request; as per | as you asked; under |
| at your earliest convenience | a named time, or cut it |
| please do not hesitate to | please |

If a swap would change the meaning, keep the precise word and explain it in plain words right after.

## 4. Readability screen

`scripts/check_language.py` reports, for each document: words, sentences, average words per sentence, the share of sentences above 25 words, Flesch Reading Ease, and Flesch-Kincaid grade.

- **House screen for a professional reader:** an average of 20 words or fewer per sentence, no letter sentence above 30 words, and a Flesch-Kincaid grade of 12 or lower. These numbers are a house choice, not a research finding.
- **A score is a screen, not a goal.** Never lengthen or chop a sentence to move a score; meaning wins (adams-plain-grade §1). The formulas count only sentence length and syllables; they cannot see ambiguity or a dropped qualifier.
- **Bullets count as sentences.** The checker scores each paragraph separately, so a resume bullet with no period still counts as 1 sentence (adams-plain-grade §3 explains why an unpunctuated list otherwise breaks a score).
- **Read the letter aloud.** The read-aloud test outranks the score.
- Formulas (adams-plain-grade §3): Reading Ease = 206.835 − 1.015 × (words per sentence) − 84.6 × (syllables per word). Grade = 0.39 × (words per sentence) + 11.8 × (syllables per word) − 15.59. The checker counts syllables by vowel groups, so 2 counters can disagree by several points.

## 5. The letter and the resume must agree

Before either document goes to the applicant or to an employer, run `scripts/check_consistency.py LETTER RESUME [--employer NAME] [--title "ROLE TITLE"]` (drafting-rules §60.08, §75.06). It reports:

| Level | What it finds |
|---|---|
| CONFLICT | The same contact detail with 2 values: email address, telephone number, LinkedIn link. A figure and its unit that the 2 documents state differently ("13 staff" in the letter, "12 staff" in the resume; "20 years" and "18 years"). |
| CHECK | A name written 2 ways ("Ernst & Young" and "Ernst and Young"; "PeopleSoft" and "Peoplesoft"). A title in the letter that the resume words differently, or does not hold. A figure, a year, or a month and year in the letter that the resume does not hold. A credential that only the letter names. The applicant's name written differently in the 2 documents. |
| INFO | Names that appear only in the letter (the target employer and the addressee belong there). A contact detail that 1 document omits (correct when a recruiter told the applicant to remove it). |

Then read both documents side by side for what the script cannot see:

- the same achievement told with verbs of different size ("led" in the letter, "supported" in the resume) (drafting-rules §40.05);
- a role's dates, the date of departure, and the reason a job ended;
- tense: a role the resume shows as ended must not read as current in the letter, and the reverse;
- the order of emphasis: the letter's lead example (§30.05) appears in the resume's top third.

## 6. The nitpick audit

Before issuing any Word file, run `scripts/check_format.py LETTER.docx RESUME.docx [--name "Applicant Name"] [--employer NAME]`. It checks each file and then compares the files with each other.

| Item | What the audit wants | Level when it fails |
|---|---|---|
| Typeface | Every run of text in each document uses 1 typeface, and both documents use the same typeface. | FAIL |
| Size | Body text in 1 size; the name and headings may be larger; nothing below 10 point; the same body size in both documents. | FAIL below 10 point; CHECK otherwise |
| Color and emphasis | Black or automatic text; no highlight, strikethrough, or hidden text; underlining only on a link. | FAIL for highlight, strikethrough, hidden text; CHECK otherwise |
| Leftovers | No tracked changes, format changes, or comments; no placeholder, for example "[figure]", "TBD", "XXX", or "Lorem ipsum". | FAIL |
| File properties | The author is the applicant; the title, subject, keywords, company, and description name no other employer and no tool. | CHECK |
| Page | US Letter paper for a United States employer; margins of 0.75 inch or more (0.5 inch or more for a federal resume); the same page size and margins in both documents. | CHECK |
| Last page | More than a few lines on the last page of a document longer than 1 page. | CHECK |
| Spaces | No double space between words; 1 sentence-spacing style (1 space or 2 spaces after a sentence, never a mix), the same in both documents; no space before a comma or a period; a space after each comma. | FAIL for a double space between words; CHECK otherwise |
| Repeated words | No "the the". | FAIL |
| Quotation marks and apostrophes | All curly or all straight, in both documents. | CHECK |
| Dashes | An en dash for a range, an em dash for a break, a hyphen only inside a word; no spaced hyphen used as a dash; 1 range style ("2015 – 2020" or "2015–2020"). | CHECK |
| Dates | 1 month style (full names, or 1 abbreviation style); no comma between a month and a year; 1 word for a current role ("Present"). | CHECK |
| Places | State names all spelled out or all 2-letter codes. | CHECK |
| Numbers | Digits (house rules); "%" or "percent", not both; 1 telephone format. | CHECK |
| Bullets | 1 bullet character; 1 indent; end punctuation on every bullet or on none. | CHECK |
| Headings | 1 case style for section headings (all capitals or title case). | CHECK |
| Alignment | Ragged right; no justified paragraph. | CHECK |
| Empty lines | No run of 2 or more empty paragraphs. | CHECK |
| Links | The visible email address or web address matches the link's target. | FAIL |
| Employer name | The target employer's name in 1 spelling and 1 capitalization (with `--employer`). | CHECK |
| Spelling | Words that the dictionary does not know, when a dictionary is installed (proper nouns and acronyms excluded). | CHECK |

Then look by eye at what the script cannot judge:

- the rendered page 1 of each document and the last page (alignment, spacing, a heading stranded at the foot of a page);
- the addressee's name and title against the posting or the employer's website, letter for letter;
- the signature name against the name at the top of each document;
- the date on the letter;
- each file name (drafting-rules §70.03).

The audit reads the fonts that the file names. It cannot know which fonts the reader's computer has; a system font (Calibri, Arial, Georgia) avoids substitution.

## 7. Report

Report every finding in 1 numbered sequence (`working-templates.md` §6) so the applicant can answer "I agree with 2 through 8". Group the findings in this order: tone; conflicts between the documents; plain language; format nitpicks. For each language change, name the rule and explain the grammar behind it. State which checks ran, which could not run, and why (for example, no dictionary or no LibreOffice).

Paste the "Checks" list and the verdict that `scripts/gate.py` prints. Fill in every line of its "Done by hand" list with 1 of: ran, partly ran, tried and failed, not tried. Never write that a check or a search found nothing when it was not tried. While the verdict is NOT READY, do not call a file final, checked, or ready to submit.

## 8. Sources and grades

- **MSCD:** Kenneth A. Adams, *A Manual of Style for Contract Drafting*, 5th edition (2023). Paragraph numbers in this file come from the owner's one-way-optimal-language skill, which cites them; this file did not check MSCD itself. Grade: *Adams*.
- **adams-smart-brevity**, version 1.5.2: Adams sentence rules and Smart Brevity document order for professional readers.
- **adams-plain-grade**, version 1.6.2: readability formulas, the read-aloud test, the swap table.
- **one-way-optimal-language** (last checked 9 November 2026): rules for text whose writer cannot answer the reader's questions; rubric R1 to R30; sentence-structure research.
- **House:** a choice of this plugin, labelled where it applies.

The 3 skills are the owner's account skills. Where they adapt MSCD from contracts to other text, this file follows their adaptation and says so.
