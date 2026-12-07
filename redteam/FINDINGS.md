# Red team, resume-and-cover-letter 0.8.1 to 0.9.0

Read on 2026-12-07 from the uploaded plugin, then retested in code. The first pass did not execute the suite. The second pass ran `python3 -m pytest` on Python 3.13.18 (Expat 2.11.0). This machine's Python 3.12.3 has Expat 2.6.1, and the checkers refuse a .docx on that interpreter. LibreOffice and Poppler were not installed, so page-count and PDF tests skipped or stayed NOT RUN. Those skips are not passes.

| ID | What was wrong | Fix | Test that fails if the fix is removed |
|---|---|---|---|
| F01 | `--pdf-confirmed` rewrote `[NOT RUN]` into `[CHECK]` and could make a checker that never started count as ran. | The flag is printed under Attestations. The NOT RUN stays. Exit 0 is impossible while it remains. | `test_gate_pdf_confirmed_by_hand_where_tools_are_missing`, `test_gate_waiver_flags_cannot_print_machine_checks_passed` |
| F02 | `--pages-confirmed` supplied the page count the limit was compared with. | The number is printed and not used. A missing render stays NOT RUN. | `test_page_count_not_run_blocks` |
| F03 | `--additions-confirmed` turned a new sentence or a new fact into a CHECK. | The finding stays FAIL. | `test_run2_gate_blocks_added_sentence`, `test_review051_gate_blocks_fact_added_inside_kept_sentence` |
| F04 | `--years-confirmed` turned an impossible year count into a CHECK. | The finding stays FAIL. | `test_review052_years_count_blocks_until_confirmed`, `test_review052_gate_passes_years_confirmed` |
| F05 | `--ai-policy-decided` cleared an AI-ban FAIL. | The ban stays FAIL. | `test_m1_ai_ban_blocks_until_applicant_decides`, `test_ai_policy_flag_does_not_clear_a_ban` |
| F06 | Instruction-like posting text was only a CHECK. | It is a FAIL. The report says a pattern is not a complete detector. | `test_m1_posting_checker_flags_injection_codeword_scam_aedt_and_knockouts` |
| F07 | A newline split the injection regex. | The checker joins whitespace and strips format characters before matching. | `test_split_line_injection_fails` |
| F08 | One or two words that existed only in the PDF were a CHECK. | One such word is a FAIL. | `test_one_pdf_only_word_fails` |
| F09 | A confidential phrase missed a hyphen or a zero-width character. | Matching folds compatibility characters, hyphens, and format characters. | `test_confidential_item_survives_hyphen_and_zero_width` |
| F10 | Some letter-versus-resume disagreements on a title, a date, or a number were CHECK. | A differing title, a date the resume does not hold, and a differing number are CONFLICT. Wording nits stay CHECK. A figure in a sentence that names the target employer stays CHECK on an external letter; `--internal` makes that figure the applicant's own and a disagreement stays CONFLICT. | `test_letter_resume_number_disagreement_is_a_conflict`, `test_external_letter_keeps_the_target_employers_figure` |
| F11 | `check_ats.py` said columns were the highest-frequency parse failure, with no source. | The sentence now cites Greenhouse's 2026-11-30 list and says that page does not rank causes. | `test_public_claims_do_not_overpromise` |
| F12 | A zip member named with `..` could be copied by `redline.py`. | `open_docx` refuses `..`, a backslash path, and an absolute path before any copy. | `test_zip_member_with_parent_path_is_refused` |
| F13 | The skill said it audited "$200k+ Segal/Sibson" positions. The script counted keywords and printed a dollar band. | The script prints a phrase count and says it is not a salary. The claim is gone from the skill and the manifests. | `test_m7_offer_and_pd_auditor`, `test_public_claims_do_not_overpromise` |
| F14 | `CHECKS PASSED` could be read as "the claims are true." | The success string is `VERDICT: MACHINE CHECKS PASSED`, and the same line says the machine did not trace claims and the files are not final. | `test_gate_waiver_flags_cannot_print_machine_checks_passed` |
| F15 | `redline.py` had no unit test. | A replacement is written as a tracked insertion. | `test_redline_records_a_tracked_replacement` |
| F16 | Eval graders are instructions to a model. | Two planted fixtures are also run through the scripts. The model graders remain intent notes. | `test_eval_posting_injection_is_a_script_failure`, `test_eval_mismatch_pair_blocks_in_the_gate` |

## Second pass

Looked for a new way to print `VERDICT: MACHINE CHECKS PASSED` without a real run.

- The five attestation flags are printed and do not change a level. A gate run with all five flags on a built resume still exits 1 on this machine, because the page count and the PDF read-back are NOT RUN without LibreOffice and Poppler.
- `check_ats.py` no longer treats a typed page count as a measurement.
- Opening a .docx that `open_docx` refuses prints `[NOT RUN]`, which the gate blocks.
- Exit 0 is still possible when every required checker runs and finds nothing. That path needs LibreOffice and Poppler, which were absent here, so `test_gate_passes_clean_pair` skipped. The skip is not a pass.
- The gate still does not compare a claim with the applicant's records. Both documents can repeat a false claim and the machine can pass. The verdict line says so. That limit is not a new hole. It is the boundary the report already states.

No blocker remains in the code that was changed. The unpublished repository is a separate problem: this run cannot create `https://github.com/CatCorner22/resume-and-cover-letter`.
