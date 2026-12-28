# Phase 0.1 — Codex's one pass: code review and new checks (steps .5 and .6, 28-12-2026)

> **What this file is.** For 0.1 the author has joined Codex's two steps into one (Decisions Log, Decided 53): a review of the test
> code, and at most ten new checks. Below stands the report, word for word (only the link to its file was made to fit this folder);
> behind it the answers.
>
> **How it ran:** on a clean copy of commit 3b55063, with Outlook blocked, 28-12-2026, 08:32 to 08:47. Its four session logs (one, and
> three helpers of its own) all name `gpt-6.3-astra` at `ultra` (Decided 54). What it was asked: the plan of 0.1, Section 13, the note
> above the table; the known points it was told to leave aside: `Phase 0.1 points left open.md`.

---

# The report, word for word

## 1. Review findings

**Two blocking findings and six should-fix findings.** These are code-review findings. I did not attempt to reach real Outlook or start the practice window.

1. **[BLOCKING]** `tests/support/fence.py:348–349,407,439–445` — Reloading the fence empties the lookup table used by the Outlook import guard. A subsequent test that clears the cached Outlook modules can load real pywin32 on an office installation. Refuse reloading the fence before its state is reset, or preserve the installed guard and its lookup table.

2. **[BLOCKING]** `tests/manual/practice_window.py:245–250,308–314` — A directory junction redirecting the practice folder to an office folder makes **Start afresh next time** delete that folder’s contents. Reject redirected practice folders before using them and check again before deletion.

3. **[should-fix]** `tests/conftest.py:96,193` and `tests/support/fence.py:850` — An existing desktop `QApplication` is reused despite the offscreen setting. A test launched inside such a process can show windows and clear the real clipboard. Refuse any Qt application whose active platform is not `offscreen`.

4. **[should-fix]** `tests/support/dummy_office.py:322–338,402–407` — The office helpers accept paths outside the made-up office. An absolute filename passed to `write_files` can overwrite an existing client document. Check resolved destinations against the office root before opening or creating anything.

5. **[should-fix]** `tests/test_safety_net_fence.py:1897,2170–2172,2180–2188` — Several inner-run checks accept a box title alone. A traceback containing the offending source line can satisfy them even when the fence missed the box. Require a failed outcome and the fence’s complete diagnostic.

6. **[should-fix]** `tests/test_safety_net_tools.py:706–713` — The T7 check probes the Send guard after connection has already failed. Installing the guard after `initialize()` could still pass. Check both dispatch guards at entry to `initialize()` using the pretend Outlook.

7. **[should-fix]** `tests/test_safety_net_send_flow.py:883,895,944,1346,1458` — Several checks count created messages or treat any positive send count as one delivery. Displaying drafts instead of sending, or sending an item twice, can pass. Assert exact send and display counts for each intended delivery.

8. **[should-fix]** `tests/manual/practice_window.py:416` — If Outlook refuses the common notice but accepts the following client attachment, the practice list shows `…` indefinitely. Version 1.8.0 has already refused the email. Recognise an earlier failed regular attachment even when the last attachment succeeded.

## 2. New checks

Added [tests/test_breakit_0_1_client_mail.py](../tests/test_breakit_0_1_client_mail.py). **All eight passed**, including two consecutive runs of the finished file.

| Line | Behaviour recorded | Result |
|---:|---|---|
| 38 | Resume uses another window’s progress against its own clients, duplicating Bharat and missing others. G24, G145, G1. | Passed |
| 70 | The last refusal is counted but its row is lost when its progress save fails. Retry disappears after restart. G71, G75. | Passed |
| 103 | Retry takes the corrected same-named document from the new folder and sends only to the failed client. | Passed |
| 129 | A document replaced during sending reaches the wrong client without warning. | Passed |
| 176 | A damaged saved selection produces one visible tick and two identical sends. | Passed |
| 203 | Validate Emails approves unchecked CC, BCC and Universal BCC names that reach Outlook. G89. | Passed |
| 226 | Hide HTML after loading another profile sends the previous client’s private letter. G62. | Passed |
| 257 | Refresh Preview shows the old client under the new subject while sending uses the new list. G181. | Passed |

### Previously unlisted faults

- **NEW FAULT:** Replacing Bharat’s document with Asha’s bytes under the same filename after confirmation sends Asha’s document to both clients. The screen reports two successes. `core/outlook_sender.py:343–349`.
- **NEW FAULT:** A damaged or hand-edited session containing selected rows `[-1, 7]` sends Harsha’s email twice despite one visible tick. The app accepts a negative row number. `ui/components/recipient_list.py:404`, `ui/main_window.py:482–485`.

**Run qualification.** The ordinary pytest invocation encountered Windows temporary-folder permission errors. I used a temporary pytest helper confined to fresh temporary directories for verification, then removed it. Only the new eight-check file remains. Both supplied Outlook blockers are untouched.

## 3. Verdict

**Yes**, this sub-phase may go to the author’s sitting once the two blocking points are settled.

---

# The answers (steps .7 and .8, by the test writer)

By the test writer, on a copy of commit 3b55063 with Codex's file in it. Each finding was made to happen first, on the state as
found. The repairs stand in the files together. No file of the app was changed. Under which change each check is red stands in
`Phase 0.1 shown able to fail.md`.

## The eight findings

| Finding | In a few words | Made to happen | Ruling | What was done, and where |
|---|---|---|---|---|
| 1 | The fence loaded a second time forgets its look-alikes of pywin32 | Yes. After `importlib.reload()` Python would have taken `pythoncom` from the disk (in my copy the file that blocks it; in the second working copy the PC's own). Seen besides: a test could switch T7 on, and refused programs were noted where nobody looks. The test that did it was red, but by luck and in untrue words (`The app's own data folder has appeared`) | repaired | `tests/support/fence.py` refuses a second loading before anything is reset, so the fence stands on as it was. One more inner test in `tests/test_safety_net_fence.py`, just before the one that takes the look-alikes out; `test_look_alikes_come_back_when_they_are_taken_out` looks at both. No test of the suite reloads it. Taken out of `sys.modules` and imported once more it is a second fence that opens nothing, and the first one stands (tried) |
| 2 | "Start afresh next time" empties the folder behind a link | Yes, with made-up files in a test's own temporary folder: with a junction in the place of the practice folder both files behind it were deleted, and the start before had written 33 more among them. With a link in the place of `data` or `office` alone nothing is deleted (Python refuses that), but the files are written there | repaired | `refuse_a_link()` in `tests/manual/practice_window.py`: neither the practice folder nor the two in it may be a link, a symbolic one or a junction. Asked before anything is written, and once more before anything is deleted. The box names the link and says how to go on: give it another name. New check `test_practice_folder_that_is_only_a_link_is_left_alone[the whole folder, data, office]`. A link deeper inside is refused by the repair of finding 4, and emptying never follows one (both tried) |
| 3 | A Qt application that is there already is taken over, also one on the real screen | Yes, with the platform `minimal`: a program with an application of its own called pytest, the run was drawn by that platform and ended green | repaired | `pytest_configure()` in `tests/conftest.py` refuses such a run before a test file is loaded: one plain line, exit code 4. That covers the clipboard as well, because it is wiped only before a test. New check `test_run_that_would_not_be_drawn_off_screen_is_refused` |
| 4 | The office's helpers write outside the made-up office | Yes: `write_files()` wrote over a file elsewhere, by a whole path and by `..`; the lists and profiles go there too. No test does it | repaired | `_inside()` in `tests/support/dummy_office.py`: each of the five methods asks it for the path before it opens or makes anything. New check `test_made_up_office_writes_nowhere_else` |
| 5 | Checks of inner runs that look for the title of a box alone | Yes. With a guard that raises an error in the place of noting a box, four checks were green for nothing, because the title stood in a line of code: `test_unanswered_question_gets_no_…`, `test_what_is_left_for_the_end_…`, `test_the_very_end_of_a_test_…` and `test_t7_switch_…[on, off]`. With no worker able to start, the line about `Who waited?` was satisfied too, though not its whole check | repaired | All nine places of `tests/test_safety_net_fence.py` that took a title alone, in seven checks, now want the fence's whole words, by one small function, `nobody_answered()`. Four of the nine Codex did not name. **Corrected after the checker of step .7:** the failed outcome, which Codex asks for as well, does need a line of its own. With `pytest.skip()` in the place of `pytest.fail()` at `tests/conftest.py:780` the reason of the skip held the same words, and all 110 stayed green. One line in `test_the_very_end_of_a_test_is_watched_too` now wants that no inner test of that shared run ends as a skip; it holds for all that the four checks of this run read there. The same change at each of the four places where the fence reports, the whole file run each time: `:780` 1 red, `:827` 4, `:835` 16, `:873` 2 |
| 6 | The check of T7 looks at the guard only after the connection | Yes: with the guard set straight after `initialize()` all four variants of the two checks stayed green | repaired | `test_t7_says_in_plain_words_why_it_fails`: at the entry to `initialize()` it tries to send by both ways to Outlook; both must be refused |
| 7 | Five checks of the send flow count created emails, or any number of sends | In part. With every email only shown, four of the five stayed green; with every email shown and sent, all five. Sent twice, none passed: the pretend Outlook refuses the second `Send()` | repaired where it holds | `as_handed()` in `tests/test_safety_net_send_flow.py`, and what it is compared with, also hold how often an email was sent (once) and only shown (never). The same hole stood in `test_refresh_offers_a_new_mailbox`: one line there |
| 8 | The practice list shows `…` for ever when the notice is refused and the client's own file is taken | Yes: three such emails stood there with `…`, while the app said `Failed: … Not sent - could not attach: Office_Notice.pdf` | repaired | `what_came_of()` in `tests/manual/practice_window.py`: a file that was refused behind the letter ends the email, whatever came after it. A picture of the letter does not count, because the app sends without it. `test_practice_list_tells_what_came_of_each_email` has such an email now |

## The eight new checks

All eight are green on version 1.8.0 and show what it does today. None is dropped: no other check does the same already; the nearest one is named.

| Check | Its gaps, and what closes them | The nearest check | Ruling |
|---|---|---|---|
| `test_resume_uses_the_other_windows_progress_on_its_own_list` | G24, G145 and G1: right | `test_two_windows_on_one_data_folder_share_everything`: two windows, but one list | Stands. The marker of G24 gets the note `1.2 may cure it first`: with one record for each list these two windows no longer disturb each other. What is left of G24 then (one list in two windows) the other check holds |
| `test_last_refusal_is_counted_but_lost_when_its_own_save_fails` | G71 and G75: right | `test_today_g71_one_failed_save_passes_without_a_word`: there the lost save is that of an email that went out | Corrected: it reads `run_record()` in the place of the progress file (P30), so that 1.2 turns it red for its own reason and not because the file is another one |
| `test_retry_takes_the_corrected_file_even_when_its_name_is_unchanged` | None: sound, as C31 and Q24 want it | `test_letter_changed_after_start[before retry]`: another letter and notice, not another client folder | Stands as it is |
| `test_document_replaced_under_the_same_name_during_a_run` | None | `test_client_file_gone_since_the_read_holds_its_email_back` | **No new fault.** The app goes by the name of a file and never looks into it (C7). Tried: the same goes out, without a word, when the file is replaced before the folder is read, before the click on Start, or during the run. So the click has nothing to do with it: somebody has put the wrong document under the client's name. The other side of it is wanted: a corrected document still reaches those who are waiting. The description says what the check writes down; no marker |
| `test_negative_row_in_a_damaged_session_sends_the_last_clients_email_twice` | G82, not decided | `test_shorter_list_at_restore_keeps_ticks_nobody_can_see`: G82 at the other end of the list | **No new fault, but a known one by a way nobody had named.** G82 says it already: a restore passes the saved row numbers on unchecked (`ui/main_window.py:557-559`, `ui/components/recipient_list.py:397-405`). The app itself never writes a number below 0; it takes a file changed by hand. Marker G82, new description. A repair of G82 that looks only at the end of the list leaves this check green (tried), and so shows what it has forgotten |
| `test_all_valid_even_when_copies_go_to_unchecked_names` | G89, Change 7 (as widened by BH20): right | `test_validate_emails_button`: the To column alone | Stands as it is |
| `test_hiding_html_after_load_profile_sends_the_previous_clients_letter` | G62, not decided: right | None; G62 is HIGH and stood in 10.14 without a check | Stands as it is |
| `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` | G181, not decided, `1.1 may cure it first`: right (question 7 of 1.1: back to tab 1 after Load Profile) | None | Stands as it is |

So there is no G210 and no G211, and `faults.md` is empty. The words `# SPEC-SILENT` are gone from the two checks that are ruled.

## For the coder

- **What the documents must follow.** Plan: F4 and F15 (Section 7), 8.2, 8.5 and 10.11 each gain one sentence for findings 1 to 4.
  16.6, point 98: "The earlier checks of part A do so already" was not so (finding 5). 10.14: G62 (by a profile), G82 (by a number
  below 0), G89 and G181 have a check now. The entry of G82: "Sending is safe" does not hold for a number below 0; it belongs to
  the known faults "by a way nobody had named" (facts sheet, Section 9). Evidence file, part E: two older lines have changed, own 3
  and own 11 (named at the head of my new lines).
- **The lists of the later repairs** grow by nine entries: `not decided` four (G24, G62, G82, G181), 1.2 three (G1, G75, G145),
  1.3 one (G71), Change 7 one (G89).
- **For the plans of 1.1 and 1.2: one more question for the author, within the new one about G160** (what happens to a letter,
  files or ticks that somebody corrects while a run is going). A document saved again under its name during a run does go out to
  those who are still waiting, unlike a change made in the app, and nothing says so. Should that stay? (Recommended: yes; a
  corrected document then reaches everybody it still can.) If not, `test_document_replaced_under_the_same_name_during_a_run`
  changes with it. And by the recommended answer to question 15 of 1.2 such a document does not count as "a changed email", so the
  question before Resume will not mention it.

---

# The independent checker (step .7, 28-12-2026)

A fresh sub-agent rebuilt each of the eight scenarios from the finding's own words and ran it on the state before the cures and on
the one with them. None of the eight happens any more; every check that came with a cure was red against the old state.

| Finding | Verdict | What was left |
|---|---|---|
| 1, 3, 6, 7, 8 | cured | nothing that matters |
| 2 | cured | tried with junctions, five neighbours among them; this account may not make symbolic links, so that half was only read |
| 4 | cured | two names nobody uses, `""` and `"."` for a profile, still write one file beside the office |
| 5 | cured in part, then closed | when the fence only skipped a test in the place of failing it, the file stayed green. One line more in `test_the_very_end_of_a_test_is_watched_too` by the test writer: no inner test of that run may end as skipped. Now the planted change turns it red |

The other 783 checks in the files that were changed, or lean on them, passed on the new state.
