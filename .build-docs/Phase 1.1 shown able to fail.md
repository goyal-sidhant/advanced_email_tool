# Phase 1.1 — Shown able to fail

> **What this file is.** A check that cannot fail protects nothing. So every check of sub-phase 1.1 is to be seen twice: green on
> the finished code, and red once one small fault has been planted in it. This file names for each new or changed check its rule and
> the fault to plant, and it says what became of the older checks (plan of 1.1, Sections 10 and 11).
>
> **Where it stands (02-01-2027, step .8).** The code is written, and every fault named here has been planted in throwaway copies of it, one at a
> time: 230 up to step .4 (72, 52 and 98 by three helpers of the coder, 8 by the test writer for dispute D1), and 36 at step .8, by the test writer, for the checks
> that were written or changed there and for four of Codex's (Section 7). Each turned its check red for the reason of its rule; the
> last column of Sections 1 and 3 says which variants. What a fault could not touch is named there too. Section 6 is older: it shows what the coverage pass of step .2 had
> tried beside a rough 1.1 of its own. The lists of the faults and their results lie outside git (`C:\Apps-dev\_claude-scratch\planted`, those of
> step .8 in `t11_settle_faults` beside it) until 1.1 is closed.
>
> **For the author:** nothing here needs an answer from you.

**How to read the tables.** *Rule* is what the check names first in its own description: a contract (C), a question (Q), a technical
choice (P) or a section of the plan; in brackets the known fault (G) that it closes. *The break* is the fault to plant: the words of
the plan's Section 10 where the check stands there; "separately" means another copy. "(own)" behind a name: the plan does not name
this check. *Variants*: how many there are; "—" is none.

---

## 1. The new checks: 89 in five files, 287 with their variants


### `tests/test_send_texts.py`: the words (plan, Section 10.2)

11 checks, 47 with their variants.

| Check | Variants | Rule | The break | Seen red at step .3 |
|---|---|---|---|---|
| `test_question_before_resume` | 10 | C4 extended, 7.1 no. 1 and 2 | Leave the "Attention" out; separately, name all addresses | yes: 4 of 6, 1 of 2, 2 of 3 and 1 of 3 ticked (in the other six everybody is ticked); 6 clients, start not known, 4 of 6 ticked (the other seven name two clients at most) |
| `test_question_before_retry` | 5 | C4 extended, 7.1 no. 3 | Leave the "Attention" out; separately, name all addresses | yes: 1 of 2 and 2 of 5 ticked (in the other three everybody is ticked); 5 clients (the other four name two at most) |
| `test_question_before_a_preview_run` | 6 | C16, 7.1 no. 4 and 5 (Q37) | Leave the sentence about emails sent by hand out | yes: all 6 |
| `test_messages_word_for_word` | — | Section 7, 8.2 | Change one word | yes (one other word in each of the 19 texts, one at a time). At step .8 `RUN_CANNOT_BE_READ` has taken the place of no. 17: yes |
| `test_words_during_a_run` | 6 | Q26, Q27, Q32, C16 | Say "going out" in Preview mode | yes: the 3 in Preview mode (in a real run these words are right) |
| `test_words_about_failed_clients` | 3 | Q34, 7.1 no. 14 | Name all addresses | yes: 5 clients (one or two are all named anyway) |
| `test_words_of_a_preview_run` | 5 | C16, 7.1 no. 15 and 16 | Say "sent" | yes: all 5 (the end of the run); all 5 (the line of an email) |
| `test_start_is_written_as_people_do` | 4 | 8.2, Section 9 | Let the error through | yes: none, empty, damaged (as saved: that moment can be read) |
| `test_addresses_are_named_client_by_client` (own) | 3 | 8.2 | Name four addresses; separately, count addresses in the place of clients | yes: four (the others have three clients at most); counted by addresses, one fault each: four, three (nobody: there is nothing to count) |
| `test_closing_waits_thirty_seconds` (own) | — | 8.1, Q32 | Another number in `config.py` | yes |
| `test_stopped_preview_run_names_its_button` (own) | 3 | C16, 7.1 no. 17, 7.2 | Name Start Sending whatever the button was; separately, another name for Resume Previous, and for Retry; separately, one other word in the text | yes, at step .8: resume, retry (after Start that name is right); resume; retry; all 3 |

### `tests/test_client_folder_reading.py`: one reading of a client folder counts as a whole (Section 10.3)

14 checks, 30 with their variants.

| Check | Variants | Rule | The break | Seen red at step .3 |
|---|---|---|---|---|
| `test_reading_changes_nothing_until_it_is_taken_over` | — | P52, 8.3, C7 | Fill `file_index` while reading | yes |
| `test_take_over_forgets_every_answer` | — | P52, C7 (G14, G50) | Keep `matches` | yes |
| `test_given_up_reading_stops_at_its_next_file` | — | P52 | Never ask it | yes |
| `test_error_in_the_middle_keeps_what_was_found` | — | 8.3, as today (G69) | Drop what was found until the error | yes |
| `test_counts_go_with_their_folder` | — | 8.3 (G50) | Leave `total_files` and `total_size` as they are in `set_directory()` | yes |
| `test_scan_without_a_folder_changes_nothing` | — | 8.3, as today (G64) | Read the last folder | yes |
| `test_look_during_a_rescan_finds_the_files` | 2 | P52, C7 (G14) | Empty the list at the start | yes: both (the list and the remembered answers emptied at the start, as in G14) |
| `test_file_added_before_a_rescan_counts_after_it` | — | P52, R24 | Do not take over | yes |
| `test_profile_after_an_earlier_folder_gives_everybody_their_files` | 2 | P52, C7 (G50) | Leave `total_files` | yes: both, by their last line (the red line comes too early; nobody loses a file, because take_over() forgets the answers too) |
| `test_folder_chosen_during_a_reading_is_read` | 8 | P52, 8.4, C7 (G63) | Return while a reading goes; separately, give the reading up when a folder cannot be opened, after Browse… and for a profile | yes: another folder, the same folder, by a profile, twice another one, Rescan (another folder after New Session cannot notice it: New Session gives the reading up itself); given up for good after Browse: one that cannot be opened; given up for good for a profile: a profile's that cannot be opened |
| `test_new_session_during_a_reading_leaves_no_file` | — | P52, 8.4 (G64) | Take the reading over | yes (the given-up reading taken over all the same); yes (New Session does not give it up) |
| `test_numbers_follow_the_reading` | 4 | P58, C31 (G65, G48, G181) | Do not join `reading_ended` | yes: all 4 (the folder's reading_ended not joined: send tab-folder, preview tab-folder; the list's: send tab-list, preview tab-list) |
| `test_moment_between_a_thread_and_its_result` | 4 | P61, C31, 8.4, 8.7 | Ask whether the thread runs, in the place of the app's own note; separately, do not wait for it | yes: all 4, each at its own place; not waited for: folder-another request, list-another request (at a click on Start no thread is replaced) |
| `test_scan_error_ends_the_waiting` | 2 | 8.4, 8.7, C31 | Leave the flag set; separately, do not tell `reading_ended` after an error, of the folder and of the list | yes: both (the flag left set, each in its own tab); both (reading_ended not told, each in its own tab) |

### `tests/test_safe_buttons.py`: questions, what is sent, the saved session, Preview mode (Section 10.4)

30 checks, 104 with their variants.

| Check | Variants | Rule | The break | Seen red at step .3 |
|---|---|---|---|---|
| `test_question_before_resume_and_retry` | 4 | C4 (extended), Change 1 (a) | Do not ask; separately, give the number of all emails | yes: all 4; yes: all 4 |
| `test_no_changes_nothing` | 6 | C4 (extended), point 178 | Open the record before the question; separately, save the session before it | yes: start-send, retry-send (Resume writes nothing when it opens its record, a Preview run opens none); yes: all 6 |
| `test_question_comes_every_time` | — | C4 (extended) | Ask once | yes |
| `test_question_says_who_is_not_ticked` | 6 | C4 (extended), Q23 | Count different addresses; separately, count every address | yes: both with two clients on one address; yes: both with one client on two addresses (an address each cannot notice either: there clients and addresses are equally many) |
| `test_retry_with_nobody_ticked_keeps_its_button` | — | P56 | Hide the button | yes |
| `test_retry_counts_those_who_failed_before_a_resume` (own) | — | 8.6, Q34 | At the click on Resume forget the clients whose email had failed before | yes |
| `test_retry_stays_when_nobody_fails_in_the_resume` (own; dispute D1) | 2 | 8.6, BH1, Q34 | When nobody fails in the Resume, forget those who failed before it, as version 1.8.0 did; separately, after a restart do not take them from the record; separately, name only those of the last go before another list; separately, let the click on Retry reach only those of the last go | yes, at step .4: each of the four |
| `test_run_that_has_gone_on_elsewhere_is_not_continued` (own) | — | P68, C3 | Go on as long as somebody is waiting; separately, do not ask at all who is waiting now | yes, at step .8: both |
| `test_start_asks_as_before` | — | C4, Section 7.2 | Another word | yes |
| `test_buttons_send_what_is_on_the_screen` | 16 | C31, Q25 (G48) | Use the emails of the last opening | yes: all 16 |
| `test_click_keeps_its_emails_while_its_question_stands_open` (own) | 4 | C31, Section 8.6 | After the Yes read the emails of the tab once more | yes: all 4 |
| `test_pointer_is_busy_while_the_emails_are_put_together` (own) | 2 | P53 | Never set the pointer; separately, never put it back | yes: both; yes: both |
| `test_universal_bcc_as_it_stands_at_the_click` | 9 | C18, Q31 (G4, G61) | Read the box only when the letter changes | yes: all 9 |
| `test_golden_emails_through_resume_and_retry` | — | C3, C31, point 160 | Build Resume's emails without CC and BCC | yes |
| `test_golden_emails_in_preview_mode` | — | C16, R35, point 161 | Display without the files | yes |
| `test_delay_holds_for_resume_and_retry` | — | R30, point 199 | Launch Retry with 0 | yes |
| `test_mailbox_stays_through_a_run` | 2 | R36, point 200 | Select the first one in `set_emails()` | yes: both |
| `test_session_is_saved_first_and_last` | 7 | C33, Change 1 (k) (G70) | Save between the record and the worker; separately, after the worker; separately, not at the end. New at step .8: at the end save the session of the click once more (Codex's review, 8); separately, do not save after a Cancel, after a stop by three failures, after an error of the worker; separately, save a correction during the run; separately, save only behind the box | yes, planted again at step .8: all but preview, each button at its own place (a Preview run opens no record, so it has no such moment); all 7; all 7. New: all 7; cancelled, stopped, worker error, each by its own fault; all 7; all but cancelled (no box comes there) |
| `test_session_that_cannot_be_saved_at_the_end_harms_nothing` | — | P55 | Show a box, or keep the buttons grey | yes: a box; yes: grey buttons |
| `test_saved_session_is_not_touched_during_a_run` | 2 | C33, P60 | Save the session there, at File › Save Session, and separately at the forced end | yes: save session; yes: closed anyway (each fault touches only its own variant) |
| `test_run_does_not_start_when_the_session_cannot_be_saved` | 4 | C33, Q33 | Go on when the save has failed | yes: all 4 |
| `test_crash_brings_back_what_was_being_sent` | — | C33, Change 1 (k) (G70) | Do not save at the start | yes |
| `test_automatic_save_goes_on_after_a_run` | — | R39, C33, point 189 | Leave it paused | yes |
| `test_preview_run_leaves_every_record_alone` | 16 | C16, Change 1 (c) (G3, G145, G146), 8.6 | Record it; separately, do not bring the buttons back; separately, not after an error of the worker | yes, planted again at step .8: all 16; the 8 with waiting or failed (in the others no button stood there before, so none can be missing). New: waiting and failed, each with broken off |
| `test_two_locks_keep_a_preview_run_out_of_the_record` (own) | — | C16, 8.6 | Go on noting after an error of the worker; separately, let the worker of a Preview run note; separately, let the end of a Preview run close the record | yes; yes; yes |
| `test_preview_run_by_resume_or_retry_changes_nothing` | 2 | C16 (G3) | Close the record | yes: both |
| `test_preview_run_never_says_sent` | 5 | C16, Change 1 (l) (G73), 7.2 | One of today's words. New at step .8: another sign in front of an opened email, of the line after Cancel, of the line of 17; separately, when the worker breaks off: leave the error, or the sentence below it, out of the box; `Error occurred` in the status line; the last line of a real run, or one without the sign of its failures | yes, planted again at step .8: all 5. New: all 5; cancelled; stopped; broken off, each of the five times |
| `test_preview_then_a_real_run` | — | C16 (G73) | Take the run for a Preview one still; separately, let `is_preview_run()` follow the tick | yes; yes |
| `test_log_line_of_a_preview_batch` | 2 | C16, Section 7.2 (G73) | Today's words | yes: both |
| `test_progress_list_at_the_end_of_a_preview_run` | 2 | C16, Section 8.5 | Today's words | yes: both |

### `tests/test_one_thing_at_a_time.py`: one thing at a time, during a run, closing (Section 10.5)

21 checks, 58 with their variants.

| Check | Variants | Rule | The break | Seen red at step .3 |
|---|---|---|---|---|
| `test_only_cancel_can_be_used_during_a_run` | 4 | C30, Q29 (G43, G78, G40, G103) | Rebuild the tab during a run; separately, switch each button alone; separately, let a click that comes although its button is grey go through (8.6, step 1) | yes: all 4; each button alone: all 4 for Start, the test button, Refresh and Cancel (Resume and Retry left on cannot be noticed: both are hidden during a run); yes: all 4 |
| `test_nothing_starts_until_a_cancelled_run_has_ended` | — | C30, C5 | Free the buttons at the click on Cancel | yes |
| `test_nothing_else_starts_during_a_test_email` | — | C30, Q29 (G206) | Leave one out; separately, save the session for a test email (8.6, step 6); separately, let a click on a grey button go through | yes: for each of the five buttons alone; yes (session saved); yes (the questions of the grey buttons come) |
| `test_resume_and_retry_wait_for_outlook` | 3 | C30 (G46) | Enable Resume by the record alone | yes: all 3 (Retry left on without Outlook: refused; after a restart there is no Retry) |
| `test_connection_that_comes_during_a_run_frees_nothing` | — | C30 (G46) | Enable Start in that handler | yes |
| `test_refresh_while_connecting_starts_no_second_attempt` | — | Feature F16 (point 209) | Take the two lines out by which an attempt that is going is not begun again | yes |
| `test_buttons_after_every_end` | 6 | C30 | Leave the lock after a worker error | yes: worker error (the fault touches no other end; with the buttons left grey after every end: all 6) |
| `test_list_is_held_back_during_a_run` | 3 | Q26 (G160) | Do not ask whether a run goes | yes: all 3 (new session and load profile ask in one place, the dropped file in another; each planted alone) |
| `test_list_buttons_are_grey_during_a_run` | — | Q26, P49 | Leave one out | yes: for each of the four alone |
| `test_line_above_the_tabs` | 8 | Q26, Q27 (G160) | Show it always; separately, leave it after an error | yes: all 8; yes: real and preview, worker error (the fault touches no other end) |
| `test_cancelling_a_preview_run_says_what_it_does` | — | C16, Change 1 (l) | Count what was open at the click | yes |
| `test_correction_during_a_run_reaches_the_next_click` | — | C31, Q27 (G160) | Rebuild the emails of the run | yes |
| `test_closing_finishes_the_email_in_hand` | 8 | C30, Q32 (G10) | Accept the close at once; separately, do not wait for the thread | yes: all 8; yes: all 8 |
| `test_closing_with_no_goes_on` | — | C30, Q32 | Cancel before the answer | yes |
| `test_closing_with_the_last_email_in_hand` | — | C30, Q32 | Close before the box | yes |
| `test_closing_when_the_worker_breaks_off` (own) | — | C30, P51 | Do not tell `run_told` after an error of the worker | yes |
| `test_run_that_ends_while_the_closing_question_stands_open` | — | C30, Q32 | Wait for a run that has ended | yes |
| `test_outlook_does_not_finish_the_last_email` | 8 | C30, P51 | Ask without an address; separately, end at once in the third case | yes: all 8; yes: finished meanwhile and Yes, real and preview (in no other story does a Yes come after the run has ended) |
| `test_slow_save_is_never_cut_off` | 2 | C30, P51, 8.8 | Ask only whether the run goes. New at step .8: leave the log at `nobody knows whether it went` | yes, planted again at step .8: both. New: when 13 is answered (in the other story no question comes, and nothing about closing stands in the log) |
| `test_open_box_at_the_end_of_a_run_brings_no_question` | — | C30, P51 | Leave the clock running | yes |
| `test_thread_that_is_only_ending_is_waited_for` (own) | 4 | P61 | Do not wait for the old thread, in each of the four places alone; separately, let Refresh ask whether the thread of the last attempt runs | yes: all 4, each by its own place alone; yes: another attempt to connect (the click is passed over) |

### `tests/test_another_list.py`: another list, and waiting for a reading (Section 10.6)

13 checks, 48 with their variants.

| Check | Variants | Rule | The break | Seen red at step .3 |
|---|---|---|---|---|
| `test_leftovers_go_with_their_list` | 7 | C31, Q34, Q35 (G47, G48) | Clear nothing; separately, clear only for another file; separately, leave one of these there: the emails, Retry, the lines, the numbers, the status line; separately, clear nothing after the Yes to a profile | yes: all 7; yes: the same file chosen again, another sheet, another start (the other four are still cleared); yes: all 7 for each thing left alone; yes: profile without its workbook (with a workbook the new list itself clears) |
| `test_left_clients_never_come_back` | — | Q34, 8.6 | Take the Retry button from what the record manager still holds | yes (also when only the end of a Preview run brings Retry back) |
| `test_refresh_keeps_everything` | — | Q35, P50 | Count every reading as another list | yes (planted after the reading, and before it) |
| `test_refresh_that_reads_another_place_is_another_list` | 2 | Q35, P50 | Compare the file alone | yes: both |
| `test_asks_before_failed_clients_are_left` | 14 | Q34 (G47) | Ask nothing; separately, leave the box on the new sheet; separately, leave the sheet, the row or the column out when two places are compared | yes: all 14; yes: another sheet with No (only there the box has to go back); yes: another sheet, another start, another column, each with Yes and No, by its own fault |
| `test_nobody_is_asked_without_failed_clients` | 4 | Q34, 8.6 | Ask always; separately, leave Resume Previous there | yes: all 4; yes: waiting only (the other stories leave no Resume) |
| `test_first_list_of_a_window_takes_nothing_away` (own) | — | 8.7 | Tell `another_list_opened` for every list that is read | yes |
| `test_nobody_is_asked_while_a_list_is_being_read` (own) | — | 8.7 | Ask before looking whether a workbook is being read | yes |
| `test_list_that_cannot_be_opened_leaves_everything` | — | Q34, 8.7 | Clear at the request | yes |
| `test_unfinished_run_survives_another_list` | — | C5, 8.6 | Clear the record | yes |
| `test_load_profile_ends_on_tab_1` | 2 | Q36 (G48) | Stay on the tab that was in front | yes: both |
| `test_send_buttons_wait` | 12 | C31, Q30 (G48, G65) | Ask only for one of the two; separately, leave one button out | yes: the 8 with the client folder, or the 4 with the list; yes: for each button alone its own 3 |
| `test_profile_is_waited_for_until_both_are_read` (own) | — | 8.8 | Name the folder before the list (7 before 6) | yes |

**What was seen on the way, and is no hole:**

- *Resume* and *Retry* left on during a run are noticed by nobody: both are hidden then, and a click that is told all the same is stopped by the second lock, whose own fault is noticed.
- A reading that is given up although the new folder cannot be opened costs only time, as long as the folder before is still set: it is read once more.
- The list emptied alone at the start of a Rescan (the remembered answers kept) is not seen by `test_look_during_a_rescan_finds_the_files`, but by two other checks.
- At the end of a run that is closed the session is saved twice; each save hides that the other is missing, and each is watched by a check of its own
  (`test_session_is_saved_first_and_last`, `test_auto_save_every_three_minutes_but_not_during_a_run`).

**Three flaws of the finished code** came to light while the faults were planted. Each is repaired, and its check stands in `tests/test_regressions_1_1.py`, seen red first: the keys
that change the tab while the window waits to close; the line under a folder chosen right after *New Session*; capitals in the name of a sheet.

---

## 2. The helpers (plan, Section 10.1)

The new proofs are green from the start, because what they prove exists already. So their breaks could be planted now: on 02-01-2027,
one at a time, in a throwaway copy of the joined files; each turned its own check red. (Their writer had planted 55 of his own before;
54 were noticed. The one that stays green takes away one of two locks that keep a dead window from saving the progress; the other
lock still holds.)

### New: 18

| Check | Rule | The break | Red on 02-01-2027 |
|---|---|---|---|
| `test_resume_and_retry_answer_their_question` | C4, 10.1 | `click_resume()` announces nothing | yes: resume |
| `test_steps_to_another_list_answer_for_failed_clients` | Q34, 10.1 | `refresh_list()` does not pass its `answer` on | yes: Refresh |
| `test_standard_starts_know_the_boxes_of_preview_mode` | C16, 10.1 | A standard start waits for the box of a real run, also with Preview mode ticked | yes |
| `test_something_happens_while_a_box_stands_open` | 10.1 | Never do what was asked for while a message box stands open | yes: message |
| `test_error_while_a_box_stands_open_is_no_error_of_the_app` | 10.1, F8 | Let the error through to the app | yes |
| `test_hold_lets_its_worker_go_soon` | P61 | Let the worker go at once | yes: both |
| `test_worker_is_held_when_it_has_told_its_result` | P61 | Hold the worker before its work, and so before its result | yes: all five |
| `test_two_workers_are_held_each_at_its_own_hold` | P61 | Both workers take the same hold | yes |
| `test_save_of_the_progress_waits_at_its_hold` | P51 | Hold every save, not that of the progress alone | yes: both |
| `test_close_waits_for_a_window_that_closes_by_itself` | C30 | Do not let the held run go | yes: all three |
| `test_close_with_no_lets_nobody_go` | C30 | Let everybody go after a No as well | yes |
| `test_close_shows_whose_thread_was_left` | P61 | Name nobody | yes: the app does not wait |
| `test_window_that_never_closes_says_who_is_left` | C30 | Let `wait_until_closed()` release the holds | yes |
| `test_clock_of_closing_fires_when_it_is_told_to` | P51 | Leave a clock for one time running after it has fired | yes: both |
| `test_program_that_ends_at_once_ends_its_window_alone` | P51 | Only note the call, and leave the window alive | yes |
| `test_refresh_beside_the_mailbox_is_one_of_the_buttons` | Q29 | Leave `refresh` out of `buttons()` | yes |
| `test_choice_that_the_app_takes_back_is_told_as_qt_tells_it` | Q34 | Tell the entry that was chosen, not the one that stands there | yes |
| `test_practice_button_loads_a_made_up_campaign` | Point 238, 10.1 | Let the click do its work during a run too | yes: during a run |

### Changed: 11

| File | Check | What is new | The break | Red on 02-01-2027 |
|---|---|---|---|---|
| `test_safety_net_support` | `test_restart_and_kill_differ[restart parked, restart with an email in hand]` | C30 (G10; point 159): closing finishes the email in hand and notes it. Both markers are gone | Do not wait for the email in hand, in the app (`restart with an email in hand`). `restart parked` is green on 1.8.0 too | yes: restart with an email in hand (restart parked cannot notice it: nothing is in hand there; green on 1.8.0 too) |
| `test_safety_net_support` | `test_readings_wait_at_their_hold[folder before its first file, folder after three files]` | 10.1: where a reading stands is read from `files_taken_in()`; from 1.1 on a half-read folder counts for nothing | Hold one file later | yes: both |
| `test_safety_net_support` | `test_held_folder_hands_out_its_files_by_name` | 10.1: the same | Hand the files out by their whole path | yes |
| `test_safety_net_support` | `test_reading_of_a_small_folder_waits_at_its_end` | 10.1: the same. Section 11 does not name it, but it would have been green for nothing | Do not wait when the folder has fewer files | yes |
| `test_safety_net_support` | `test_close_knows_by_itself_whether_a_run_goes[asks nothing during a run]` | P61: it lets the hold go meanwhile, because the app waits for that thread | Ask the app whether it is sending | yes: both variants |
| `test_safety_net_support` | `test_drivers_stand_ins_end_with_the_test` | One place more: `MainWindow._end_program` | Put that stand-in in place for good | yes: second |
| `test_safety_net_support` | `test_driver_fails_a_check_that_makes_a_mistake` | Three variants more: a file the Excel tab does not take; a clock of closing that stands still; no such kind of worker | Say nothing when the clock stands still | yes: a clock of closing that stands still |
| `test_safety_net_support` | `test_nobody_can_go_on_in_a_window_that_has_ended` | Two steps more: `wait_until_closed()`, `fire_close_wait()` | Let `wait_until_closed()` through | yes |
| `test_safety_net_support` | `test_fixtures_give_an_empty_office_window` | One line more, for the new states of the driver | Begin with a window that counts as closed | yes |
| `test_safety_net_support` | `test_restart_after_a_close_only_starts_the_app_again[the driver, the test itself]` | A check may call `window.close()` itself | Close the window a second time | yes: the test itself |
| `test_safety_net_tools` | `test_practice_switches_do_what_they_say[client fails]` | C16: a Preview run ends in `Preview Finished` | The title of a real run, in the app | yes |

---

## 3. Older checks that hold a new rule, or that had to follow one

"As in 0.1": what the check proves has not changed, and its fault stands in `Phase 0.1 shown able to fail.md`.

| File | Check in 0.1 | Its name now | Why, and the rule it holds | The break | Seen red at step .3 |
|---|---|---|---|---|---|
| `test_safety_net_matching` | `test_answers_given_during_a_rescan_are_kept[one code, two codes with AND]` | `test_rescan_takes_no_file_from_anybody` | 8.3, C7 (G14): emails that are put together during a Rescan hold everybody's own files. The marker of G12 stays on the second variant | Empty the list at the start of a Rescan | yes: both |
| `test_safety_net_matching` | `test_resume_during_a_folder_read_sends_without_the_files` | `test_resume_after_a_restart_waits_for_the_folder` | C31, C7 (G65): box 7 first, then each waiting client gets the own file | Do not ask whether the folder is being read | yes |
| `test_safety_net_golden_emails` | `test_golden_emails[and]` | the same | C18 (G4): eight of the nine handed emails have another BCC in the golden file, which is now called `emails.json` | Read the box only when the letter changes | yes; as in 0.1 |
| `test_safety_net_golden_emails` | `test_golden_emails[or]` | the same | Unchanged, but for the file it reads | As in 0.1 | yes; as in 0.1 |
| `test_safety_net_golden_emails` | `test_golden_file_is_complete` | the same | Unchanged, but for the file it reads | As in 0.1 | as in 0.1 |
| `test_safety_net_golden_emails` | `test_universal_bcc_after_the_letter[typed last, emptied, replaced]` | the same | C18 (G4, G61): the emails put together when the tab is opened carry the box as it stands. Four markers are gone | Read the box only when the letter changes | yes: all 3 |
| `test_safety_net_contracts` | `test_c4_start_asks_and_no_changes_nothing[display]` | the same | Q37: the words of message 4 | Today's question | yes |
| `test_safety_net_send_flow` | `test_buttons_in_every_state[running, cancelling, after preview mode]` | the same | C30 (G40): the test button and Refresh are grey during a run; a Preview run ends in `Preview Finished` | Leave the test button, or Refresh, on during a run; separately, today's end of a Preview run | yes: running, cancelling, for each of the two buttons; yes: after preview mode (the 10 other moments stay green) |
| `test_safety_net_send_flow` | `test_preview_mode_only_displays` | the same | C16: the whole words of messages 4 and 16 | Today's words | yes: the question, and the box at the end |
| `test_safety_net_send_flow` | `test_email_in_hand_when_the_app_dies_goes_out_twice` | the same | The same fault (G10, closed in 1.2); the address now also stands in the question of Resume | Note the client before the email goes out | yes |
| `test_safety_net_send_flow` | `test_letter_changed_after_start[during the run]` | the same | Q27 (G160; point 154): the line above the tabs says what the run does not take over. The other two variants stay pinned to G201 | Give the run the new letter | yes: during the run (before resume and before retry no run is going) |
| `test_safety_net_send_flow` | `test_closing_during_a_run[no, yes]` | the same | Q32, C33 (G10): message 12; after a Yes the window closes by itself when the run has ended | Accept the close at once; separately, cancel or save the session before the answer; separately, no session at the end | yes: yes (after a No nothing closes); cancelled before the answer: no (after a Yes it is cancelled anyway), saved before the answer: both; yes: yes, with both saves at the end taken out (one hides the other) |
| `test_safety_net_send_flow` | `test_finished_run_is_not_offered_again` | the same | 8.7: not in Section 11. A comment said that from 1.1 on any list empties the progress list; the first list of a window does not. Its last line compares the whole list now | Tell `another_list_opened` for every list that is read | yes |
| `test_safety_net_record_of_a_run` | `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[same sitting, after a restart, after Cancel]` | the same | Dispute D1: its last line said that no button is left, and 8.6 says the contrary. Now Retry stays there, and nobody is on offer once the app has been closed. Still pinned to G44, 1.2 | When nobody fails in the Resume, forget those who failed before it; separately, each part of what closes G44 in 1.2: offer Retry from the record when the tab is opened, keep the run open, count all its failed emails at the end. And as in 0.1: Resume tries the failed clients again | yes, at step .4: each of the five |
| `test_safety_net_record_of_a_run` | `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[emails refused]` | the same | Its last click on Resume says `answer=None`; the other variant is gone, see below. Still pinned to G45, 1.2 | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g71_first_save_fails[no earlier run, an earlier finished run]` | the same | The click on Resume says `answer=None` (Section 11). Still pinned to G71, 1.3 | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g71_one_failed_save_passes_without_a_word[end of the run]` | the same | The same | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g74_resume_with_nobody_waiting_ticked_refuses` | the same | The same. Still pinned to G74, 1.2 | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g76_resume_with_only_failed_left_gives_untrue_reason[refused, exactly three, blank addresses]` | the same | The same. Still pinned to G76, 1.2 | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run` | the same | Only its description: the question now says how many are left out | As in 0.1 | as in 0.1 |
| `test_safety_net_record_of_a_run` | `test_today_g145_any_other_start_forgets_the_waiting_clients[another list, a few clients]` | the same | Unchanged, pinned to 1.2; its third variant is gone, see below | As in 0.1 | as in 0.1 |
| `test_breakit_0_1_client_mail` | `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` | `test_preview_shows_the_new_clients_after_a_profile_load` | Q36 (G181): tab 1 comes to the front; Preview, opened again, shows the new clients | Stay on the tab that was in front, and do not make Preview anew | yes |
| `test_breakit_0_1_client_mail` | `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` | `test_refresh_that_ends_brings_an_open_preview_up_to_date` | P58 (G181), the second half of the same row | Do not join `reading_ended` to tab 5 | yes |
| `test_send_ux` | `test_finish_with_failures_offers_retry_of_only_failed_rows` | the same | C4 (extended): `Confirm Retry` is answered with Yes | Retry all clients | yes |
| `test_tab_send_resume` | `test_resume_continues_checkpoint_and_sends_only_remaining` | the same | C4 (extended): `Confirm Resume` is answered with Yes | Resume all clients | yes |
| `test_safety_net_record_of_a_run` | — | `test_second_stop_leaves_both_groups_on_offer` (new, own) | R32, R33 (point 181 of 0.1): a promise that only the checks of G46 held | Count only the failures of the last go; separately, hide Resume after a second stop | yes; yes |

Twenty-nine more older checks (37 with their variants) click Resume or Retry. They wait for the new question through `click_resume()`
and `click_retry()` of the driver, and are red until it comes; nothing in them has changed.

---

## 4. Older checks that are gone

39 rows, 56 with their variants. Each wrote down a fault of version 1.8.0, or a story that 1.1 ends. Dropped because a new
check says the new rule, and more. Where variants stand behind a name, only these are gone.

| File | Check in 0.1 | Fault | What says it now |
|---|---|---|---|
| `test_safety_net_record_of_a_run` | `test_today_g2_resume_sends_without_asking` | G2 | `test_question_before_resume_and_retry` |
| `test_safety_net_record_of_a_run` | `test_today_g2_retry_sends_without_asking` | G2 | `test_question_before_resume_and_retry` |
| `test_safety_net_record_of_a_run` | `test_today_g3_preview_run_counts_as_sent_and_resume_skips_them` | G3 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_today_g3_preview_mode_ticked_while_continuing_a_real_run[resume, retry]` | G3 | `test_preview_run_by_resume_or_retry_changes_nothing` |
| `test_safety_net_record_of_a_run` | `test_today_g43_resume_during_a_run_sends_waiting_clients_twice` | G43 | `test_only_cancel_can_be_used_during_a_run` |
| `test_safety_net_record_of_a_run` | `test_today_g43_cancel_reaches_only_the_newer_of_two_runs` | G43 | `test_only_cancel_can_be_used_during_a_run`, `test_nothing_starts_until_a_cancelled_run_has_ended` |
| `test_safety_net_record_of_a_run` | `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[Outlook not connected]` | G46 | `test_resume_and_retry_wait_for_outlook` |
| `test_safety_net_record_of_a_run` | `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | G46 | `test_resume_and_retry_wait_for_outlook`, `test_second_stop_leaves_both_groups_on_offer` |
| `test_safety_net_record_of_a_run` | `test_today_g46_clients_marked_early_are_never_sent` | G46 | `test_resume_and_retry_wait_for_outlook` |
| `test_safety_net_record_of_a_run` | `test_today_g46_start_becomes_clickable_during_a_run` | G46 | `test_connection_that_comes_during_a_run_frees_nothing` |
| `test_safety_net_record_of_a_run` | `test_today_g47_leftover_retry_button_sends_new_lists_rows[new session, another file, profile, another sheet]` | G47 | `test_leftovers_go_with_their_list` |
| `test_safety_net_record_of_a_run` | `test_today_g47_leftover_retry_button_without_such_rows` | G47 | `test_leftovers_go_with_their_list`, `test_retry_with_nobody_ticked_keeps_its_button` |
| `test_safety_net_record_of_a_run` | `test_today_g48_start_after_load_profile_sends_previous_campaign` | G48 | `test_leftovers_go_with_their_list`, `test_load_profile_ends_on_tab_1` |
| `test_safety_net_record_of_a_run` | `test_today_g48_send_tab_opened_while_a_list_is_loading[Start during the load, Start after it, Resume during the load, Retry during the load, test email during the load]` | G48 | `test_send_buttons_wait`, `test_numbers_follow_the_reading`, `test_buttons_send_what_is_on_the_screen` |
| `test_safety_net_record_of_a_run` | `test_today_g48_corrected_letter_of_a_profile_is_not_used[resume, retry, test email]` | G48 | `test_load_profile_ends_on_tab_1`, `test_buttons_send_what_is_on_the_screen`, `test_leftovers_go_with_their_list`, `test_unfinished_run_survives_another_list` |
| `test_safety_net_record_of_a_run` | `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | G70 | `test_session_is_saved_first_and_last`, `test_automatic_save_goes_on_after_a_run` |
| `test_safety_net_record_of_a_run` | `test_today_g70_after_a_crash_an_older_campaign_continues` | G70 | `test_crash_brings_back_what_was_being_sent` |
| `test_safety_net_record_of_a_run` | `test_today_g73_preview_run_is_reported_as_sent` | G73 | `test_preview_run_never_says_sent` |
| `test_safety_net_record_of_a_run` | `test_today_g75_look_in_preview_mode_forgets_the_failed_clients` | G3 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[failed client unticked, ticks unchanged, nobody ticked]` | G78 | `test_only_cancel_can_be_used_during_a_run` |
| `test_safety_net_record_of_a_run` | `test_today_g145_any_other_start_forgets_the_waiting_clients[preview mode]` | G145 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_today_g145_preview_look_after_a_stop_makes_resume_send_twice` | G145 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_today_g146_preview_run_continued_after_a_restart_really_sends` | G146 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_preview_run_continued_in_the_same_sitting_only_displays` | G146 | `test_preview_run_leaves_every_record_alone` |
| `test_safety_net_record_of_a_run` | `test_failed_clients_can_be_retried_after_a_look_at_another_list` | Q34 | `test_left_clients_never_come_back`, `test_asks_before_failed_clients_are_left` |
| `test_safety_net_matching` | `test_emails_put_together_during_a_folder_read` | G65 | `test_send_buttons_wait` |
| `test_safety_net_matching` | `test_retry_and_test_email_during_a_folder_read_go_without_the_files[retry, test email]` | G65 | `test_send_buttons_wait` |
| `test_safety_net_matching` | `test_emails_stay_without_files_after_the_folder_has_been_read` | G14 | `test_numbers_follow_the_reading`, `test_send_buttons_wait` |
| `test_safety_net_matching` | `test_a_look_during_a_rescan_takes_the_file_away[preview, test matching]` | G14 | `test_look_during_a_rescan_finds_the_files` |
| `test_safety_net_matching` | `test_profile_after_an_earlier_folder_leaves_clients_without_files[before the first file, after three files]` | G50 | `test_profile_after_an_earlier_folder_gives_everybody_their_files` |
| `test_safety_net_matching` | `test_folder_chosen_during_a_read_is_never_read` | G63 | `test_folder_chosen_during_a_reading_is_read` |
| `test_safety_net_matching` | `test_same_folder_chosen_again_during_a_read_loses_its_first_files` | G63 | `test_folder_chosen_during_a_reading_is_read` |
| `test_safety_net_matching` | `test_folder_of_a_profile_during_a_read_is_never_read` | G63 | `test_folder_chosen_during_a_reading_is_read` |
| `test_safety_net_matching` | `test_new_session_during_a_folder_read_keeps_its_files` | G64 | `test_new_session_during_a_reading_leaves_no_file` |
| `test_safety_net_send_flow` | `test_connection_states[start was on]` | G46 | `test_resume_and_retry_wait_for_outlook` |
| `test_safety_net_send_flow` | `test_setup_replaced_during_a_run[new session, load profile, another workbook]` | G160 | `test_list_is_held_back_during_a_run`, `test_list_buttons_are_grey_during_a_run` |
| `test_safety_net_send_flow` | `test_test_email_during_a_run` | G40 | `test_only_cancel_can_be_used_during_a_run` |
| `test_safety_net_send_flow` | `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | G103 | `test_only_cancel_can_be_used_during_a_run`, `test_mailbox_stays_through_a_run` |
| `test_safety_net_send_flow` | `test_run_begun_during_a_test_email` | G206 | `test_nothing_else_starts_during_a_test_email` |

With these, and with the changes of Section 3, every line under "1.1" in `Phase 0.1 marked checks.md` is done (53), and so are
those of G14, G50, G63, G64 and G181, of G61, and of G4 but for Preview (Change 3). No check is marked for 1.1 any more.

---

## 5. Green already on version 1.8.0

A new check should be red before the code exists. These are green, and have to be:

| Check | Why |
|---|---|
| All 18 new proofs of the helpers | They prove the helpers, which exist already. That they can fail stands in Section 2 |
| test_client_folder_reading: test_scan_without_a_folder_changes_nothing | 8.3 says "as today" |
| test_client_folder_reading: test_folder_chosen_during_a_reading_is_read[one that cannot be opened, a profile's that cannot be opened] | 8.4 says "as today" (G97) |
| test_safe_buttons: test_no_changes_nothing[start-send], test_start_asks_as_before | Start asks in these words already, and a No changes nothing; 1.1 must not lose it |
| test_safe_buttons: test_mailbox_stays_through_a_run (both) | Sound today (point 200); guards the new code |
| test_safe_buttons: test_automatic_save_goes_on_after_a_run | Sound today (point 189); guards the new code |
| test_one_thing_at_a_time: test_refresh_while_connecting_starts_no_second_attempt | Sound today (point 209) |
| test_one_thing_at_a_time: test_buttons_after_every_end, all but [preview] | 1.8.0 frees all buttons after each end; guards the lock that 1.1 brings |
| test_one_thing_at_a_time: test_run_that_ends_while_the_closing_question_stands_open | 1.8.0 closes at once after every Yes; here 1.1 must go on doing so |
| test_another_list: test_nobody_is_asked_without_failed_clients[no run] | Today nobody is ever asked; guards against a question that always comes |
| test_another_list: test_nobody_is_asked_while_a_list_is_being_read | The request is passed over today as well (G66), and the plan keeps that |
| test_another_list: test_first_list_of_a_window_takes_nothing_away | Nothing clears the progress list today; guards against a list that always does |

---

## 6. Rule by rule: what the coverage pass has tried

To see whether any rule of the plan's Sections 5, 7.2 and 8 is without a check, 148 small faults were planted, one at a time,
into one rough 1.1 of the test writer's own, beside which the whole suite was green. Eight went unnoticed at first. Three showed a
hole: a client whose email had failed before a Resume and who was unticked then, the Resume button after another list, the leftovers
after a profile whose workbook is gone. One check looked at the wrong moment: `is_preview_run()`. Three were locks that hide each
other. These seven have their checks now. The last one, Start while the app is connecting, changes nothing: Outlook is not connected
then, and that alone keeps Start grey.

**One place the coverage pass did not see (dispute D1, step .4).** The older check of G44 was green beside that rough 1.1. So there, too, Retry was gone after a
Resume in which nobody fails, as in version 1.8.0, and nobody noticed that this contradicts Section 8.6. `test_retry_stays_when_nobody_fails_in_the_resume` holds the rule now.

The column on the right names the check that saw the fault first; others may see it too. The same faults can be planted at step .3.
The rough 1.1 is deleted: the coder writes the code from the plan alone.

| Rule | The fault | Seen first by |
|---|---|---|
| 8.3 read_folder changes nothing | read fills the index | `test_reading_changes_nothing_until_it_is_taken_over` |
| 8.3 take_over forgets every answer | answers outlive their files | `test_reading_changes_nothing_until_it_is_taken_over` |
| 8.3 is_given_up | never asks whether given up | `test_given_up_reading_stops_at_its_next_file` |
| 8.3 after an error what was found | error drops the files | `test_error_in_the_middle_keeps_what_was_found` |
| 8.3 set_directory | totals stay with the old folder | `test_counts_go_with_their_folder` |
| 8.3 count, size and time | time of the reading | `test_reading_changes_nothing_until_it_is_taken_over` |
| 8.3 after an error 0 | error gives its number | `test_error_in_the_middle_keeps_what_was_found` |
| 8.3 into the log | no line in the log | `test_reading_changes_nothing_until_it_is_taken_over` |
| 8.4 every request ends with a reading | request passed over | `test_folder_chosen_during_a_reading_is_read[another folder]` |
| 8.4 New Session | new session gives nothing up | `test_new_session_during_a_reading_leaves_no_file` |
| 8.4 New Session | bar stays after new session | `test_new_session_during_a_reading_leaves_no_file` |
| 8.4 is_reading_folder, P61 | folder is read while its thread runs | `test_new_session_during_a_reading_leaves_no_file` |
| 8.4 is_reading_folder | waits without a folder | `test_new_session_during_a_reading_leaves_no_file` |
| 8.4 reading_ended | folder read, not told | `test_numbers_follow_the_reading[send tab-folder]` |
| 8.4 reading_ended after an error | folder failed, not told | `test_scan_error_ends_the_waiting[folder]` |
| P61 | old folder thread not waited for | `test_moment_between_a_thread_and_its_result[folder-another request]` |
| 8.4 a folder that cannot be opened | closed folder stops the reading (browse) | `test_folder_chosen_during_a_reading_is_read[one that cannot be opened]` |
| 8.4 a folder that cannot be opened | closed folder stops the reading (profile) | `test_folder_chosen_during_a_reading_is_read[a profile's that cannot be opened]` |
| 8.4 they know it already | statistics come too late | `test_look_during_a_rescan_finds_the_files[preview]` |
| 8.5, 7.2 | log of a preview batch | `test_preview_run_never_says_sent[all opened]` |
| 8.5, 7.2 | stop text of a preview batch | `test_preview_run_never_says_sent[stopped]` |
| 8.5 | summary after preview | `test_preview_run_never_says_sent[all opened]` |
| 8.5 | sign of the last line | `test_preview_run_never_says_sent[two refused]` |
| 8.5 | bar stays after preview | `test_progress_list_at_the_end_of_a_preview_run[without failures]` |
| 8.6 step 7, C16 | preview worker notes | `test_two_locks_keep_a_preview_run_out_of_the_record` |
| 8.6 get_address_in_hand | address stays in hand | `test_slow_save_is_never_cut_off[when the time is over]` |
| 8.6 get_address_in_hand | address from the window's signal | `test_outlook_does_not_finish_the_last_email[closes anyway-real]` |
| 8.6 run_ended | run_ended behind the box | `test_line_above_the_tabs[real-complete]` |
| 8.6 run_told | run_told before the box | `test_closing_with_the_last_email_in_hand` |
| 8.6 run_told | run_told missing after an error | `test_closing_when_the_worker_breaks_off` |
| 8.6 is_preview_run | preview run is the tick of now | `test_preview_then_a_real_run` |
| P61 | run thread not waited for | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| P61 | test thread not waited for | `test_thread_that_is_only_ending_is_waited_for[another test email]` |
| P61 | connection thread not waited for | `test_thread_that_is_only_ending_is_waited_for[another attempt to connect]` |
| P61 | click on Refresh passed over | `test_thread_that_is_only_ending_is_waited_for[another attempt to connect]` |
| 8.6 get_failed_clients | failed clients in another order | `test_refresh_that_reads_another_place_is_another_list[another sheet]` |
| 8.6 clear_leftovers | leftover: emails | `test_leftovers_go_with_their_list[another file]` |
| 8.6 clear_leftovers | leftover: failed clients | `test_leftovers_go_with_their_list[another file]` |
| 8.6 clear_leftovers | leftover: lines | `test_leftovers_go_with_their_list[another file]` |
| 8.6 clear_leftovers | leftover: numbers | `test_leftovers_go_with_their_list[another file]` |
| 8.6 clear_leftovers | leftover: status line | `test_leftovers_go_with_their_list[another file]` |
| 8.6 clear_leftovers | leftover: resume button | `test_nobody_is_asked_without_failed_clients[waiting only]` |
| 8.6 clear_leftovers | unfinished record goes too | `test_unfinished_run_survives_another_list` |
| 8.6 buttons | resume by the record alone | `test_nothing_else_starts_during_a_test_email` |
| 8.6 buttons | retry without outlook | `test_nothing_else_starts_during_a_test_email` |
| 8.6 buttons | start while connecting | nobody, and rightly so: see above |
| 8.6 buttons | test button during a run | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.6 buttons | refresh during a run | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.6 buttons | refresh during a test email | `test_nothing_else_starts_during_a_test_email` |
| 8.6 buttons | three buttons during a test email | `test_nothing_else_starts_during_a_test_email` |
| 8.6 buttons | cancel twice | `test_nothing_starts_until_a_cancelled_run_has_ended` |
| 8.6 'a run is going' | free at the click on cancel | `test_nothing_starts_until_a_cancelled_run_has_ended` |
| 8.6 end of any run | locked after a worker error | `test_buttons_after_every_end[worker error]` |
| 8.6 after a worker error | resume by itself after an error | `test_buttons_after_every_end[worker error]` |
| 8.6 shown | resume not after a stop | `test_no_changes_nothing[start-send]` |
| 8.6 end of a preview run | buttons gone after preview | `test_preview_run_leaves_every_record_alone[waiting-to the end]` |
| 8.6 step 1 | no second lock | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.6 step 2 | does not wait for the list | `test_send_buttons_wait[start-list]` |
| 8.6 step 2 | does not wait for the folder | `test_send_buttons_wait[start-client folder]` |
| 8.6 step 2, P54 | switched off files are not waited for | `test_send_buttons_wait[start-client folder switched off]` |
| 8.6 step 3 | emails of the last opening | `test_buttons_send_what_is_on_the_screen[start-letter]` |
| 8.6 step 3 | summary does not follow | `test_buttons_send_what_is_on_the_screen[start-file for everyone]` |
| 8.6 step 3 | status line changes at the click | `test_no_changes_nothing[start-send]` |
| 8.6 step 3 | click forgets its emails (start) | `test_click_keeps_its_emails_while_its_question_stands_open[start]` |
| 8.6 step 3 | click forgets its emails (test) | `test_click_keeps_its_emails_while_its_question_stands_open[test email]` |
| P53 | pointer is never busy | `test_pointer_is_busy_while_the_emails_are_put_together[start is clicked]` |
| P53 | pointer stays busy | `test_pointer_is_busy_while_the_emails_are_put_together[the tab is opened]` |
| 8.6 step 4, P56 | retry hides its button | `test_retry_with_nobody_ticked_keeps_its_button` |
| 8.6 step 5 | resume does not ask | `test_question_before_resume_and_retry[resume-send]` |
| 8.6 step 5 | question counts all emails | `test_question_before_resume_and_retry[resume-send]` |
| 8.6 step 5 | start asks today's preview question | `test_no_changes_nothing[start-display]` |
| 8.6 step 5 | session before the question | `test_no_changes_nothing[start-send]` |
| 8.6 step 6 | session behind the record | `test_session_is_saved_first_and_last[start]` |
| 8.6 end of any run | session is not saved at the end | `test_session_is_saved_first_and_last[start]` |
| P55 | box when the last save fails | `test_session_that_cannot_be_saved_at_the_end_harms_nothing` |
| 8.6 step 6 | test email saves the session | `test_nothing_else_starts_during_a_test_email` |
| 8.6 step 6, Q33 | goes on without the save | `test_run_does_not_start_when_the_session_cannot_be_saved[start]` |
| 8.6 step 7 | mailbox of the last run | `test_mailbox_chosen_after_a_run_is_used[resume]` |
| 8.6 step 7, C16 | preview opens a record | `test_session_is_saved_first_and_last[preview]` |
| 8.6 step 7, C16 | preview closes the record | `test_two_locks_keep_a_preview_run_out_of_the_record` |
| 8.6 after a worker error | goes on noting after an error | `test_two_locks_keep_a_preview_run_out_of_the_record` |
| 8.6 what the run was started with | failed clients by the ticks of now | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.6 whom Retry reaches | retry forgets those before a resume | `test_retry_counts_those_who_failed_before_a_resume` |
| 8.6 set_emails | status during a reading | `test_numbers_follow_the_reading[send tab-folder]` |
| 8.6 set_emails | status during a test email | `test_nothing_else_starts_during_a_test_email` |
| R30 | delay of a retry | `test_delay_holds_for_resume_and_retry` |
| 7.2 | preview cancelled says cancelled | `test_preview_run_never_says_sent[cancelled]` |
| 8.6 | box after a cancelled preview run | `test_preview_run_leaves_every_record_alone[no run before-cancelled]` |
| 8.7 is_reading_list, P61 | list is read while its thread runs | `test_moment_between_a_thread_and_its_result[list-click on Start]` |
| 8.7 reading_ended | list read, not told | `test_numbers_follow_the_reading[send tab-list]` |
| 8.7 reading_ended after an error | list failed, not told | `test_scan_error_ends_the_waiting[list]` |
| 8.7 another_list_opened | first list is another list | `test_first_list_of_a_window_takes_nothing_away` |
| P50 | another list: the file alone | `test_leftovers_go_with_their_list[another sheet]` |
| P50 | another list: not the row | `test_leftovers_go_with_their_list[another start]` |
| P50 | another list: not the column | `test_asks_before_failed_clients_are_left[another column-yes]` |
| P50 | another list: not the sheet | `test_leftovers_go_with_their_list[another sheet]` |
| P50 | same file chosen is the same list | `test_leftovers_go_with_their_list[the same file chosen again]` |
| P50, Q35 | every reading is another list | `test_refresh_keeps_everything` |
| 8.7 may_leave_list | nobody is asked | `test_leftovers_go_with_their_list[another file]` |
| 8.7 may_leave_list | asked while a list is being read | `test_nobody_is_asked_while_a_list_is_being_read` |
| 8.7 No | box stays on the new sheet | `test_asks_before_failed_clients_are_left[another sheet-no]` |
| 8.7 hold_back | browse is not held back | `test_list_buttons_are_grey_during_a_run` |
| 8.7 hold_back | worksheet is not held back | `test_list_buttons_are_grey_during_a_run` |
| 8.7 hold_back | apply is not held back | `test_list_buttons_are_grey_during_a_run` |
| 8.7 hold_back | validate is held back | `test_list_buttons_are_grey_during_a_run` |
| 8.7 hold_back | held back for ever | `test_only_cancel_can_be_used_during_a_run[start]` |
| P49 | a dropped file gets through | `test_list_is_held_back_during_a_run[dropped file]` |
| P61 | old list thread not waited for | `test_moment_between_a_thread_and_its_result[list-another request]` |
| P61 | list request passed over | `test_moment_between_a_thread_and_its_result[list-another request]` |
| 8.7 a file that cannot be opened | cleared at the request | `test_list_that_cannot_be_opened_leaves_everything` |
| 8.8 run_line | line on tab 6 | `test_line_above_the_tabs[real-complete]` |
| 8.8 run_line | line stays behind the box | `test_line_above_the_tabs[real-complete]` |
| 8.8 run_line | the same line on tab 1 | `test_line_above_the_tabs[real-complete]` |
| 8.8, C18 | universal bcc not read | `test_universal_bcc_as_it_stands_at_the_click[typed last-start]` |
| 8.8 | letter still in its box | `test_buttons_send_what_is_on_the_screen[start-letter]` |
| 8.8 | tab made anew during a run | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.8 | tab made anew when a reading ends in a run | `test_only_cancel_can_be_used_during_a_run[start]` |
| 8.8 reason | folder named before the list | `test_profile_is_waited_for_until_both_are_read` |
| 8.8, Q26 | new session during a run | `test_list_is_held_back_during_a_run[new session]` |
| P60 | save session during a run | `test_saved_session_is_not_touched_during_a_run[save session]` |
| 8.8, Q26 | load profile during a run | `test_list_is_held_back_during_a_run[load profile]` |
| 8.8 | new session says nothing of them | `test_asks_before_failed_clients_are_left[new session-yes]` |
| 8.8 | profile says nothing of them | `test_asks_before_failed_clients_are_left[profile-yes]` |
| 8.8 | leftovers outlive a new session | `test_leftovers_go_with_their_list[new session]` |
| 8.8 | leftovers outlive a profile | `test_leftovers_go_with_their_list[profile without its workbook]` |
| 8.8 | profile of the same list keeps them | `test_leftovers_go_with_their_list[profile]` |
| 8.8, Q36 | stays on its tab after a profile | `test_leftovers_go_with_their_list[profile]` |
| 8.8 | nothing is asked before another list | `test_leftovers_go_with_their_list[another file]` |
| 8.8 | leftovers outlive another list | `test_leftovers_go_with_their_list[another file]` |
| P58 | preview is not brought up to date | `test_numbers_follow_the_reading[preview tab-folder]` |
| 8.8 closing | closes at once | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | closing does not cancel | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | closing leaves the tabs usable | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | closing leaves the menus usable | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | closing says nothing below | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | the X asks again | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8 closing | does not look whether the run has ended | `test_run_that_ends_while_the_closing_question_stands_open` |
| 8.8 closing, P61 | window goes before the thread | `test_closing_finishes_the_email_in_hand[an email in hand-start]` |
| 8.8, P51 | asks though nothing is in hand | `test_slow_save_is_never_cut_off[when the time is over]` |
| 8.8 | everything stays grey at 13 | `test_outlook_does_not_finish_the_last_email[stays-real]` |
| 8.8 | a No closes all the same | `test_outlook_does_not_finish_the_last_email[stays-real]` |
| 8.8 | not looked at once more (ended) | `test_outlook_does_not_finish_the_last_email[finished meanwhile and Yes-real]` |
| 8.8 | not looked at once more (answered) | `test_slow_save_is_never_cut_off[when 13 is answered]` |
| 8.8 | place of the window is lost | `test_outlook_does_not_finish_the_last_email[closes anyway-real]` |
| 8.8, C33 | session saved at the forced end | `test_outlook_does_not_finish_the_last_email[closes anyway-real]` |
| 8.8 | clock goes on behind the run | `test_open_box_at_the_end_of_a_run_brings_no_question` |
| 8.8 every 30 seconds | clock runs only once | `test_slow_save_is_never_cut_off[when the time is over]` |
| C33, R39 | auto-save goes on during a run | `test_automatic_save_goes_on_after_a_run` |

---

## 7. Step .8 (02-01-2027): what Codex's review has shown about the checks

**Finding 8 was right, and the hole was wider than it says.** `test_session_is_saved_first_and_last` had the same letter and the same ticks at the beginning of
the run and at its end. So no check noticed when the session of the click was saved once more at the end, and the corrections made during the run were lost with it;
nor when the last save was missing after a Cancel, after a stop by three failures or after an error of the worker. These four faults were planted beside the checks as
they were: all 472 in the nine files that look at a session stayed green, each time. Now each fault is noticed.

**Seven rules that steps .6 and .7 have added to the plan or made exact.** Each of these faults was planted beside the checks as they were, and 430 of them stayed green every
time: those of the five new files, of both files of steps .5 to .7, of the send flow and of the record of a run.

| Rule | The fault | Noticed now by |
|---|---|---|
| 7.2, the signs | Another sign in front of an opened email | `test_preview_run_never_says_sent`, all 5 |
| 7.2, the signs | Another sign in front of the line of 17 | the same, [stopped] |
| 7.2, a run in Preview mode that breaks off | The box does not say which error it was | the same, [broken off] |
| 7.2, a run in Preview mode that breaks off | Its last line has no sign of the failures | the same, [broken off] |
| 8.6, which buttons are shown | After such a run Resume and Retry of the run before are gone | `test_preview_run_leaves_every_record_alone`, [waiting-broken off] and [failed-broken off] |
| P68 | Resume goes on although the run has gone on elsewhere while its question stood open | `test_run_that_has_gone_on_elsewhere_is_not_continued` |
| 8.8 | The log leaves it at `nobody knows whether it went`, although the answer is just being noted down | `test_slow_save_is_never_cut_off`, [when 13 is answered] |

**The 28 checks of steps .5 to .7** stand in `tests/test_breakit_1_1_client_mail.py` (14 of Codex's) and `tests/test_regressions_1_1.py` (14 of the coder's). Ten of Codex's and all of
the coder's were red on the code before its repair, as `Phase 1.1 Codex break-it checks.md`, `Phase 1.1 Codex code review.md` and the head of the second file say. Four of
Codex's were green from the start, and no paper says that anybody has seen them red. At step .8 one fault was planted for each, and each turned its check red:

| Check | Rule | The fault |
|---|---|---|
| `test_preview_after_restart_does_not_choose_whose_failures_to_recover` | P62 | After a restart a Resume in Preview mode takes the clients whose email had failed from the record already, by the ticks of that moment |
| `test_abandoned_scan_error_cannot_release_retry_or_supply_its_files` | P52, C31 | The error of a reading that was given up ends the waiting |
| `test_worker_error_does_not_hide_a_failure_from_new_session` | P63, Q34 | After an error of the worker nobody keeps whose email had failed |
| `test_two_changes_of_mind_after_cancel_do_not_cancel_twice` | P65 | Closing cancels a run that was cancelled already once more |

---

## 8. Codex's checks and the coder's own (steps .3b to .9): a line for each

**Codex's** (`tests/test_breakit_1_1_client_mail.py`): ten were red on commit `80ef791`, each for the reason its number has in `Phase 1.1 Codex break-it checks.md`; the other four have their planted fault in Section 7.

**The coder's** (`tests/test_regressions_1_1.py`, 19 checks, 33 with their variants). Nearly all were written before the repair, and red on the code as it was; the independent checker of step .7 has seen them red there too.

| Check | Variants | What was wrong, or the fault that was planted | Seen red |
|---|---|---|---|
| `test_tab_keys_do_nothing_while_the_window_waits_to_close` | 3 | The keys hung on the window itself, which stays alive | yes: all 3, on `7bdce04` |
| `test_line_under_the_folder_says_that_it_is_being_read` | — | The line and the bar were set only when the new reading began | yes, on `7bdce04` |
| `test_capitals_of_a_sheet_name_make_no_other_list` | — | The names of two sheets were compared with their capitals | yes, on `7bdce04` |
| `test_progress_file_that_cannot_be_read_is_said_plainly` | — | `resume_session()` was asked for the reason | yes, on `80ef791` |
| `test_nothing_starts_beside_what_began_meanwhile` | — | No second look after the Yes | yes, on `80ef791` |
| `test_answer_during_the_last_log_line_is_not_cut_off` | — | The last line of the log was written after the look at Outlook | yes, on `26c3529` |
| `test_new_session_while_a_workbook_is_read_harms_nothing` | 2 | A result without a sheet was taken in | yes: both, on `26c3529` |
| `test_lock_at_any_read_of_the_progress_file_is_said_plainly` | 7 | Each read was trusted; the reason was found in two looks | yes: (1) on `80ef791`; (2), (3), (4) on `26c3529`; the three pairs on `2e3bd49` |
| `test_lock_after_the_yes_forgets_no_failed_client` | — | The tab did not keep which run its failed clients belong to | yes, on `26c3529`; and with that rule alone taken out of the code of now |
| `test_no_to_the_second_question_keeps_the_app_open` | — | Another request to close was accepted while the question stood open | yes, on `26c3529` |
| `test_each_click_saves_its_own_session` | — | All clicks shared one saved session | yes, on `26c3529` |
| `test_folder_counts_as_being_read_until_its_files_are_taken_over` | — | The mark went before the files were taken over | yes, on `26c3529` |
| `test_stopped_preview_run_names_the_button_it_was_begun_with` | 3 | The box named *Start Sending* for every run | yes: resume, retry, on `26c3529` (`start` holds the approved words) |
| `test_another_run_in_the_place_of_the_one_asked_about` | — | Only the waiting clients were compared, not the run | yes, on `2e3bd49` |
| `test_worksheet_box_still_works_after_a_no` | — | Planted: the box stays deaf after the No | yes |
| `test_closing_waits_for_a_reading_that_is_only_ending` | 2 | Planted: closing waits for neither reading | yes: both |
| `test_time_left_counts_the_pauses_to_come` | 2 | The pause that follows was not counted | yes: both, on `2e3bd49` |
| `test_each_run_counts_and_names_for_itself` | 2 | Planted, one at a time: the button, and the numbers, are left over from the run before | yes: each its own |
| `test_second_resume_after_a_restart_loses_no_failed_client` | — | Planted: the tab does not keep the run after the first Resume | yes |

**The coder's sweep** (small changes in every line of 1.1, one at a time, in throwaway copies; more than 500 in all): what nobody noticed in the end are starting values that are set again before anybody reads them, two lines that clear what is clear already, and borders of
numbers that only look different (50 letters of a subject, or 51).
