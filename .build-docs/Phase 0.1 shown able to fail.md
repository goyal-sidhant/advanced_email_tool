# Phase 0.1 — Shown able to fail

> **What this file is.** A check that cannot fail protects nothing. So every new check of sub-phase 0.1 is
> seen twice: green (it passes) on version 1.8.0 as it is, and red (it fails) once one small fault has been
> planted. This file has a line for each check and each fault: what was changed, where, and what the check
> then said (plan of 0.1, Section 11). Written by the test writer, part by part.
>
> **For the author:** nothing here needs an answer from you. The faults were planted in throwaway copies in which
> Outlook is blocked twice over; the project itself was never changed.

**How to read the tables.** *Row* is the place of the check in its table of the plan's Section 10; "own" is a
check the plan does not name. *Variants* names those this change turns red ("—": the check has none). *Where* gives
the file and the line changed, as the files stood when that part was finished. Each change was undone by
throwing its copy away. A check is judged by its own words, never by the exit code alone.
"Inner test" and "inner run": some checks start a whole test run in a small copy of the project and read what became
of it.

---

## Part A: the fence (26-12-2026; made again on 27-12-2026)

Five independent checkers have looked at part A since it was first finished, three more at the repaired fence, three at the
finished one, two at the last repairs, and two at what these had changed. What they found is settled in the plan, Sections
16.4 and 16.6. So the fence and its checks have changed five times, the last time at the beginning of part B, when the file
`conftest.py` at the top of the project came as well (16.5). Each time all changes below were planted again, the old ones
and the new ones: the lines and the words are those of the files as they now stand.

- **Green:** 186 passed on version 1.8.0: the 82 existing tests, and 58 new checks with 104 variants.
- **Red:** 202 changes, looked at through 327 results: 304 red, each for the reason its line gives, and
  23 green because they had to be (such as the variant `first` where only a second test can notice a leak).
- Most changes are made in the fence itself, because these checks prove the fence. The two corrected tests at
  the end prove the app, so there the change is made in the app.
- Every one of the 104 variants has been red at least once.
- What no check would notice stands in the plan, Section 16.4.

### The checks of the plan's Section 10.2

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_run_refuses_to_start_beside_a_data_folder` | — | The call of `refuse_if_real_data_folder_exists()` taken out | `tests/conftest.py:206` | Exit code 1 instead of 4: the inner test ran beside the data folder, and only the look after it was red |
| 1 | `test_run_refuses_to_start_beside_a_data_folder` | — | The refusal does not name the folder | `tests/support/constants.py:110` | The path of the folder is missing from `Not started: a data folder lies beside the code …` |
| 1 | `test_run_refuses_to_start_beside_a_data_folder` | — | T7's switch lifts F1 as well | `tests/conftest.py:206` | Exit code 1 instead of 4 in the second run, the one with the switch |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | `LOGS_DIR` left out of `point_data_folder_at()` | `tests/support/fence.py:164` | The inner test failed: `Before this test began: The app's own data folder has appeared, …` |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | The names not set while `conftest.py` is loaded | `tests/conftest.py:164` | The same words: the line at the top of the inner file went into `.app_data` beside the code |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | `-p no:cacheprovider` taken out | `pytest.ini:4` | New files: `.pytest_cache/README.md` and three more |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | The platform set with `setdefault` | `tests/conftest.py:82` | The inner test failed: `'minimal' == 'offscreen'` |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | The PC's own letters not set (P24) | `tests/conftest.py:83` | The inner test failed: `[] != []`, Qt knows no letters |
| 2 | `test_run_leaves_nothing_in_its_folder` | — | Every run of a small copy writes the same report file | `tests/support/small_copy.py:173` | The second run, which never starts, tells what became of the first: `Left contains 1 more item` |
| 3 | `test_every_saved_file_lies_in_the_tests_own_folder` | — | `TEMPLATES_DIR` left out of `point_data_folder_at()` | `tests/support/fence.py:162` | `TEMPLATES_DIR` lies outside the test's folder, in `.app_data` beside the code |
| 4 | `test_between_tests_the_names_never_point_beside_the_code` | — | The names set only for each test, through its `monkeypatch`, not when `conftest.py` is loaded | `tests/conftest.py:164, 648, 666, 673` | All seven names lie outside the folder of the run, in `.app_data` beside the code |
| 5 | `test_each_test_starts_with_an_empty_data_folder` | first, second | One data folder for the whole run | `tests/conftest.py:634, 636, 674` | Six entries are there at the start. (`first` can only see what an earlier test has left; `test_every_saved_file_…` ran before it) |
| 6 | `test_outlook_is_refused_and_noted_without_a_pretend` | — | `Dispatch` refuses without noting it | `tests/support/fence.py:318` | `Dispatch(Outlook.Application)` is missing from `gate.breaches` |
| 6 | `test_outlook_is_refused_and_noted_without_a_pretend` | — | `gate.clear()` empties the record too | `tests/support/fence.py:280` | `[]` instead of the two attempts |
| 6 | `test_outlook_is_refused_and_noted_without_a_pretend` | — | `gate.use()` begins a new record | `tests/support/fence.py:276` | `[]` instead of the two attempts |
| 6 | `test_outlook_is_refused_and_noted_without_a_pretend` | — | `breaches` always empty | `tests/support/fence.py:285` | `[]` instead of the two attempts |
| 6 | `test_outlook_is_refused_and_noted_without_a_pretend` | — | `server unavailable` put into the refusal | `tests/support/constants.py:126` | The app says `Outlook stopped responding — restart Outlook, …` instead of `Error: …` |
| 7 | `test_swallowed_outlook_attempt_fails_its_test` | — | The breaches not looked at after a test | `tests/conftest.py:926` | The inner test is reported as `passed`, not `failed` |
| 8 | `test_swallowed_program_start_fails_its_test` | — | The refused programs not looked at after a test | `tests/conftest.py:927` | The inner test is reported as `passed`, not `failed` |
| 9 | `test_unanswered_question_gets_no_and_fails_its_test` | — | Yes when nobody answers | `tests/support/dialog_guard.py:61` | The line `rows after New Session: 2` is missing: the list was cleared |
| 10 | `test_unanswered_file_chooser_fails_its_test` | — | File windows not noted | `tests/support/dialog_guard.py:324` | The inner test is reported as `passed`, not `failed` |
| 11 | `test_box_that_never_came_fails_its_test` | — | The unused answers not looked at | `tests/conftest.py:838` | The inner test is reported as `passed`, not `failed` |
| 12 | `test_error_inside_a_button_fails_only_its_test` | — | `sys.excepthook` not held | `tests/support/fence.py:781` | `The run has nothing on test_button_raises`: Qt ended the whole inner run there |
| 12 | `test_error_inside_a_button_fails_only_its_test` | — | The errors that were noted not looked at after a test | `tests/conftest.py:830` | The inner test is reported as `passed`, not `failed` |
| 13 | `test_error_in_a_worker_thread_fails_only_its_test` | — | `threading.excepthook` not held | `tests/support/fence.py:781` | The report names the error of the `QThread`, but not `made-up error in a plain thread` |
| 13 | `test_error_in_a_worker_thread_fails_only_its_test` | — | The errors that were noted not looked at after a test | `tests/conftest.py:830` | The inner test is reported as `passed`, not `failed` |
| 14 | `test_late_result_meets_the_tests_own_stand_in` | — | The window not let work at the end of a test | `tests/conftest.py:974` | The next inner test met the box `Test Sent` itself, and nobody answered it |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | What was handed in is forgotten, not done | `tests/support/fence.py:690` | The first inner test is reported as `passed`, not `failed` |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | Not done after a body that failed | `tests/conftest.py:818` | The third report holds `what only follows from the failure`: it was done later, when the fixtures ended |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | The oldest first | `tests/support/fence.py:688` | The notes begin with `the older`, not with `the newer` |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | What it raises is swallowed | `tests/support/fence.py:694` | The second inner test is reported as `passed`, not `failed` |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | What it raises is reported on top of the body's own failure | `tests/conftest.py:837, 839` | The third report holds `what only follows from the failure` |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | An announced box that never came is reported on top of it | `tests/conftest.py:837` | The third report holds `announced and never came` |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | A skip treated like a failure | `tests/conftest.py:722` | The inner test that skips itself is reported as `skipped`, not `failed` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | `sys.excepthook` not held, as for the button | `tests/support/fence.py:781` | No inner test has a result: the run was ended |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | The records looked at only when the fence's own fixture ends | `tests/conftest.py:714` | The last line of the run: `5 failed, 22 passed, 3 skipped, 17 errors` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | What was handed in done only after the look | `tests/conftest.py:818, 841` | The last line of the run: `19 failed, 11 passed, 1 error` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | The window works before what was handed in is done | `tests/conftest.py:818, 823` | The last line of the run: `20 failed, 10 passed, 1 error` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | The window works only after the look | `tests/conftest.py:823, 841` | The last line of the run: `20 failed, 10 passed, 1 error` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | F5's two modules looked up in their packages, not by their whole names | `tests/support/fence.py:533` | The last line of the run: `2 failed, 3 passed, 25 errors` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | The app's log looked up in its package | `tests/support/fence.py:230` | The last line of the run is an error of the fence itself: `module 'utils' has no attribute 'logger'` |
| 16 | `test_run_goes_on_after_every_misbehaving_test` | — | The theme manager looked up in its package | `tests/support/fence.py:820` | The last line of the run: `2 failed, 3 passed, 25 errors` |
| 17 | `test_other_programs_are_refused_and_noted` | — | Python let through | `tests/support/fence.py:574` | `DID NOT RAISE OSError`: the third command ran |
| 17 | `test_other_programs_are_refused_and_noted` | — | Refused without noting | `tests/support/fence.py:578` | The list is empty instead of holding the three commands |
| 18 | `test_new_outlook_check_never_runs_for_real` | — | The name replaced only in `core.outlook_sender`, with both modules loaded before | `tests/support/fence.py:533` | No call from `ui.tab_send` is noted; the app's own function ran, and its `tasklist` was refused |
| 18 | `test_new_outlook_check_never_runs_for_real` | — | The name replaced only in `ui.tab_send` | `tests/support/fence.py:533` | The direct call is missing: `['ui.tab_send']` alone |
| 19 | `test_every_way_to_open_a_box_is_guarded` | QMenu.exec_, QMenu.exec | Menus not noted | `tests/support/dialog_guard.py:477` | Nothing is noted: `[]` instead of the menu |
| 19 | `test_every_way_to_open_a_box_is_guarded` | all 14 | No box noted at all | `tests/support/dialog_guard.py:256` | Nothing is noted: `[]` instead of the box |
| 19 | `test_every_way_to_open_a_box_is_guarded` | all 14 | `shown` gives the record itself, not a copy | `tests/support/dialog_guard.py:168` | `[]` instead of the box: the check could empty the record |
| 19 | `test_every_way_to_open_a_box_is_guarded` | all 14 | `unanswered()` always empty | `tests/support/dialog_guard.py:176` | `[]` instead of the box |
| 19 | `test_every_way_to_open_a_box_is_guarded` | all 14 | `titles()` always empty | `tests/support/dialog_guard.py:172` | `[]` instead of the title |
| 20 | `test_answers_go_to_the_box_with_that_title` | — | Answers handed out in order, whatever the title | `tests/support/dialog_guard.py:268` | The first reply is Yes instead of Cancel (`16384 != 4194304`) |
| 20 | `test_answers_go_to_the_box_with_that_title` | — | A title that only begins alike taken for the same | `tests/support/dialog_guard.py:268` | `Complete with Errors` gets the answer for `Complete`: Yes instead of Cancel |
| 20 | `test_answers_go_to_the_box_with_that_title` | — | `times` left aside | `tests/support/dialog_guard.py:127` | The last box counts as unanswered (`At index 4 diff: False != True`) |
| 21 | `test_a_reply_the_box_does_not_offer_is_no_answer` | — | Any announced reply taken | `tests/support/dialog_guard.py:302` | The answer is OK instead of No (`1024 == 65536`) |
| 22 | `test_a_test_that_undoes_its_patches_still_has_a_guard` | — | The notes of the whole run's guard not looked at | `tests/conftest.py:645, 765, 829` | The inner test is reported as `passed`, not `failed` |
| 22 | `test_a_test_that_undoes_its_patches_still_has_a_guard` | — | That guard not installed (run with `-o faulthandler_timeout=8`) | `tests/conftest.py:170` | `The run has nothing on test_patches_are_undone`: the box ended the whole inner run |
| 22 | `test_a_test_that_undoes_its_patches_still_has_a_guard` | — | Yes when nobody answers | `tests/support/dialog_guard.py:61` | The line `answer after the undo: No` is missing |
| 23 | `test_temporary_files_and_theme_do_not_leak` | second | The theme manager not reset | `tests/support/fence.py:820` | A theme manager is there at the start |
| 23 | `test_temporary_files_and_theme_do_not_leak` | second | The style sheet left in place | `tests/support/fence.py:827` | The app's light style sheet is there at the start |
| 23 | `test_temporary_files_and_theme_do_not_leak` | first, second | pytest not made to choose its own folder first (P25) | `tests/conftest.py:633` | `first`: `tmp_path` lies in the folder of the run. `second`: pytest's folder went away with the first test (`FileNotFoundError`) |
| 24 | `test_stuck_test_ends_the_run_with_a_list_of_threads` | — | `faulthandler_exit_on_timeout` taken out | `pytest.ini:6` | Exit code `None` instead of 1: the small copy had to end the run after 40 seconds |
| 25 | `test_stuck_end_after_a_failure_ends_the_run_too` | — | The hook `pytest_exception_interact` taken out | `tests/conftest.py:276` | Exit code `None` instead of 1 |
| 25 | `test_stuck_end_after_a_failure_ends_the_run_too` | — | `faulthandler_exit_on_timeout` taken out | `pytest.ini:6` | Exit code `None` instead of 1 |
| 25 | `test_stuck_end_after_a_failure_ends_the_run_too` | — | The hook sets the limit without ending the run | `tests/conftest.py:328` | Exit code `None` instead of 1 |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The data fence lifted together with the Outlook block | `tests/support/fence.py:474` | `'inside: data names': 0` instead of 7, and so afterwards |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The look-alikes left out when the switch is on | `tests/support/fence.py:419` | `'while loaded: look-alikes': 0` instead of 3 |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The look-alikes put back only when no error came | `tests/support/fence.py:474` | `'afterwards: look-alikes': 0` instead of 3 |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | What was loaded of the PC's own pywin32 stays | `tests/support/fence.py:479` | `'afterwards: parts of pywin32': ['win32com.client.gencache']` instead of `[]` |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The look-alikes' finder not put back after `real_outlook()` | `tests/support/fence.py:480` | `'afterwards: pythoncom anew from': 'copy'` instead of `'the fence'`: whoever loads it anew gets past the fence |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | Their finder stays inside `real_outlook()` | `tests/support/fence.py:471` | `'inside: pythoncom anew from': 'the fence'` instead of `'copy'`: T7 would get the look-alikes |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The switch lifts F15 as well | `tests/conftest.py:82` | `'in the check: platform': 'minimal'` instead of `'offscreen'` |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The switch lifts one half of F5 | `tests/support/fence.py:533` | `'in the check: new outlook': ['core.outlook_sender']`: the call through `ui.tab_send` is missing |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | The switch lifts F9 as well | `tests/conftest.py:841` | The inner test that leaves a box open is reported as passed |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on | A check in T7's file, named as `file::check`, not taken for T7 | `tests/conftest.py:272` | Nothing was seen (`{}`): the run was refused |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | off | `real_outlook()` works without the switch | `tests/support/fence.py:445` | `'the error: name': 'ValueError'`, that of its inside, instead of `'OutlookBlockedError'` |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | off | Every value of the switch counts as on | `tests/support/fence.py:92` | Nothing was seen (`{}`): with the value `0` the run was refused |
| 27 | `test_with_t7s_switch_on_no_other_file_runs` | all 3 | The refusal left out of `pytest_configure` | `tests/conftest.py:211` | Exit code 0 instead of 4: the inner tests ran |
| 27 | `test_with_t7s_switch_on_no_other_file_runs` | all 3 | Refused only in `pytest_collection_modifyitems` | `tests/conftest.py:211, 467` | `a test file was loaded`: `tests/test_other.loaded` |
| 28 | `test_decoy_data_folder_stays_untouched` | — | Only `USER_DATA_DIR` moved in `point_data_folder_at()` | `tests/support/fence.py:162` | `DECOY TEMPLATE` stands in the Template box |
| 28 | `test_decoy_data_folder_stays_untouched` | — | The handlers of the log left open in `reset_app_logger()` | `tests/support/fence.py:228` | The decoy's `logs/app.log` has grown |
| 28 | `test_decoy_data_folder_stays_untouched` | — | All names moved but `USER_DATA_DIR` | `tests/support/fence.py:161` | Only the listener notices: `os.mkdir` of the decoy folder, five times |
| 28 | `test_decoy_data_folder_stays_untouched` | — | The old `preferences.json` read there and forgotten | `tests/support/fence.py:160` | Only the listener notices: `open` of the decoy's `preferences.json` |
| 29 | `test_fence_with_a_hole_is_caught` | — | In the check itself: all seven names moved | `tests/test_safety_net_fence.py:1983` | Nothing of the decoy has changed: `'logs/app.log' in set()` |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | The lines left out | `tests/conftest.py:552` | No line at all instead of four |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | The note left out | `tests/conftest.py:549` | The line of G12 ends without `question 2` |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Any word taken in `closes_in` | `tests/support/constants.py:87` | `test_question_in_the_wrong_place` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Any other name taken in a marker | `tests/conftest.py:502` | `test_name_nobody_knows` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Any text taken as a gap | `tests/support/constants.py:85` | `test_two_gaps_in_one_marker` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Sorted as plain text | `tests/conftest.py:551` | G12 stands before G9 |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | A value without a name taken | `tests/conftest.py:506` | `test_value_without_a_name` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Only the nearest marker of a check looked at | `tests/conftest.py:470` | `test_wrong_one_above_a_right_one` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | A number taken for a text | `tests/conftest.py:503` | `test_quotes_forgotten` and `test_note_that_is_a_number` are not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | A number taken for a text in `note` alone | `tests/conftest.py:504` | `test_note_that_is_a_number` is not named |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | Wrong markers looked up for the list of `--collect-only` as well | `tests/conftest.py:546` | Exit code 3 instead of 4: an internal error in the place of the refusal |
| 30 | `test_list_of_marked_checks_says_what_closes_them` | — | The markers looked at only after `-m` has chosen | `tests/conftest.py:437` | Exit code 0 instead of 4: nobody saw the wrong ones |

### 28 checks the plan does not name

They write down what else the later parts rely on, the two holes that part A found in its own fence (own 4 and own 3;
plan, Section 16.4, rulings 1 and 2), from own 11 to own 21 what the five checkers found, own 22 and own 23 what three more
found when they looked at the repaired fence, and own 24 and own 25 what two found when they looked at the last repairs. Own
26 belongs to the file `conftest.py` at the top of the project; own 27 and own 28 came with the last points (plan, 16.6).

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | all 6 | The breaches not looked at after a test | `tests/conftest.py:926` | The words of the fence are missing from the report; the two that skip stay `skipped` |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | fails, fails as expected | The findings not added to the body's own failure | `tests/conftest.py:728` | The words of the fence are missing from the report |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | fails without a trace | They are added as a note, which pytest does not show behind such a failure | `tests/conftest.py:725` | The words of the fence are missing from the report |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | fails as expected, gives up | A test may expect to fail | `tests/conftest.py:466` | The inner test is reported as `skipped` (pytest's word for an expected failure), not `failed` |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | gives up | `xfail` switched off in `pytest_configure()` already, as by `--runxfail` | `tests/conftest.py:213, 466` | The words of the body itself are missing: `pytest.xfail()` did nothing, and the body went on |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | skips, skips as unittest does | A skip left a skip | `tests/conftest.py:723` | The inner test is reported as `skipped`, not `failed` |
| own 1 | `test_a_breach_counts_whatever_became_of_the_body` | skips as unittest does | The skip of `unittest` not known as one | `tests/conftest.py:721` | The same |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | Nothing looked at any more when the fence's own fixture ends | `tests/conftest.py:662` | What was handed in before the set-up failed was not done: `[] == ['done']` |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | The words in front left out for a test that a marker has skipped | `tests/conftest.py:767` | `Not by this test, whose body never ran:` is missing from its report |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | What the undoing of a test's patches sets off not looked at | `tests/conftest.py:675` | The inner test whose window goes with a patch has nothing to report: its box and its error were lost |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | Only the errors looked at that it sets off, not the boxes | `tests/conftest.py:675` | The box `Gone with its patch?` is missing from that report |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | before its first test | The attempts to reach Outlook forgotten when a test begins | `tests/conftest.py:645` | The first of the three findings is missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | before its first test | The refused programs forgotten when a test begins | `tests/conftest.py:645` | The second is missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | before its first test | The boxes nobody answered forgotten when a test begins | `tests/conftest.py:645` | The third is missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | before its first test | The words `Before this test began` left out | `tests/conftest.py:827` | All three are missing in this form |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | in the set-up of one test | The fixtures `gate` and `programs` empty the records they hand out | `tests/conftest.py:1027, 1033` | The attempt to reach Outlook and the program are missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | in the set-up of one test | The fixture `dialogs` forgives the boxes nobody has answered | `tests/conftest.py:1021` | The box is missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | after the last test | The hook `pytest_runtest_teardown` taken out | `tests/conftest.py:737` | The inner test passed: all three findings are missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | after the last test | That hook looks at the boxes alone | `tests/conftest.py:765` | The attempt to reach Outlook and the program are missing |
| own 3 | `test_a_fixture_of_a_whole_file_is_watched_too` | after the last test | That hook puts its words for a test whose body never ran in front of everything | `tests/conftest.py:766` | None of the three findings stands at the beginning of its line |
| own 4 | `test_programs_started_without_subprocess_are_refused_too` | all 5 | Refused without noting | `tests/support/fence.py:578` | The list is empty instead of holding the command |
| own 4 | `test_programs_started_without_subprocess_are_refused_too` | startfile | `os.startfile` left out of the list of events | `tests/support/constants.py:158` | Nothing is noted; Windows itself did not find the made-up file |
| own 4 | `test_programs_started_without_subprocess_are_refused_too` | multiprocessing | `_winapi.CreateProcess` left out of the list of events | `tests/support/constants.py:156` | `DID NOT RAISE OSError`: another Python ran |
| own 5 | `test_announced_answers_reach_the_app` | all 12 | An announced answer never found | `tests/support/dialog_guard.py:269` | The app gets the safe answer, or `was_answered` is false |
| own 6 | `test_two_files_for_a_window_that_takes_one_are_no_answer` | — | Any number of paths taken by every window | `tests/support/dialog_guard.py:322` | The app gets `C:/made-up/a.xlsx` instead of nothing |
| own 7 | `test_an_announced_menu_entry_is_chosen_as_by_a_click` | — | The entry chosen without its `trigger()` | `tests/support/dialog_guard.py:475` | The function behind the entry was not called: `[] == ['Remove']` |
| own 7 | `test_an_announced_menu_entry_is_chosen_as_by_a_click` | — | An entry chosen although it is greyed out | `tests/support/dialog_guard.py:472` | The menu gives back the entry instead of nothing |
| own 7 | `test_an_announced_menu_entry_is_chosen_as_by_a_click` | — | An announced entry that has not come yet is not told | `tests/support/dialog_guard.py:189` | `unused_answers()` is `[]` instead of `['Remove']` |
| own 8 | `test_small_copy_shields_its_programs` | — | The PC's own settings of pytest handed on | `tests/support/small_copy.py:233` | `PYTEST_ADDOPTS` and two more reach the program |
| own 8 | `test_small_copy_shields_its_programs` | — | The other settings of the PC handed on | `tests/support/small_copy.py:233` | T7's switch, `PYTHONSAFEPATH` and the others reach the program |
| own 8 | `test_small_copy_shields_its_programs` | — | T7's switch dropped from the names of those settings | `tests/support/constants.py:180` | It reaches the program |
| own 8 | `test_small_copy_shields_its_programs` | — | The output printed as it is | `tests/support/small_copy.py:264` | `UnicodeEncodeError`: the code page of this PC has no `⚠` |
| own 9 | `test_small_copy_blocks_outlook_a_second_way` | pythoncom, win32com.client | The files that block Outlook left out | `tests/support/small_copy.py:135` | `the PC's own pywin32 is within reach` (it was only looked for, nothing was loaded) |
| own 9 | `test_small_copy_blocks_outlook_a_second_way` | pythoncom, win32com.client | Their own folder not on the import path | `tests/support/small_copy.py:236` | The same, for the program that is started by its path |
| own 9 | `test_small_copy_blocks_outlook_a_second_way` | pythoncom, win32com.client | A switch may put something else in the place of that folder | `tests/support/small_copy.py:236` | The same |
| own 10 | `test_practice_fence_in_one_call` | beside a data folder | F1 left out of `apply_practice_fence()` | `tests/support/fence.py:898` | Exit code 0 instead of 4 |
| own 10 | `test_practice_fence_in_one_call` | clean folder | The data names not moved in `apply_practice_fence()` | `tests/support/fence.py:899` | `something was written beside the code`: `.app_data/logs/app.log` |
| own 10 | `test_practice_fence_in_one_call` | clean folder | F6 in the practice window as well | `tests/support/fence.py:903` | Exit code 1: `No test starts another program` for the harmless Python |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | Nobody looks whether the app's data folder has appeared | `tests/conftest.py:931` | The inner test is reported as `passed`, not `failed` |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | The names of a `config` loaded anew not moved | `tests/support/fence.py:160` | In the next inner test `USER_DATA_DIR` is `.app_data` beside the code |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | A `config` that was only taken out not looked for | `tests/support/fence.py:160` | The same, in the inner test after the one that takes it out |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | F5's stand-ins put in place once, not before every test | `tests/conftest.py:649` | After the app was loaded anew none of its two calls is noted: `[]`. Its own function ran, and its `tasklist` was refused |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | F5's two modules looked up in their packages, not by their whole names | `tests/support/fence.py:533` | The inner test after the one that takes the packages out ends in an error: `module 'core' has no attribute 'outlook_sender'` |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | The app's log looked up in its package | `tests/support/fence.py:230` | The same: `module 'utils' has no attribute 'logger'` |
| own 11 | `test_config_loaded_anew_is_noticed_and_fenced_again` | — | The theme manager looked up in its package | `tests/support/fence.py:820` | The same: `module 'utils' has no attribute 'theme_manager'` |
| own 12 | `test_look_alikes_come_back_when_they_are_taken_out` | — | Nobody hands them out again | `tests/support/fence.py:418` | The inner test is reported as `passed`: the app met the second lock of the copy, and nothing was noted |
| own 12 | `test_look_alikes_come_back_when_they_are_taken_out` | — | The breaches not looked at after a test | `tests/conftest.py:926` | The inner test is reported as `passed`, not `failed` |
| own 13 | `test_gate_asks_a_pretend_how_it_connects` | — | `connect(how)` never asked | `tests/support/fence.py:321` | The connection fails: the pretend itself was handed out |
| own 13 | `test_gate_asks_a_pretend_how_it_connects` | — | The word left out | `tests/support/fence.py:321` | The connection fails: `connect()` lacks its `how` |
| own 13 | `test_gate_asks_a_pretend_how_it_connects` | — | A new gate at every call of `install_outlook_stand_ins()` | `tests/support/fence.py:415` | `a second call must not lose the pretend` |
| own 13 | `test_gate_asks_a_pretend_how_it_connects` | — | That call leaves in place what stands under the three names already | `tests/support/fence.py:419` | `whatever stood under the three names must go` |
| own 14 | `test_run_stuck_while_a_file_is_loaded_ends_too` | — | No limit while the test files are loaded | `tests/conftest.py:215` | Exit code `None` instead of 1: the small copy had to end the run after 40 seconds |
| own 14 | `test_run_stuck_while_a_file_is_loaded_ends_too` | — | The limit set without ending the run | `tests/conftest.py:328` | Exit code `None` instead of 1 |
| own 14 | `test_run_stuck_while_a_file_is_loaded_ends_too` | — | `faulthandler_exit_on_timeout` taken out | `pytest.ini:6` | Exit code `None` instead of 1 |
| own 15 | `test_run_stuck_after_its_last_test_ends_too` | — | No limit after the last test | `tests/conftest.py:260` | Exit code `None` instead of 1 |
| own 15 | `test_run_stuck_after_its_last_test_ends_too` | — | The limit set without ending the run | `tests/conftest.py:328` | Exit code `None` instead of 1 |
| own 15 | `test_run_stuck_after_its_last_test_ends_too` | — | `faulthandler_exit_on_timeout` taken out | `pytest.ini:6` | Exit code `None` instead of 1 |
| own 16 | `test_run_that_dies_is_red_and_says_where` | sys.exit in a button | Nobody asks at the end of the program whether the run is still going | `tests/conftest.py:158` | Exit code 0 instead of 1 |
| own 16 | `test_run_that_dies_is_red_and_says_where` | worker thrown away, window kept to the end | Nobody listens to what Qt says | `tests/conftest.py:216` | Exit code 3221226505 instead of 1, and no reason |
| own 16 | `test_run_that_dies_is_red_and_says_where` | worker thrown away | The listener not put back after a test that has taken it away | `tests/conftest.py:665` | The same |
| own 16 | `test_run_that_dies_is_red_and_says_where` | second application | Nobody looks for a second application | `tests/conftest.py:842` | Exit code 3221225477 instead of 1: Qt crashed in the next test |
| own 16 | `test_run_that_dies_is_red_and_says_where` | second application | The application of the run made only for the first test that asks for one | `tests/conftest.py:173, 660, 842` | Exit code 0 instead of 1: the one that `main.main()` made was the first, and nobody was told |
| own 16 | `test_run_that_dies_is_red_and_says_where` | window kept to the end | Nobody listens any more when PyQt throws the application away, as before | `tests/conftest.py:94, 156` | Exit code 3221226505 instead of 1, and no reason, behind `1 passed` |
| own 16 | `test_run_that_dies_is_red_and_says_where` | window kept to the end | Python's hooks for errors that nobody caught not given back after a test | `tests/support/fence.py:785` | Exit code 0 instead of 1: the hook of a test that was over had taken the error, and nobody was told |
| own 16 | `test_run_that_dies_is_red_and_says_where` | worker thrown away | The note about a started worker keeps it alive | `tests/support/fence.py:737` | The next, harmless test is named: only when the notes were emptied for it did the worker go |
| own 17 | `test_t7s_switch_counts_only_from_the_start_of_the_run` | — | `real_outlook()` asks for the switch at the moment of the call | `tests/support/fence.py:444` | `DID NOT RAISE OutlookBlockedError` |
| own 17 | `test_t7s_switch_counts_only_from_the_start_of_the_run` | — | `real_outlook()` works without the switch | `tests/support/fence.py:445` | The same |
| own 18 | `test_nothing_is_left_on_the_application_or_the_current_folder` | first, second | The clipboard left as it is | `tests/support/fence.py:825` | It is `None`, as nobody has used it yet, and not empty |
| own 18 | `test_nothing_is_left_on_the_application_or_the_current_folder` | second | The clipboard made ready once, but never emptied | `tests/support/fence.py:825` | The text copied in the turn before is still there (`text/plain`) |
| own 18 | `test_nothing_is_left_on_the_application_or_the_current_folder` | second | Windows that wait to be deleted left waiting | `tests/support/fence.py:824` | The window of the turn before is still there |
| own 18 | `test_nothing_is_left_on_the_application_or_the_current_folder` | second | The current folder not put back | `tests/conftest.py:670` | The run stands in the `tmp_path` of the turn before |
| own 18 | `test_nothing_is_left_on_the_application_or_the_current_folder` | second | What a test has patched undone by pytest alone, after the fence | `tests/conftest.py:668` | The same: `monkeypatch.chdir()` leads back there |
| own 19 | `test_settings_of_pytest_are_those_of_the_plan` | — | `--disable-plugin-autoload` taken out | `pytest.ini:4` | `addopts` differs |
| own 19 | `test_settings_of_pytest_are_those_of_the_plan` | — | `--strict-markers` taken out | `pytest.ini:4` | `addopts` differs |
| own 19 | `test_settings_of_pytest_are_those_of_the_plan` | — | `-p no:cacheprovider` taken out | `pytest.ini:4` | `addopts` differs |
| own 19 | `test_settings_of_pytest_are_those_of_the_plan` | — | 30000 seconds instead of 300 | `pytest.ini:5` | `faulthandler_timeout` differs |
| own 19 | `test_settings_of_pytest_are_those_of_the_plan` | — | `faulthandler_exit_on_timeout` taken out | `pytest.ini:6` | It is missing |
| own 20 | `test_fingerprint_sees_every_change` | — | Only the size of a file looked at | `tests/support/fence.py:861` | The two fingerprints are the same |
| own 20 | `test_fingerprint_sees_every_change` | — | Nothing said about a folder that is not there | `tests/support/fence.py:858` | `DID NOT RAISE FileNotFoundError` |
| own 21 | `test_small_copy_ends_its_program_after_the_time_limit` | — | No time limit | `tests/support/small_copy.py:253` | Exit code 0 instead of `None`: the program ran to its own end |
| own 21 | `test_small_copy_ends_its_program_after_the_time_limit` | — | Its output through a pipe, as before | `tests/support/small_copy.py:247, 259` | `the other program was waited for` |
| own 22 | `test_error_of_a_window_left_behind_fails_one_test` | — | What earlier tests have left is cleared away before the hooks are held | `tests/conftest.py:642, 643` | `The run has nothing on test_meets_what_was_left_behind`: Qt ended the whole inner run there |
| own 22 | `test_error_of_a_window_left_behind_fails_one_test` | — | What comes of it told as if this test had caused it | `tests/conftest.py:645` | The words `Before this test began:` are missing |
| own 23 | `test_ctrl_c_is_heard_while_a_small_copy_works` | — | One long wait for the program, as before | `tests/support/small_copy.py:253` | `the program was waited for` |
| own 23 | `test_ctrl_c_is_heard_while_a_small_copy_works` | — | The program left alone when the run is stopped | `tests/support/small_copy.py:256` | `PermissionError`: it still lives and holds its file |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Nobody waits for a worker that a test has left at work | `tests/conftest.py:819` | The box that its end opens is missing from the report of its own test |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | One that is still at work after the wait not told | `tests/conftest.py:831` | The inner test that leaves it has nothing to report |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Waited for straight after the body as well | `tests/conftest.py:819` | `it is still at work: Worker` stands in the report of a test whose fixture held the worker, and let it go at its end |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The workers of an earlier test counted too | `tests/conftest.py:655` | The harmless inner test beside such a worker is reported as `failed` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The noting by a function of Python in the place of `start()` | `tests/support/fence.py:740` | The worker that a signal was to start never began: `TypeError: start(…)` in the place of the box |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The clock that a test has put in its place asked how long to wait | `tests/conftest.py:891` | The harmless inner test whose clock has no time left is reported as `failed` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The `isRunning()` that a test has put in the place of Qt's own asked | `tests/conftest.py:854` | The harmless inner test that has one is reported as `failed`: `it is still at work: Worker` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | An announced box judged straight after the body, although a worker is still at work | `tests/conftest.py:836` | The harmless inner test whose box comes with the end of its worker is reported as `failed`: `This box was announced and never came` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Only the worker noted that was started last | `tests/support/fence.py:737` | Of the two that a failing set-up leaves, the box of the older one is missing from its report |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Nobody waits when the set-up of the test has failed | `tests/conftest.py:819` | The boxes of both are missing from its report |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | One look that finds nobody at work is enough, with a pause of 0.3 seconds planted before each look, so that the gap is met every time | `tests/conftest.py:894, 896` | The box of the worker that is started by the end of another is missing. (With the same pause alone the check stays green, as it must) |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The window not let work while a worker is waited for | `tests/conftest.py:893` | The box of the older one is missing: only the window lets it go |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The pretend Outlook taken out before the workers are waited for | `tests/conftest.py:662` | The harmless inner test whose worker asks for it at its end is reported as `failed`: `Outlook was asked for, with no pretend one in place` |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Nobody looks what a test file makes while it is loaded | `tests/conftest.py:398` | No file is named: the inner run died |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Only an application looked for, not a window | `tests/conftest.py:429` | `tests.test_c_window` is not named |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Each file compared with the application of the run, not with what stood there before it | `tests/conftest.py:424` | The harmless `tests.test_d_harmless` is named as well |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | The application of a file that cannot be loaded goes with it | `tests/conftest.py:428` | No file is named, and nobody hears of the misspelt name: the inner run died |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | The refusal left out of the file `conftest.py` at the top | `conftest.py:69` | Exit code 0 instead of 4: the quick try beside the code ran |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | Only the first name on the command line looked at | `conftest.py:66` | The same, when a file in `tests/` is named before it |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | That file not taken along into the small copies | `tests/support/constants.py:168` | Exit code 0 instead of 4 |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | A worker that has worked on after its test, but has ended meanwhile, not told | `tests/conftest.py:832` | The inner test that leaves it has nothing to report |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Nobody waits for a worker that a test has left at work | `tests/conftest.py:819` | The same |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Not even a moment allowed | `tests/support/constants.py:47` | `Nobody has waited` stands in the report of a test whose worker needs a tenth of a second more |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | It is told on top of the body's own failure | `tests/conftest.py:832` | `Nobody has waited` stands behind that failure |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Nobody waits after a body that has failed | `tests/conftest.py:819` | The box that the end of its worker opens is missing from its report |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | The hook `pytest_keyboard_interrupt` taken out | `tests/conftest.py:219` | Exit code 1 instead of 2, and no report of the red test before it |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | The fence tells its findings all the same | `tests/conftest.py:676` | The same |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | It waits all the same | `tests/conftest.py:662` | The worker has come to its end: `tests/test_inner.waited_for` is there |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | What was handed in not done any more | `tests/conftest.py:662` | `tests/test_inner.ended` is missing |

### The two corrected tests (plan, Section 10.13)

| Test | The change | Where | The corrected test | What it says |
|---|---|---|---|---|
| `test_failed_init_keeps_start_disabled_and_refresh_reconnects` | Refresh does not connect again | `ui/tab_send.py:415` | red | `Timed out waiting for: reconnect` |
| `test_failed_init_keeps_start_disabled_and_refresh_reconnects` | The same, with the test as it was before | `ui/tab_send.py:415`; `tests/test_tab_send_startup.py:87, 100` | red | The same words: this the old test noticed already |
| `test_failed_init_keeps_start_disabled_and_refresh_reconnects` | A pause of 0.3 seconds after `self.done.emit(...)` | `ui/tab_send.py:129` | green, as it must be | — |
| `test_failed_init_keeps_start_disabled_and_refresh_reconnects` | The same pause, with the test as it was before | `ui/tab_send.py:129`; `tests/test_tab_send_startup.py:87, 100` | red | `Timed out waiting for: reconnect`: this is what the correction cures |
| `test_failed_init_keeps_start_disabled_and_refresh_reconnects` | The same pause, and the last step does not wait but only asks whether the second thread still runs | `ui/tab_send.py:129`; `tests/test_tab_send_startup.py:100` | red | It does (`isRunning()` is true): without the last step it would run on into the next test |
| `test_test_send_runs_off_the_ui_thread` | `run()` instead of `start()` | `ui/tab_send.py:567` | red | The email was sent in the window's own thread |
| `test_test_send_runs_off_the_ui_thread` | The same, with the test as it was before | `ui/tab_send.py:567`; `tests/test_tab_send_test_email.py:112` | red | The same: this the old test noticed already |
| `test_test_send_runs_off_the_ui_thread` | The button not switched on again | `ui/tab_send.py:572` | red | `Timed out waiting for: result handled` |
| `test_test_send_runs_off_the_ui_thread` | The same, with the test as it was before | `ui/tab_send.py:572`; `tests/test_tab_send_test_email.py:112` | green | The old test does not notice: this is what the correction adds |

**Is the corrected test really steady?** The pause above only imitates a slow moment. So the reconnect test was also
run on a processor that was kept busy: everything on one single processor, with two small programs that compute
without a pause and three test runs at a time.

| | Runs of the test | Failed |
|---|---|---|
| As it was | 1,500 | 6, each with `Timed out waiting for: reconnect` |
| Corrected | 1,500 | none |

(The corrected one also passed 300 of 300 on two busy processors; there the old one did not fail in 150 either. With the
fence as it now stands the corrected one passed 300 more on one busy processor.)

**Is the stuck end of `test_stuck_end_after_a_failure_ends_the_run_too` steady?** A checker had seen it red 14 times in 19
on a slow, busy processor, although the fence did its work: pytest needed too long to put the report of the inner failure
together. With 1.8 seconds planted in front of that failure it was red 3 times in 3 as it was, and green 3 times in 3 as
it is now, without that report. With the fence as it now stands, on one slow processor that three computing programs kept
busy, 78 runs of the checks about runs that stand still, die or are stopped, about test files that make something while
they are loaded, and about workers that nobody waited for were all green. The check about Ctrl+C was green in 120 more
runs there, and in 80 on the idle PC; that about a run which the person stops in 40 more. The whole suite was green there
as well, twice, beside two such programs, in 91 and in 238 seconds. None of the stuck runs needed more than 11 of its 40
seconds.
