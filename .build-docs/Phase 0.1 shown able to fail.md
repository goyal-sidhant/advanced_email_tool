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

---

## Part B: the helpers (27 and 28-12-2026)

The checks of `tests/test_safety_net_support.py` prove the pretend Outlook, the holds, the made-up office and the
driver of the window, on which all later checks stand. So nearly every change is made in these helpers; one is made in
the app, because only the app can make that mistake (row 6: a whole number read as `201.0`).

- **Green:** 140 passed on version 1.8.0: the 17 checks of the plan's Section 10.3 with their 47 variants, and 37 more
  with 93.
- **Red:** 162 changes, looked at through 224 results: 218 red, each for the reason its line gives, and 6 green
  because they had to be (such as the variant `first` where only the next test can notice a leak).
- Every one of the 140 variants has been red at least once. All changes were planted twice in the finished files, once
  on this PC as it is and once on two of its processors that three computing programs kept busy, because one of them
  had been green once by luck (plan, Section 16.7, ruling 11).
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Section 16.7.

### The checks of the plan's Section 10.3

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | The same email handed out by every `CreateItem` | `tests/support/fake_outlook.py:445` | `1 == 4` emails |
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | Always the window's own thread noted | `tests/support/fake_outlook.py:445` | The email sent from a thread of its own bears the number of the window's |
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | Always the first connection noted | `tests/support/fake_outlook.py:440` | `1 == 4`: the four emails name one connection |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | item kind | `CreateItem` takes any number | `tests/support/fake_outlook.py:621` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | mailbox number | The numbers in front of the mailbox not looked at | `tests/support/fake_outlook.py:765` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | mailbox missing | The right numbers without a mailbox do nothing, and nobody hears of it | `tests/support/fake_outlook.py:764` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | name set | An email takes any name that is set | `tests/support/fake_outlook.py:705` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | name read | An email answers to any name that is read | `tests/support/fake_outlook.py:712` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | picture tag | Any tag makes a picture of the letter | `tests/support/fake_outlook.py:823` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | another thread | A connection works in every thread | `tests/support/fake_outlook.py:598` | `DID NOT RAISE` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | once | `times` ignored: refused for ever | `tests/support/fake_outlook.py:541` | The second email is refused as well |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | address, once | `refuse()` does nothing | `tests/support/fake_outlook.py:239` | The email went out: `(True, 'Email sent successfully')` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | file | `refuse_attachment()` does nothing | `tests/support/fake_outlook.py:253` | The email went out: `(True, 'Email sent successfully')` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | missing file | A file that is not there is attached as an empty one | `tests/support/fake_outlook.py:470` | The email went out: `(True, 'Email sent successfully')` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | mailbox | `refuse_account()` does nothing | `tests/support/fake_outlook.py:274` | The email bears the mailbox: `'office@example.com' is None` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | connection | `refuse_connection()` does nothing | `tests/support/fake_outlook.py:262` | The app is connected: `(True, '')` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | address, once | `accept_everything()` does nothing | `tests/support/fake_outlook.py:282` | The last email is still refused |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | file | `accept_everything()` does nothing | `tests/support/fake_outlook.py:282` | The refusal before it still holds: `one.pdf` is refused as well |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | mailbox | `accept_everything()` does nothing | `tests/support/fake_outlook.py:282` | The last email has no mailbox either |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | connection | `accept_everything()` does nothing | `tests/support/fake_outlook.py:282` | The last attempt to connect is still refused |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | address | `accept()` does nothing | `tests/support/fake_outlook.py:243` | The email is still refused after `accept()` |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | file | In the name of a refused file brackets have a meaning of their own | `tests/support/fake_outlook.py:561` | The email with the file `two [1].pdf` went out |
| 3 | `test_pretend_outlook_refuses_what_it_is_told_to` | connection | A refused attempt to connect is not written down | `tests/support/fake_outlook.py:431` | No attempt stands there, but the app has made two |
| 4 | `test_pretend_outlook_holds_until_released` | sent, displayed, refused | A hold releases whoever comes at once | `tests/support/hold.py:161` | More emails were handed than the first |
| 4 | `test_pretend_outlook_holds_until_released` | connection | A hold releases whoever comes at once | `tests/support/hold.py:161` | `After the attempt to connect Start Sending is switched on: ✓ Online` |
| 4 | `test_pretend_outlook_holds_until_released` | refused | The refusal looked up before the email is held | `tests/support/fake_outlook.py:511, 518` | `Complete with Errors` should have come …; what came was `Complete` (Successfully sent 8 emails!) |
| 5 | `test_a_hold_nobody_releases_fails_its_test` | — | The holds that ran out not looked at by the fence | `tests/conftest.py:871` | The inner test is reported as `passed`, not `failed` |
| 5 | `test_a_hold_nobody_releases_fails_its_test` | — | A hold whose time is over ends in an error, and the email with it | `tests/support/hold.py:164` | The inner test fails in its body: `the worker did not go on by itself` |
| 6 | `test_made_up_office_is_what_the_plan_says` | — | Two flow clients with one code | `tests/support/dummy_office.py:61` | The rows of `clients_flow.xlsx` are not those of the plan |
| 6 | `test_made_up_office_is_what_the_plan_says` | — | One amount of the golden list mistyped | `tests/support/dummy_office.py:88` | The rows of `clients_golden.xlsx` are not those of the plan |
| 6 | `test_made_up_office_is_what_the_plan_says` | — | The app reads whole numbers as 201.0 | `core/excel_handler.py:177` | The codes are `201.0`, `202.0`, …: no file name holds these signs (spike SP5) |
| 7 | `test_driver_reaches_office_ready` | slow folder | The driver does not wait for the client folder | `tests/support/app_harness.py:1476` | `ready_to_send()` came back while the folder was still being read |
| 7 | `test_driver_reaches_office_ready` | all 3 | The driver does not wait for the workbook | `tests/support/app_harness.py:1476` | `clients_flow.xlsx was not loaded; the window holds None` |
| 8 | `test_driver_refuses_a_click_a_person_could_not_make` | not shown | Not looked whether the button is shown | `tests/support/app_harness.py:1052` | `DID NOT RAISE` |
| 8 | `test_driver_refuses_a_click_a_person_could_not_make` | greyed out | Not looked whether the button is greyed out | `tests/support/app_harness.py:1056` | `DID NOT RAISE` |
| 8 | `test_driver_refuses_a_click_a_person_could_not_make` | another tab in front | Not looked whether another tab is in front | `tests/support/app_harness.py:1054` | `DID NOT RAISE` |
| 9 | `test_driver_parks_at_a_pause` | one after the other, two windows | A run parks at its first pause, whichever was asked for | `tests/support/app_harness.py:317` | One email handed instead of three |
| 9 | `test_driver_parks_at_a_pause` | one after the other | A park holds for every later run too | `tests/support/app_harness.py:1153` | `Waited 5 seconds in vain for a worker to come to park_at_pause(5)`: the second run stood at pause 3 |
| 9 | `test_driver_parks_at_a_pause` | one after the other | `next_run` takes the run that is going | `tests/support/app_harness.py:1095` | `Waited 5 seconds in vain for the end of the run, which stands at park_at_pause(5)` |
| 9 | `test_driver_parks_at_a_pause` | two windows | `next_run` takes the run that is going | `tests/support/app_harness.py:1095` | `The run has pause 2 behind it already: it is at its pause 3` |
| 9 | `test_driver_parks_at_a_pause` | two windows | A park stops the run of another window | `tests/support/app_harness.py:1152` | `Waited 5 seconds in vain for the end of the run, which stands at park_at_pause(2)` |
| 10 | `test_restart_and_kill_differ` | kill parked, kill with an email in hand | `kill_and_restart()` closes the window normally | `tests/support/app_harness.py:2077` | The saved session is another one than before the kill |
| 10 | `test_restart_and_kill_differ` | kill with an email in hand | The dead run goes on writing into the data folder | `tests/support/app_harness.py:250` | The progress file is another one than before the kill |
| 10 | `test_restart_and_kill_differ` | restart with an email in hand | The dead run goes on writing into the data folder | `tests/support/app_harness.py:250` | The record says sent `[0, 1, 2]` |
| 10 | `test_restart_and_kill_differ` | kill with an email in hand, restart with an email in hand | The email in hand is dropped when the window ends | `tests/support/app_harness.py:2220` | Two emails were handed instead of three |
| 10 | `test_restart_and_kill_differ` | kill parked, kill with an email in hand | The run of a window that has ended goes on, neither cancelled nor cut off | `tests/support/app_harness.py:2249, 2251` | The progress file is another one than before the kill |
| 10 | `test_restart_and_kill_differ` | restart parked, restart with an email in hand | The run of a window that has ended goes on, neither cancelled nor cut off | `tests/support/app_harness.py:2249, 2251` | The record says that all eight were sent |
| 10 | `test_restart_and_kill_differ` | kill parked, kill with an email in hand | The window that has died is not hidden | `tests/support/app_harness.py:2078` | The old window is still shown |
| 10 | `test_restart_and_kill_differ` | all 4 | The new window is not shown | `tests/support/app_harness.py:2101` | The new window is hidden |
| 11 | `test_only_progress_saves_fail_when_told` | — | Every save fails while the switch is on | `tests/support/app_harness.py:187` | `PermissionError` at the save of another file |
| 11 | `test_only_progress_saves_fail_when_told` | — | No save fails | `tests/support/app_harness.py:187` | `DID NOT RAISE` |
| 11 | `test_only_progress_saves_fail_when_told` | — | `times` ignored | `tests/support/app_harness.py:153` | `PermissionError` at the second save as well |
| 12 | `test_driver_leaves_no_thread_and_no_timer_behind` | — | `finish()` does not wait for the threads | `tests/support/app_harness.py:430` | A thread still runs when `finish()` has come back |
| 12 | `test_driver_leaves_no_thread_and_no_timer_behind` | — | The auto-save timers are not stopped | `tests/support/app_harness.py:2246` | The auto-save timer still runs |
| 13 | `test_drivers_stand_ins_end_with_the_test` | second | The pause put in place by plain assignment, not through `monkeypatch` | `tests/support/app_harness.py:249` | `the pause` is not the app's own any more |
| 13 | `test_drivers_stand_ins_end_with_the_test` | second | `.finish` not handed to `at_end_of_test()` | `tests/support/app_harness.py:593` | The auto-save timer of the first turn's window still runs |
| 13 | `test_drivers_stand_ins_end_with_the_test` | first, second | The pause put in place as a plain function, not as a static method | `tests/support/app_harness.py:249` | `is_static` is false while the driver runs |
| 14 | `test_readings_wait_at_their_hold` | workbook | The reading of a workbook does not wait at its hold | `tests/support/app_harness.py:343` | Nobody has come to the hold |
| 14 | `test_readings_wait_at_their_hold` | folder before its first file, folder after three files | The reading of a folder does not wait at its hold | `tests/support/app_harness.py:375` | Nobody has come to the hold |
| 14 | `test_readings_wait_at_their_hold` | folder after three files | It waits at the first file, whatever `after_files` says | `tests/support/app_harness.py:378` | No client of rows 0 to 2 has a file |
| 14 | `test_readings_wait_at_their_hold` | folder after three files | The files are handed out as Windows lists them | `tests/support/app_harness.py:377` | The first three files are those of 208, 207 and 206 |
| 15 | `test_profile_brings_the_folder_before_the_workbook` | — | `load_profile()` does not hold the workbook back | `tests/support/app_harness.py:1819` | `the workbook was opened` comes first |
| 16 | `test_end_of_a_test_is_silent` | last pause | A run held in a pause simply goes on, neither cancelled nor cut off | `tests/support/app_harness.py:2249, 2251` | The last email was handed: eight instead of seven |
| 16 | `test_end_of_a_test_is_silent` | last send, test email | The workers are left joined to their window when they are let go | `tests/support/app_harness.py:2254` | A box came after `finish()`: `Complete with Errors`, or `Test Failed` |
| 16 | `test_end_of_a_test_is_silent` | last send, test email | The email in hand goes out | `tests/support/app_harness.py:428` | One email more was handed |
| 16 | `test_end_of_a_test_is_silent` | connection, folder | Only those are let go that already stand at their hold (and a worker that is cut off still comes to one) | `tests/support/app_harness.py:371, 383, 426, 2271`; `tests/support/fake_outlook.py:356, 430` | `Waited 5 seconds in vain for the threads of a window that has ended` |
| 17 | `test_a_run_nobody_waited_for_fails_its_test` | run, test email | Not looked whether a run or a test email still goes | `tests/support/app_harness.py:421` | `DID NOT RAISE` |
| 17 | `test_a_run_nobody_waited_for_fails_its_test` | test email | Looked only at runs | `tests/support/app_harness.py:2296` | `DID NOT RAISE` |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_hold_says_what_has_happened` | released early | A release before anybody has come is forgotten | `tests/support/hold.py:160` | The worker still stands there after 5 seconds |
| own 1 | `test_hold_says_what_has_happened` | reached by the window | It also waits in the window's own thread | `tests/support/hold.py:155` | `DID NOT RAISE`, after the test itself had stood still for 30 seconds |
| own 1 | `test_hold_says_what_has_happened` | nobody comes | A wait that was in vain says nothing | `tests/support/hold.py:106` | `DID NOT RAISE` |
| own 1 | `test_hold_says_what_has_happened` | something still queued | The window does not handle what is still queued once the hold is reached | `tests/support/hold.py:213` | What the worker had told before the hold was not heard |
| own 2 | `test_pretend_outlook_counts_what_waits` | emails | An email is counted when it is created, not when it is handed over | `tests/support/fake_outlook.py:447, 509` | `Waited 5 seconds in vain for a worker to come to hold_send(2)` |
| own 2 | `test_pretend_outlook_counts_what_waits` | emails | `release_holds()` always drops the email in hand | `tests/support/fake_outlook.py:357` | The email to `chandra@example.com`, which was held, is missing |
| own 2 | `test_pretend_outlook_counts_what_waits` | attempts to connect | Only the last `hold_connection()` holds | `tests/support/fake_outlook.py:329` | `Waited 5 seconds in vain for a worker to come to hold_connection()` |
| own 2 | `test_pretend_outlook_counts_what_waits` | emails | `sent_to()` in the order in which the emails went out | `tests/support/fake_outlook.py:202` | `deepak@example.com` comes first, whose email was created later |
| own 2 | `test_pretend_outlook_counts_what_waits` | emails | `accept_everything()` lets the holds go as well | `tests/support/fake_outlook.py:284` | The held email has gone out as well |
| own 2 | `test_pretend_outlook_counts_what_waits` | emails | An email that comes to its hold only after the end of the test is not dropped | `tests/support/fake_outlook.py:511` | The email went out |
| own 3 | `test_holds_are_let_go_when_their_test_ends` | second | The fixture `outlook` does not let its holds go | `tests/conftest.py:992` | The thread of the first turn still stands at its hold |
| own 3 | `test_holds_are_let_go_when_their_test_ends` | second | The fixture `outlook` lets them go without dropping the email in hand | `tests/conftest.py:992` | `'send' == 'send dropped'`: the email of the first turn went out after its end |
| own 3 | `test_holds_are_let_go_when_their_test_ends` | first | A hold releases whoever comes at once | `tests/support/hold.py:161` | The email went out at once |
| own 4 | `test_pretend_outlook_has_the_mailboxes_of_now` | — | The list of mailboxes not copied | `tests/support/fake_outlook.py:175` | A mailbox added to the test's own list has appeared in the pretend Outlook |
| own 4 | `test_pretend_outlook_has_the_mailboxes_of_now` | — | The app is always told that Outlook is online | `tests/support/fake_outlook.py:645` | The app takes the pretend Outlook for online |
| own 4 | `test_pretend_outlook_has_the_mailboxes_of_now` | — | The app gets the mailboxes of the first look | `tests/support/fake_outlook.py:666` | `The mailbox second@example.com is not offered in Send from` |
| own 4 | `test_pretend_outlook_has_the_mailboxes_of_now` | — | `refresh_mailboxes()` does not wait for a new attempt to connect | `tests/support/app_harness.py:857` | `⏳ Connecting to Outlook…` in the place of `✓ Online` |
| own 5 | `test_window_that_ends_leaves_unused_holds_in_force` | closed, died | A window that ends lets go every hold of the test | `tests/support/app_harness.py:2220` | The new window is connected already: its attempt was not held |
| own 5 | `test_window_that_ends_leaves_unused_holds_in_force` | died | The run of a dead window goes on, neither cancelled nor cut off | `tests/support/app_harness.py:2249, 2251` | The dead run has used up the hold of the next attempt to connect |
| own 6 | `test_worker_cut_off_while_it_connects_does_not_get_through` | — | A worker that is cut off may connect by the second way | `tests/support/fake_outlook.py:430, 444` | `3 == 2`: the dead run has created one more email |
| own 7 | `test_made_up_office_writes_more_lists` | — | `write_list()` passes over a blank row | `tests/support/dummy_office.py:316` | The blank row is missing |
| own 7 | `test_made_up_office_writes_more_lists` | — | `rewrite_sheet()` does not mind when nothing was changed | `tests/support/dummy_office.py:370` | `DID NOT RAISE` |
| own 7 | `test_made_up_office_writes_more_lists` | — | `rewrite_sheet()` changes other parts of the workbook as well | `tests/support/dummy_office.py:372` | Every part of the workbook is another one |
| own 8 | `test_made_up_office_writes_more_files` | — | `write_files()` gives every file the same content | `tests/support/dummy_office.py:404` | `1 == 3`: the files are all alike |
| own 9 | `test_made_up_office_keeps_what_is_there` | — | `keep=True` writes every file anew | `tests/support/dummy_office.py:253` | The files the person had changed are the old ones again |
| own 10 | `test_made_up_profile_is_like_one_of_the_app` | everything, nothing | One key of a made-up profile misspelt | `tests/support/dummy_office.py:463` | The two files have other keys |
| own 10 | `test_made_up_profile_is_like_one_of_the_app` | nothing | A path that is left out written as null | `tests/support/dummy_office.py:478` | `None` where the app writes an empty text |
| own 11 | `test_made_up_office_can_be_written_by_hand` | — | Started by hand, it does not find the app's `config.py` | `tests/support/dummy_office.py:522` | `ModuleNotFoundError: No module named 'config'` |
| own 12 | `test_fixtures_give_an_empty_office_window` | — | The fixture `app` hands out a window that is ready to send | `tests/conftest.py:1009` | The window holds the flow list |
| own 13 | `test_driver_reaches_every_campaign` | other | The other list with the client folder of the flow list | `tests/support/app_harness.py:905` | The clients of the other list have no file of their own |
| own 13 | `test_driver_reaches_every_campaign` | golden and | The Universal BCC always typed before the letter | `tests/support/app_harness.py:914` | The Universal BCC stood in its box when the letter was taken over |
| own 13 | `test_driver_reaches_every_campaign` | golden or | The Universal BCC always typed after the letter | `tests/support/app_harness.py:911` | The box was still empty when the letter was taken over |
| own 13 | `test_driver_reaches_every_campaign` | golden or, golden and | The Universal BCC of the campaign before stays | `tests/support/app_harness.py:899` | Back at the flow list, `records@example.com` still stands in the box |
| own 13 | `test_driver_reaches_every_campaign` | all 3 | The two switches for files left as they are | `tests/support/app_harness.py:922` | Back at the flow list, both switches are still off |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a button that is greyed out | Not looked whether the button is greyed out | `tests/support/app_harness.py:1056` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a list that cannot be loaded | `load_list()` does not look whether the list has arrived | `tests/support/app_harness.py:630` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a heading that is not there | `load_list()` does not look at the column boxes | `tests/support/app_harness.py:633` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a choice the app does not know | `whole_mapping()` takes any key | `tests/support/dummy_office.py:152` | Another failure, which does not name the key |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a heading in other capitals, a sheet that is not there, a saved list that is not there | An entry that is not offered is passed over | `tests/support/app_harness.py:1620` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the sheet that is shown | `choose_sheet()` does not mind the sheet that is shown already | `tests/support/app_harness.py:1571` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a start before the first row | `apply_start()` does not look what the boxes have taken | `tests/support/app_harness.py:1555` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a letter nobody takes over | `compose()` does not look whether the letter was taken over | `tests/support/app_harness.py:672` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a folder that is not there | `set_attachments()` does not mind a folder the app has not taken | `tests/support/app_harness.py:710` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a row the search hides | `tick()` passes over a row that is not in the table | `tests/support/app_harness.py:736` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | Select All beside a search | `tick_all()` does not look who is ticked | `tests/support/app_harness.py:751` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | Preview of an unticked client | `preview()` shows whoever is chosen when the client is not offered | `tests/support/app_harness.py:1760` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the email of an unticked client | `file_names()` takes the row for the place among the emails | `tests/support/app_harness.py:1368` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a campaign that is not there | `ready_to_send()` does not mind a campaign that is not there | `tests/support/app_harness.py:916` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a list nobody loads | `wait_for_list()` waits only for the end of the reading | `tests/support/app_harness.py:1502` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | no attempt to connect | `wait_connection_end()` does not mind that nobody has tried | `tests/support/app_harness.py:829` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a connection that is refused, a connection that is not refused | `connect_outlook()` does not look at Start Sending | `tests/support/app_harness.py:816` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a mailbox that is not offered | `choose_mailbox()` leaves the box as it is when the mailbox is not offered | `tests/support/app_harness.py:870` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the end of no run, the pauses of no run | No words for a window without a run | `tests/support/app_harness.py:1166` | `AttributeError: 'NoneType' object has no attribute …` in the place of plain words |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the end of no test email | `wait_test_email_end()` does not mind that none was sent | `tests/support/app_harness.py:1207` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a kind of work that is not noted | `threads()` gives an empty list for a word it does not know | `tests/support/app_harness.py:1988` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | half the name of a menu entry | An entry of the menus that is not there is passed over | `tests/support/app_harness.py:1867` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a menu entry that is greyed out | A greyed-out entry of the menus is chosen all the same | `tests/support/app_harness.py:1868` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a timer that stands still | `fire_auto_save()` fires a timer that stands still | `tests/support/app_harness.py:1884` | The timer has fired all the same |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a damaged progress file | A progress file that cannot be read counts as none | `tests/support/app_harness.py:476` | `DID NOT RAISE` |
| own 15 | `test_wait_for_a_run_says_what_came_instead` | it still goes | A wait that was in vain says nothing | `tests/support/hold.py:106` | The driver goes on as if the run had ended |
| own 15 | `test_wait_for_a_run_says_what_came_instead` | it still goes | The hold at which the run stands is not named | `tests/support/app_harness.py:1260` | The words `which stands at hold_send(2)` are missing |
| own 15 | `test_wait_for_a_run_says_what_came_instead` | another box, no box, it came before | Not looked whether the box has come | `tests/support/app_harness.py:1226` | `DID NOT RAISE` |
| own 15 | `test_wait_for_a_run_says_what_came_instead` | it came before | A box that had come before the wait is not told | `tests/support/app_harness.py:1243` | The words `It had come already, before anybody waited for it` are missing |
| own 16 | `test_progress_file_is_not_read_while_it_is_written` | another window | The driver looks only at the runs of its own window | `tests/support/app_harness.py:1319` | `DID NOT RAISE` |
| own 16 | `test_progress_file_is_not_read_while_it_is_written` | its own window, another window | Not looked whether a run is going | `tests/support/app_harness.py:1339` | `DID NOT RAISE` |
| own 17 | `test_run_whose_end_nobody_has_seen_fails_its_test` | — | A run whose thread has ended, and whose end the window has not handled yet, counts as waited for | `tests/support/app_harness.py:2293` | `DID NOT RAISE` |
| own 18 | `test_refused_save_of_the_progress_is_printed` | — | A save that Windows has refused is not printed | `tests/support/app_harness.py:1325` | `0 == 1` lines |
| own 18 | `test_refused_save_of_the_progress_is_printed` | — | Those the test has asked for are printed as well | `tests/support/app_harness.py:1322` | `2 == 1` lines |
| own 18 | `test_refused_save_of_the_progress_is_printed` | — | Printed as it stands, with signs that not every command window can show | `tests/support/app_harness.py:1324` | The Hindi word of the path stands there as it is |
| own 19 | `test_restart_says_when_it_goes_another_way` | the window stays open | `close_normally()` does not look whether the window has closed | `tests/support/app_harness.py:2020` | `True is False` |
| own 19 | `test_restart_says_when_it_goes_another_way` | the question comes, the question does not come | Not looked whether the restore question has come | `tests/support/app_harness.py:2109` | `DID NOT RAISE` |
| own 20 | `test_restart_comes_back_when_everything_is_in_place` | workbook | A restart does not wait for the readings | `tests/support/app_harness.py:2112` | `restart()` came back while the list was still being read |
| own 20 | `test_restart_comes_back_when_everything_is_in_place` | folder | A restart does not wait for the readings | `tests/support/app_harness.py:2112` | `restart()` came back while the folder was still being read |
| own 20 | `test_restart_comes_back_when_everything_is_in_place` | connection | A restart does not wait for the connection | `tests/support/app_harness.py:2113` | `restart()` came back while the window was still connecting |
| own 21 | `test_every_text_is_what_a_person_sees` | — | Hidden parts are read as well | `tests/support/app_harness.py:500` | `BCC: hidden` stands among the texts |
| own 21 | `test_every_text_is_what_a_person_sees` | — | Of a drop-down box the whole list is read | `tests/support/app_harness.py:509` | `behind it` stands among the texts |
| own 21 | `test_every_text_is_what_a_person_sees` | — | The letter is missing among the texts | `tests/support/app_harness.py:513` | `Dear Asha, …` is missing among the texts |
| own 22 | `test_preview_shows_what_holds_now` | — | `preview()` does not open the tab afresh when it is in front | `tests/support/app_harness.py:1756` | The subject is that of before |
| own 22 | `test_preview_shows_what_holds_now` | — | The letter is missing among the texts | `tests/support/app_harness.py:513` | The letter does not stand in `every_text` |
| own 23 | `test_set_up_shows_every_change` | all 11 | `set_up()` remembers its first answer | `tests/support/app_harness.py:1949, 1963` | `set()`: nothing seems to have changed |
| own 24 | `test_ticks_in_the_app_and_on_screen` | — | `ticked(on_screen=True)` gives what the app holds | `tests/support/app_harness.py:772` | Row 3, which the search hides, counts as seen |
| own 25 | `test_progress_history_keeps_what_was_wiped` | — | `progress_history()` gives only what still stands there | `tests/support/app_harness.py:1402` | `✓ Outlook connected` is missing |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `pauses()` always means the newest run | `tests/support/app_harness.py:1113` | Five pauses in the place of two |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `wait_run_end()` always waits for the newest run | `tests/support/app_harness.py:1195` | `Waited 5 seconds in vain for the end of the run, which stands at park_at_pause(5)` |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `park_at_pause()` always means the next run | `tests/support/app_harness.py:1095` | `Waited 5 seconds in vain for a worker to come to park_at_pause(7)` |
| own 27 | `test_threads_tell_who_did_the_work` | — | Always the window's own thread noted for a reading | `tests/support/app_harness.py:341` | The list seems to have been read in the window's own thread |
| own 27 | `test_threads_tell_who_did_the_work` | — | Only one of the two ways to read a workbook noted | `tests/support/app_harness.py:251` | One reading instead of two |
| own 28 | `test_other_tabs_do_what_their_names_say` | — | `test_matching()` gives the title with its code | `tests/support/app_harness.py:1683` | `<b>Matched Files for: 201</b>` |
| own 28 | `test_other_tabs_do_what_their_names_say` | — | `load_saved_list()` chooses the list, but does not click Load | `tests/support/app_harness.py:1731` | All eight are still ticked |
| own 28 | `test_other_tabs_do_what_their_names_say` | — | `new_session()` clicks Yes, whatever the answer | `tests/support/app_harness.py:1779` | After No the window is empty |
| own 29 | `test_driver_waits_for_a_reading_that_another_one_starts` | — | No second look whether the end of one reading has started another | `tests/support/app_harness.py:1480` | `browse_list()` came back while the folder was still being read |
| own 30 | `test_every_way_to_read_a_workbook_waits` | — | Only the reading by Browse… can be held | `tests/support/app_harness.py:342` | Nobody has come to the hold |
| own 30 | `test_every_way_to_read_a_workbook_waits` | — | The hold that was asked for last stops the next reading of a workbook | `tests/support/app_harness.py:343` | The second hold was reached, and the first was not |
| own 31 | `test_reading_of_a_small_folder_waits_at_its_end` | — | A folder with fewer files than the hold wants is read to its end | `tests/support/app_harness.py:378` | Nobody has come to the hold |
| own 31 | `test_reading_of_a_small_folder_waits_at_its_end` | — | The hold that was asked for last stops the next reading of a folder | `tests/support/app_harness.py:375` | The second hold was reached, and the first was not |
| own 32 | `test_held_folder_hands_out_its_files_by_name` | — | The files of a held folder come by their whole path | `tests/support/app_harness.py:377` | `201_a.pdf` comes first, not `201_0.pdf`, which lies in a subfolder |
| own 32 | `test_held_folder_hands_out_its_files_by_name` | — | Capitals count in the order of a held folder | `tests/support/app_harness.py:377` | `201_B.pdf` comes before `201_a.pdf` |
| own 33 | `test_profile_holds_no_later_reading` | no workbook is named, answered with No | The hold of `load_profile()` is left behind when no workbook is read | `tests/support/app_harness.py:1826` | The next reading has met the old hold, not the one of the test |
| own 34 | `test_files_for_everyone_are_touched_only_when_they_differ` | — | The files for everyone are always set anew | `tests/support/app_harness.py:707` | `['changed'] == []` |
| own 35 | `test_failing_saves_hold_for_every_window` | — | Every window has stand-ins of its own | `tests/support/app_harness.py:264` | `PermissionError`, although the switch is off: that of the second window is still on |
| own 36 | `test_switch_for_failing_saves_works_without_a_driver` | — | `put_back()` does not know its own function again | `tests/support/app_harness.py:165` | The app's own function is not back in its place |
| own 36 | `test_switch_for_failing_saves_works_without_a_driver` | — | `fails` does not count | `tests/support/app_harness.py:159` | `fails` is still true after the one save that was to fail |
| own 37 | `test_finish_may_come_early_and_twice` | — | `finish()` ends only its own window | `tests/support/app_harness.py:2206` | The second window is still shown |
| own 37 | `test_finish_may_come_early_and_twice` | — | The small timers of a window not stopped | `tests/support/app_harness.py:2247` | The timer of the Compose tab still runs |
| own 37 | `test_finish_may_come_early_and_twice` | — | `start()` does not put the pretend Outlook it is given into the gate | `tests/support/app_harness.py:589` | The emails of the last window went to the pretend Outlook of the others |

---

## Part B: the send flow (28-12-2026)

The checks of `tests/test_safety_net_send_flow.py` write down what the app does, so every change below is made in the app.

- **Green:** 80 passed on version 1.8.0: the 35 checks of the plan's Section 10.4 with their 66 variants, and 12 more with
  14. The corrected test of `tests/test_send_batch.py` passes as well.
- **Red:** 127 changes, looked at through 172 results: 161 red, each for the reason its line gives, and 11 green
  because they had to be (such as `no` when the run is cancelled only after a Yes). The green ones have no line of their own.
- Every one of the 80 variants has been red at least once. All changes were planted in the finished checks.
- Where the break that a row of the plan names turns only some of its variants red, other lines show the rest.
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Section 16, with the records of this part.

### The checks of the plan's Section 10.4

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_full_run_from_start_to_complete` | — | The last email left out | `core/outlook_sender.py:478` | Seven clients were handed theirs: `harsha@example.com` is missing |
| 1 | `test_full_run_from_start_to_complete` | — | The files put into the email in the other order | `core/email_builder.py:289` | The own file comes first and the notice behind it |
| 1 | `test_full_run_from_start_to_complete` | — | The mailbox not handed to the record at Start | `ui/tab_send.py:611` | The progress file names no mailbox |
| 1 | `test_full_run_from_start_to_complete` | — | A finished run stays open in the record | `data/checkpoint.py:197` | The progress file says `in_progress` |
| 2 | `test_standard_start_cancelled` | — | Resume not shown after a Cancel | `ui/tab_send.py:748` | `'resume': 'hidden'` instead of `Resume Previous` |
| 2 | `test_standard_start_cancelled` | — | `Completed` written only when the run has reached its end (the pin, G116) | `ui/tab_send.py:743` | The line `✓ Completed: …` is missing |
| 3 | `test_standard_start_stopped` | — | `Completed` written only when the run has reached its end (the pin, G116) | `ui/tab_send.py:743` | The line `⚠ Completed: …` is missing |
| 3 | `test_standard_start_stopped` | — | The run stops after four failures, not three | `core/outlook_sender.py:438` | `Sending Stopped` should have come at the end of the run; what came was `Complete with Errors` |
| 4 | `test_standard_start_with_errors` | — | Retry not shown | `ui/tab_send.py:773` | `'retry': 'hidden'` instead of `↻ Retry 2 Failed` |
| 4 | `test_standard_start_with_errors` | — | A run with failures not saved as `completed` (the pin, G75) | `ui/tab_send.py:733` | The progress file says `interrupted` |
| 4 | `test_standard_start_with_errors` | — | No pause after a refused email | `core/outlook_sender.py:522` | Five pauses instead of seven |
| 5 | `test_buttons_in_every_state` | running | Cancel left off during a run | `ui/tab_send.py:624` | `'cancel': 'greyed out: ⬛ Cancel'` |
| 5 | `test_buttons_in_every_state` | cancelling | Cancel left off during a run | `ui/tab_send.py:624` | ``Nobody could click `Cancel` now: it is greyed out`` |
| 5 | `test_buttons_in_every_state` | built, connecting, refused, ready | Resume shown from the beginning | `ui/tab_send.py:360` | `'resume': 'Resume Previous'` instead of `hidden` |
| 5 | `test_buttons_in_every_state` | stopped, complete, with errors, after preview mode | Cancel left on at the end of a run | `ui/tab_send.py:737` | `'cancel': '⬛ Cancel'`, which can be clicked |
| 5 | `test_buttons_in_every_state` | worker error | Cancel left on after an error outside an email | `ui/tab_send.py:808` | `'cancel': '⬛ Cancel'`, which can be clicked |
| 5 | `test_buttons_in_every_state` | cancelled, cancelled with a failure, stopped, complete, with errors, after preview mode | The mailbox, the delay and Preview mode stay greyed out after a run | `ui/tab_send.py:738` | The three boxes are greyed out |
| 5 | `test_buttons_in_every_state` | built, connecting, refused | The line beside the mailbox never changed until Outlook is connected | `ui/tab_send.py:188, 377, 396` | The line is empty |
| 5 | `test_buttons_in_every_state` | after preview mode | The tick at Preview mode taken away at the end of a run | `ui/tab_send.py:741` | `'preview': 'unticked'` |
| 5 | `test_buttons_in_every_state` | cancelled with a failure, stopped, with errors | Retry does not say how many | `ui/tab_send.py:772` | `'retry': '↻ Retry Failed'` |
| 5 | `test_buttons_in_every_state` | running, cancelling | The test button switched off during a run (the pin, G40) | `ui/tab_send.py:624` | `'test': 'greyed out: 📧 Send Test Email First'` |
| 5 | `test_buttons_in_every_state` | worker error | Start left off after an error outside an email | `ui/tab_send.py:807` | `'start': 'greyed out: ▶ Start Sending'` |
| 6 | `test_run_continued_after_a_restart` | — | No look for an unfinished run when the tab is opened | `ui/tab_send.py:464` | Resume is hidden |
| 7 | `test_pre_send_summary` | some without | Every email counted as one with files | `ui/tab_send.py:482` | `With attachments: 8` instead of `6` |
| 7 | `test_pre_send_summary` | all | The red line also when nobody goes without | `ui/tab_send.py:491` | `⚠ 0 without attachments` |
| 7 | `test_pre_send_summary` | some without | View List names every client | `ui/tab_send.py:489` | The box begins with `1. asha@example.com` |
| 8 | `test_notice_for_everyone_hides_missing_client_files` | — | Only emails with a file of the client counted | `ui/tab_send.py:482` | `With attachments: 6` instead of `8` |
| 9 | `test_chosen_mailbox_is_used` | — | The mailbox not selected at Start | `ui/tab_send.py:604` | All eight go from `office@example.com` |
| 10 | `test_refused_mailbox_sends_from_the_default_one` | — | A refused mailbox is a failed email | `core/outlook_sender.py:318` | `Complete` should have come at the end of the run; what came was `Complete with Errors` |
| 11 | `test_no_mailbox_found` | from the start | Start left off when there is no mailbox | `ui/tab_send.py:391` | `After the attempt to connect Start Sending is greyed out: ✓ Online` |
| 11 | `test_no_mailbox_found` | after a Refresh that failed | The chosen mailbox forgotten together with the old list | `core/outlook_sender.py:162` | No test email went: the app has no mailbox to send it from |
| 11 | `test_no_mailbox_found` | from the start, after a Refresh that failed | The empty list of mailboxes not told in the box | `ui/tab_send.py:433` | The box is empty |
| 12 | `test_mailbox_is_taken_by_its_place_in_outlooks_list` | — | The mailbox looked up in Outlook by its address | `core/outlook_sender.py:315` | All eight go from `second@example.com` |
| 13 | `test_resume_after_a_restart_goes_from_the_first_mailbox` | — | Resume takes the mailbox that the record names | `ui/tab_send.py:691` | All eight go from `second@example.com` (the first marker: Change 8) |
| 13 | `test_resume_after_a_restart_goes_from_the_first_mailbox` | — | Resume writes a line when the two mailboxes differ | `ui/tab_send.py:695` | `⚠ The first emails went from second@example.com` (the second marker: 1.2) |
| 14 | `test_three_blank_addresses_stop_the_run` | — | A blank address not counted in the streak of failures | `core/outlook_sender.py:505` | `Sending Stopped` should have come at the end of the run; what came was `Complete with Errors` |
| 15 | `test_nobody_ticked_starts_nothing` | — | Start does not look whether there is an email | `ui/tab_send.py:584` | The question `Are you sure you want to send 0 emails?` |
| 15 | `test_nobody_ticked_starts_nothing` | — | The test button says nothing when there is no email | `ui/tab_send.py:522` | The box `No emails to test.` is missing |
| 15 | `test_nobody_ticked_starts_nothing` | — | Start begins a new record before it looks whether there is an email | `ui/tab_send.py:585` | The record of the stopped run is gone |
| 15 | `test_nobody_ticked_starts_nothing` | — | The Pre-Send Summary not emptied when nobody is ticked | `ui/tab_send.py:476` | `With attachments: 8` and `✓ All have attachments` still stand there |
| 16 | `test_preview_mode_only_displays` | — | Preview mode sends as well | `core/outlook_sender.py:359` | None is displayed, all eight are handed |
| 17 | `test_delay_box_reaches_the_run` | — | Always one second handed to the run | `ui/tab_send.py:644` | `[1, 1, …] == [5, 5, …]` |
| 17 | `test_delay_box_reaches_the_run` | — | The box begins at 0 and goes to 60 | `ui/tab_send.py:225` | `(1, 0, 60, ' seconds') == (1, 1, 30, ' seconds')` |
| 18 | `test_pause_lasts_as_long_as_the_delay_says` | — | A tenth of the time | `core/outlook_sender.py:536` | Half a second instead of 5 |
| 18 | `test_pause_lasts_as_long_as_the_delay_says` | — | The whole pause in one piece | `core/outlook_sender.py:540` | `5.0 <= 0.1` |
| 19 | `test_cancel_during_the_last_email_counts_as_complete` | — | A look at Cancel once more after the last email | `core/outlook_sender.py:525` | `Complete` should have come at the end of the run; what came was no box at all |
| 20 | `test_cancel_while_an_email_is_going_out` | — | Nothing noted once Cancel has been clicked | `ui/tab_send.py:70` | The record does not know the third email: `[0, 1] == [0, 1, 2]` |
| 20 | `test_cancel_while_an_email_is_going_out` | — | Not said whose email is going out | `ui/tab_send.py:701` | The line still says `Sending: 2/8 — …` |
| 21 | `test_email_in_hand_when_the_app_dies_goes_out_twice` | — | The client noted before the email goes out | `ui/tab_send.py:70, 78` | `[0, 1, 2] == [0, 1]`: the record knows the email in hand |
| 21 | `test_email_in_hand_when_the_app_dies_goes_out_twice` | — | Resume names the client in doubt | `ui/tab_send.py:695` | `⚠ chandra@example.com may have the email already` |
| 22 | `test_letter_changed_after_start` | during the run | The new emails written into the list that the run is using | `ui/tab_send.py:457` | From the third client on `GST papers for …` instead of `GST return for …` |
| 22 | `test_letter_changed_after_start` | before resume | Resume takes the emails of the stopped run | `ui/tab_send.py:678` | Rows 2 to 7 get the old letter: `GST return for …` |
| 22 | `test_letter_changed_after_start` | before retry | Retry takes the emails of the run before | `ui/tab_send.py:780` | Rows 1 and 4 get the old letter: `GST return for …` |
| 22 | `test_letter_changed_after_start` | before resume | Resume writes a line when the subject is no longer that of Start | `ui/tab_send.py:695` | `⚠ This is another email than the first clients have` (the pin, G201) |
| 22 | `test_letter_changed_after_start` | before retry | Retry writes a line when the subject is no longer that of Start | `ui/tab_send.py:797` | `⚠ This is another email than the first clients have` (the pin, G201) |
| 22 | `test_letter_changed_after_start` | before resume, before retry | The question of 1.1 before Resume and Retry, which also says that the email has changed | `ui/tab_send.py:695, 797` | The box says `They have changed …` |
| 23 | `test_setup_replaced_during_a_run` | new session | New Session does nothing while a run is going | `ui/main_window.py:619` | No box `New Session?` |
| 23 | `test_setup_replaced_during_a_run` | load profile | Load Profile does nothing while a run is going | `ui/main_window.py:774` | No box `Load Profile?` |
| 23 | `test_setup_replaced_during_a_run` | another workbook | Browse… does nothing while a run is going | `ui/tab_excel.py:369` | The flow list is still there |
| 23 | `test_setup_replaced_during_a_run` | all 3 | The run cancelled when its set-up is replaced | `ui/main_window.py:334, 627` | `Complete` should have come at the end of the run; what came was no box at all |
| 24 | `test_connection_states` | refused then connected | Start not switched on when Outlook is connected | `ui/tab_send.py:391` | `('✓ Online', False) == ('✓ Online', True)` |
| 24 | `test_connection_states` | offline | Start not switched on when Outlook is connected | `ui/tab_send.py:391` | `After the attempt to connect Start Sending is greyed out: ⚠ Outlook is in offline mode` |
| 24 | `test_connection_states` | start was on | Start not switched off when the app connects | `ui/tab_send.py:379` | Start can be clicked while the app connects again |
| 24 | `test_connection_states` | refused then connected, start was on | Start switched on when the connection is refused | `ui/tab_send.py:395` | Start can be clicked after the refusal |
| 24 | `test_connection_states` | offline | Offline mode not looked at | `core/outlook_sender.py:272` | `✓ Online` instead of `⚠ Outlook is in offline mode` |
| 25 | `test_online_line_is_never_brought_up_to_date` | — | The online line looked up again at a Refresh | `ui/tab_send.py:420` | `⚠ Outlook is in offline mode` instead of `✓ Online` |
| 26 | `test_new_outlook_is_explained` | — | No box about New Outlook | `ui/tab_send.py:399` | No box at all |
| 27 | `test_each_outlook_error_leads_to_its_advice` | security prompt | `-2147467260` not looked for | `core/outlook_sender.py:27` | `Error: made-up error: -2147467260`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | security prompt | `operation aborted` not looked for | `core/outlook_sender.py:27` | `Error: made-up error: operation aborted`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | restart Outlook | `rpc server` not looked for | `core/outlook_sender.py:30` | `Error: made-up error: rpc server`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | restart Outlook | `server unavailable` not looked for | `core/outlook_sender.py:30` | `Error: made-up error: server unavailable`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | restart Outlook | `-2147023174` not looked for | `core/outlook_sender.py:30` | `Error: made-up error: -2147023174`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | not installed | `not registered` not looked for | `core/outlook_sender.py:33` | `Error: made-up error: not registered`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | not installed | `invalid class string` not looked for | `core/outlook_sender.py:33` | `Error: made-up error: invalid class string`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | address was rejected | `unknown recipient` not looked for | `core/outlook_sender.py:35` | `Error: made-up error: unknown recipient`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | address was rejected | `address is not valid` not looked for | `core/outlook_sender.py:35` | `Error: made-up error: address is not valid`, the raw text |
| 27 | `test_each_outlook_error_leads_to_its_advice` | no Outlook | `not registered` not looked for when the app connects | `core/outlook_sender.py:135` | `Failed to connect to Outlook: made-up error: not registered` |
| 27 | `test_each_outlook_error_leads_to_its_advice` | Outlook does not start | `cannot start` not looked for when the app connects | `core/outlook_sender.py:137` | `Failed to connect to Outlook: made-up error: cannot start` |
| 28 | `test_new_outlook_is_found_out` | runs | Another program looked for in the list, `outlook.exe` | `core/outlook_sender.py:55` | `False is True` |
| 28 | `test_new_outlook_is_found_out` | switched on, list of programs fails | The entry read, but the answer always no | `core/outlook_sender.py:68` | `False is True` |
| 28 | `test_new_outlook_is_found_out` | switched off | The entry read, but the answer always yes | `core/outlook_sender.py:68` | `True is False` |
| 28 | `test_new_outlook_is_found_out` | no entry | Yes when there is no entry | `core/outlook_sender.py:70` | `True is False` |
| 28 | `test_new_outlook_is_found_out` | list of programs fails | No as soon as the list of programs fails | `core/outlook_sender.py:58` | `False is True` |
| 28 | `test_new_outlook_is_found_out` | all 5 | A time limit of 60 seconds for the list of programs, not of 5 | `core/outlook_sender.py:53` | `60` instead of `5` |
| 29 | `test_error_outside_an_email_frees_the_buttons` | — | Start left off after an error outside an email | `ui/tab_send.py:807` | `'start': 'greyed out: ▶ Start Sending'` |
| 29 | `test_error_outside_an_email_frees_the_buttons` | — | Such an error closes the run, and tells the window that it is complete | `ui/tab_send.py:817` | The record is closed |
| 30 | `test_test_email_during_a_run` | — | The test button switched off during a run | `ui/tab_send.py:624` | ``Nobody could click `Send Test Email First` now: it is greyed out`` |
| 30 | `test_test_email_during_a_run` | — | The status line left alone when a test email ends during a run | `ui/tab_send.py:573` | The line still says `Sending test email...` |
| 31 | `test_test_email_that_does_not_go_out` | no | The test email goes whatever the answer | `ui/tab_send.py:550` | The button is greyed out: the test email is on its way |
| 31 | `test_test_email_that_does_not_go_out` | refused | What follows a refused test email left out | `ui/tab_send.py:579` | `Test Failed` should have come at the end of the test email; what came was no box at all |
| 31 | `test_test_email_that_does_not_go_out` | refused | The line about a refused test email left out | `ui/tab_send.py:579` | The line `✗ Test email failed: …` is missing |
| 32 | `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | — | Refresh does nothing during a run | `ui/tab_send.py:414` | All eight go from `second@example.com` |
| 33 | `test_refresh_between_runs_goes_back_to_the_first_mailbox` | — | The same mailbox chosen again after a Refresh | `ui/tab_send.py:418` | The box still shows `second@example.com (Second)` |
| 34 | `test_closing_during_a_run` | no, yes | The window closes without a question | `ui/main_window.py:664` | The question `Sending in Progress` is missing |
| 34 | `test_closing_during_a_run` | yes | The run cancelled after Yes | `ui/main_window.py:677` | `Complete` should have come at the end of the run; what came was no box at all |
| 34 | `test_closing_during_a_run` | yes | The session not saved at the close | `ui/main_window.py:678` | `no session was saved at the close` |
| 34 | `test_closing_during_a_run` | no | The session saved, and the timer stopped, before the question | `ui/main_window.py:663` | The timer stands still, although the window has stayed |
| 35 | `test_log_lines_of_a_run` | — | The reason of a failure not written into the log | `data/checkpoint.py:137` | No line ends in `Checkpoint: failed #2 (bharat@example.com): Error: made-up refusal` |
| 35 | `test_log_lines_of_a_run` | — | The subject written into the log (the pin, G112) | `core/outlook_sender.py:364` | Six lines hold a subject, such as `Sent: GST return for Asha Traders` |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_only_ticked_clients_get_an_email` | in one go, cancelled and resumed | An email made for every client of the list, ticked or not | `ui/main_window.py:482` | `Ready: 8 emails to send` instead of `3` |
| own 1 | `test_only_ticked_clients_get_an_email` | in one go, cancelled and resumed | The emails put together from the last ticked client to the first | `ui/main_window.py:482` | Row 6 is handed first, then 4 and 1 |
| own 1 | `test_only_ticked_clients_get_an_email` | cancelled and resumed | Resume counts from the first row on, and not by the rows that were planned | `data/checkpoint.py:285` | `Resume Failed`: rows 0 and 2 are not in the list of emails |
| own 2 | `test_summary_follows_the_ticks` | — | No red line when only one client goes without a file | `ui/tab_send.py:491` | `✓ All have attachments`, although the client of row 6 has none |
| own 2 | `test_summary_follows_the_ticks` | — | The red line stays when nobody goes without a file any more | `ui/tab_send.py:498` | The red line of before is still shown |
| own 2 | `test_summary_follows_the_ticks` | — | The red line stays when nobody is ticked any more | `ui/tab_send.py:478` | The red line of before is still shown |
| own 3 | `test_view_list_names_fifty_and_counts_the_rest` | — | View List does not say how many more there are | `ui/tab_send.py:510` | The box ends with the fiftieth client, as if there were no other |
| own 3 | `test_view_list_names_fifty_and_counts_the_rest` | — | It says so already at fifty | `ui/tab_send.py:510` | `... and 0 more` |
| own 4 | `test_run_hides_resume_and_retry` | — | Resume not hidden when a run begins | `ui/tab_send.py:629` | `('Resume Previous', 'hidden') == ('hidden', 'hidden')` |
| own 4 | `test_run_hides_resume_and_retry` | — | Retry not hidden when a run begins | `ui/tab_send.py:628` | `('hidden', '↻ Retry 3 Failed') == ('hidden', 'hidden')` |
| own 5 | `test_progress_is_shown_while_a_run_is_going` | — | The progress not shown after each email | `ui/tab_send.py:706` | `Progress: 0/8 (0%)` instead of `3/8 (38%)` |
| own 5 | `test_progress_is_shown_while_a_run_is_going` | — | No estimate of the time that is left | `ui/tab_send.py:715` | `Sending: 3/8` without the time that is left |
| own 5 | `test_progress_is_shown_while_a_run_is_going` | — | Not said whose email is going out | `ui/tab_send.py:701` | The line still says `Ready: 8 emails to send` |
| own 5 | `test_progress_is_shown_while_a_run_is_going` | — | The bar stays when the run is over | `ui/components/progress_log.py:279` | The bar is still shown |
| own 5 | `test_progress_is_shown_while_a_run_is_going` | — | The bar comes only when the first email has gone | `ui/components/progress_log.py:248` | `Ready` and no bar while the first email is going out |
| own 6 | `test_copy_log_takes_the_whole_list` | — | Copy Log takes only the small text above the list | `ui/components/progress_log.py:107` | `Done: 2/5` instead of the list |
| own 6 | `test_copy_log_takes_the_whole_list` | — | Copy Log leaves out the last line | `ui/components/progress_log.py:107` | The line that says why the run stopped is missing |
| own 6 | `test_copy_log_takes_the_whole_list` | — | Clear leaves the list as it is | `ui/components/progress_log.py:215` | The lines are still there |
| own 6 | `test_copy_log_takes_the_whole_list` | — | Clear forgets the stopped run as well | `ui/tab_send.py:334` | There is no record any more |
| own 7 | `test_mailbox_chosen_after_a_run_is_used` | resume | The mailbox not selected at Resume | `ui/tab_send.py:692` | The six go from `office@example.com` |
| own 7 | `test_mailbox_chosen_after_a_run_is_used` | retry | The mailbox not selected at Retry | `ui/tab_send.py:788` | The two go from `office@example.com` |
| own 8 | `test_refresh_offers_a_new_mailbox` | — | Refresh does not ask Outlook for the mailboxes | `core/outlook_sender.py:206` | Only `office@example.com (Office)` is offered |
| own 9 | `test_every_thread_prepares_itself_for_outlook` | — | `CoInitialize()` left out before an email is sent | `core/outlook_sender.py:151` | Nine connections of a thread that has not called it: those of the test email and of the run |
| own 9 | `test_every_thread_prepares_itself_for_outlook` | — | `CoInitialize()` left out when the app connects, in both its places | `ui/tab_send.py:112`; `core/outlook_sender.py:110` | The first connection of the start-up thread |
| own 10 | `test_finished_run_is_not_offered_again` | — | A finished run stays open in the record | `data/checkpoint.py:197` | `'resume': 'Resume Previous'` instead of `hidden` |
| own 10 | `test_finished_run_is_not_offered_again` | — | Resume not taken away at the end of a run | `ui/tab_send.py:741` | `'resume': 'Resume Previous'` instead of `hidden` |
| own 11 | `test_mailbox_without_an_address_is_passed_over` | — | The mailbox chosen by its place in the box, not by its address | `ui/tab_send.py:604` | All eight go from the mailbox `Local` |
| own 11 | `test_mailbox_without_an_address_is_passed_over` | — | A line in the log when the mailbox has no address | `ui/tab_send.py:606` | `No address:  (Local)` stands in the log |
| own 12 | `test_run_begun_during_a_test_email` | — | Start switched off while a test email is going out | `ui/tab_send.py:563` | `'start': 'greyed out: ▶ Start Sending'`: nobody can click it meanwhile |
| own 12 | `test_run_begun_during_a_test_email` | — | The test button left on while its email is going out | `ui/tab_send.py:562` | `'test': '📧 Send Test Email First'`, which can be clicked once more |
| own 12 | `test_run_begun_during_a_test_email` | — | The status line left alone when a test email ends during a run | `ui/tab_send.py:573` | The line still says `Sending: 2/8 — …` |

### The corrected test (plan, Section 10.13)

| Test | The change | Where | The corrected test | What it says |
|---|---|---|---|---|
| `test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | Cancel looked at only once, before the pause | `core/outlook_sender.py:537` | red | `the pause went on after the cancel`: some 300 slices instead of 3 |
| `test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | Cancel looked at only once, before the pause; with the test as it was before | `core/outlook_sender.py:537`; `tests/test_send_batch.py:31, 43, 47` | green | The old test does not notice: this is what the correction adds |
| `test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | The whole pause in one piece | `core/outlook_sender.py:540` | red | `30.0 <= 0.1`: `one slice of the pause is longer than a cancel may take` |
| `test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | The whole pause in one piece; with the test as it was before | `core/outlook_sender.py:540`; `tests/test_send_batch.py:31, 43, 47` | green | The old test does not notice: this is what the correction adds |

---

## Part B: the first repair's own faults (28-12-2026)

The checks of `tests/test_safety_net_record_of_a_run.py` prove the app itself, so every change is made in the app. The one
the plan names for a row stands first. Many of them are the later repair in a few lines: a check that turns red with it is
one that this repair will have to replace. The others show that a check notices more than that one change.

- **Green:** 82 passed on version 1.8.0: the 48 checks of the plan's Section 10.5 with their 77 variants, and 4 more
  with 5.
- **Red:** 92 changes, looked at through 151 results: 135 red, each for the reason its line gives, and 16 green
  because they had to be. Those 16 show what is not enough to repair a fault, or that a change reaches only the variant
  it is meant for:
  - G1: the name of the workbook alone, noted at Start, leaves the rows that have moved and the clients who have changed
    places as they are (4 results), and the address alone the clients who share one (2);
  - G48: emails put together afresh by Start alone leave Resume, Retry and the test email with the old letter (3);
  - G71: the error let out at `data/checkpoint.py:167` alone is caught again at `:157`, so a run that is cancelled still
    says nothing (1); a line about the end of a run says nothing of a save in the middle (1);
  - G145: a Preview run that opens no record leaves the two real starts as they are (2);
  - G45, G48 and G78, one variant each that the change must not reach: `emails refused` when Retry waits for the
    connection, `Start after it` when Start waits for the reading, `ticks unchanged` when Retry goes by the emails of the
    run (3).
- Every one of the 82 variants has been red at least once. Each change was planted once more after the last word of its
  check had been changed.
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Section 16, under this part's limits.

### The checks of the plan's Section 10.5

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_today_g1_resume_sends_to_same_row_numbers_of_another_list` | — | The address of each planned client noted at Start; Resume and Retry refuse when another one stands in such a row | `ui/tab_send.py:609, 678, 780` | `The click has started no run`: the app says `Other Clients` |
| 1 | `test_today_g1_resume_sends_to_same_row_numbers_of_another_list` | — | The place of the workbook noted at Start; Resume and Retry refuse when another one is loaded | `ui/tab_send.py:609, 678, 780` | `The click has started no run`: the app says `Other File` |
| 2 | `test_today_g1_rows_moved_in_the_same_list` | resume, retry | The address of each planned client noted at Start; Resume and Retry refuse when another one stands in such a row | `ui/tab_send.py:609, 678, 780` | `The click has started no run`: the app says `Other Clients` |
| 3 | `test_today_g1_clients_with_one_address_change_places` | resume, retry | The address and the client code of each planned client noted at Start; Resume and Retry refuse when another one stands in such a row | `ui/tab_send.py:609, 678, 780` | `The click has started no run`: the app says `Other Clients` |
| 4 | `test_today_g1_progress_file_of_version_1_8_0_is_continued_by_row_number` | — | Resume refuses a file that does not name its clients | `ui/tab_send.py:674` | `The click has started no run`: the app says `Older Version` |
| 5 | `test_today_g2_resume_sends_without_asking` | — | Resume asks first | `ui/tab_send.py:695` | A box has come at the click: `Confirm Resume` |
| 6 | `test_today_g2_retry_sends_without_asking` | — | Retry asks first | `ui/tab_send.py:791` | A box has come at the click: `Confirm Retry` |
| 7 | `test_today_g3_preview_run_counts_as_sent_and_resume_skips_them` | — | Nothing noted of an email in Preview mode | `ui/tab_send.py:70` | The record says that nobody was sent, not rows 0 and 1 |
| 8 | `test_today_g3_preview_mode_ticked_while_continuing_a_real_run` | resume | Nothing noted of an email in Preview mode | `ui/tab_send.py:70` | The record holds only rows 0 and 1 as sent |
| 8 | `test_today_g3_preview_mode_ticked_while_continuing_a_real_run` | retry | Nothing noted of an email in Preview mode | `ui/tab_send.py:70` | The record holds nobody as sent |
| 9 | `test_today_g5_start_after_cancel_sends_everyone_again` | — | Start stops, with a box, when a run is unfinished | `ui/tab_send.py:588` | `The click has started no run`: the app says `Unfinished Run` |
| 10 | `test_today_g43_resume_during_a_run_sends_waiting_clients_twice` | — | Resume does nothing during a run | `ui/tab_send.py:669` | `The click has started no run`, and no box came |
| 11 | `test_today_g43_cancel_reaches_only_the_newer_of_two_runs` | — | Cancel reaches every run that is still going | `ui/tab_send.py:652, 661` | `Complete` should have come at the end of the first run; it was cancelled as well |
| 11 | `test_today_g43_cancel_reaches_only_the_newer_of_two_runs` | — | Cancel cancels nothing | `ui/tab_send.py:661` | `Complete: 6 sent, 0 failed` in the place of `Cancelled: 1 sent, 0 failed` |
| 12 | `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent` | same sitting, after a restart | Retry offered for every failed client of the record, not only for those of this run | `ui/tab_send.py:768` | `↻ Retry 3 Failed` is on offer |
| 12 | `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent` | after Cancel | Retry offered for every failed client of the record, not only for those of this run | `ui/tab_send.py:768` | `↻ Retry 1 Failed` is on offer |
| 12 | `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent` | all 3 | Resume tries the failed clients again as well | `data/checkpoint.py:290` | The clients who had failed were sent as well |
| 13 | `test_today_g45_retry_drops_clients_not_yet_tried` | stopped, cancelled | Retry goes on with the record of the run, and a run is closed only when nobody waits | `ui/tab_send.py:730, 792` | The record is open and still holds all eight as planned |
| 14 | `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume` | emails refused, Outlook not connected | Retry goes on with the record of the run, and a run is closed only when nobody waits | `ui/tab_send.py:730, 792` | `The click has started a run`: Resume has found rows 5 to 7 |
| 14 | `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume` | Outlook not connected | Retry does nothing while Outlook is not connected | `ui/tab_send.py:779` | `The click has started no run`, and no box came |
| 15 | `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | — | Resume does nothing while Outlook is not connected | `ui/tab_send.py:669` | `The click has started no run`, and no box came |
| 15 | `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | — | Without a connection no client is noted as failed | `ui/tab_send.py:72` | Retry is not on offer, only Resume |
| 16 | `test_today_g46_clients_marked_early_are_never_sent` | — | Resume does nothing while Outlook is not connected | `ui/tab_send.py:669` | `The click has started no run`, and no box came |
| 16 | `test_today_g46_clients_marked_early_are_never_sent` | — | Without a connection no client is noted as failed | `ui/tab_send.py:72` | Rows 2 to 4 got their email as well |
| 17 | `test_today_g46_start_becomes_clickable_during_a_run` | — | Start not switched on during a run | `ui/tab_send.py:391` | Start cannot be clicked once the connection has come |
| 18 | `test_today_g47_leftover_retry_button_sends_new_lists_rows` | all 4 | Retry hidden and the progress list emptied when another list arrives | `ui/main_window.py:334` | No button is on offer |
| 18 | `test_today_g47_leftover_retry_button_sends_new_lists_rows` | all 4 | Only the progress list emptied when another list arrives | `ui/main_window.py:334` | The old lines are gone |
| 19 | `test_today_g47_leftover_retry_button_without_such_rows` | — | `Nothing to Retry` leaves the button where it is | `ui/tab_send.py:784` | `↻ Retry 2 Failed` is still on offer |
| 20 | `test_today_g48_start_after_load_profile_sends_previous_campaign` | — | Start puts the emails together afresh at the click | `ui/tab_send.py:584` | The question asks for 5 emails, not for 8 |
| 20 | `test_today_g48_start_after_load_profile_sends_previous_campaign` | — | The Send tab in front is made anew when a list arrives | `ui/main_window.py:349` | `Recipients: 5`, not 8 |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | Start during the load | Start does nothing while a workbook is loading | `ui/tab_send.py:584` | `The click has started no run`, and no box came |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | Resume during the load | Resume does nothing while a workbook is loading | `ui/tab_send.py:669` | `The click has started no run`, and no box came |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | Retry during the load | Retry does nothing while a workbook is loading | `ui/tab_send.py:779` | `The click has started no run`, and no box came |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | test email during the load | The test email does nothing while a workbook is loading | `ui/tab_send.py:521` | `No test email was sent from this window` |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | Start after it | Start puts the emails together afresh at the click | `ui/tab_send.py:584` | The five clients of the other list got an email |
| 21 | `test_today_g48_send_tab_opened_while_a_list_is_loading` | Start during the load, Resume during the load, Retry during the load, test email during the load | The Send tab in front is made anew when a list arrives | `ui/main_window.py:349` | The tab holds the emails of the other list |
| 22 | `test_today_g48_corrected_letter_of_a_profile_is_not_used` | all 3 | Resume, Retry and the test email put the emails together afresh at the click | `ui/tab_send.py:521, 669, 779` | The emails bear the corrected subject |
| 23 | `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | — | The session saved when a run starts | `ui/main_window.py:323` | There is a session file straight after the click |
| 23 | `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | — | The session saved when a run ends | `ui/main_window.py:323` | There is a session file after `Complete` |
| 23 | `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | — | The automatic save does not rest during a run | `data/session_manager.py:336` | There is a session file at the pause |
| 24 | `test_today_g70_after_a_crash_an_older_campaign_continues` | — | The session saved when a run starts | `ui/main_window.py:323` | Rows 2 to 7 got the new letter |
| 25 | `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | — | A failed save stops the run, and a box says so | `data/checkpoint.py:159, 168` | The run never came to its fourth pause: it has stopped, with the box `Send Error` |
| 25 | `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | — | A line in the progress list says that a save has failed | `data/checkpoint.py:168`; `ui/tab_send.py:706` | `The progress could not be saved` stands in the list |
| 25 | `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | — | Resume goes by what the app itself knows, not by the file | `data/checkpoint.py:280, 301` | Resume has sent to rows 4 to 7 alone |
| 25 | `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | — | The status line says that a save has failed | `data/checkpoint.py:168`; `ui/tab_send.py:746, 755` | `…, progress not saved` stands in the status line |
| 26 | `test_today_g71_failed_saves_to_the_end_offer_the_run_again` | — | A failed save stops the run, and a box says so | `data/checkpoint.py:159, 168` | `Complete` should have come; what came was `Send Error` |
| 26 | `test_today_g71_failed_saves_to_the_end_offer_the_run_again` | — | Resume goes by what the app itself knows, not by the file | `data/checkpoint.py:280, 301` | `The click has started no run`: nobody is left |
| 26 | `test_today_g71_failed_saves_to_the_end_offer_the_run_again` | — | The status line says that a save has failed | `data/checkpoint.py:168`; `ui/tab_send.py:746, 755` | `…, progress not saved` stands in the status line |
| 27 | `test_today_g71_one_failed_save_passes_without_a_word` | third client | A failed save stops the run, and a box says so | `data/checkpoint.py:159, 168` | The run never came to its third pause: it has stopped, with the box `Send Error` |
| 27 | `test_today_g71_one_failed_save_passes_without_a_word` | end of the run | The end of the run writes a line when it cannot be saved | `data/checkpoint.py:168`; `ui/tab_send.py:733` | `The end of this run could not be saved` stands in the list |
| 27 | `test_today_g71_one_failed_save_passes_without_a_word` | third client, end of the run | The status line says that a save has failed | `data/checkpoint.py:168`; `ui/tab_send.py:746, 755` | `…, progress not saved` stands in the status line |
| 28 | `test_today_g71_first_save_fails` | all 3 | A run does not start when its first save fails, and a box says so | `data/checkpoint.py:168`; `ui/tab_send.py:609` | No run has started; the app says `Not Started` |
| 28 | `test_today_g71_first_save_fails` | no earlier run | The record written whole at each save, as 1.2 plans it | `data/checkpoint.py:144` | The next save has brought the whole record |
| 28 | `test_today_g71_first_save_fails` | an earlier finished run | The record written whole at each save, as 1.2 plans it | `data/checkpoint.py:144` | `KeyError: 'completed_at'`: the file is that of the new run |
| 28 | `test_today_g71_first_save_fails` | an earlier unfinished run | The record written whole at each save, as 1.2 plans it | `data/checkpoint.py:144` | The record holds all eight as planned |
| 29 | `test_today_g143_unreadable_progress_file_is_passed_over` | — | A box says that the progress file cannot be read | `ui/tab_send.py:463` | A box has come when the Send tab was opened: `Unreadable` |
| 29 | `test_today_g143_unreadable_progress_file_is_passed_over` | — | A line in the progress list says that the progress file cannot be read | `ui/tab_send.py:463` | `The record of the last run cannot be read` stands in the list |
| 30 | `test_today_g73_preview_run_is_reported_as_sent` | — | In Preview mode the progress list says `Displayed` | `ui/tab_send.py:709` | `✓ Displayed: asha@example.com` stands in the list |
| 30 | `test_today_g73_preview_run_is_reported_as_sent` | — | In Preview mode the app's log says `displayed` | `core/outlook_sender.py:526` | The line `Batch complete: 8 sent, …` is not in the log |
| 30 | `test_today_g73_preview_run_is_reported_as_sent` | — | In Preview mode the box at the end says that nothing was sent | `ui/tab_send.py:757` | `Displayed, nothing was sent` in the box |
| 31 | `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run` | no longer ticked, gone from the list | A run closed only when everyone planned is done | `ui/tab_send.py:730` | The record is still open |
| 31 | `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run` | no longer ticked, gone from the list | Resume names in the progress list whom it leaves out | `ui/tab_send.py:609, 697` | `⚠ Left out: gopal@example.com` stands in the list |
| 31 | `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run` | no longer ticked, gone from the list | The status line says how many are left | `ui/tab_send.py:755` | `Complete: 4 sent, 0 failed, 2 left` in the status line |
| 32 | `test_today_g74_resume_with_nobody_waiting_ticked_refuses` | — | Resume does not refuse when it finds nobody | `ui/tab_send.py:680` | `The click has started a run`, one without any email |
| 33 | `test_today_g75_failed_clients_forgotten_after_a_restart` | — | Retry offered from the saved file when the Send tab is opened | `ui/tab_send.py:463` | `↻ Retry 2 Failed` is on offer |
| 33 | `test_today_g75_failed_clients_forgotten_after_a_restart` | — | A line in the progress list says how many clients failed in the saved run | `ui/tab_send.py:463` | `2 emails of the last run have failed` stands in the list |
| 34 | `test_today_g75_failed_clients_forgotten_when_another_run_starts` | — | A new record keeps the failed rows | `data/checkpoint.py:85` | Rows 1 and 4 stand in the new record as failed |
| 35 | `test_today_g75_retry_of_some_failed_clients_forgets_the_others` | — | A new record keeps the failed rows that are not planned now | `data/checkpoint.py:85` | Row 4 stands in the new record as failed |
| 36 | `test_today_g76_resume_with_only_failed_left_gives_untrue_reason` | all 3 | No stop at the last email of a run | `core/outlook_sender.py:511` | `Sending Stopped` should have come; what came was `Complete with Errors` |
| 36 | `test_today_g76_resume_with_only_failed_left_gives_untrue_reason` | all 3 | Resume says the truth when nobody is left waiting | `ui/tab_send.py:685` | `Nobody is left waiting.` in the box |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | all 3 | The Send tab not made anew during a run | `ui/main_window.py:444` | The status line still says `Sending: 1/8` |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | failed client unticked, nobody ticked | Retry offered from the emails of the run itself | `ui/tab_send.py:770` | `↻ Retry 1 Failed` is on offer |
| 38 | `test_today_g116_stopped_run_is_logged_as_completed` | cancelled, stopped | `Completed` written only when the run has reached its end | `ui/tab_send.py:743` | The line `Completed: …` is missing |
| 38 | `test_today_g116_stopped_run_is_logged_as_completed` | cancelled, stopped | The summary counts against the emails planned | `ui/components/progress_log.py:278` | `Done: 2/8` |
| 39 | `test_today_g116_resume_and_retry_lines_are_wiped` | resume, retry | The progress list not emptied when a run begins | `ui/tab_send.py:631` | The earlier lines still stand there |
| 40 | `test_today_g129_end_message_and_retry_button_disagree` | — | The box names the number on the button | `ui/tab_send.py:763` | The box says `Use 'Retry 4 Failed'` |
| 41 | `test_today_g145_any_other_start_forgets_the_waiting_clients` | all 3 | An unfinished record is not replaced | `data/checkpoint.py:81` | The record is still that of the stopped run |
| 41 | `test_today_g145_any_other_start_forgets_the_waiting_clients` | preview mode | A Preview run opens no record | `ui/tab_send.py:609` | The record is still that of the stopped run |
| 42 | `test_today_g145_preview_look_after_a_stop_makes_resume_send_twice` | — | A Preview run opens no record | `ui/tab_send.py:609` | The record is still that of the stopped run, with rows 0 to 3 as sent |
| 43 | `test_today_g146_preview_run_continued_after_a_restart_really_sends` | — | A Preview run opens no record | `ui/tab_send.py:609` | `Nobody could click Resume Previous now: it is not shown` |
| 43 | `test_today_g146_preview_run_continued_after_a_restart_really_sends` | — | Resume asks first | `ui/tab_send.py:695` | A box has come at the click: `Confirm Resume` |
| 44 | `test_preview_run_continued_in_the_same_sitting_only_displays` | — | Preview mode not looked at when a run begins | `ui/tab_send.py:618` | Nothing was displayed: all of it was sent |
| 45 | `test_two_clients_with_one_address_each_get_their_own_email` | resume, retry | Resume and Retry find their clients by the address alone | `ui/tab_send.py:678, 780` | Nine emails: Bharat got his twice |
| 45 | `test_two_clients_with_one_address_each_get_their_own_email` | resume | Resume and Retry leave out an address that has had an email | `ui/tab_send.py:678, 780` | Seven emails: Eshan got none |
| 45 | `test_two_clients_with_one_address_each_get_their_own_email` | retry | Resume and Retry leave out an address that has had an email | `ui/tab_send.py:678, 780` | `The click has started no run`: the app says `Nothing to Retry` |
| 46 | `test_clients_ticked_after_the_stop_are_no_part_of_the_run` | — | Resume takes every ticked client who was not sent yet | `ui/tab_send.py:678` | Rows 6 and 7 got an email as well |
| 47 | `test_failed_clients_can_be_retried_after_a_look_at_another_list` | — | Retry hidden when another list arrives | `ui/main_window.py:334` | No button is on offer |
| 48 | `test_corrected_address_is_used_by_retry` | — | Retry looks for the address that failed | `ui/tab_send.py:771, 780` | `The click has started no run`: the app says `Nothing to Retry` |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_waiting_clients_can_be_resumed_after_a_look_at_another_list` | another list, new session | The saved run and its button thrown away when a list arrives | `ui/main_window.py:334` | No button is on offer |
| own 1 | `test_waiting_clients_can_be_resumed_after_a_look_at_another_list` | another list, new session | Resume goes by the rows ticked now, not by those that wait | `ui/tab_send.py:678` | All eight got an email, two of them for the second time |
| own 2 | `test_client_left_by_a_cancelled_retry_stays_on_offer` | — | A cancelled run closed like one that has reached its end | `ui/tab_send.py:730` | `The click has started no run`: the app says `Resume Failed` |
| own 2 | `test_client_left_by_a_cancelled_retry_stays_on_offer` | — | Resume not shown after a Cancel | `ui/tab_send.py:748` | Neither button is on offer |
| own 3 | `test_today_g75_look_in_preview_mode_forgets_the_failed_clients` | — | A Preview run opens no record | `ui/tab_send.py:609` | The record still names rows 1 and 4 as failed |
| own 3 | `test_today_g75_look_in_preview_mode_forgets_the_failed_clients` | — | Retry stays on offer after every later run | `ui/tab_send.py:768` | `↻ Retry 2 Failed` is on offer |
| own 4 | `test_test_email_leaves_a_stopped_run_alone` | — | The test email opens a record of its own | `ui/tab_send.py:567` | The record holds row 0 alone |
| own 4 | `test_test_email_leaves_a_stopped_run_alone` | — | The test email takes Resume away | `ui/tab_send.py:567` | No button is on offer |

---

## Part C: the emails themselves (28-12-2026)

These checks prove the app, so nearly every change is made in the app; only the checks about the golden file itself are
shown by a change in that file.

- **Green:** 47 passed on version 1.8.0: the 6 checks of the plan's Section 10.6 with 13 variants, and the 13 of its
  Section 10.7 with 34; and the corrected test in `tests/test_persistence.py`.
- **Red:** 115 changes, looked at through 212 results: 183 red, each for the reason its line gives, and 29 green
  because they had to be (a variant that this change must not touch, or the old test beside the corrected one).
- Every one of the 47 variants has been red at least once. All changes were planted in the finished files, on a PC that
  many other test programs kept busy.
- Each gap that a marker of `test_golden_emails` names was closed roughly, one after the other ("what closes G4", and
  so on): the check turns red each time, so each marker names a repair that will indeed ask for a new golden file.
- Where a line names several places, all of them were changed at the same time.

### The checks of the plan's Section 10.6

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_golden_emails` | or, and | Whole numbers written with commas | `core/template_engine.py:85` | `row 0 (Asha Traders), subject: stored '… Rs. 150000', handed '… Rs. 150,000'`, and so on for each client |
| 1 | `test_golden_emails` | or | A code counts only at the start of a file's name | `core/attachment_matcher.py:133` | `Challan_20261010.pdf` is missing for rows 0 to 2 |
| 1 | `test_golden_emails` | and | A code counts only at the start of a file's name | `core/attachment_matcher.py:133` | Row 8, whose code is empty, gets no file by the Return Type |
| 1 | `test_golden_emails` | or, and | `Send()` called twice for each email | `core/outlook_sender.py:364` | `times sent: stored 1, handed 2` for each client |
| 1 | `test_golden_emails` | or, and | No warning in the log about a variable nobody knows | `core/template_engine.py:87` | The line about `NoSuchColumn` is missing in the log |
| 1 | `test_golden_emails` | or, and | A text with a colon or a semicolon is a variable as well | `core/template_engine.py:28, 38` | The style line is gone from the letter of each of the nine |
| 1 | `test_golden_emails` | or, and | Each email is opened in Outlook as well as sent | `core/outlook_sender.py:363` | `times displayed: stored 0, handed 1` for each client |
| 1 | `test_golden_emails` | or, and | The reason of a failure is not told | `ui/tab_send.py:711` | `✗ Failed: Unknown` without `No recipients specified` |
| 1 | `test_golden_emails` | or, and | The client without an address is passed over, not counted as failed | `core/outlook_sender.py:479` | `Complete with Errors` should have come, but `Complete` came |
| 1 | `test_golden_emails` | and | The box of the Universal BCC is read when the emails are put together (what closes G4) | `ui/main_window.py:450` | `row 0 (Asha Traders), bcc: stored NEVER_ASSIGNED, handed 'records@example.com'`, and so on |
| 1 | `test_golden_emails` | or, and | No email is put together for a client without an address (what closes G6) | `ui/main_window.py:485` | Row 4 is missing on the Send tab: `5 != 4` |
| 1 | `test_golden_emails` | or, and | One email for each address (what would close G9) | `ui/main_window.py:485` | Row 9, who shares the address of row 0, is missing |
| 1 | `test_golden_emails` | or | A code counts only where no letter or digit stands beside it (what would close G11) | `core/attachment_matcher.py:133, 225` | Row 0 gets `101_GSTR3B.pdf` alone, without `1010_GSTR3B.pdf` and `Challan_20261010.pdf` |
| 1 | `test_golden_emails` | and | A code counts only where no letter or digit stands beside it (what would close G11) | `core/attachment_matcher.py:133, 225` | Row 0 goes without `1010_GSTR3B.pdf` |
| 1 | `test_golden_emails` | and | With AND, a client with only one code gets no file (what would close G12) | `core/email_builder.py:286` | Rows 5 and 8 get no file of their own |
| 1 | `test_golden_emails` | or, and | Capitals do not matter in the name of a variable (what closes G31) | `core/template_engine.py:79` | The name stands in the letter where the file says `{MISSING}` |
| 1 | `test_golden_emails` | or, and | A date is written as in the office, 20-04-2026 (what closes G32) | `core/template_engine.py:85` | `due 20-04-2026` where the file says `due 2026-04-20 00:00:00` |
| 1 | `test_golden_emails` | or, and | The values are written into the letter as text, not as code (what would close G33) | `core/email_builder.py:250` | `Dear Bharat & Sons <Exports>,` where the file says `Dear Bharat & Sons ,` |
| 1 | `test_golden_emails` | or, and | A space inside the brackets does not matter (what closes this part of G52) | `core/template_engine.py:43` | The name stands in the letter where the file says `{ Client Name }` |
| 1 | `test_golden_emails` | or, and | A comma separates two addresses as well | `core/email_builder.py:331` | `row 3 (Deepak Textiles), to: stored 'deepak@example.com, …', handed 'deepak@example.com; …'` |
| 1 | `test_golden_emails` | or, and | The CC is left out | `core/outlook_sender.py:323` | `row 1 (Bharat & Sons <Exports>), cc: stored 'accounts@example.com', handed NEVER_ASSIGNED` |
| 1 | `test_golden_emails` | or | Capitals do not matter when the Universal BCC is compared with the client's own | `core/email_builder.py:240` | Row 3 has the address once, not twice |
| 1 | `test_golden_emails` | or, and | The files for everyone come last | `core/email_builder.py:289` | `everyone: stored ['Golden_Notice.pdf'], handed ['1010_GSTR3B.pdf']` |
| 1 | `test_golden_emails` | or | Subfolders are always read | `utils/file_utils.py:294` | Row 0 also gets `101_GSTR3B_2025.pdf` |
| 2 | `test_golden_file_is_complete` | — | One client taken out of the file | `tests/golden/emails_v1_8_0.json:109` | Row 7 of the campaign `or` is missing |
| 2 | `test_golden_file_is_complete` | — | One client stands there twice | `tests/golden/emails_v1_8_0.json:122` | Row 7 stands there a second time |
| 2 | `test_golden_file_is_complete` | — | One field taken out of one entry | `tests/golden/emails_v1_8_0.json:113` | The entry has eight fields, not nine |
| 2 | `test_golden_file_is_complete` | — | The subject of one entry names another client | `tests/golden/emails_v1_8_0.json:115` | `or, Harsha Pharma`: the subject names somebody else |
| 3 | `test_universal_bcc_after_the_letter` | typed last, replaced | The box is read when the emails are put together | `ui/main_window.py:450` | The emails of the first run carry the new address |
| 3 | `test_universal_bcc_after_the_letter` | emptied | The box is read when the emails are put together | `ui/main_window.py:450` | The emails of the first run do not carry the address that was removed |
| 3 | `test_universal_bcc_after_the_letter` | typed last | The box is never read | `ui/main_window.py:397` | Red in the second run: no email carries the address |
| 3 | `test_universal_bcc_after_the_letter` | emptied | An empty box is not taken over | `ui/main_window.py:397` | Red in the second run: the address that was removed still gets a copy |
| 3 | `test_universal_bcc_after_the_letter` | replaced | The first address ever typed is kept | `ui/main_window.py:397` | Red in the second run: the old address still gets the copies |
| 4 | `test_universal_bcc_with_two_addresses` | none | Only the first address of the box is added | `core/email_builder.py:241` | `records@example.com` alone |
| 4 | `test_universal_bcc_with_two_addresses` | one of them | Only the first address of the box is added | `core/email_builder.py:241` | `audit@example.com` is missing |
| 4 | `test_universal_bcc_with_two_addresses` | both | Only the first address of the box is added | `core/email_builder.py:241` | `audit@example.com` stands there once, not twice |
| 4 | `test_universal_bcc_with_two_addresses` | one of them, both | The addresses of the box are taken one by one | `core/email_builder.py:241` | No address stands there twice |
| 5 | `test_preview_shows_neither_cc_nor_bcc` | or, and | The line for the CC is filled and shown | `ui/tab_preview.py:373` | `CC: accounts@example.com` stands on the tab |
| 5 | `test_preview_shows_neither_cc_nor_bcc` | or, and | The same line holds the BCC | `ui/tab_preview.py:373` | `BCC: records@example.com` stands on the tab |
| 5 | `test_preview_shows_neither_cc_nor_bcc` | or, and | Preview stops where a client has no address | `ui/tab_preview.py:372` | Row 4: the address and the letter of the client before are still there |
| 5 | `test_preview_shows_neither_cc_nor_bcc` | and | Preview's own copy of the rules takes AND for OR | `core/email_builder.py:437` | Row 0: Preview shows the files of other clients as well |
| 5 | `test_preview_shows_neither_cc_nor_bcc` | or, and | Preview does not show the files for everyone | `core/email_builder.py:408` | Row 0: `📎 Golden_Notice.pdf` is missing |
| 6 | `test_inline_picture` | goes out | The picture is not attached | `core/outlook_sender.py:413` | Only two files: the picture is missing |
| 6 | `test_inline_picture` | refused | A picture that cannot be put in stops the email (what closes G110) | `core/outlook_sender.py:433` | `Complete` should have come, but `Sending Stopped` came |
| 6 | `test_inline_picture` | goes out | The file of the picture is not deleted | `core/outlook_sender.py:427` | Eight files are left in the temporary folder |
| 6 | `test_inline_picture` | refused | It is deleted after a refusal too | `core/outlook_sender.py:433` | No file is left in the temporary folder |
| 6 | `test_inline_picture` | goes out | The letter goes on showing the picture as text | `core/outlook_sender.py:423` | `src="cid:image_…"` is missing in the letter |
| 6 | `test_inline_picture` | goes out | The picture comes behind the other files | `core/outlook_sender.py:334, 351` | The picture is the last file |
| 6 | `test_inline_picture` | refused | Nobody hears of a picture that could not be put in, not even the log | `core/outlook_sender.py:432` | No line in the log |

### The checks of the plan's Section 10.7

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_c1_file_that_cannot_be_attached_holds_the_email_back` | one file, two files | The email goes out without its file | `core/outlook_sender.py:351` | `Complete with Errors` should have come, but `Complete` came |
| 1 | `test_c1_file_that_cannot_be_attached_holds_the_email_back` | two files | The app stops at the first file that is refused | `core/outlook_sender.py:350` | Only the first of the two, `203_a.pdf`, is named |
| 1 | `test_c1_file_that_cannot_be_attached_holds_the_email_back` | one file, two files | Retry is not offered | `ui/tab_send.py:773` | The button `↻ Retry 1 Failed` is hidden |
| 1 | `test_c1_file_that_cannot_be_attached_holds_the_email_back` | one file, two files | Retry hands the email over without its own files | `ui/tab_send.py:800` | Row 2 is handed the notice alone |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | Opening a workbook adds one byte to it | `core/excel_handler.py:53` | The fingerprint of `clients_flow.xlsx` is another one |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | openpyxl opens the file itself, and so holds it open | `core/excel_handler.py:53` | `Waited 5 seconds in vain for clients_flow.xlsx to be let go`: Windows refuses to replace it |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | Each email makes a file beside the code and deletes it | `core/outlook_sender.py:359` | `made_up.txt` beside the code was deleted |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | Opening a workbook puts an identical copy in its place | `core/excel_handler.py:53` | `clients_flow.xlsx` was replaced, which the fingerprint cannot see |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | Each email renames a file beside the code, and back | `core/outlook_sender.py:359` | `main.py` was renamed |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | A folder reading opens each file and holds it open | `utils/file_utils.py:313` | `Waited 5 seconds in vain for 201_GSTR3B.pdf to be let go`: Windows refuses to replace it |
| 2 | `test_c2_workbook_and_client_files_stay_byte_for_byte` | — | A folder reading leaves a file in the client folder | `core/attachment_matcher.py:81` | `flow_files/read.txt` is new |
| 3 | `test_c3_each_client_once_over_cancel_resume_and_retry` | — | Resume takes every planned client | `data/checkpoint.py:292` | After the first Resume Asha has the email a second time |
| 3 | `test_c3_each_client_once_over_cancel_resume_and_retry` | — | Each Resume begins the list of the sent ones afresh | `data/checkpoint.py:313` | Only after the second Resume: Asha and Bharat have the email a second time |
| 3 | `test_c3_each_client_once_over_cancel_resume_and_retry` | — | Retry takes only the failures of the last Resume | `ui/tab_send.py:779` | Deepak never gets the email |
| 4 | `test_c4_start_asks_and_no_changes_nothing` | send, display | Start goes on whatever the answer | `ui/tab_send.py:599` | `a run was started` |
| 4 | `test_c4_start_asks_and_no_changes_nothing` | send, display | The question does not say how many emails | `ui/tab_send.py:595` | `Are you sure you want to send the emails?` |
| 4 | `test_c4_start_asks_and_no_changes_nothing` | send, display | The progress file is begun before the question | `ui/tab_send.py:591` | A record is there |
| 4 | `test_c4_start_asks_and_no_changes_nothing` | send, display | No is noted on the screen | `ui/tab_send.py:600` | The status line is another one |
| 5 | `test_c7_attachments_are_exactly_these` | client files off, both off | The switch for the client files is not looked at | `core/email_builder.py:265` | Each client gets their own files all the same |
| 5 | `test_c7_attachments_are_exactly_these` | or one code, everyone off | No first code is taken | `core/email_builder.py:271` | Nobody gets a file of their own |
| 5 | `test_c7_attachments_are_exactly_these` | or two codes, and | No first code is taken | `core/email_builder.py:271` | The files go by the Return Type alone |
| 5 | `test_c7_attachments_are_exactly_these` | and | AND is taken for OR | `core/email_builder.py:281` | 201 also gets `201_GSTR1.pdf` and the file of 203 |
| 5 | `test_c7_attachments_are_exactly_these` | everyone off, both off | The switch for the files for everyone is not looked at | `core/email_builder.py:261` | Each client gets the notice all the same |
| 5 | `test_c7_attachments_are_exactly_these` | second code only or, second code only and | Client files only where an Identifier 1 is chosen | `core/email_builder.py:265` | Nobody gets a file of their own |
| 5 | `test_c7_attachments_are_exactly_these` | client files off, both off | Preview does not look at the switch for the client files | `core/email_builder.py:421` | Preview shows the client's own files, which no email holds |
| 5 | `test_c7_attachments_are_exactly_these` | second code only or, second code only and | Preview shows client files only where an Identifier 1 is chosen | `core/email_builder.py:421` | Preview shows the notice alone |
| 5 | `test_c7_attachments_are_exactly_these` | everyone off, both off | Preview does not look at the switch for the files for everyone | `core/email_builder.py:408` | Preview shows the notice, which no email holds |
| 5 | `test_c7_attachments_are_exactly_these` | and | With AND, a client with only one code gets no file (what would close G12) | `core/email_builder.py:286` | 203 gets no file |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | all 4 | The app writes straight into the file | `utils/file_utils.py:26` | The file holds 40 characters of the second save |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | session | A broken save of the session answers that all is well | `data/session_manager.py:73` | It answers `True` |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | saved list | A broken save of a list answers that all is well | `data/recipient_lists.py:117` | It answers that the list is saved |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | progress | A broken save of the progress does not even stand in the log | `data/checkpoint.py:167` | `Error saving checkpoint: …` is missing in the log |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | progress | The error of a broken save of the progress is let out (what closes G71) | `data/checkpoint.py:158, 167` | `OSError`: whoever records the email hears of it |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | preferences | A preference that was not saved stands in the log | `utils/file_utils.py:55` | `Error saving preference: …` stands in the log |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | all 4 | The new file is copied over the old one, not put in its place | `utils/file_utils.py:29` | `written into the old file, which a crash would have cut off` |
| 6 | `test_c8_save_cut_off_half_way_keeps_the_last_good_file` | all 4 | What a broken save has written is cleared away | `utils/file_utils.py:28` | The `.tmp` is not there |
| 7 | `test_save_cut_off_half_way_destroys_the_earlier_file` | template | A template is written into a new file, which then takes the place of the old one | `data/template_storage.py:103` | The earlier file is still whole |
| 7 | `test_save_cut_off_half_way_destroys_the_earlier_file` | profile | The same for a profile | `ui/main_window.py:755` | The earlier file is still whole |
| 7 | `test_save_cut_off_half_way_destroys_the_earlier_file` | theme | The same for the theme | `utils/theme_manager.py:72` | The earlier file is still whole |
| 7 | `test_save_cut_off_half_way_destroys_the_earlier_file` | theme | The theme is saved by the function that saves the other preferences | `utils/theme_manager.py:72` | The earlier file is still whole |
| 8 | `test_c9_saved_list_follows_clients_and_names_the_missing_one` | — | No box names the client who is gone | `ui/tab_recipients.py:157` | The box `Partial Load` has not come |
| 8 | `test_c9_saved_list_follows_clients_and_names_the_missing_one` | — | A saved list goes by the old row numbers | `data/recipient_lists.py:166` | Rows 0, 2 and 5 are ticked |
| 8 | `test_c9_saved_list_follows_clients_and_names_the_missing_one` | — | The box says how many are missing, but not who | `ui/tab_recipients.py:165` | `• farida@example.com` is missing in the box |
| 9 | `test_c10_every_address_is_checked_and_no_row_is_dropped` | — | Only the rows shown are checked | `ui/tab_excel.py:615` | `✓ All 150 emails valid` |
| 9 | `test_c10_every_address_is_checked_and_no_row_is_dropped` | — | The Recipients tab gets the first hundred rows | `ui/main_window.py:341, 385` | `100 == 150` rows |
| 9 | `test_c10_every_address_is_checked_and_no_row_is_dropped` | — | Nothing says that the table shows only the first hundred | `ui/tab_excel.py:623` | The line `Showing first 100 of 150 rows` is missing |
| 9 | `test_c10_every_address_is_checked_and_no_row_is_dropped` | — | An empty address counts as a wrong one | `ui/tab_excel.py:617` | `⚠ 2 invalid email(s)` |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | workbook | The list is read inside the click | `ui/tab_excel.py:411` | It was done in the window's own thread |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | folder | The folder is read inside the click | `ui/tab_attachments.py:300` | It was done in the window's own thread |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | connection | The window itself connects to Outlook | `ui/tab_send.py:383` | It was done in the window's own thread |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | test email | The test email goes out inside the click | `ui/tab_send.py:567` | It was done in the window's own thread |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | run | The whole run goes out inside the click | `ui/tab_send.py:651` | It was done in the window's own thread |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | test email, run | The emails go through the connection of the start-up | `core/outlook_sender.py:302` | No email was created: a connection works only in the thread that has made it |
| 10 | `test_c11_slow_work_runs_off_the_windows_thread` | run | One connection for the whole run | `core/outlook_sender.py:302` | One connection for eight emails |
| 11 | `test_c12_whole_mapping_comes_back` | all 3 | What is brought back leaves out the CC | `ui/tab_excel.py:741` | `cc` stands at the app's own guess |
| 11 | `test_c12_whole_mapping_comes_back` | all 3 | What is brought back leaves out the To column | `ui/tab_excel.py:740` | `to` stands at the app's own guess |
| 11 | `test_c12_whole_mapping_comes_back` | all 3 | What is brought back leaves out the BCC | `ui/tab_excel.py:742` | `bcc` stands at the app's own guess |
| 11 | `test_c12_whole_mapping_comes_back` | all 3 | What is brought back leaves out Identifier 1 | `ui/tab_excel.py:743` | `identifier` stands at the app's own guess |
| 11 | `test_c12_whole_mapping_comes_back` | all 3 | What is brought back leaves out Identifier 2 | `ui/tab_excel.py:744` | `identifier2` stands at the app's own guess |
| 11 | `test_c12_whole_mapping_comes_back` | session, profile | AND is not brought back | `ui/tab_excel.py:748` | OR in the place of AND |
| 11 | `test_c12_whole_mapping_comes_back` | profile with OR | OR is not brought back | `ui/tab_excel.py:749` | AND in the place of OR |
| 12 | `test_c13_mapping_change_keeps_hand_picked_ticks` | — | Another column ticks everybody again | `ui/main_window.py:388` | All eight are ticked |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The test email keeps the CC | `ui/tab_send.py:557` | `accounts@example.com` gets the test email too |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The test email keeps the BCC | `ui/tab_send.py:558` | `records@example.com` gets the test email too |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The first email itself is changed, not a copy | `ui/tab_send.py:555` | The run then sends Bharat's email to the own mailbox |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The mailbox chosen is not looked at | `ui/tab_send.py:528` | The question names `office@example.com` |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The test email goes without its files | `ui/tab_send.py:559` | No file is attached |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | preview mode ticked | With Preview mode ticked the test email is only opened | `ui/tab_send.py:143, 567` | Displayed once and never sent |
| 13 | `test_c14_test_email_goes_to_the_own_mailbox_only` | normal, preview mode ticked | The test email opens a record of its own | `ui/tab_send.py:556` | A record is there |

### The corrected test (plan, Section 10.13)

| Test | The change | Where | The corrected test | What it says |
|---|---|---|---|---|
| `test_save_session_is_atomic_no_tmp_left_behind` | The app writes straight into the file (`tmp_path = path`) | `utils/file_utils.py:26` | red | The session file holds the beginning of the second save, not the first one whole |
| `test_save_session_is_atomic_no_tmp_left_behind` | The same, with the test as it was before | `utils/file_utils.py:26`; `tests/test_persistence.py:28` | green | The old test does not notice: this is what the correction adds |
