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

## Part A: the fence (26-12-2026; made again on 27-12-2026, and in part on 28-12-2026)

Five independent checkers have looked at part A since it was first finished, three more at the repaired fence, three at the
finished one, two at the last repairs, two at what these had changed, and one once more when the helpers of part B stood.
What they found is settled in the plan, Sections 16.4, 16.6 and 16.8. So the fence and its checks have changed six times,
the fifth time at the beginning of part B, when the file `conftest.py` at the top of the project came as well (16.5). The
first five times all changes below were planted again, each alone. The sixth time eight came to them (five of own 24, one
each of own 26, own 28 and own 29), and the 202 old ones were planted again up to twelve at once, where neither their
places nor their checks touch each other; those that disturbed each other were planted once more apart.

**The lines.** They are those of the files as they stood when the row was written; since then some have moved, those of
`tests/conftest.py` above all (plan, 16.8, point 101). When the files of all writers of part B have been joined, every
line number in this file is worked out once more, for both parts.

- **Green:** 187 passed on version 1.8.0: the 82 existing tests, and 59 new checks with 105 variants.
- **Red:** 210 changes, looked at through 335 results: 311 red, each for the reason its line gives, and
  24 green because they had to be (such as the variant `first` where only a second test can notice a leak).
- Most changes are made in the fence itself, because these checks prove the fence. The two corrected tests at
  the end prove the app, so there the change is made in the app.
- Every one of the 105 variants has been red at least once.
- What no check would notice stands in the plan, Sections 16.4 and 16.8.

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

### 29 checks the plan does not name

They write down what else the later parts rely on, the two holes that part A found in its own fence (own 4 and own 3;
plan, Section 16.4, rulings 1 and 2), from own 11 to own 21 what the five checkers found, own 22 and own 23 what three more
found when they looked at the repaired fence, and own 24 and own 25 what two found when they looked at the last repairs. Own
26 belongs to the file `conftest.py` at the top of the project; own 27 and own 28 came with the last points (plan, 16.6),
and own 29 when one more had looked at the repairs of these (plan, 16.8).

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
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | An announced box that has not come forgotten at the very end, when a worker was at work after the body | `tests/conftest.py:867` | The inner test whose box never comes beside a worker has nothing to report |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | The fixture `outlook` takes its pretend out of the gate itself | `tests/conftest.py:1086` | The harmless inner test whose worker asks for it at its end is reported as `failed`: `Outlook was asked for, with no pretend one in place` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Asked only before the window works whether a worker is at work | `tests/conftest.py:856` | The harmless inner test whose window starts the worker is reported as `failed`: `This box was announced and never came` |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | Asked behind it whether the new worker is still at work, not whether there is one; with a pause of 0.3 seconds in front | `tests/conftest.py:856` | The harmless inner test whose window starts the worker is reported as `failed`: `This box was announced and never came` |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Nobody looks what a test file makes while it is loaded | `tests/conftest.py:398` | No file is named: the inner run died |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Only an application looked for, not a window | `tests/conftest.py:429` | `tests.test_c_window` is not named |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | Each file compared with the application of the run, not with what stood there before it | `tests/conftest.py:424` | The harmless `tests.test_d_harmless` is named as well |
| own 25 | `test_file_that_makes_an_application_or_a_window_is_named` | — | The application of a file that cannot be loaded goes with it | `tests/conftest.py:428` | No file is named, and nobody hears of the misspelt name: the inner run died |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | The refusal left out of the file `conftest.py` at the top | `conftest.py:69` | Exit code 0 instead of 4: the quick try beside the code ran |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | Only the first name on the command line looked at | `conftest.py:66` | The same, when a file in `tests/` is named before it |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | That file not taken along into the small copies | `tests/support/constants.py:168` | Exit code 0 instead of 4 |
| own 26 | `test_run_outside_the_folder_tests_is_refused` | — | The path of a named file taken as it was written | `conftest.py:67` | Exit code 0 instead of 4: `tests/../test_try.py` ran |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | A worker that has worked on after its test, but has ended meanwhile, not told | `tests/conftest.py:832` | The inner test that leaves it has nothing to report |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Nobody waits for a worker that a test has left at work | `tests/conftest.py:819` | The same |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Not even a moment allowed | `tests/support/constants.py:47` | `Nobody has waited` stands in the report of a test whose worker needs a tenth of a second more |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | It is told on top of the body's own failure | `tests/conftest.py:832` | `Nobody has waited` stands behind that failure |
| own 27 | `test_worker_that_works_on_after_its_test_is_told` | — | Nobody waits after a body that has failed | `tests/conftest.py:819` | The box that the end of its worker opens is missing from its report |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | The hook `pytest_keyboard_interrupt` taken out | `tests/conftest.py:219` | Exit code 1 instead of 2, and no report of the red test before it |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | The fence tells its findings all the same | `tests/conftest.py:676` | The same |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | It waits all the same | `tests/conftest.py:662` | The worker has come to its end: `tests/test_inner.waited_for` is there |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | What was handed in not done any more | `tests/conftest.py:662` | `tests/test_inner.ended` is missing |
| own 28 | `test_run_that_the_person_stops_still_tells_its_reports` | — | Python's log complains when it has nowhere to write to | `tests/conftest.py:261` | Python's complaints stand among the run's own words: `--- Logging error ---` |
| own 29 | `test_run_stuck_after_it_was_stopped_ends_too` | — | No limit for the end of a run that was stopped | `tests/conftest.py:262` | Exit code `None` instead of 1: the small copy had to end the run after 40 seconds |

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
driver of the window, on which all later checks stand. So most changes are made in these helpers; ten are made in
the app, because only the app can make that mistake (such as row 6: a whole number read as `201.0`).

- **Green:** 188 passed on version 1.8.0: the 17 checks of the plan's Section 10.3 with 48 variants, and 46 more with
  140.
- **Red:** 204 changes, looked at through 313 results: 302 red, each for the reason its line gives, and 11 green
  because they had to be (such as the variant `first` where only the next test can notice a leak).
- Every one of the 188 variants has been red at least once. The first 162 changes were planted twice in the files as they
  then stood, once on this PC as it is and once on two of its processors that three computing programs kept busy, because
  one of them had been green once by luck (plan, Section 16.7, ruling 11).
- Then three checkers looked at the helpers (plan, Section 16.8). That brought 42 changes more, and ten new ones in
  the place of ten that were no longer possible, were red with other words, or are caught by a second lock now. All the
  others were planted again, up to twelve at once where neither their places nor their checks touch each other, and
  those that disturbed each other once more apart, on a PC that was busy with much else.
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Sections 16.7 and 16.8.

### The checks of the plan's Section 10.3

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | The same email handed out by every `CreateItem` | `tests/support/fake_outlook.py:448` | The second email cannot be sent, because the first has gone: `Error: The item has been moved or deleted.` |
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | Always the window's own thread noted | `tests/support/fake_outlook.py:445` | The email sent from a thread of its own bears the number of the window's |
| 1 | `test_pretend_outlook_notes_everything_in_order` | — | Always the first connection noted | `tests/support/fake_outlook.py:440` | `1 == 4`: the four emails name one connection |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | item kind | `CreateItem` takes any number | `tests/support/fake_outlook.py:621` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | mailbox number | The numbers in front of the mailbox not looked at | `tests/support/fake_outlook.py:765` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | mailbox missing | The right numbers without a mailbox do nothing, and nobody hears of it | `tests/support/fake_outlook.py:764` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | name set | An email takes any name that is set | `tests/support/fake_outlook.py:705` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | name read | An email answers to any name that is read | `tests/support/fake_outlook.py:712` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | picture tag | Any tag makes a picture of the letter | `tests/support/fake_outlook.py:823` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | another thread | A connection works in every thread | `tests/support/fake_outlook.py:598` | `DID NOT RAISE` |
| 2 | `test_pretend_outlook_accepts_only_the_calls_of_today` | no CoInitialize | Outlook handed to a worker thread that has not called `CoInitialize()` | `tests/support/fence.py:342` | `DID NOT RAISE` |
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
| 6 | `test_made_up_office_is_what_the_plan_says` | — | The made-up profile holds the letter of the flow list, and a Universal BCC | `tests/support/dummy_office.py:278` | The letter in `audit.json` is not that of the plan |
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
| 10 | `test_restart_and_kill_differ` | kill with an email in hand | The dead run goes on writing into the data folder, past both locks | `tests/support/app_harness.py:271, 458` | The progress file is another one than before the kill |
| 10 | `test_restart_and_kill_differ` | restart with an email in hand | The dead run goes on writing into the data folder, past both locks | `tests/support/app_harness.py:271, 458` | The record says sent `[0, 1, 2]` |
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
| 12 | `test_driver_leaves_no_thread_and_no_timer_behind` | — | Work that still goes is not told | `tests/support/app_harness.py:2533` | `DID NOT RAISE` |
| 12 | `test_driver_leaves_no_thread_and_no_timer_behind` | — | Any hold that is still set excuses every work, as before | `tests/support/app_harness.py:320` | `DID NOT RAISE` |
| 13 | `test_drivers_stand_ins_end_with_the_test` | second | The pause put in place by plain assignment, not through `monkeypatch` | `tests/support/app_harness.py:249` | `the pause` is not the app's own any more |
| 13 | `test_drivers_stand_ins_end_with_the_test` | second | `.finish` not handed to `at_end_of_test()` | `tests/support/app_harness.py:593` | The auto-save timer of the first turn's window still runs |
| 13 | `test_drivers_stand_ins_end_with_the_test` | first, second | The pause put in place as a plain function, not as a static method | `tests/support/app_harness.py:249` | `is_static` is false while the driver runs |
| 13 | `test_drivers_stand_ins_end_with_the_test` | second | They are put in place by plain assignment, not through `monkeypatch` | `tests/support/app_harness.py:278` | `Python's own os.replace` and three more are not Python's any more |
| 14 | `test_readings_wait_at_their_hold` | workbook | The reading of a workbook does not wait at its hold | `tests/support/app_harness.py:343` | Nobody has come to the hold |
| 14 | `test_readings_wait_at_their_hold` | folder before its first file, folder after three files | The reading of a folder does not wait at its hold | `tests/support/app_harness.py:375` | Nobody has come to the hold |
| 14 | `test_readings_wait_at_their_hold` | folder after three files | It waits at the first file, whatever `after_files` says | `tests/support/app_harness.py:378` | No client of rows 0 to 2 has a file |
| 14 | `test_readings_wait_at_their_hold` | folder after three files | The files are handed out as Windows lists them | `tests/support/app_harness.py:377` | The first three files are those of 208, 207 and 206 |
| 15 | `test_profile_brings_the_folder_before_the_workbook` | — | `load_profile()` does not hold the workbook back | `tests/support/app_harness.py:1819` | `the workbook was opened` comes first |
| 16 | `test_end_of_a_test_is_silent` | last pause | A run held in a pause simply goes on, neither cancelled nor cut off | `tests/support/app_harness.py:2249, 2251` | The last email was handed: eight instead of seven |
| 16 | `test_end_of_a_test_is_silent` | last send, test email | The workers are left joined to their window when they are let go | `tests/support/app_harness.py:2254` | A box came after `finish()`: `Complete with Errors`, or `Test Failed` |
| 16 | `test_end_of_a_test_is_silent` | last send, test email | The email in hand goes out | `tests/support/app_harness.py:428` | One email more was handed |
| 16 | `test_end_of_a_test_is_silent` | connection, folder | Only those are let go that already stand at their hold (and a worker that is cut off still comes to one) | `tests/support/app_harness.py:371, 383, 426, 2271`; `tests/support/fake_outlook.py:356, 430` | `Waited 5 seconds in vain for the threads of a window that has ended` |
| 16 | `test_end_of_a_test_is_silent` | connection | Only a hold at which the worker stands already excuses it | `tests/support/app_harness.py:320` | `Nobody has waited for the end of an attempt to connect` |
| 16 | `test_end_of_a_test_is_silent` | folder | Only a hold at which the worker stands already excuses it | `tests/support/app_harness.py:320` | `Nobody has waited for the end of the reading of a client folder` |
| 17 | `test_a_run_nobody_waited_for_fails_its_test` | run, test email | Not looked whether a run, a test email or anything else still goes | `tests/support/app_harness.py:492` | `DID NOT RAISE` |
| 17 | `test_a_run_nobody_waited_for_fails_its_test` | test email | Looked only at runs | `tests/support/app_harness.py:2528` | `DID NOT RAISE` |
| 17 | `test_a_run_nobody_waited_for_fails_its_test` | test email | Work that still goes is not told | `tests/support/app_harness.py:2533` | `DID NOT RAISE` |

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
| own 8 | `test_made_up_office_writes_more_files` | — | `write_files()` gives every file the same content | `tests/support/dummy_office.py:407` | `1 == 3`: the files are all alike |
| own 8 | `test_made_up_office_writes_more_files` | — | A made-up file holds its own name alone, not that of its folder | `tests/support/dummy_office.py:407` | Two files of one name in two folders are alike |
| own 9 | `test_made_up_office_keeps_what_is_there` | — | `keep=True` writes every file anew | `tests/support/dummy_office.py:253` | The files the person had changed are the old ones again |
| own 10 | `test_made_up_profile_is_like_one_of_the_app` | everything, nothing | One key of a made-up profile misspelt | `tests/support/dummy_office.py:463` | The two files have other keys |
| own 10 | `test_made_up_profile_is_like_one_of_the_app` | nothing | A path that is left out written as null | `tests/support/dummy_office.py:478` | `None` where the app writes an empty text |
| own 11 | `test_made_up_office_can_be_written_by_hand` | — | Started by hand, it does not find the app's `config.py` | `tests/support/dummy_office.py:522` | `ModuleNotFoundError: No module named 'config'` |
| own 12 | `test_fixtures_give_an_empty_office_window` | — | The fixture `app` hands out a window that is ready to send | `tests/conftest.py:1009` | The window holds the flow list |
| own 13 | `test_driver_reaches_every_campaign` | other | The other list with the client folder of the flow list | `tests/support/app_harness.py:905` | The clients of the other list have no file of their own |
| own 13 | `test_driver_reaches_every_campaign` | golden and | The Universal BCC always typed before the letter | `tests/support/app_harness.py:914` | The Universal BCC stood in its box when the letter was taken over |
| own 13 | `test_driver_reaches_every_campaign` | golden or | The Universal BCC always typed after the letter | `tests/support/app_harness.py:911` | The box was still empty when the letter was taken over |
| own 13 | `test_driver_reaches_every_campaign` | golden or, golden and | The Universal BCC of the campaign before stays | `tests/support/app_harness.py:899` | Back at the flow list, `records@example.com` still stands in the box |
| own 13 | `test_driver_reaches_every_campaign` | all 3 | The two switches for files left as they are | `tests/support/app_harness.py:1038` | `Nobody could click Add Files... now: it is greyed out`: the next campaign cannot be set up |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a button that is greyed out | Not looked whether the button is greyed out | `tests/support/app_harness.py:1056` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a list that cannot be loaded | `load_list()` does not look whether the list has arrived | `tests/support/app_harness.py:709` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a heading that is not there | `load_list()` does not look at the column boxes | `tests/support/app_harness.py:633` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a choice the app does not know | `whole_mapping()` takes any key | `tests/support/dummy_office.py:152` | Another failure, which does not name the key |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a heading in other capitals, a sheet that is not there, a saved list that is not there | An entry that is not offered is passed over | `tests/support/app_harness.py:1620` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the sheet that is shown | `choose_sheet()` does not mind the sheet that is shown already | `tests/support/app_harness.py:1571` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a start before the first row | `apply_start()` does not look what the boxes have taken | `tests/support/app_harness.py:1555` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a letter nobody takes over | `compose()` does not look whether the letter was taken over | `tests/support/app_harness.py:672` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a folder that is not there | `set_attachments()` does not mind a folder the app has not taken | `tests/support/app_harness.py:710` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a row the search hides | `tick()` passes over a row that is not in the table | `tests/support/app_harness.py:736` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | Select All beside a search | `tick_all()` does not look who is ticked | `tests/support/app_harness.py:751` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | Preview of an unticked client | `preview()` shows whoever is chosen when the client is not offered | `tests/support/app_harness.py:1921` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the email of an unticked client | `file_names()` takes the row for the place among the emails | `tests/support/app_harness.py:1368` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a campaign that is not there | `ready_to_send()` does not mind a campaign that is not there | `tests/support/app_harness.py:916` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a list nobody loads | `wait_for_list()` waits only for the end of the reading | `tests/support/app_harness.py:1502` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | no attempt to connect | `wait_connection_end()` does not mind that nobody has tried | `tests/support/app_harness.py:829` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a connection that is refused, a connection that is not refused | `connect_outlook()` does not look at Start Sending | `tests/support/app_harness.py:816` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a mailbox that is not offered | `choose_mailbox()` leaves the box as it is when the mailbox is not offered | `tests/support/app_harness.py:986` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the end of no run, the pauses of no run | No words for a window without a run | `tests/support/app_harness.py:1166` | `AttributeError: 'NoneType' object has no attribute …` in the place of plain words |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the end of no test email | `wait_test_email_end()` does not mind that none was sent | `tests/support/app_harness.py:1207` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a kind of work that is not noted | `threads()` gives an empty list for a word it does not know | `tests/support/app_harness.py:1988` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | half the name of a menu entry | An entry of the menus that is not there is passed over | `tests/support/app_harness.py:1867` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a menu entry that is greyed out | A greyed-out entry of the menus is chosen all the same | `tests/support/app_harness.py:1868` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a timer that stands still | `fire_auto_save()` fires a timer that stands still | `tests/support/app_harness.py:1884` | The timer has fired all the same |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a damaged progress file | A progress file that cannot be read counts as none | `tests/support/app_harness.py:476` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out table | `tick()` does not look whether the table is greyed out | `tests/support/app_harness.py:824` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out box in the table | `tick()` does not look whether the box itself is greyed out | `tests/support/app_harness.py:829` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out Select All | `tick_all()` does not look at its button | `tests/support/app_harness.py:843` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out subject, a greyed-out letter, a greyed-out Universal BCC, a letter that takes no text | `compose()` does not look at its three boxes | `tests/support/app_harness.py:740, 743, 746` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | files for everyone while they are switched off, a client folder while client files are switched off | `set_attachments()` does not look at Add Files… and Browse… | `tests/support/app_harness.py:793, 796` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out Send tab, a hidden Preview tab | Not looked whether a person could go to the Send tab, or to Preview | `tests/support/app_harness.py:1193` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out list | `load_list()` does not look whether the tab is greyed out | `tests/support/app_harness.py:699` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out start | `apply_start()` does not look at its two boxes | `tests/support/app_harness.py:1705` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a greyed-out Test Matching | `test_matching()` does not look at its box | `tests/support/app_harness.py:1831` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a letter that takes no text | Not looked whether a box takes any text | `tests/support/app_harness.py:1178` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a menu entry in no menu, an entry of a greyed-out menu | Every entry of the window looked through, whether it stands in a menu or not | `tests/support/app_harness.py:2045` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | the same list, damaged meanwhile, the same list, held, the same list beside another load | `load_list()` looks only at the path the window holds | `tests/support/app_harness.py:709` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a table of the list before | What stands beside a box of the Recipients table not looked at | `tests/support/app_harness.py:887` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a mailbox under another name | The text of an entry of `Send from` not looked at | `tests/support/app_harness.py:988` | `DID NOT RAISE` |
| own 14 | `test_driver_fails_a_check_that_makes_a_mistake` | a client in Preview under another name | The text of an entry of Preview not looked at | `tests/support/app_harness.py:1923` | `DID NOT RAISE` |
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
| own 23 | `test_set_up_shows_every_change` | a client, by the app itself | `set_up()` hands out the app's own rows | `tests/support/app_harness.py:2133` | `set()`: nothing seems to have changed |
| own 24 | `test_ticks_in_the_app_and_on_screen` | — | `ticked(on_screen=True)` gives what the app holds | `tests/support/app_harness.py:772` | Row 3, which the search hides, counts as seen |
| own 25 | `test_progress_history_keeps_what_was_wiped` | — | `progress_history()` gives only what still stands there | `tests/support/app_harness.py:1402` | `✓ Outlook connected` is missing |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `pauses()` always means the newest run | `tests/support/app_harness.py:1262` | Five pauses in the place of seven |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `wait_run_end()` always waits for the newest run | `tests/support/app_harness.py:1195` | `Waited 5 seconds in vain for the end of the run, which stands at park_at_pause(5)` |
| own 26 | `test_two_runs_of_one_window_are_told_apart` | — | `park_at_pause()` always means the next run | `tests/support/app_harness.py:1095` | `Waited 5 seconds in vain for a worker to come to park_at_pause(7)` |
| own 27 | `test_threads_tell_who_did_the_work` | — | Always the window's own thread noted for a reading | `tests/support/app_harness.py:341` | The list seems to have been read in the window's own thread |
| own 27 | `test_threads_tell_who_did_the_work` | — | Only one of the two ways to read a workbook noted | `tests/support/app_harness.py:251` | One reading instead of two |
| own 27 | `test_threads_tell_who_did_the_work` | — | In the app: a run does not call `CoInitialize()` any more, as in an early version | `core/outlook_sender.py:151` | `Complete` should have come at the end of the run; what came was `Sending Stopped` |
| own 27 | `test_threads_tell_who_did_the_work` | — | In the app: subject, letter and BCC set only behind `Send()` | `core/outlook_sender.py:326, 330, 338, 364` | `Complete` should have come at the end of the run; what came was `Sending Stopped` |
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
| own 38 | `test_email_that_has_been_sent_takes_no_more` | — | An email that has been sent still takes changes, and they are written down | `tests/support/fake_outlook.py:611` | `it still takes: to` |
| own 39 | `test_other_work_nobody_waited_for_fails_its_test` | the reading of a workbook-over but not heard of, the reading of a client folder-over but not heard of, an attempt to connect-over but not heard of | Work that has ended, but whose end the window has not heard of, counts as waited for | `tests/support/app_harness.py:2533` | `DID NOT RAISE` |
| own 39 | `test_other_work_nobody_waited_for_fails_its_test` | the reading of a workbook-at work, the reading of a client folder-at work, an attempt to connect-at work | Work that still goes is not told | `tests/support/app_harness.py:2533` | `DID NOT RAISE` |
| own 39 | `test_other_work_nobody_waited_for_fails_its_test` | all 6 | Not looked whether a run, a test email or anything else still goes | `tests/support/app_harness.py:492` | `DID NOT RAISE` |
| own 39 | `test_other_work_nobody_waited_for_fails_its_test` | all 6 | Looked only at runs | `tests/support/app_harness.py:2528` | `DID NOT RAISE` |
| own 40 | `test_only_a_hold_of_its_own_excuses_a_run` | for a folder, of the window before | Any hold that is still set excuses every work, as before | `tests/support/app_harness.py:320` | `DID NOT RAISE` |
| own 40 | `test_only_a_hold_of_its_own_excuses_a_run` | it has not come to yet | Only a hold at which the worker stands already excuses it | `tests/support/app_harness.py:320` | `Nobody has waited for the end of a run`, although it would have stopped at its hold |
| own 40 | `test_only_a_hold_of_its_own_excuses_a_run` | for a folder, of the window before | What the window holds back during a run taken for a test email, or a reading, that is not over | `tests/support/app_harness.py:2532` | The test email, which was waited for, is told as well |
| own 40 | `test_only_a_hold_of_its_own_excuses_a_run` | it has not come to yet | What the window holds back during a run taken for a test email, or a reading, that is not over | `tests/support/app_harness.py:2532` | `Nobody has waited for the end of a test email`, which was waited for |
| own 40 | `test_only_a_hold_of_its_own_excuses_a_run` | for a folder, of the window before | Not looked whether a run, a test email or anything else still goes | `tests/support/app_harness.py:492` | `DID NOT RAISE` |
| own 41 | `test_dead_run_stays_away_from_the_saved_files` | all 3 | Python's own ways to replace and remove a file left to a window that has ended | `tests/support/app_harness.py:278` | The dead run has changed the saved files |
| own 41 | `test_dead_run_stays_away_from_the_saved_files` | saves by a name of its own | The new file that was to take the place of a saved one left behind | `tests/support/app_harness.py:460` | A `.tmp` lies beside the saved files |
| own 41 | `test_dead_run_stays_away_from_the_saved_files` | puts the record before it aside | A file that was only to be put aside goes, as a new one does | `tests/support/app_harness.py:460` | The progress file is gone |
| own 42 | `test_close_knows_by_itself_whether_a_run_goes` | asks nothing during a run | `close_normally()` asks only the app whether a run goes | `tests/support/app_harness.py:2208` | Nothing was announced, so nobody misses the question |
| own 42 | `test_close_knows_by_itself_whether_a_run_goes` | still asks after its end | `close_normally()` asks only the app whether a run goes | `tests/support/app_harness.py:2208` | The question was answered without a word, and the window has closed |
| own 42 | `test_close_knows_by_itself_whether_a_run_goes` | still asks after its end | An app that says for nothing that it is sending is blamed on the test | `tests/support/app_harness.py:2515` | `Nobody has waited for the end of a run`, although the test has |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: the Recipients table not built anew for a second list | `ui/components/recipient_list.py:152` | The clients of the flow list stand there |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: the table of the Excel tab not filled anew for a second list | `ui/tab_excel.py:556` | The clients of the flow list stand there |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: the name of the first file stays on the Excel tab | `ui/tab_excel.py:445` | `clients_flow.xlsx` stands there |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: the list of the files for everyone stays empty on the screen | `ui/components/file_list.py:297` | `[]` in the place of `Audit_Checklist.pdf` |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: every entry of Preview names the first client | `ui/tab_preview.py:295` | `The entry of Preview that stands for row 4 (mohan@example.org) reads 5. indus@example.org` |
| own 43 | `test_second_list_stands_on_every_tab` | — | In the app: every entry of `Send from` names the first mailbox | `ui/tab_send.py:428` | `office@example.com (Office)` stands there twice |
| own 44 | `test_button_in_a_hidden_part_is_not_shown` | — | `buttons()` asks only the button itself whether it is hidden | `tests/support/app_harness.py:1586` | The button counts as shown |
| own 45 | `test_every_column_box_reaches_the_emails` | all 6 | In the app: the five column boxes, and OR and AND, joined to nothing | `ui/tab_excel.py:234, 246, 258, 280, 292, 306` | The email is that of before the choice |
| own 46 | `test_driver_chooses_an_entry_as_a_person_does` | — | An entry chosen without Qt's word that a person did it | `tests/support/app_harness.py:1207` | Only the changes are heard |

### The checks that came with the points 134 to 142 of the checker for steadiness (28-12-2026)

- **Green:** 7 new checks with 9 variants, and the four checks of a run that stands still, which want a line of the list
  of threads now. The six that start no run of their own twelve times in a row, and all of them once more on one
  processor beside two programs that only compute.
- **Red:** 26 changes, looked at through 38 results: 31 red, each for the reason its line gives, and 7 green because they
  had to be (a run that only waits ends without the fence's own limit as well, and the other way round).
- Point 140 has no check: only words came of it, and what they advise was tried 72 times.
- Every older change that lies in a file touched here was planted again: 119 of part B, through 175 results, and 106 of
  part A, through 147 results. Each was red, or green, as before. One of them has another old text now: "A wait that was
  in vain says nothing" (`tests/support/hold.py`), because that line names the time of the wait itself.

**In the fence** (`tests/test_safety_net_fence.py`)

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own (point 134) | `test_run_that_computes_for_ever_ends_too` | in Python | Python's own two functions left in their place | `tests/conftest.py:231` | Exit code `None` instead of 1: the list was written, and the small copy had to end the run after 40 seconds |
| own (point 134) | `test_run_that_computes_for_ever_ends_too` | in C | Python's own limit no longer set behind that of the fence | `tests/conftest.py:389` | Exit code `None` instead of 1, and no list: the fence's own thread never gets Python's lock |
| own (point 134) | `test_run_that_computes_for_ever_ends_too` | in Python | The thread that ends the run never started | `tests/conftest.py:393` | Exit code `None` instead of 1: the list was written, and the small copy had to end the run after 40 seconds |
| own (point 134) | `test_run_that_the_person_stops_still_tells_its_reports` | — | The program waits for that thread at its end | `tests/conftest.py:392` | Exit code `None` instead of 2: the run was over, and its program went on until the small copy ended it |
| own (point 134) | `test_no_time_limit_is_left_over_from_an_earlier_test` | — | An earlier limit not taken off | `tests/conftest.py:404` | `2 <= 1`: that of the loading still runs beside that of the test |
| own (point 134) | `test_run_that_computes_for_ever_ends_too` | in Python, while it prints | The run ended without the list of threads | `tests/conftest.py:472` | No line of a list names the inner file, only the line that says where it happened |
| own (point 134) | `test_stuck_test_ends_the_run_with_a_list_of_threads` | — | The run ended without the list of threads | `tests/conftest.py:472` | No line of a list names the inner file, only the line that says where it happened |
| own (point 134) | `test_stuck_end_after_a_failure_ends_the_run_too` | — | The run ended without the list of threads | `tests/conftest.py:472` | No line of a list names the inner file, only the line that says where it happened |
| own (point 134) | `test_run_stuck_while_a_file_is_loaded_ends_too` | — | The run ended without the list of threads | `tests/conftest.py:472` | No line of a list names the inner file, only the line that says where it happened |
| own (point 134) | `test_run_stuck_after_its_last_test_ends_too` | — | The run ended without the list of threads | `tests/conftest.py:472` | No line of a list names the inner file, only the line that says where it happened |
| own (point 134) | `test_run_that_computes_for_ever_ends_too` | while it prints | The program ended by `os._exit()`, after which Qt still clears up | `tests/conftest.py:474` | Exit code `None` instead of 1: the list was written, and the small copy had to end the run after 40 seconds. What Qt says then is to be printed, and the thread that was printing is gone |

**In the helpers** (`tests/test_safety_net_support.py`)

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `load_list()` does not ask whether the window has ended | `tests/support/app_harness.py:642` | `['another list'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `compose()` does not ask whether the window has ended | `tests/support/app_harness.py:677` | `['another letter'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `set_attachments()` does not ask whether the window has ended | `tests/support/app_harness.py:725` | `['another notice'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `tick()` does not ask whether the window has ended | `tests/support/app_harness.py:753` | `['a tick'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `tick_all()` does not ask whether the window has ended | `tests/support/app_harness.py:771` | `['Select All'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `open_send_tab()` does not ask whether the window has ended | `tests/support/app_harness.py:813` | `['the Send tab'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `connect_outlook()` does not ask whether the window has ended | `tests/support/app_harness.py:839` | `['the connection'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `_look()` does not ask whether the window has ended | `tests/support/app_harness.py:1080` | `['a click'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `preview()` does not ask whether the window has ended | `tests/support/app_harness.py:1819` | `['Preview'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `choose_in_menu()` does not ask whether the window has ended | `tests/support/app_harness.py:1928` | `['the menu'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | `close_normally()` does not ask whether the window has ended | `tests/support/app_harness.py:2085` | `['a close'] == []` |
| own (point 135) | `test_nobody_can_go_on_in_a_window_that_has_ended` | — | The app started once more through the same driver | `tests/support/app_harness.py:2168` | `['a restart', 'a death'] == []` |
| own (point 135) | `test_restart_after_a_close_only_starts_the_app_again` | — | `restart()` closes the window also when the test has closed it | `tests/support/app_harness.py:2085, 2120` | `'Typed before the close' == 'Changed while the app was closed'`: the second close has saved over the change |
| own (point 137) | `test_readings_that_come_to_no_end_fail_their_test` | — | The driver looks a thousand times | `tests/support/app_harness.py:1536` | `DID NOT RAISE`: it came back only when the check itself began no more readings |
| own (point 137) | `test_readings_that_come_to_no_end_fail_their_test` | — | It gives up without a word | `tests/support/app_harness.py:1545` | `DID NOT RAISE` |
| own (point 138) | `test_shortened_wait_does_not_count_for_the_end_of_a_window` | — | The end of a window waits only as long as every other wait | `tests/support/app_harness.py:2351` | `Waited 0.1 seconds in vain for the threads of a window that has ended: ScanWorker` |
| own (point 142) | `test_worker_of_a_new_kind_ends_with_its_window` | — | Only the five workers of version 1.8.0 known, by their names | `tests/support/app_harness.py:1205` | Both files were saved beside the next window, or the workers still ran |
| own (point 142) | `test_worker_of_a_new_kind_ends_with_its_window` | — | Only what the window itself holds looked at | `tests/support/app_harness.py:1205` | `of a tab.json` was saved beside the next window, or its worker still ran |
| own (point 142) | `test_worker_of_a_new_kind_ends_with_its_window` | — | Only what its tabs hold looked at | `tests/support/app_harness.py:1205` | `of the window.json` was saved beside the next window, or its worker still ran |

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

---

## Part D: reading Excel, T3 (28-12-2026)

The checks of `tests/test_safety_net_excel_reading.py` write down how the app reads a list of clients. So every change is made in
the app: in its reader, in the Excel tab, and in a few places that hand the list on.

- **Green:** 73 passed on version 1.8.0: the 32 checks of the plan's Section 10.8 with 54 variants (one more than the plan names),
  and 12 more with 19.
- **Red:** 128 changes, looked at through 229 results: 174 red, each for the reason its line gives, and 55 green because
  they had to be (a variant that the change does not touch; and `own 4`, to which the repair named in row 5 does not
  reach).
- Every one of the 73 variants has been red at least once. Each change named in the plan's row was tried first, and none had to
  be exchanged; the others show what the named one does not reach.
- All changes were planted at least twice, the last time in the finished file; those that have to do with worker threads once more
  on two processors that two computing programs kept busy.
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Section 16.

### The checks of the plan's Section 10.8

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_list_chosen_with_browse` | workbook, macro workbook | Other words for the number of rows | `ui/tab_excel.py:480` | `'8 clients' == '8 rows'` |
| 1 | `test_list_chosen_with_browse` | macro workbook | `.xlsm` taken out of the endings | `core/excel_handler.py:101` | Nothing is loaded; nobody answered `Error Loading File`: `File must be .xlsx or .xlsm format` |
| 1 | `test_list_chosen_with_browse` | macro workbook | The ending compared with its capitals | `core/excel_handler.py:101` | The same |
| 1 | `test_list_chosen_with_browse` | workbook, macro workbook | The folder not remembered | `ui/components/dialogs.py:125` | `None` in the place of the folder |
| 1 | `test_list_chosen_with_browse` | workbook, macro workbook | A new list comes with nobody ticked | `ui/tab_recipients.py:296` | `[]` in the place of the eight rows |
| 1 | `test_list_chosen_with_browse` | workbook, macro workbook | The table on the tab leaves out the last client | `ui/tab_excel.py:569` | Harsha Pharma is missing in the table |
| 1 | `test_list_chosen_with_browse` | workbook, macro workbook | The addresses not looked at | `ui/tab_excel.py:620` | An empty text in the place of `✓ All 8 emails valid` |
| 2 | `test_apply_reads_from_the_chosen_row_and_column` | — | The chosen row not looked at (`header_row_idx = 0`) | `core/excel_handler.py:150` | Three made-up headings, from the empty cells beside the title: `['Column_1', …, 'Column_3']` |
| 2 | `test_apply_reads_from_the_chosen_row_and_column` | — | The chosen column not looked at (`col_offset = 0`) | `core/excel_handler.py:151` | Column A is read as well: `'Column_1' != 'Client Code'`, and there is one heading more |
| 2 | `test_apply_reads_from_the_chosen_row_and_column` | — | The Row box takes no number above 99 | `ui/tab_excel.py:180` | `(1, 1, 99) != (1, 1, 1000)` |
| 3 | `test_only_apply_and_refresh_use_the_boxes` | all 3 | The first row with more than one filled cell taken for the headings | `core/excel_handler.py:151` | The real headings are found: `['Column_1', …, 'Email']` |
| 3 | `test_only_apply_and_refresh_use_the_boxes` | another sheet, profile | The boxes set back to 1 by a change of sheet, and by every newly read file | `ui/tab_excel.py:442, 471` | `(1, 1) == (3, 2)` |
| 4 | `test_sheet_chosen_by_hand_is_forgotten` | restore, profile | A restore and a profile ask for the first sheet of the workbook by its name | `ui/tab_excel.py:1003` | The clients of `Clients` are listed: `[201, 202, 203]` |
| 4 | `test_sheet_chosen_by_hand_is_forgotten` | restore, profile | The Worksheet box shows the sheet that was read | `ui/tab_excel.py:454` | The box says `Second` |
| 4 | `test_sheet_chosen_by_hand_is_forgotten` | restore | The saved ticks not put back at a restore | `ui/main_window.py:559` | `[0, 1] == [1]` |
| 5 | `test_boxes_keep_the_last_workbooks_numbers` | another file, new session first | The boxes set back to 1 when a new file has been read | `ui/tab_excel.py:442` | `(1, 1) == (3, 2)` |
| 5 | `test_boxes_keep_the_last_workbooks_numbers` | new session first | The boxes set back to 1 by New Session alone | `ui/tab_excel.py:804` | `(1, 1) == (3, 2)` |
| 5 | `test_boxes_keep_the_last_workbooks_numbers` | another file, new session first | Refresh takes no notice of the boxes | `ui/tab_excel.py:708` | `Refreshed — 8 rows reloaded from file` |
| 6 | `test_start_past_the_end_gives_an_empty_list` | all 3 | An error when no column is left | `core/excel_handler.py:227` | Nobody answered `Error Loading File` / `No column is left`; the eight clients are still there |
| 6 | `test_start_past_the_end_gives_an_empty_list` | row, first row past the end | A start below the last row reads from row 1 after all | `core/excel_handler.py:154` | `'8 rows' == '0 rows'` |
| 6 | `test_start_past_the_end_gives_an_empty_list` | all 3 | The table on the tab not emptied | `ui/tab_excel.py:559` | Eight empty lines still stand there |
| 6 | `test_start_past_the_end_gives_an_empty_list` | first row past the end | The first row past the end taken for one of the list (`>` in the place of `>=`) | `core/excel_handler.py:153` | Nobody answered `Error Loading File` / `Error loading file: list index out of range` |
| 7 | `test_heading_cells` | empty, zero | The columns without a heading counted from 0 | `core/excel_handler.py:162` | `'Column_2' != 'Column_3'` |
| 7 | `test_heading_cells` | empty, zero | Counted from column A, whatever column is read first | `core/excel_handler.py:162` | `'Column_4' != 'Column_3'` |
| 7 | `test_heading_cells` | number | Only a text that is not blank taken for a heading | `core/excel_handler.py:162` | `'Column_3' != '2026'` |
| 7 | `test_heading_cells` | space | Only a text that is not blank taken for a heading | `core/excel_handler.py:162` | `'Column_3' != ' '` |
| 7 | `test_heading_cells` | date | Only a text that is not blank taken for a heading | `core/excel_handler.py:162` | `'Column_3' != '2026-04-01 00:00:00'` |
| 8 | `test_repeated_heading_keeps_the_right_hand_value` | — | The left-hand value kept | `core/excel_handler.py:177` | `[100, 200] == [900, '']` |
| 8 | `test_repeated_heading_keeps_the_right_hand_value` | — | The second heading of the same name gets a name of its own (Change 10) | `core/excel_handler.py:163` | `Amount` is offered once: `1 == 2` |
| 9 | `test_headings_that_differ_only_in_capitals` | — | The email goes to the address under the chosen heading | `core/email_builder.py:221` | `['right@example.com'] == ['left@example.com']` |
| 9 | `test_headings_that_differ_only_in_capitals` | — | Refresh puts the chosen heading back exactly | `ui/tab_excel.py:119` | `'EMAIL' == 'Email'` after Refresh |
| 9 | `test_headings_that_differ_only_in_capitals` | — | Of two headings that differ only in capitals the app chooses the left one | `ui/tab_excel.py:522` | `'Email' == 'EMAIL'` straight after Browse… |
| 10 | `test_blank_rows_are_skipped_and_blank_cells_stay_blank` | — | Blank rows kept | `core/excel_handler.py:170` | The second client is an empty one |
| 10 | `test_blank_rows_are_skipped_and_blank_cells_stay_blank` | — | The used-range note not looked at (`reset_dimensions()`) | `core/excel_handler.py:143` | The third client has no `Email` at all |
| 11 | `test_blank_row_is_judged_by_the_columns_read` | — | The whole row looked at, not only the columns read | `core/excel_handler.py:170` | `'4 rows' == '3 rows'` after Apply |
| 11 | `test_blank_row_is_judged_by_the_columns_read` | — | 0 and FALSE taken for empty (`if not any(row_values)`) | `core/excel_handler.py:170` | `'2 rows' == '4 rows'` after Browse… |
| 11 | `test_blank_row_is_judged_by_the_columns_read` | — | FALSE read as the number 0 | `core/excel_handler.py:177` | `(int, 0) != (bool, False)` |
| 12 | `test_row_with_only_a_space_counts_as_a_client` | — | The text looked at without the spaces around it | `core/excel_handler.py:170` | Only Asha is loaded |
| 13 | `test_formula` | never calculated, saved value | The formula itself read | `core/excel_handler.py:58` | `=TEXT(A2,"000")` stands in the row |
| 14 | `test_wrong_used_range_note_drops_rows` | — | The used-range note not looked at (`reset_dimensions()`) | `core/excel_handler.py:143` | `Loaded 8 rows from Excel` |
| 14 | `test_wrong_used_range_note_drops_rows` | — | A line in the log when the sheet goes on below its note | `core/excel_handler.py:148` | The warning stands in the log |
| 15 | `test_short_row_without_a_used_range_note_says_missing` | — | A short row filled up with empty cells | `core/excel_handler.py:173` | `'Reminder: ' == 'Reminder: {MISSING}'` |
| 15 | `test_short_row_without_a_used_range_note_says_missing` | — | The used-range note never looked at (`reset_dimensions()`) | `core/excel_handler.py:143` | The list with its note says `{MISSING}` as well |
| 16 | `test_sheet_in_view_is_read_but_the_first_is_shown` | refresh, apply | The Worksheet box shows the sheet that was read | `ui/tab_excel.py:454` | The box says `Feb` |
| 16 | `test_sheet_in_view_is_read_but_the_first_is_shown` | refresh, apply | Browse… reads the first sheet (Change 12) | `core/excel_handler.py:114` | January's client is listed from the beginning |
| 16 | `test_sheet_in_view_is_read_but_the_first_is_shown` | refresh | Refresh reads the sheet in view once more | `ui/tab_excel.py:694` | February's client is still listed |
| 16 | `test_sheet_in_view_is_read_but_the_first_is_shown` | apply | Apply reads the sheet in view once more | `ui/tab_excel.py:886` | February's client is still listed |
| 17 | `test_another_sheet_or_apply_resets_columns_and_ticks` | sheet and back, apply | The columns put back when a list was there before (G54) | `ui/tab_excel.py:482` | To is still `Email` |
| 17 | `test_another_sheet_or_apply_resets_columns_and_ticks` | sheet and back, apply | The ticks of every list remembered and put back (G58) | `ui/tab_excel.py:475, 490` | `[0, 2] == [0, 1, 2]` |
| 17 | `test_another_sheet_or_apply_resets_columns_and_ticks` | sheet and back, apply | AND goes back to OR with the other choices | `ui/tab_excel.py:512` | The logic is `OR` again |
| 18 | `test_sheet_names_ignore_capitals` | — | The name of a sheet compared exactly | `core/excel_handler.py:67` | `(False, "Sheet 'CLIENTS' not found")` in the place of `(True, '')` |
| 18 | `test_sheet_names_ignore_capitals` | — | An unknown name reads the sheet in view | `core/excel_handler.py:69` | `(True, '')` for a sheet that is not there |
| 18 | `test_sheet_names_ignore_capitals` | — | Apply's own way to read takes the sheet in view, whatever name it is given | `core/excel_handler.py:222` | `[303] == [301, 302]` |
| 19 | `test_file_that_cannot_be_loaded` | all 4 | The tab emptied when a load has failed | `ui/tab_excel.py:418` | `No file selected`, and nothing of the list is left |
| 19 | `test_file_that_cannot_be_loaded` | all 4 | The tab stays greyed out when a load has failed | `ui/tab_excel.py:415` | Nothing can be used any more |
| 19 | `test_file_that_cannot_be_loaded` | old format | `.xls` let through | `core/excel_handler.py:101` | No box has come: `'open file' != 'critical'`, the last window was that of Browse… |
| 19 | `test_file_that_cannot_be_loaded` | gone | Nobody looks whether the file is there | `core/excel_handler.py:98` | Windows' own words in the box: `[Errno 2] No such file or directory` |
| 19 | `test_file_that_cannot_be_loaded` | damaged | Plain words for a damaged workbook (G130) | `core/excel_handler.py:8, 124` | `Invalid Excel file format` |
| 19 | `test_file_that_cannot_be_loaded` | locked | No words of its own for a file that another program holds | `core/excel_handler.py:126` | Windows' own words in the box: `[Errno 13] Permission denied` |
| 20 | `test_failed_load_empties_the_reader_but_not_the_tab` | — | The reader not emptied before a load | `core/excel_handler.py:92` | `Validation Complete` should have come; what came was `Email Validation Issues` (Found 1 issue(s): …) |
| 20 | `test_failed_load_empties_the_reader_but_not_the_tab` | — | The tab emptied when a load has failed | `ui/tab_excel.py:418` | Nobody stands on the tab any more |
| 21 | `test_error_cell_is_taken_as_text` | — | An error of Excel read as an empty cell | `core/excel_handler.py:177` | `'Balance ' != 'Balance #N/A'` |
| 21 | `test_error_cell_is_taken_as_text` | — | A line in the log for every error of Excel | `core/excel_handler.py:178` | The warning stands in the log |
| 22 | `test_merged_cells_count_only_for_their_first_row` | — | An empty cell gets the value of the row above | `core/excel_handler.py:177` | The partner has the code 201 as well |
| 22 | `test_merged_cells_count_only_for_their_first_row` | — | Merged cells looked up in the workbook, and their value given to every row | `core/excel_handler.py:57, 143` | The same: the workbook really holds merged cells |
| 23 | `test_codes_shown_with_zeros_lose_them` | — | A number filled up to three digits when it is read | `core/excel_handler.py:177` | `'001' != '1'` in the table |
| 23 | `test_codes_shown_with_zeros_lose_them` | — | The same in the letters alone | `core/template_engine.py:85` | `'Code 001' != 'Code 1'` in the subjects |
| 24 | `test_list_asked_for_during_a_load_is_dropped` | — | The second request kept, and loaded when the first load has ended | `ui/tab_excel.py:399, 425` | `Loaded 5 rows from Excel`: the other list has come |
| 24 | `test_list_asked_for_during_a_load_is_dropped` | — | A box says that a list is still loading | `ui/tab_excel.py:399` | `['Still loading'] == []` |
| 24 | `test_list_asked_for_during_a_load_is_dropped` | — | Browse… not greyed out while a list is loading | `ui/tab_excel.py:428` | Browse… can be clicked |
| 25 | `test_profile_loaded_during_a_load_mixes_two_campaigns` | — | The second request kept, and loaded when the first load has ended | `ui/tab_excel.py:399, 425` | Two workbooks were read since the click on Refresh: `3 == (1 + 1)` |
| 25 | `test_profile_loaded_during_a_load_mixes_two_campaigns` | — | A box says that a list is still loading | `ui/tab_excel.py:399` | Nobody answered `Still loading` |
| 26 | `test_new_session_during_a_load_brings_the_list_back` | — | A list that arrives after New Session forgotten | `ui/tab_excel.py:416, 795` | `New session started` still stands at the bottom, and no list has come |
| 27 | `test_columns_are_guessed_by_these_words` | all 5 | Nothing guessed | `ui/tab_excel.py:510` | Identifier 1 is not chosen |
| 27 | `test_columns_are_guessed_by_these_words` | email before to | The word `to` looked for before `email` | `ui/tab_excel.py:525` | To is `To Address` |
| 27 | `test_columns_are_guessed_by_these_words` | cc first | A heading that begins with CC never taken for To | `ui/tab_excel.py:528` | To is `Client Mail` |
| 27 | `test_columns_are_guessed_by_these_words` | paid | Only whole words counted for Identifier 1 | `ui/tab_excel.py:540` | Identifier 1 is `Client Code` |
| 27 | `test_columns_are_guessed_by_these_words` | no address | To left empty where no heading speaks of an address | `ui/tab_excel.py:525` | To is empty |
| 28 | `test_change_saved_in_excel_counts_only_after_refresh` | — | The columns not put back after Refresh | `ui/tab_excel.py:702` | Identifier 2 is not chosen any more |
| 28 | `test_change_saved_in_excel_counts_only_after_refresh` | — | The workbook read afresh when the Send tab opens | `ui/main_window.py:477` | The new address is used without Refresh |
| 28 | `test_change_saved_in_excel_counts_only_after_refresh` | — | Refresh shows the list as it was read first | `ui/tab_excel.py:700` | The old address is still used after Refresh |
| 29 | `test_renamed_heading_is_swapped_for_the_guess_at_refresh` | — | A box says that the heading has gone, and To is left empty | `ui/tab_excel.py:730` | To is empty: `None == 'CC Email'` |
| 29 | `test_renamed_heading_is_swapped_for_the_guess_at_refresh` | — | Only a box says so | `ui/tab_excel.py:730` | `['Column not found'] == []` |
| 30 | `test_rows_and_columns_hidden_in_excel_are_loaded` | row | The workbook opened in the ordinary way, and hidden rows left out | `core/excel_handler.py:57, 143` | `Loaded 1 rows from Excel` |
| 30 | `test_rows_and_columns_hidden_in_excel_are_loaded` | column | The headings looked through from right to left | `ui/tab_excel.py:527` | To is `Email` |
| 30 | `test_rows_and_columns_hidden_in_excel_are_loaded` | column | The workbook opened in the ordinary way, and hidden columns left out | `core/excel_handler.py:57, 143` | The same: the workbook really holds a hidden column |
| 31 | `test_validate_emails_button` | — | Validate Emails leaves out the blank addresses | `core/excel_handler.py:423` | `Found 5 issue(s):` |
| 31 | `test_validate_emails_button` | — | The line on the tab counts blank addresses too | `ui/tab_excel.py:617` | `⚠ 5 invalid email(s)` |
| 31 | `test_validate_emails_button` | — | No suggestion for a known slip | `core/excel_handler.py:436` | `Did you mean asha@gmail.com?` is missing |
| 31 | `test_validate_emails_button` | — | Wrong addresses not marked in the table | `ui/tab_excel.py:601` | `('', False) != ('Invalid email format', True)`: no cell is marked |
| 31 | `test_validate_emails_button` | — | A comma separates addresses as well | `core/validators.py:95` | `Row 6` is missing: two addresses with a comma count as right |
| 32 | `test_validate_emails_names_the_wrong_excel_row` | — | The number each row has in the sheet noted, and named | `core/excel_handler.py:166, 180, 431` | `Row 6: bad: Missing @ symbol` |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_cell_beside_the_list_does_not_stop_the_load` | without one | Nobody looks whether a cell still has a heading | `core/excel_handler.py:175` | Nobody answered `Error Loading File` / `Error loading file: list index out of range` |
| own 1 | `test_cell_beside_the_list_does_not_stop_the_load` | with a used-range note | Nothing read right of the last heading | `core/excel_handler.py:158` | `Column_4` is missing |
| own 2 | `test_every_word_of_the_guess_counts_in_its_order` | — | The word `recipient` not looked for | `ui/tab_excel.py:525` | To is `Phone`, simply the first column |
| own 2 | `test_every_word_of_the_guess_counts_in_its_order` | — | The word `gstin` not looked for | `ui/tab_excel.py:537` | Identifier 1 is `Client` |
| own 2 | `test_every_word_of_the_guess_counts_in_its_order` | — | The word `mail` looked for before `e-mail` | `ui/tab_excel.py:525` | To is `Mail` |
| own 3 | `test_refresh_reads_the_same_sheet_from_the_same_start` | — | Apply reads the sheet in view | `ui/tab_excel.py:886` | The clients of the first sheet are listed |
| own 3 | `test_refresh_reads_the_same_sheet_from_the_same_start` | — | Refresh reads the sheet in view | `ui/tab_excel.py:694` | The clients of the first sheet are listed |
| own 3 | `test_refresh_reads_the_same_sheet_from_the_same_start` | — | Refresh takes no notice of the boxes | `ui/tab_excel.py:708` | `Refreshed — 4 rows reloaded from file`: the headings count as a client |
| own 3 | `test_refresh_reads_the_same_sheet_from_the_same_start` | — | The columns not put back after Refresh | `ui/tab_excel.py:702` | Identifier 2 is not chosen any more |
| own 4 | `test_number_typed_but_not_applied_counts_at_refresh` | row | Refresh reads from where the list was read before | `ui/tab_excel.py:696, 878` | `Refreshed — 8 rows reloaded from file` |
| own 4 | `test_number_typed_but_not_applied_counts_at_refresh` | column | Refresh reads from where the list was read before | `ui/tab_excel.py:696, 878` | `Client Code` is still the first heading |
| own 4 | `test_number_typed_but_not_applied_counts_at_refresh` | row | Refresh looks at the boxes only from 3 on | `ui/tab_excel.py:708` | `Refreshed — 8 rows reloaded from file` |
| own 4 | `test_number_typed_but_not_applied_counts_at_refresh` | column | Refresh looks at the boxes only from 3 on | `ui/tab_excel.py:708` | `Client Code` is still the first heading |
| own 5 | `test_worksheet_box_offers_the_sheets_of_this_workbook` | — | The sheets of the workbook before not taken out of the Worksheet box | `ui/tab_excel.py:452` | The box still names `Jan`: at Refresh nobody answered `Error Loading File` / `Sheet 'Jan' not found` |
| own 5 | `test_worksheet_box_offers_the_sheets_of_this_workbook` | — | Only the first sheet offered | `ui/tab_excel.py:453` | `['Jan'] == ['Jan', 'Feb']` |
| own 6 | `test_tab_is_greyed_out_while_a_list_is_loading` | — | Only Browse… greyed out while a list is loading | `ui/tab_excel.py:431` | Refresh, Worksheet, Apply and Validate Emails can be used meanwhile |
| own 6 | `test_tab_is_greyed_out_while_a_list_is_loading` | — | They stay greyed out when the load has ended | `ui/tab_excel.py:415, 458` | Refresh cannot be clicked after the load |
| own 6 | `test_tab_is_greyed_out_while_a_list_is_loading` | — | Refresh can be clicked before there is a list | `ui/tab_excel.py:147` | Refresh can be used in the empty window |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | To | The box of To joined to nothing | `ui/tab_excel.py:234` | `['accounts.201@example.net'] == ['asha@example.com']`: the choice stands in its box alone |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | CC | The box of CC joined to nothing | `ui/tab_excel.py:246` | `[] == ['asha@example.com']` |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | BCC | The box of BCC joined to nothing | `ui/tab_excel.py:258` | `[] == ['asha@example.com']` |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | Identifier 1 | The box of Identifier 1 joined to nothing | `ui/tab_excel.py:280` | `'201_GSTR1.pdf' != 'Asha Traders.pdf'` |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | Identifier 2 | The box of Identifier 2 joined to nothing | `ui/tab_excel.py:292` | `Asha Traders.pdf` is missing |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | AND and OR | The buttons OR and AND joined to nothing | `ui/tab_excel.py:306` | Both files of 201, as with OR |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | To, CC, BCC, Identifier 1, Identifier 2 | The boxes stay deaf after a list was read | `ui/tab_excel.py:513` | The choice does not reach the email |
| own 7 | `test_column_chosen_by_hand_counts_for_the_emails` | To, CC, BCC, Identifier 1, Identifier 2 | The boxes stay deaf after a Refresh | `ui/tab_excel.py:752` | The second choice, after the Refresh, does not reach the email |
| own 8 | `test_refresh_keeps_every_column_choice` | — | `-- None --` not put back after Refresh | `ui/tab_excel.py:726` | Identifier 1 is `Client Code` again, the app's own guess |
| own 8 | `test_refresh_keeps_every_column_choice` | — | BCC not put back after Refresh | `ui/tab_excel.py:742` | BCC is not chosen any more |
| own 9 | `test_blank_template_is_read_as_it_is_meant` | — | Another heading for the address in the blank template | `ui/tab_excel.py:916` | `'Address' != 'Email'` |
| own 9 | `test_blank_template_is_read_as_it_is_meant` | — | The sheet with the instructions in view | `ui/tab_excel.py:970` | The instructions are read as a list |
| own 10 | `test_new_session_leaves_nothing_on_the_excel_tab` | — | The name of the file left standing after New Session | `ui/tab_excel.py:800` | `two_sheets.xlsx` still stands there |
| own 10 | `test_new_session_leaves_nothing_on_the_excel_tab` | — | The table on the tab not emptied by New Session | `ui/tab_excel.py:819` | The clients still stand in the table |
| own 10 | `test_new_session_leaves_nothing_on_the_excel_tab` | — | The column boxes and AND left as they were | `ui/tab_excel.py:813` | The choices still stand in their boxes, AND among them |
| own 10 | `test_new_session_leaves_nothing_on_the_excel_tab` | — | The Worksheet box left as it was | `ui/tab_excel.py:805` | `Clients` and `Second` are still offered |
| own 10 | `test_new_session_leaves_nothing_on_the_excel_tab` | — | Refresh not greyed out by New Session | `ui/tab_excel.py:803` | Refresh can still be clicked |
| own 11 | `test_headings_of_the_list_reach_the_compose_tab` | — | The Compose tab not told of a new list | `ui/main_window.py:336` | `[] != ['Client Code', 'Client Name', 'Email']`: no heading is offered for the subject, and none for the letter |
| own 11 | `test_headings_of_the_list_reach_the_compose_tab` | — | The headings offered for the subject alone | `ui/tab_compose.py:387` | The same for the letter alone |
| own 11 | `test_headings_of_the_list_reach_the_compose_tab` | — | The line under the letter not worked out anew when a list comes | `ui/tab_compose.py:389` | It still calls `Client Name` missing, as before the list came |
| own 12 | `test_recipients_tab_puts_the_chosen_columns_first` | — | The Recipients tab not told of another choice of columns | `ui/main_window.py:384` | `Accounts Email` still stands first |

---

## Part D: matching (28-12-2026)

- **Green:** the 48 checks of `tests/test_safety_net_matching.py`, 75 with their variants, on version 1.8.0.
- **Red:** 108 changes, looked at through 142 results: 141 red, each for the reason its line gives, and 1 green because it
  had to be: a Start that waits for the reading (row 12) does not help a run that is started after it (row 13). Every one of
  the 75 variants has been red at least once.
- Every change is made in the app itself, because these checks write down what the app does. A change named in a row of the
  plan stands first among those of its row.

### The checks of the plan's Section 10.9

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_code_anywhere_in_the_name_ignoring_capitals` | — | A code counts only when no letter or digit stands beside it | `core/attachment_matcher.py:133` | 101 gets only `101_a.pdf` |
| 1 | `test_code_anywhere_in_the_name_ignoring_capitals` | — | Capitals count | `core/attachment_matcher.py:133` | abc77 gets nothing |
| 1 | `test_code_anywhere_in_the_name_ignoring_capitals` | — | The spaces around a code count | `core/email_builder.py:270`; `core/attachment_matcher.py:122` | abc77 gets nothing |
| 2 | `test_folder_names_never_count` | — | The whole path of a file is looked at, not its name alone | `core/attachment_matcher.py:133` | The client gets `summary.pdf` |
| 2 | `test_folder_names_never_count` | — | Subfolders are never read | `utils/file_utils.py:294` | `Found 0 files`: the check would prove nothing, and says so |
| 3 | `test_subfolders_only_when_ticked` | off | Subfolders are always read | `utils/file_utils.py:294` | `Found 6 files` in the place of 5 |
| 3 | `test_subfolders_only_when_ticked` | on | Subfolders are never read | `utils/file_utils.py:294` | `Found 5 files` in the place of 6 |
| 3 | `test_subfolders_only_when_ticked` | off, on | "Include subfolders" is ticked when the app starts | `ui/tab_attachments.py:158` | The box is ticked at the start |
| 4 | `test_client_folder_with_a_long_path` | 241 characters | The sign for a long path is never put in front | `utils/file_utils.py:82` | Outlook is handed the path without the sign |
| 4 | `test_client_folder_with_a_long_path` | on a server | The sign for a long path is never put in front | `utils/file_utils.py:82` | The path of 241 characters stays as it is |
| 4 | `test_client_folder_with_a_long_path` | 240 characters | It is put there from 240 characters on | `utils/file_utils.py:82` | Outlook is handed the path with the sign |
| 4 | `test_client_folder_with_a_long_path` | on a server | It is put there from 240 characters on | `utils/file_utils.py:82` | The path of 240 characters is changed |
| 4 | `test_client_folder_with_a_long_path` | on a server | A path on a server is treated like one on a drive | `utils/file_utils.py:85` | `UNC` is missing in the path |
| 4 | `test_client_folder_with_a_long_path` | on a server | A path that has the sign gets a second one | `utils/file_utils.py:78` | The sign stands there twice |
| 5 | `test_subfolder_tick_counts_only_after_rescan` | — | A click on "Include subfolders" reads the folder again | `ui/tab_attachments.py:159` | `Found 5 files` straight after the click, in the place of 6 |
| 5 | `test_subfolder_tick_counts_only_after_rescan` | — | Rescan does not look at the tick | `ui/tab_attachments.py:288` | Still `Found 6 files` after Rescan |
| 6 | `test_file_added_after_the_read_needs_a_rescan` | — | The folder is read again before each answer | `core/attachment_matcher.py:124` | The late file goes along without a Rescan |
| 6 | `test_file_added_after_the_read_needs_a_rescan` | — | Rescan is joined to nothing | `ui/tab_attachments.py:165` | The late file is missing after Rescan as well |
| 7 | `test_and_with_one_code_empty_uses_the_other_alone` | second empty | With AND a client needs both codes, or gets no file | `core/email_builder.py:279` | Client 203 gets nothing |
| 7 | `test_and_with_one_code_empty_uses_the_other_alone` | first empty | With AND a client needs both codes, or gets no file | `core/email_builder.py:279` | The client without a code gets nothing |
| 7 | `test_and_with_one_code_empty_uses_the_other_alone` | second empty, first empty | AND is treated as OR | `core/email_builder.py:281` | Client 201 gets three files in the place of one |
| 8 | `test_statistics_count_each_code_alone` | — | The match line counts the codes of Identifier 1 alone | `ui/main_window.py:374` | `2/2` in the place of `3/3` |
| 8 | `test_statistics_count_each_code_alone` | — | AND is treated as OR | `core/email_builder.py:281` | Client 202 gets both files, that of 101 among them |
| 9 | `test_match_line_and_its_list` | two missing | The red line comes only for more than two codes | `ui/tab_attachments.py:342` | The match line ends in `✓`: nothing says that two codes have no file |
| 9 | `test_match_line_and_its_list` | all | The red line comes always | `ui/tab_attachments.py:342` | `0 unmatched` in red |
| 9 | `test_match_line_and_its_list` | two missing | View List names only the first code | `ui/tab_attachments.py:363` | `2. 208` is missing in the box |
| 10 | `test_without_a_code_column_nobody_gets_a_client_file` | — | The tab is always told which codes there are | `ui/main_window.py:366` | The match line is empty |
| 10 | `test_without_a_code_column_nobody_gets_a_client_file` | — | Without a column of codes the tab's own list of codes is emptied, and the line stays | `ui/main_window.py:379` | The box `Error` in the place of `Report Generated` |
| 10 | `test_without_a_code_column_nobody_gets_a_client_file` | — | The emails keep the column of codes chosen before | `ui/main_window.py:357` | Every client still gets the own file |
| 11 | `test_answers_given_during_a_rescan_are_kept` | one code | The answers are forgotten when the folder has been read | `core/attachment_matcher.py:94` | The match line says `8/8` |
| 11 | `test_answers_given_during_a_rescan_are_kept` | two codes with AND | The answers are forgotten when the folder has been read | `core/attachment_matcher.py:94` | Client 202 has the own file after all |
| 11 | `test_answers_given_during_a_rescan_are_kept` | two codes with AND | An answer for two codes together is remembered as well | `core/attachment_matcher.py:219, 229` | Client 201 goes without as well |
| 11 | `test_answers_given_during_a_rescan_are_kept` | one code, two codes with AND | A Rescan does not forget the answers of before | `core/attachment_matcher.py:82` | While the folder is being read a client still has the file found before |
| 11 | `test_answers_given_during_a_rescan_are_kept` | one code, two codes with AND | Rescan is joined to nothing | `ui/tab_attachments.py:165` | Nothing is being read, and the clients have their files |
| 12 | `test_emails_put_together_during_a_folder_read` | — | Start does nothing while the client folder is being read | `ui/tab_send.py:584` | `No run was started in this window` |
| 13 | `test_emails_stay_without_files_after_the_folder_has_been_read` | — | The answers are forgotten when the folder has been read | `core/attachment_matcher.py:94` | The match line says `8/8` in the place of `3/8` |
| 14 | `test_resume_during_a_folder_read_sends_without_the_files` | — | Resume does nothing while the client folder is being read | `ui/tab_send.py:669` | `No run was started in this window` |
| 15 | `test_profile_after_an_earlier_folder_leaves_clients_without_files` | before the first file, after three files | Another folder sets the number of files back to 0 | `core/attachment_matcher.py:61` | Each of the five clients gets the own file |
| 16 | `test_folder_chosen_during_a_read_is_never_read` | — | The folder chosen during a reading is read afterwards | `ui/tab_attachments.py:285, 316` | `Found 5 files`: those of the folder that is shown |
| 17 | `test_same_folder_chosen_again_during_a_read_loses_its_first_files` | — | The folder chosen during a reading is read afterwards | `ui/tab_attachments.py:285, 316` | `Found 8 files` in the place of 5 |
| 18 | `test_new_session_during_a_folder_read_keeps_its_files` | — | A reading that ends when no folder is set any more is ignored, and its files are thrown away | `ui/tab_attachments.py:305` | `No folder selected` in the place of `Found 8 files (…)` |
| 18 | `test_new_session_during_a_folder_read_keeps_its_files` | — | Rescan without a folder empties the list of files | `core/attachment_matcher.py:77` | After Rescan nobody gets a file |
| 19 | `test_folder_that_cannot_be_opened_keeps_the_old_files` | — | The Folder box takes the new name only when the folder could be opened | `ui/tab_attachments.py:266, 275` | The box still shows the folder of before |
| 19 | `test_folder_that_cannot_be_opened_keeps_the_old_files` | — | A folder that cannot be opened takes the files of the one before away | `core/attachment_matcher.py:55` | Nobody gets a file |
| 20 | `test_folder_that_disappears_reads_as_empty` | — | A folder that is not there is an error | `utils/file_utils.py:320` | `Error scanning: …` in the place of `Found 0 files (0 B)` |
| 21 | `test_folder_read_that_breaks_off_looks_complete` | closed subfolder | A subfolder that cannot be opened is named in the log | `utils/file_utils.py:296` | The log holds a warning that names the folder `closed` |
| 21 | `test_folder_read_that_breaks_off_looks_complete` | connection lost | A reading that breaks off is an error | `utils/file_utils.py:322` | `Error scanning: …` in the place of `Found 3 files (…)` |
| 22 | `test_filler_in_the_code_cell_brings_other_clients_files` | all 4 | A filler is no code for the emails | `core/email_builder.py:271` | The client gets nothing |
| 22 | `test_filler_in_the_code_cell_brings_other_clients_files` | all 4 | A filler is no code for the match line | `ui/main_window.py:372` | The match line is empty |
| 23 | `test_code_shown_with_zeros_brings_other_clients_files` | — | A number is read with zeros in front, as Excel shows it | `core/excel_handler.py:177` | The third client gets only the own file |
| 24 | `test_two_codes_in_one_cell_find_nothing` | semicolon | The cell is split at a semicolon and at a slash | `core/email_builder.py:272` | The client gets `201_a.pdf` and `202_a.pdf` |
| 24 | `test_two_codes_in_one_cell_find_nothing` | slash | The cell is split at a semicolon and at a slash | `core/email_builder.py:272` | The client gets `GST-101_a.pdf` |
| 24 | `test_two_codes_in_one_cell_find_nothing` | semicolon, slash | The red line comes only for more than one code | `ui/tab_attachments.py:342` | There is no red line |
| 25 | `test_every_kind_of_file_is_taken` | lock file, shortcut, copy | Lock files, shortcuts and copies are left out | `utils/file_utils.py:336` | The client gets `201_a.pdf` alone |
| 25 | `test_every_kind_of_file_is_taken` | empty file | A file of 0 bytes is left out | `utils/file_utils.py:313` | The client gets `201_a.pdf` alone |
| 25 | `test_every_kind_of_file_is_taken` | old version in a subfolder | Of several files with one name only the first is kept | `core/attachment_matcher.py:91` | The client gets `201_a.pdf` alone |
| 25 | `test_every_kind_of_file_is_taken` | old version in a subfolder | The file of that name in the client folder itself is attached, wherever the one that was found lies | `core/email_builder.py:287` | `201_a.pdf` twice, and the old one not at all |
| 25 | `test_every_kind_of_file_is_taken` | lock file | Hidden files are left out | `utils/file_utils.py:313` | The client gets `201_a.pdf` alone |
| 26 | `test_file_in_both_halves_is_attached_twice` | — | A file goes along only once, however its path is written | `core/email_builder.py:287` | Client 201 has the file once |
| 27 | `test_static_file_edits_reach_every_client` | — | A drop adds nothing | `ui/components/file_list.py:155` | `M.pdf` is missing after the drop |
| 27 | `test_static_file_edits_reach_every_client` | — | Remove takes the file off the screen only | `ui/components/file_list.py:163` | `Z.pdf` is still there after Remove |
| 27 | `test_static_file_edits_reach_every_client` | — | A file that stands there already is added once more | `ui/components/file_list.py:269` | `Z.pdf` stands there twice |
| 27 | `test_static_file_edits_reach_every_client` | — | Clear All empties only the list on the screen | `ui/components/file_list.py:323` | `A.pdf` and `M.pdf` are still there after Clear All |
| 27 | `test_static_file_edits_reach_every_client` | — | Nobody is told when the list changes | `ui/tab_attachments.py:114` | Nobody gets `Z.pdf` and `A.pdf` |
| 27 | `test_static_file_edits_reach_every_client` | — | Remove takes the file off the emails only, not off the screen | `ui/components/file_list.py:162` | `Z.pdf` still stands in the list |
| 28 | `test_file_for_everyone_that_is_gone_still_counts` | — | Only files that are there count as attachments | `ui/tab_send.py:482` | `With attachments: 0` |
| 28 | `test_file_for_everyone_that_is_gone_still_counts` | — | The text at the stop names the reason of the last failure | `core/outlook_sender.py:513` | The box names `Office_Notice.pdf` |
| 29 | `test_test_matching_box` | no match | Another text when no file matches | `ui/tab_attachments.py:390` | `Nothing found for "999"` |
| 29 | `test_test_matching_box` | all 4 | Enter is not joined to the test | `ui/tab_attachments.py:227` | The title is still `Matched Files`, the list empty |
| 29 | `test_test_matching_box` | all 4 | The button Test is not joined to the test | `ui/tab_attachments.py:231` | The title is still `Matched Files`, the list empty |
| 29 | `test_test_matching_box` | nothing typed | An empty box is looked up like a code | `ui/tab_attachments.py:378` | `No files match ""` |
| 29 | `test_test_matching_box` | no folder | Not looked whether a folder was read | `ui/tab_attachments.py:382` | `No files match "201"` |
| 29 | `test_test_matching_box` | match | The size left out of the lines | `ui/components/file_list.py:423` | `201_GSTR3B.pdf` without its size |
| 30 | `test_remove_on_test_matching_changes_nothing` | — | The emails follow the list of Test Matching | `ui/tab_attachments.py:237` | The email holds only `101_a.pdf` |
| 31 | `test_file_dropped_on_test_matching_goes_to_nobody` | — | The emails follow the list of Test Matching | `ui/tab_attachments.py:237` | The email holds `Office_Notice.pdf` as well |
| 32 | `test_match_report` | saved | The sheet `Unmatched` left out | `core/attachment_matcher.py:456` | The report has two sheets in the place of three |
| 32 | `test_match_report` | cannot be saved | A save that failed is called a success | `core/attachment_matcher.py:397` | `Report Generated` in the place of `Report Not Saved` |
| 33 | `test_size_warnings` | over | The limit itself counts as too much | `ui/tab_attachments.py:469` | 1000 bytes `exceed 25MB limit!` |
| 33 | `test_size_warnings` | approaching | A word only above 90% of the limit | `ui/tab_attachments.py:474` | No word at 801 bytes |
| 33 | `test_size_warnings` | approaching, over | Only the first file is counted | `ui/components/file_list.py:362` | No word, whatever the second file needs |
| 33 | `test_size_warnings` | approaching, over | The warning stays when the files are gone | `ui/tab_attachments.py:479` | The warning is still there |

### 15 checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_another_folder_takes_the_place_of_the_first` | — | The list of files is not emptied, neither when a folder is set nor when it is read | `core/attachment_matcher.py:59, 81` | `Found 15 files`: those of the folder before are still there |
| own 1 | `test_another_folder_takes_the_place_of_the_first` | — | The answers are not forgotten, neither when a folder is set nor when it is read | `core/attachment_matcher.py:60, 82` | The match line still counts the files of the folder before |
| own 2 | `test_match_line_follows_the_list` | — | A new list does not renew the match line | `ui/tab_attachments.py:491` | The match line is empty |
| own 2 | `test_match_line_follows_the_list` | — | A code that stands there twice counts twice | `ui/main_window.py:372` | `2/3` in the place of `1/2` |
| own 2 | `test_match_line_follows_the_list` | — | The red line stays when every code has a file again | `ui/tab_attachments.py:354` | `8/8`, and the red line of the list before |
| own 2 | `test_match_line_follows_the_list` | — | A list without any code leaves the match line as it is | `ui/tab_attachments.py:328` | Still `8/8` |
| own 3 | `test_client_file_gone_since_the_read_holds_its_email_back` | — | A file that is not there any more is left out when the emails are put together | `core/email_builder.py:287` | The client got the email without the file: `Complete` in the place of `Complete with Errors` |
| own 3 | `test_client_file_gone_since_the_read_holds_its_email_back` | — | An email goes out without a file that could not be attached | `core/outlook_sender.py:351` | The client got the email without the file, as in the line above |
| own 4 | `test_browse_cancelled_changes_nothing` | — | Not looked whether a folder was chosen | `ui/tab_attachments.py:265` | The Folder box is empty |
| own 5 | `test_folder_line_and_buttons_follow_the_reading` | — | Generate Report does not look whether there are codes | `ui/tab_attachments.py:394` | The file window `Save Match Report` in the place of the box |
| own 5 | `test_folder_line_and_buttons_follow_the_reading` | — | Generate Report can be clicked after a folder without files | `ui/tab_attachments.py:309` | The button is switched on |
| own 5 | `test_folder_line_and_buttons_follow_the_reading` | — | Generate Report can be clicked from the start | `ui/tab_attachments.py:191` | The button is switched on |
| own 5 | `test_folder_line_and_buttons_follow_the_reading` | — | Rescan is not greyed out while the folder is being read | `ui/tab_attachments.py:293` | The button is switched on |
| own 6 | `test_new_session_forgets_the_files` | — | New Session leaves the list of files and the answers in place | `core/attachment_matcher.py:474` | Every client of the next list gets a file of the old folder |
| own 6 | `test_new_session_forgets_the_files` | — | New Session leaves the number of files as it was | `core/attachment_matcher.py:477` | The match line says `0/8`, although no folder was chosen |
| own 6 | `test_new_session_forgets_the_files` | — | New Session leaves the match line as it was | `ui/tab_attachments.py:528` | Still `8/8` |
| own 6 | `test_new_session_forgets_the_files` | — | New Session leaves the list of Test Matching as it was | `ui/tab_attachments.py:517` | `201_GSTR3B.pdf` is still there |
| own 7 | `test_next_answer_of_test_matching_replaces_the_last` | — | The list of Test Matching is not emptied before the next answer | `ui/components/file_list.py:413` | `201_GSTR3B.pdf` still stands below `No files match "999"` |
| own 8 | `test_switches_grey_out_their_half` | — | The list for everyone stays usable when it is switched off | `ui/tab_attachments.py:433` | The list still takes files |
| own 8 | `test_switches_grey_out_their_half` | — | Browse… stays usable when the client files are switched off | `ui/tab_attachments.py:437` | The five parts about the folder are not alike |
| own 8 | `test_switches_grey_out_their_half` | — | Rescan can be clicked although there is no folder | `ui/tab_attachments.py:439` | Rescan is switched on |
| own 8 | `test_switches_grey_out_their_half` | — | Generate Report can be clicked although there is no folder | `ui/tab_attachments.py:442` | Generate Report is switched on |
| own 9 | `test_filler_beside_a_real_code` | OR | In the second column a sign for "none" is no code | `core/email_builder.py:276` | The client gets only the own file |
| own 9 | `test_filler_beside_a_real_code` | AND | In the second column a sign for "none" is no code | `core/email_builder.py:276` | The client gets the own file |
| own 10 | `test_retry_and_test_email_during_a_folder_read_go_without_the_files` | retry | Retry does nothing while the client folder is being read | `ui/tab_send.py:779` | No box came: Retry has started no run |
| own 10 | `test_retry_and_test_email_during_a_folder_read_go_without_the_files` | test email | Send Test Email First does nothing while the client folder is being read | `ui/tab_send.py:521` | `No test email was sent from this window` |
| own 11 | `test_a_look_during_a_rescan_takes_the_file_away` | preview, test matching | The answers are forgotten when the folder has been read | `core/attachment_matcher.py:94` | Client 201 has the own file after all |
| own 11 | `test_a_look_during_a_rescan_takes_the_file_away` | preview | While the folder is being read the old list of files is still there | `core/attachment_matcher.py:81` | Preview shows the file during the reading |
| own 11 | `test_a_look_during_a_rescan_takes_the_file_away` | test matching | While the folder is being read the old list of files is still there | `core/attachment_matcher.py:81` | Test Matching finds the file during the reading |
| own 12 | `test_folder_of_a_profile_during_a_read_is_never_read` | — | The folder set during a reading is read afterwards | `ui/tab_attachments.py:285, 316` | `Found 5 files`: those of the folder that is shown |
| own 13 | `test_closed_folder_keeps_the_old_files` | browse, profile | The Folder box takes the new name only when the folder could be opened, after Browse… and from a profile | `ui/tab_attachments.py:266, 275, 546, 551` | The box still shows the folder of before |
| own 13 | `test_closed_folder_keeps_the_old_files` | profile | A box says that the folder of the profile could not be opened | `ui/main_window.py:881` | `Attachment Folder Not Opened` stands among the boxes |
| own 14 | `test_file_whose_size_cannot_be_read_is_left_out` | not ticked, ticked | A file whose size cannot be read is named in the log | `utils/file_utils.py:304, 315` | The log holds a warning that names `203_GSTR3B.pdf` |
| own 15 | `test_list_after_a_folder_without_files_is_not_counted` | no list | A new list renews the match line whenever a folder is set | `ui/tab_attachments.py:491` | The red line comes at once |
| own 15 | `test_list_after_a_folder_without_files_is_not_counted` | another list | A new list renews the match line whenever a folder is set | `ui/tab_attachments.py:491` | The red line speaks of the eight codes of the new list |

---

## Part D: the saved state (28-12-2026)

The checks of `tests/test_safety_net_state.py` write down what the app keeps from one start to the next, and what it brings
back: the session, profiles, saved lists, templates and preferences. So every change here is made in the app itself, always
in a throwaway copy.

- **Green:** 82 passed on version 1.8.0: the 37 checks of the plan's Section 10.10 with their 63 variants, and 14 more
  with 19.
- **Red:** 127 changes, looked at through 177 results: 147 red, each for the reason its line gives, and 30 green because
  they had to be (a variant with which the change has nothing to do).
- Every one of the 82 variants has been red at least once.
- Where a line names several places, all of them were changed at the same time.
- What no check would notice stands in the plan, Section 16.

### The checks of the plan's Section 10.10

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_session_file_holds_exactly_this` | files for everyone off, client files off | The ticks saved under another key | `ui/main_window.py:505` | `Left contains 1 more item: {'selected_indices': [0, 2, 4, …]}` |
| 1 | `test_session_file_holds_exactly_this` | files for everyone off, client files off | The subfolder tick always saved as a new window has it | `ui/main_window.py:502` | `{'attachment_recursive': False} != {'attachment_recursive': True}` |
| 1 | `test_session_file_holds_exactly_this` | files for everyone off | The switch for the files for everyone always saved as on | `ui/main_window.py:503` | `{'enable_static_attachments': True} != {… False}` |
| 1 | `test_session_file_holds_exactly_this` | client files off | The switch for the client files always saved as on | `ui/main_window.py:504` | `{'enable_dynamic_attachments': True} != {… False}` |
| 1 | `test_session_file_holds_exactly_this` | files for everyone off, client files off | The name of the sheet saved as well (for the pin, G23) | `ui/main_window.py:496` | `Left contains 1 more item: {'sheet': 'Clients'}` |
| 1 | `test_session_file_holds_exactly_this` | files for everyone off, client files off | The time of the save noted without its minutes | `data/session_manager.py:56` | The time noted does not lie between the two moments of the check |
| 2 | `test_restore_brings_back_the_whole_set_up` | files for everyone off, client files off | The Universal BCC not brought back | `ui/main_window.py:531` | `{'universal_bcc': ''} != {'universal_bcc': 'records@example.com'}` |
| 2 | `test_restore_brings_back_the_whole_set_up` | files for everyone off, client files off | The column choices not brought back | `ui/main_window.py:554` | The columns are the app's guess: `'cc': None` and so on |
| 2 | `test_restore_brings_back_the_whole_set_up` | files for everyone off | The switch for the files for everyone not brought back | `ui/main_window.py:547` | `{'everyone_on': True} != {'everyone_on': False}` |
| 2 | `test_restore_brings_back_the_whole_set_up` | client files off | The switch for the client files not brought back | `ui/main_window.py:548` | `{'client_files_on': True} != {'client_files_on': False}` |
| 2 | `test_restore_brings_back_the_whole_set_up` | files for everyone off, client files off | The subfolder tick not brought back | `ui/main_window.py:542` | `{'subfolders': False} != {'subfolders': True}` |
| 3 | `test_restore_question_always_says_custom_and_zero` | — | The number of ticks read from the right key | `data/session_manager.py:149` | `Recipients: 6 selected` instead of `0 selected` |
| 3 | `test_restore_question_always_says_custom_and_zero` | — | The name of the chosen template saved with the session | `ui/main_window.py:507` | `Template: Monthly GST` instead of `Custom` |
| 3 | `test_restore_question_always_says_custom_and_zero` | — | The time since the save given in minutes alone | `ui/main_window.py:592` | `Last saved: 150 minute(s) ago` instead of `2 hour(s) ago` |
| 4 | `test_restore_ticks_by_row_number` | — | The addresses of the ticked rows saved as well, and the rows that hold them ticked | `ui/main_window.py:506, 559` | `[1, 3] == [0, 2]`: Asha and Chandra are ticked where they stand now |
| 5 | `test_shorter_list_at_restore_keeps_ticks_nobody_can_see` | — | Only rows ticked that the list has | `ui/main_window.py:559` | `1 of 4 recipients selected` instead of `2 of 4` |
| 6 | `test_restore_forgets_the_mailbox` | session | Once the box is filled, the mailbox chosen that the session names | `ui/tab_send.py:435` | "Send from" shows `second@example.com (Second)` |
| 6 | `test_restore_forgets_the_mailbox` | profile | The mailbox chosen that the profile names | `ui/main_window.py:897` | "Send from" shows `second@example.com (Second)` |
| 7 | `test_session_with_nobody_ticked_comes_back_with_everybody` | — | An empty list of ticks brought back as well | `ui/main_window.py:558` | `[] == [0, 1, 2, …]`: nobody is ticked |
| 8 | `test_answer_no_leaves_the_file_until_the_next_save` | closing | A window without a list not saved at the close | `ui/main_window.py:678` | The file still holds the campaign: its list, subject, notice, folder and ticks |
| 8 | `test_answer_no_leaves_the_file_until_the_next_save` | automatic save | A window without a list not saved by the timer | `data/session_manager.py:340` | The file still holds the campaign: its list, subject, notice, folder and ticks |
| 8 | `test_answer_no_leaves_the_file_until_the_next_save` | closing, automatic save | The session brought back whatever the answer | `ui/main_window.py:610` | The new window holds the flow list |
| 9 | `test_workbook_gone_at_restore_drops_columns_and_ticks` | gone, cannot be opened | The saved choices kept, and put on the next list that arrives | `ui/main_window.py:349, 514` | After Browse… the columns are the saved ones: CC and Identifier 2 `Client Name`, AND |
| 9 | `test_workbook_gone_at_restore_drops_columns_and_ticks` | cannot be opened | A workbook that is no ZIP file told in the app's own words (for the pin G130) | `core/excel_handler.py:55` | `Invalid Excel file format` instead of `… File is not a zip file` |
| 10 | `test_client_folder_gone_at_restore_is_not_mentioned` | — | A client folder that is gone told in a box | `ui/main_window.py:540` | `Left contains one more item: 'Attachment Folder Not Found'` |
| 10 | `test_client_folder_gone_at_restore_is_not_mentioned` | — | Only emails with a file of the client counted as having one (for the pin G41) | `ui/tab_send.py:482` | `⚠ 8 without attachments` instead of `✓ All have attachments` |
| 10 | `test_client_folder_gone_at_restore_is_not_mentioned` | — | The folder that is gone kept for the next save | `ui/main_window.py:501, 538` | The session file still names the folder |
| 11 | `test_subfolder_tick_without_a_rescan_counts_after_the_next_load` | session, profile | Saved is whether the folder was read with subfolders, not whether the box is ticked | `ui/tab_attachments.py:512` | The box is not ticked any more |
| 12 | `test_empty_app_is_offered_for_restore` | — | The editor's own style text passed over when the letter is looked at | `data/session_manager.py:121` | ``The question `Restore Previous Session?` has not come`` |
| 13 | `test_auto_save_every_three_minutes_but_not_during_a_run` | — | The timer saves during a run too | `data/session_manager.py:336` | During the run a session was saved |
| 13 | `test_auto_save_every_three_minutes_but_not_during_a_run` | — | The timer joined to nothing | `data/session_manager.py:322` | `the timer has saved nothing` |
| 13 | `test_auto_save_every_three_minutes_but_not_during_a_run` | — | Nothing saved at the close | `ui/main_window.py:678` | `the close has saved nothing` |
| 13 | `test_auto_save_every_three_minutes_but_not_during_a_run` | — | The timer fires every eighteen seconds | `config.py:56` | `18000` instead of `180000` milliseconds |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | The list left where it is | `ui/main_window.py:632` | The window still holds `clients_flow.xlsx`, its rows and its columns |
| 14 | `test_new_session_clears_the_first_four_tabs` | no | Everything emptied whatever the answer | `ui/main_window.py:625` | After No the window is empty |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | The letter left where it is | `ui/main_window.py:633` | The Compose tab still holds the letter and the Universal BCC |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | The files left where they are | `ui/main_window.py:634` | The Attachments tab still holds the notice, the folder and its tick |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | The Recipients tab left as it is | `ui/main_window.py:635` | `0 of 0 recipients selected` in the place of `No data loaded` |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | The tab in front stays there | `ui/main_window.py:637` | The Send tab is still in front |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | AND stays chosen | `ui/tab_excel.py:817` | Only `columns` differs, and that behind the four choices the report shows: AND is still chosen |
| 14 | `test_new_session_clears_the_first_four_tabs` | yes | "Include subfolders" stays ticked | `ui/tab_attachments.py:524` | `{'subfolders': True} != {'subfolders': False}` |
| 15 | `test_save_session_is_no_separate_copy` | new session | New Session keeps the saved file | `ui/main_window.py:626` | `['current_session.json'] == []` |
| 15 | `test_save_session_is_no_separate_copy` | new session, next save | Save Session writes a second file of its own as well | `ui/main_window.py:645` | `Left contains one more item: 'saved_by_hand.json'` |
| 15 | `test_save_session_is_no_separate_copy` | new session | New Session says that the saved session goes as well | `ui/main_window.py:622` | The question names the saved session |
| 16 | `test_refresh_ticks_everyone_again` | — | The ticks kept when the same number of rows arrives | `ui/main_window.py:343` | `[0, 2] == [0, 1, 2, …]`: the two ticks have stayed |
| 17 | `test_search_text_decides_who_is_ticked_after_a_reload` | refresh | Every row ticked, whatever the search shows | `ui/tab_recipients.py:296` | `[0, 1, 2, …] == [0]`: all eight are ticked |
| 17 | `test_search_text_decides_who_is_ticked_after_a_reload` | another list | Every row ticked, whatever the search shows | `ui/tab_recipients.py:296` | `5 of 5 selected (showing 1)` instead of `1 of 5` |
| 18 | `test_saved_list_ticks_every_row_with_that_address` | — | Only the first row with the address ticked | `data/recipient_lists.py:185` | `[0] == [0, 1]`: Asha alone is ticked |
| 19 | `test_saved_list_looks_at_the_whole_to_cell` | — | The addresses of a cell compared one by one, in any order | `data/recipient_lists.py:175, 182` | `[0] == []`: Asha is found and ticked |
| 20 | `test_old_list_without_addresses_ticks_by_row_number` | — | A list without addresses refused | `data/recipient_lists.py:169` | `[] == [0, 2]`: nobody is ticked |
| 20 | `test_old_list_without_addresses_ticks_by_row_number` | — | A row that is not there any more ticked as well | `data/recipient_lists.py:171` | `[0, 2, 9] == [0, 2]` |
| 21 | `test_names_that_share_one_file` | template-a sign | `_` put for a character that is not kept, in the name of a template | `data/template_storage.py:50` | `Left contains one more item: 'GST_Reminder.json'`: each name has a file |
| 21 | `test_names_that_share_one_file` | template-50 characters | The name of a template cut at 60 characters | `data/template_storage.py:51` | Two files, one for each name: `… have not filed - June.json` |
| 21 | `test_names_that_share_one_file` | template-50 characters | `_` not kept in the name of a template | `data/template_storage.py:50` | The file is called `GSTR-3B2026 letter …`, without the `_` |
| 21 | `test_names_that_share_one_file` | saved list-a sign | `_` put for a character that is not kept, in the name of a saved list | `data/recipient_lists.py:50` | `Left contains one more item: 'GST_Reminder.json'`: each name has a file |
| 21 | `test_names_that_share_one_file` | saved list-50 characters | The name of a saved list cut at 60 characters | `data/recipient_lists.py:51` | Two files, one for each name: `… have not filed - June.json` |
| 21 | `test_names_that_share_one_file` | saved list-50 characters | `_` not kept in the name of a saved list | `data/recipient_lists.py:50` | The file is called `GSTR-3B2026 letter …`, without the `_` |
| 22 | `test_template_save_load_delete` | — | Load does not set the letter | `ui/tab_compose.py:203` | `Second letter` still stands there under the first subject |
| 22 | `test_template_save_load_delete` | — | Load empties the Universal BCC as well | `ui/tab_compose.py:204` | `'' == 'second@example.com'` |
| 22 | `test_template_save_load_delete` | — | Delete says so, but keeps the file | `data/template_storage.py:160` | `['Monthly GST.json'] == []` |
| 23 | `test_text_file_is_imported` | UTF-8 with BOM | `utf-8-sig` tried first (for the pin, G96) | `ui/tab_compose.py:528` | The invisible sign in front of `Dear` is gone |
| 23 | `test_text_file_is_imported` | Windows | `cp1252` left out | `ui/tab_compose.py:528` | `'Dear Müller \x96 50 \x80'` instead of `Dear Müller – 50 €` |
| 23 | `test_text_file_is_imported` | Latin-1 | `latin-1` left out | `ui/tab_compose.py:528` | The letter of before still stands there |
| 23 | `test_text_file_is_imported` | UTF-8 | Both kinds of UTF-8 left out | `ui/tab_compose.py:528` | The signs come in as two or three others each: `Dear MÃ¼ller â€“ 50 â‚¬` |
| 23 | `test_text_file_is_imported` | UTF-8 with BOM | Both kinds of UTF-8 left out | `ui/tab_compose.py:528` | The same, with `ï»¿` in front |
| 24 | `test_picture_in_the_letter_is_kept` | all 3 | The pictures taken out of a letter that is put into the editor | `ui/components/rich_text_editor.py:439` | The first file of the email is no picture of the letter: `None == b'\x89PNG…'` |
| 25 | `test_profile_round_trip` | — | The Universal BCC of the profile not taken over | `ui/main_window.py:861` | `{'universal_bcc': 'audit@example.com'} != {… 'records@example.com'}` |
| 25 | `test_profile_round_trip` | — | Of the profile's columns `cc` left out | `ui/main_window.py:840` | The columns come back with `'cc': None` |
| 25 | `test_profile_round_trip` | — | Of the profile's columns `bcc` left out | `ui/main_window.py:840` | The columns come back with `'bcc': None` |
| 25 | `test_profile_round_trip` | — | Of the profile's columns `identifier2` left out | `ui/main_window.py:840` | Only `columns` differs, and that behind the four choices the report shows: Identifier 2 is missing |
| 25 | `test_profile_round_trip` | — | The switch for the files for everyone left as it is | `ui/main_window.py:894` | `{'everyone_on': True} != {'everyone_on': False}` |
| 25 | `test_profile_round_trip` | — | The switch for the client files left as it is | `ui/main_window.py:895` | `{'client_files_on': False} != {'client_files_on': True}` |
| 25 | `test_profile_round_trip` | — | The subfolder tick of the profile not taken over | `ui/main_window.py:883` | `{'subfolders': False} != {'subfolders': True}` |
| 25 | `test_profile_round_trip` | — | The name of the sheet saved in the profile (for the pin, G23) | `ui/main_window.py:714` | The part `excel` holds `'sheet': 'Clients'` as well |
| 26 | `test_profile_keeps_earlier_files_and_folder` | none given, all missing | The files for everyone always replaced | `ui/main_window.py:869` | The list of the files for everyone is empty |
| 26 | `test_profile_keeps_earlier_files_and_folder` | none given, all missing | The client folder always replaced | `ui/main_window.py:880` | The Folder box is empty |
| 27 | `test_one_of_two_files_for_everyone_is_gone` | session | Only files that are there brought back | `ui/main_window.py:536` | `Gone.pdf` is missing from the list |
| 27 | `test_one_of_two_files_for_everyone_is_gone` | profile | The files replaced only when every one of the profile is there | `ui/main_window.py:869` | The notice of before still stands in the list |
| 27 | `test_one_of_two_files_for_everyone_is_gone` | session | A file that is gone shown like any other | `ui/components/file_list.py:296` | The line of `Gone.pdf` is not red |
| 28 | `test_profile_without_its_workbook_keeps_the_old_list` | all 3 | The list and the ticks emptied before a profile is taken over | `ui/main_window.py:836` | The window holds no list any more |
| 28 | `test_profile_without_its_workbook_keeps_the_old_list` | cannot be opened | A workbook that is no ZIP file told in the app's own words (for the pin G130) | `core/excel_handler.py:55` | `Invalid Excel file format` instead of `… File is not a zip file` |
| 29 | `test_profile_with_its_workbook_gone_loses_its_columns` | — | The profile's columns kept, and put on the next list that arrives | `ui/main_window.py:349, 849` | After Browse… the columns are those of the profile |
| 29 | `test_profile_with_its_workbook_gone_loses_its_columns` | — | After the box nothing of the profile taken over (for the pin G77) | `ui/main_window.py:856` | The letter and the folder are not there |
| 30 | `test_profile_for_the_list_on_screen_ticks_everyone` | — | The ticks kept when the same number of rows arrives | `ui/main_window.py:343` | `[0, 1, 2] == [0, 1, 2, 3, …]`: the three ticks have stayed |
| 31 | `test_files_that_are_no_profile` | other json | Any JSON file taken for a profile | `ui/main_window.py:792` | `Load Profile?` came in the place of `Invalid Profile` |
| 31 | `test_files_that_are_no_profile` | broken json | No box for a file that is no JSON | `ui/main_window.py:819` | `Load Error` did not come |
| 32 | `test_profile_that_breaks_off_leaves_half_of_itself` | — | Every part of the profile looked at before anything is changed | `ui/main_window.py:834` | The window still holds the eight flow clients |
| 33 | `test_answer_no_changes_nothing` | load profile | The profile loaded whatever the answer | `ui/main_window.py:809` | The window holds the campaign of the profile |
| 33 | `test_answer_no_changes_nothing` | replace template | The template replaced whatever the answer | `ui/tab_compose.py:244` | `Monthly GST.json` holds other bytes |
| 33 | `test_answer_no_changes_nothing` | replace saved list | The saved list replaced whatever the answer | `ui/tab_recipients.py:210` | `Demand notices.json` holds other bytes |
| 33 | `test_answer_no_changes_nothing` | delete template | The template deleted whatever the answer | `ui/tab_compose.py:273` | `Monthly GST.json` is gone |
| 33 | `test_answer_no_changes_nothing` | delete saved list | The saved list deleted whatever the answer | `ui/tab_recipients.py:247` | `Demand notices.json` is gone |
| 34 | `test_two_preference_writers_keep_each_others_keys` | — | The theme manager begins with an empty file | `utils/theme_manager.py:66` | The last folder is lost: `Right contains 1 more item: {'last_dir/excel': 'C:/one'}` |
| 34 | `test_two_preference_writers_keep_each_others_keys` | — | The other writer begins with an empty file | `utils/file_utils.py:48` | The theme is lost: `Right contains 1 more item: {'theme': 'dark'}` |
| 35 | `test_window_size_and_last_folders_are_remembered` | — | The size of the window saved, but not read | `ui/main_window.py:74` | `(1100, 750) == (1000, 700)` |
| 35 | `test_window_size_and_last_folders_are_remembered` | — | The file windows open nowhere | `ui/components/dialogs.py:113` | `Select Excel File` opens in no folder |
| 35 | `test_window_size_and_last_folders_are_remembered` | — | Of a chosen folder the folder above it remembered | `ui/components/dialogs.py:123` | `Select Attachments Folder` opens in the folder above |
| 35 | `test_window_size_and_last_folders_are_remembered` | — | The window may be made smaller | `config.py:93` | `(800, 600) == (900, 600)` |
| 36 | `test_app_data_lies_beside_the_code` | — | The data in a folder on the computer itself | `config.py:24` | All seven names lie in `C:/Users/Public/Advanced Email Tool` |
| 37 | `test_two_windows_on_one_data_folder_share_everything` | — | A run offered only to the window that has started it | `ui/tab_send.py:464` | The second window does not offer Resume Previous |
| 37 | `test_two_windows_on_one_data_folder_share_everything` | — | A session file of its own for a second window | `data/session_manager.py:36` | `[0, 1, 2, …] == [0]`: the first window's session is as it was |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_save_that_fails_is_told` | session | No box when Save Session fails | `ui/main_window.py:647` | No box came: `Right contains one more item: 'Warning'` |
| own 1 | `test_save_that_fails_is_told` | saved list | No box when the save of a list fails | `ui/tab_recipients.py:230` | The last box is `Overwrite?`: nobody was told |
| own 1 | `test_save_that_fails_is_told` | session | Session and saved lists written straight into their files, not swapped in | `utils/file_utils.py:26, 29` | The save went through although the file was held, and no box came |
| own 1 | `test_save_that_fails_is_told` | saved list | Session and saved lists written straight into their files, not swapped in | `utils/file_utils.py:26, 29` | The same: the last box is `Overwrite?` |
| own 2 | `test_saved_list_can_be_deleted` | — | Delete says so, but keeps the file | `data/recipient_lists.py:222` | `Demand notices.json` is still there |
| own 2 | `test_saved_list_can_be_deleted` | — | The box not filled anew after a Delete | `ui/tab_recipients.py:250` | The box still offers `Demand notices (2)` |
| own 2 | `test_saved_list_can_be_deleted` | — | The oldest list first in the box | `data/recipient_lists.py:257` | `Quarterly filers (1)` stands in front of the newer `Demand notices (2)` |
| own 2 | `test_saved_list_can_be_deleted` | — | Load goes on although no list is chosen | `ui/tab_recipients.py:133` | The box `Error` came |
| own 2 | `test_saved_list_can_be_deleted` | — | Delete asks although no list is chosen | `ui/tab_recipients.py:235` | `Left contains one more item: 'Delete List?'` |
| own 3 | `test_list_or_template_that_is_gone_is_told` | saved list | No box for a saved list whose file is gone | `ui/tab_recipients.py:171` | `Right contains one more item: ('Error', "Could not load list 'Demand notices'.")` |
| own 3 | `test_list_or_template_that_is_gone_is_told` | template | No box for a template whose file is gone | `ui/tab_compose.py:207` | `Right contains one more item: ('Error', "Could not load template 'Monthly GST'.")` |
| own 4 | `test_nobody_ticked_saves_no_list` | — | A name asked for although nobody is ticked | `ui/tab_recipients.py:191` | `Save Recipient List` came in the place of `Error` |
| own 5 | `test_delete_and_save_while_no_template_is_chosen` | — | Delete asks also when no template is chosen | `ui/tab_compose.py:263` | `Delete Template?` came |
| own 5 | `test_delete_and_save_while_no_template_is_chosen` | — | Save takes `-- New Template --` for a name | `ui/tab_compose.py:212` | Nobody was asked for a name: `Right contains one more item: 'Save Template'` |
| own 5 | `test_delete_and_save_while_no_template_is_chosen` | — | New Session leaves the template chosen | `ui/tab_compose.py:297` | The box still shows `Monthly GST`: Save would write over it |
| own 6 | `test_save_writes_over_the_chosen_template` | — | Save does not write | `ui/tab_compose.py:216` | The file still holds `GST return for {Client Name}` |
| own 6 | `test_save_writes_over_the_chosen_template` | — | Save asks first (for the pin, G91) | `ui/tab_compose.py:215` | A box nobody had announced: `Overwrite?` |
| own 6 | `test_save_writes_over_the_chosen_template` | — | The day on which it was made written anew | `data/template_storage.py:98` | Another time stands there |
| own 7 | `test_new_session_empties_the_search_box` | — | New Session leaves the text in the search box | `ui/components/recipient_list.py:451` | `[1] == [0, 1, 2, 3, 4]`: only Jaya is ticked |
| own 8 | `test_older_file_without_the_switches_turns_them_on` | session | A switch the session does not name taken for off | `ui/main_window.py:547` | `(False, True) == (True, True)` |
| own 8 | `test_older_file_without_the_switches_turns_them_on` | profile | A switch the profile does not name taken for off | `ui/main_window.py:895` | `(True, False) == (True, True)` |
| own 9 | `test_text_file_goes_behind_the_letter_or_nowhere` | no | No replaces the letter as well | `ui/tab_compose.py:491` | The letter of before is gone |
| own 9 | `test_text_file_goes_behind_the_letter_or_nowhere` | cancel | Cancel puts the file behind the letter too | `ui/tab_compose.py:489` | The letter holds the lines of the file |
| own 10 | `test_page_is_imported_and_a_pdf_refused` | html | Of an HTML file everything taken, not its body alone | `ui/tab_compose.py:562` | The title of the page stands in the letter too |
| own 10 | `test_page_is_imported_and_a_pdf_refused` | pdf | A file of another kind passed over without a word | `ui/tab_compose.py:473` | `Right contains one more item: ('Unsupported', …)` |
| own 11 | `test_profile_gets_its_ending` | — | The ending `.json` not added | `ui/main_window.py:749` | The file is called `monthly` |
| own 12 | `test_damaged_session_does_not_disturb_the_start` | — | A session file that cannot be read stops the start | `data/session_manager.py:94` | `JSONDecodeError`: the error comes up in the app's start |
| own 13 | `test_closed_while_the_saved_list_is_read_loses_it` | — | Nothing saved at the close while a list is being read | `ui/main_window.py:678` | The session still names `clients_flow.xlsx` and the rows [0, 2] |
| own 14 | `test_save_without_outlook_forgets_the_mailbox` | — | The mailbox of the saved file kept as long as none is chosen | `ui/main_window.py:506` | `'second@example.com' == ''`: the mailbox is still there |

---

## Part E: the author's two tools (28-12-2026)

The checks of `tests/test_safety_net_tools.py` prove T7 and the practice window before the author uses them. So nearly every
change is made in these two tools, in their two start files or in what they stand on (the fence, the shared names, the
driver); two are made in the app, because T7 must also bear a mistake of the app (row 2), and the practice window has to
follow `main.py` (own 4).

- **Green:** 29 passed on version 1.8.0, and T7 skipped: the 9 checks of the plan's Section 10.11 with their 14 variants, and
  13 more with 15.
- **Red:** 103 changes, looked at through 132 results: 120 red, each for the reason its line gives, and 12
  green because they had to be (such as the start file that a change does not touch).
- Every one of the 29 variants has been red at least once.
- T7 itself is never run for this, and was not (the plan's Section 11, point 3): the first line of the table names the
  checks that take its steps against the pretend Outlook.
- What no check would notice stands with the other decisions of part E in the plan, Section 16.

### The checks of the plan's Section 10.11

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| T7 | `test_one_made_up_email_opens_in_the_real_outlook` | — | None: only the author ever runs it | `tests/test_office_pc_smoke.py` | Its steps are tried by `test_t7_opens_one_email_and_can_send_none` (row 2), its own two lines by `test_t7_itself_takes_these_steps_inside_real_outlook` (own 1), and that it is skipped by row 1 |
| 1 | `test_t7_is_skipped_and_says_why` | — | The skip taken out of T7 | `tests/test_office_pc_smoke.py:77` | `failed` instead of `skipped`: `real_outlook()` has refused, because the switch is off |
| 1 | `test_t7_is_skipped_and_says_why` | — | The marker `office_pc` taken off T7 | `tests/test_office_pc_smoke.py:76` | No test is found by the marker `office_pc` |
| 1 | `test_t7_is_skipped_and_says_why` | — | The sentence does not say how T7 is started | `tests/support/constants.py:75` | The reason of the skip ends with `T7 opens one email in the real Outlook.` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | T7's refusal of `Send` taken out | `tests/test_office_pc_smoke.py:124` | The second email went out: `(True, 'Email sent successfully')` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | only Dispatch works | Only what `EnsureDispatch` hands out guarded | `tests/test_office_pc_smoke.py:181` | The second email went out: `(True, 'Email sent successfully')` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The app calls `Send()` in display mode | `core/outlook_sender.py:360` | T7 itself fails: `(False, 'Error: T7 never sends an email, …')` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | T7 does not look into the app's log | `tests/test_office_pc_smoke.py:279` | `DID NOT RAISE`: T7 passes although the picture is missing |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | Only errors in the log count, no warnings | `tests/test_office_pc_smoke.py:216` | The same: a missing picture is only a warning |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The guard set by plain assignment, not by the test's `monkeypatch` | `tests/test_office_pc_smoke.py:182` | Once the patches are undone, still nobody can send |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The mailboxes not printed | `tests/test_office_pc_smoke.py:258` | No line `Mailbox found: …` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | Only the first mailbox printed | `tests/test_office_pc_smoke.py:257` | `second@example.com` is not named |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The picture left as text in the letter | `tests/test_office_pc_smoke.py:274` | One attachment instead of two |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The square is not blue | `tests/test_office_pc_smoke.py:196` | `#ffffff` instead of `#0000ff` |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The made-up file not attached | `tests/test_office_pc_smoke.py:273` | One attachment instead of two |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | Nothing printed about what to look at | `tests/test_office_pc_smoke.py:281` | The black window does not say what to look at |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | The letter does not ask to leave Send alone | `tests/test_office_pc_smoke.py:64` | `not click Send` is missing from the letter |
| 2 | `test_t7_opens_one_email_and_can_send_none` | EnsureDispatch works, only Dispatch works | Another address, which a mail can reach | `tests/support/constants.py:343` | `office@example.com` instead of `nobody@example.com` |
| 3 | `test_start_files_hold_exactly_these_lines` | Run T7 | A second test file named in `Run T7.bat` | `tests/manual/Run T7.bat:14` | The line names `tests/test_checkpoint.py` as well |
| 3 | `test_start_files_hold_exactly_these_lines` | Run T7 | `setlocal` taken out | `tests/manual/Run T7.bat:9` | `setlocal` is missing: the switch would stay on in the black window |
| 3 | `test_start_files_hold_exactly_these_lines` | Practice Window | One of the two `..` left out | `tests/manual/Practice Window.bat:5` | The line starts the window one folder too deep |
| 3 | `test_start_files_hold_exactly_these_lines` | Run T7 | The switch gets another name in the fence alone | `tests/support/constants.py:71` | The file sets a switch that the fence does not know |
| 4 | `test_practice_window_starts_fenced` | — | Only `install_outlook_stand_ins()` in the place of `apply_practice_fence()` | `tests/manual/practice_window.py:309` | New files beside the code: `.app_data/logs/app.log` |
| 4 | `test_practice_window_starts_fenced` | — | `--check` closes the main window | `tests/manual/practice_window.py:136` | A session and a window size were saved |
| 4 | `test_practice_window_starts_fenced` | — | The current folder left as it is | `tests/manual/practice_window.py:315` | The current folder is that of the code, so the file windows open there |
| 4 | `test_practice_window_starts_fenced` | — | The title of the real app left | `tests/manual/practice_window.py:331` | `Advanced Email Tool v1.8.0`: it looks like the real app |
| 4 | `test_practice_window_starts_fenced` | — | The look-alikes left out of the practice fence | `tests/support/fence.py:901` | Outlook is not the pretend one |
| 5 | `test_practice_window_refuses_beside_a_data_folder` | — | F1 left out of `apply_practice_fence()` | `tests/support/fence.py:898` | In the place of the refusal come the first line of the log and the line of JSON: the window was built |
| 5 | `test_practice_window_refuses_beside_a_data_folder` | — | The refusal shown in a box with `--check` too | `tests/manual/practice_window.py:191` | Nothing was printed; off-screen the program dies at the box |
| 5 | `test_practice_window_refuses_beside_a_data_folder` | — | The refusal ends like any other error | `tests/manual/practice_window.py:140` | Exit code 1 instead of 4 |
| 5 | `test_practice_window_refuses_beside_a_data_folder` | — | The made-up office written before the fence is asked | `tests/manual/practice_window.py:309` | The practice folder was made |
| 6 | `test_practice_window_says_in_a_box_why_it_does_not_start` | a data folder, another error | No box is shown | `tests/manual/practice_window.py:194` | No box: `[]`. A double-click would do nothing |
| 6 | `test_practice_window_says_in_a_box_why_it_does_not_start` | another error | A box for the refusal of F1 alone | `tests/manual/practice_window.py:193` | No box: `[]` |
| 6 | `test_practice_window_says_in_a_box_why_it_does_not_start` | a data folder | The Qt application made only after the call of `apply_practice_fence()` | `tests/manual/practice_window.py:131, 145, 310` | As a program: no application was there when the box came |
| 6 | `test_practice_window_says_in_a_box_why_it_does_not_start` | a data folder, another error | The practice folder made before the fence is asked | `tests/manual/practice_window.py:309` | The practice folder is there |
| 6 | `test_practice_window_says_in_a_box_why_it_does_not_start` | another error | What went wrong written by hand to the error output, which a double-click does not have | `tests/manual/practice_window.py:142` | `'NoneType' object has no attribute 'write'`, and no box |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | The office written anew at every start (`keep` left out) | `tests/manual/practice_window.py:314` | The changed workbook is not as it was left |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | The folder emptied at every start | `tests/manual/practice_window.py:311` | The changed workbook is not as it was left |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | The folder never emptied | `tests/manual/practice_window.py:311` | `Changed by a person` instead of `Asha Traders` |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | The button joined to nothing | `tests/manual/practice_window.py:480` | `Changed by a person` instead of `Asha Traders` |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | The click empties the folder at once | `tests/manual/practice_window.py:543` | The workbooks are gone straight after the click |
| 7 | `test_practice_folder_stays_and_starts_afresh_when_asked` | — | Everything in the temporary folder emptied, not the practice folder alone | `tests/manual/practice_window.py:313` | The file beside the folder is gone |
| 8 | `test_practice_switches_do_what_they_say` | client fails | The ticks of the clients joined to nothing | `tests/manual/practice_window.py:459` | `Complete` came instead of `Complete with Errors` |
| 8 | `test_practice_switches_do_what_they_say` | save fails | The tick for the saves joined to nothing | `tests/manual/practice_window.py:461` | The second run has changed the progress file |
| 8 | `test_practice_switches_do_what_they_say` | no outlook | The tick for Outlook joined to nothing | `tests/manual/practice_window.py:463` | At the next start the tick is off |
| 8 | `test_practice_switches_do_what_they_say` | no outlook | The tick for Outlook not kept for the next start | `tests/manual/practice_window.py:538` | At the next start the tick is off |
| 8 | `test_practice_switches_do_what_they_say` | client fails | A displayed email called `sent` | `tests/manual/practice_window.py:415` | Six lines, but none says `displayed` |
| 8 | `test_practice_switches_do_what_they_say` | client fails | A client whose tick was taken away still fails | `tests/manual/practice_window.py:524` | In Preview mode Bharat still fails |
| 8 | `test_practice_switches_do_what_they_say` | no outlook | The kept tick is set, but Outlook is not refused | `tests/manual/practice_window.py:535` | The window connects at the next start: `✓ Online` |
| 8 | `test_practice_switches_do_what_they_say` | no outlook | The tick can be set, but not taken away | `tests/manual/practice_window.py:537` | Refresh does not connect |
| 8 | `test_practice_switches_do_what_they_say` | save fails | The switch for the saves turned on for good | `tests/manual/practice_window.py:461` | The third run changes nothing either |
| 8 | `test_practice_switches_do_what_they_say` | client fails | The list never brought up to date | `tests/manual/practice_window.py:486` | The list stays empty |
| 8 | `test_practice_switches_do_what_they_say` | save fails | Every save fails, not that of the progress alone | `tests/support/app_harness.py:187` | The session cannot be saved |
| 9 | `test_practice_ends_with_its_main_window` | — | The small window keeps the program going (`WA_QuitOnClose` left on) | `tests/manual/practice_window.py:448` | Exit code 99: the check had to end the loop after 5 seconds |
| 9 | `test_practice_ends_with_its_main_window` | — | The small window never shown | `tests/manual/practice_window.py:342` | Only the main window was shown |
| 9 | `test_practice_ends_with_its_main_window` | — | The place asked of the variable `TEMP`, not of `tempfile` | `tests/manual/practice_window.py:308` | The checks would use the person's own practice folder |
| 9 | `test_practice_ends_with_its_main_window` | — | The app's own function for saving not put back | `tests/manual/practice_window.py:378` | Something of the tool is left in the app |

### Checks the plan does not name

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 1 | `test_t7_itself_takes_these_steps_inside_real_outlook` | — | T7 takes its steps without asking for the real Outlook | `tests/test_office_pc_smoke.py:80` | `[True]`: it would only meet the look-alikes, and the sitting would be in vain |
| own 1 | `test_t7_itself_takes_these_steps_inside_real_outlook` | — | T7 opens the way, but takes no steps | `tests/test_office_pc_smoke.py:81` | `['open', 'closed']`: it would pass without having opened anything |
| own 2 | `test_t7s_guard_bears_the_way_pywin32_works` | Outlook is known to it, Outlook is new to it | Everything `Dispatch` makes is guarded, not the application alone | `tests/test_office_pc_smoke.py:177` | pywin32 gets objects of T7 in the place of its own |
| own 2 | `test_t7s_guard_bears_the_way_pywin32_works` | Outlook is known to it, Outlook is new to it | The guard hides names that begin with `_` | `tests/test_office_pc_smoke.py:124` | The mailbox cannot be set: `Could not set sender account: _oleobj_` |
| own 2 | `test_t7s_guard_bears_the_way_pywin32_works` | Outlook is new to it | The guard says yes to every name, as if Outlook had it | `tests/test_office_pc_smoke.py:126` | pywin32 takes the first object for the better one, which it is not |
| own 2 | `test_t7s_guard_bears_the_way_pywin32_works` | Outlook is new to it | Only `Send` with a capital is refused | `tests/test_office_pc_smoke.py:124` | `send()` in small letters gets past T7 |
| own 2 | `test_t7s_guard_bears_the_way_pywin32_works` | Outlook is new to it | Only `CreateItem` with its capitals gives an email without `Send` | `tests/test_office_pc_smoke.py:127` | An email made by `createitem()` can be sent |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | Outlook refuses | T7 does not look whether it has connected | `tests/test_office_pc_smoke.py:255` | It speaks of a missing mailbox instead |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | no mailbox | T7 does not look whether there is a mailbox | `tests/test_office_pc_smoke.py:260` | Python's own words: `'NoneType' object has no attribute 'email'` |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | Outlook refuses | The guard set only after T7 has connected | `tests/test_office_pc_smoke.py:248, 256` | `DID NOT RAISE`: until then an email could be sent |
| own 4 | `test_practice_window_is_started_like_the_app` | — | The theme left out | `tests/manual/practice_window.py:328` | No style sheet: it would not look like the app |
| own 4 | `test_practice_window_is_started_like_the_app` | — | The theme manager not made known to the app | `tests/manual/practice_window.py:327` | No theme is ticked in the menu |
| own 4 | `test_practice_window_is_started_like_the_app` | — | The two settings for sharp drawing left out | `tests/manual/practice_window.py:177` | It would be drawn in another size than the app |
| own 4 | `test_practice_window_is_started_like_the_app` | — | The window does not connect by itself | `tests/manual/practice_window.py:343` | Neither the connection nor the question about the last session comes |
| own 4 | `test_practice_window_is_started_like_the_app` | — | main.py gets one more step, a window of full size | `main.py:65` | One window has the whole screen, the other has not: the tool has to follow |
| own 4 | `test_practice_window_is_started_like_the_app` | — | The exit code of Qt's loop thrown away | `tests/manual/practice_window.py:147` | Exit code 0 instead of 7 |
| own 4 | `test_practice_window_is_started_like_the_app` | — | A line written by hand into the black window, which is not there | `tests/manual/practice_window.py:137` | It does not start: `'NoneType' object has no attribute 'write'` |
| own 5 | `test_practice_window_with_check_draws_off_screen` | — | With `--check` a setting of the PC wins | `tests/manual/practice_window.py:175` | `drawn by minimal`: on a PC that has set `windows`, real windows would open |
| own 6 | `test_practice_window_with_check_prints_any_other_error` | — | Any other error shown in a box, also with `--check` | `tests/manual/practice_window.py:143` | Nothing was printed |
| own 6 | `test_practice_window_with_check_prints_any_other_error` | — | Where it happened is told nowhere | `tests/manual/practice_window.py:142` | The error output is empty |
| own 6 | `test_practice_window_with_check_prints_any_other_error` | — | An error without words of its own told by nothing | `tests/manual/practice_window.py:190` | An empty line in the place of `MemoryError` |
| own 7 | `test_practice_window_tells_the_pretend_outlook_from_the_real_one` | — | `--check` calls any Outlook the pretend one | `tests/manual/practice_window.py:367` | `[True, True, True]` |
| own 8 | `test_practice_folder_in_use_is_emptied_at_a_later_start` | — | The file with the wish deleted first | `tests/manual/practice_window.py:245, 250` | The wish is forgotten: the later start leaves the workbook as it is |
| own 8 | `test_practice_folder_in_use_is_emptied_at_a_later_start` | — | What could not be deleted passed over without a word | `tests/manual/practice_window.py:247` | `the practice window has started all the same`, as if the folder were empty |
| own 8 | `test_practice_folder_in_use_is_emptied_at_a_later_start` | — | Python's own words alone | `tests/manual/practice_window.py:251` | The box does not say what to do |
| own 8 | `test_practice_folder_in_use_is_emptied_at_a_later_start` | — | Only the office emptied, not the data | `tests/manual/practice_window.py:246, 248` | The settings of before are still there |
| own 8 | `test_practice_folder_in_use_is_emptied_at_a_later_start` | — | The wishes read before the folder is emptied, and not once more after it | `tests/manual/practice_window.py:313` | The next tick writes the old wish down again: the folder would be emptied at every start |
| own 9 | `test_practice_goes_on_where_it_was_left` | — | A data folder of its own for every start | `tests/manual/practice_window.py:309` | Nothing is offered, and no list comes |
| own 10 | `test_practice_switches_name_every_client_of_the_made_up_office` | — | Addresses split at a comma as well, unlike the app | `tests/manual/practice_window.py:398` | The line of Deepak with two addresses is one the app never hands over |
| own 10 | `test_practice_switches_name_every_client_of_the_made_up_office` | — | The clients of the golden list left out | `tests/manual/practice_window.py:397` | Three To lines of that list are missing |
| own 10 | `test_practice_switches_name_every_client_of_the_made_up_office` | — | Only the first client of an address named | `tests/manual/practice_window.py:400` | `Asha Traders` alone: nobody knows that Jaya Mills fails too |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | An email whose file is gone called unfinished | `tests/manual/practice_window.py:416` | `…` instead of `refused` |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | A picture named by its random file | `tests/manual/practice_window.py:578` | `tmp….png` instead of `a picture in the letter` |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | A line written once and never again | `tests/manual/practice_window.py:582` | The test email stays `…` after it has gone |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | What the app has not set yet shown as it is | `tests/manual/practice_window.py:579` | `NEVER_ASSIGNED` in the place of an empty text |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | An email in hand called `refused` | `tests/manual/practice_window.py:416` | The test email is `refused` while it is still in hand |
| own 12 | `test_practice_list_never_calls_an_unfinished_line_sent` | — | What came of an email asked last, after its files | `tests/manual/practice_window.py:577, 580` | `sent`, and no file beside it |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | Copy joined to nothing | `tests/manual/practice_window.py:477` | Nothing is on the clipboard |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | A second click does not take the wish back | `tests/manual/practice_window.py:542` | The folder would be emptied all the same |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | Nothing beside the button says what the next start will do | `tests/manual/practice_window.py:543` | The words beside the button stay the same |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | The small window has an X that works | `tests/manual/practice_window.py:449` | Closed by mistake, the switches would be gone |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | A damaged file with the wishes not borne | `tests/manual/practice_window.py:212` | `JSONDecodeError`: the practice window would never start again |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | The small window stays on the screen after the end | `tests/manual/practice_window.py:605` | It is still shown |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | The small window without its title | `tests/manual/practice_window.py:447` | It bears no name |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | The list of emails without its headings | `tests/manual/practice_window.py:467` | Nothing says what the columns mean |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | One wish wipes the other | `tests/manual/practice_window.py:221` | `Start afresh` has wiped `Outlook cannot be reached` |
| own 13 | `test_practice_switches_window_keeps_its_small_promises` | — | The report of `--check` names no client | `tests/manual/practice_window.py:596` | Bharat's tick is missing |

---

## The last small settling: points 174, 175, 184, 185, 197, 198, 204, 205 and 207 (28-12-2026)

30 changes, each planted alone in a throwaway copy. The older ones of the changed checks were planted once more as well (31
changes, 45 results): all came out as their lines say.

### Part B: the send flow

The two lines of own 9 go with their check (point 207); the first two lines here show who notices the same now.

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_full_run_from_start_to_complete` | — | `CoInitialize()` left out before an email is sent | `core/outlook_sender.py:151` | `Complete` should have come at the end of the run; what came was `Sending Stopped` (46 of the 79 variants of this file are red) |
| 1 | `test_full_run_from_start_to_complete` | — | `CoInitialize()` left out when the app connects, in both its places | `ui/tab_send.py:112`; `core/outlook_sender.py:110` | `After the attempt to connect Start Sending is greyed out` (62 of the 79) |
| 22 | `test_letter_changed_after_start` | during the run | Start switched on and Cancel off when the letter is changed during a run | `ui/main_window.py:404` | `['start'] == ['cancel']`: a second run can be started, and nobody can stop this one |
| 22 | `test_letter_changed_after_start` | during the run | The same when the files are changed | `ui/main_window.py:420` | `['start'] == ['cancel']` |
| 23 | `test_setup_replaced_during_a_run` | load profile, another workbook | Start switched on and Cancel off when a list arrives | `ui/main_window.py:348` | `['start'] == ['cancel']` |
| 23 | `test_setup_replaced_during_a_run` | new session | Start switched on and Cancel off by New Session | `ui/main_window.py:627` | `['start'] == ['cancel']` |
| 30 | `test_test_email_during_a_run` | — | Start switched on when a test email ends | `ui/tab_send.py:572` | `['start', 'cancel'] == ['cancel']`: Start can be clicked in the middle of the run |
| 30 | `test_test_email_during_a_run` | — | Start and the three boxes switched on, and Cancel off, when a test email ends | `ui/tab_send.py:573` | `['start', 'mailbox', 'delay', 'preview'] == ['cancel']` |
| 30 | `test_test_email_during_a_run` | — | The app forgets that it is sending when a test email ends | `ui/tab_send.py:573` | `is_sending()` says no, although the run is going |
| 32 | `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | — | Start switched on after Refresh | `ui/tab_send.py:420` | `['start', 'cancel'] == ['cancel']` |
| 32 | `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | — | Start switched on whenever the mailboxes are filled in | `ui/tab_send.py:434` | `['start', 'cancel'] == ['cancel']` |
| 32 | `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | — | Refresh ends the recording of the run | `ui/tab_send.py:420` | `(True, [0, 1]) == (False, [0, 1, 2, …])`: the record is still open and knows two of the eight |
| 34 | `test_closing_during_a_run` | no | Start switched on and Cancel off after a No at the X | `ui/main_window.py:674` | `['start'] == ['cancel']` |
| 34 | `test_closing_during_a_run` | no, yes | The X ends the recording of the run, before the question | `ui/main_window.py:663` | `(True, [0, 1]) == (False, [0, 1, 2, …])` |
| 34 | `test_closing_during_a_run` | yes | The X ends the recording of the run, after Yes | `ui/main_window.py:677` | `(True, [0, 1]) == (False, [0, 1, 2, …])` |
| own 10 | `test_finished_run_is_not_offered_again` | — | Cancel switched off when the tab is opened | `ui/tab_send.py:460` | `[] == ['cancel']`: nobody can stop the run |
| own 10 | `test_finished_run_is_not_offered_again` | — | Start switched on when the tab is opened, if Outlook is connected | `ui/tab_send.py:460` | `['start', 'cancel'] == ['cancel']` |
| own 10 | `test_finished_run_is_not_offered_again` | — | The mailbox, the delay and Preview mode switched on when the tab is opened | `ui/tab_send.py:460` | `['cancel', 'mailbox', 'delay', 'preview'] == ['cancel']` |
| own 10 | `test_finished_run_is_not_offered_again` | — | Start switched on where the tab looks for an unfinished run | `ui/tab_send.py:463` | `['start', 'cancel'] == ['cancel']` |
| own 10 | `test_finished_run_is_not_offered_again` | — | Cancel switched off at the same place | `ui/tab_send.py:463` | `[] == ['cancel']` |
| own 10 | `test_finished_run_is_not_offered_again` | — | The tab writes a line about a finished run when it is opened | `ui/tab_send.py:463` | `['ℹ The last run is complete'] == []` |
| own 12 | `test_run_begun_during_a_test_email` | — | Start switched on when a test email ends | `ui/tab_send.py:572` | `['start', 'cancel'] == ['cancel']` |
| own 12 | `test_run_begun_during_a_test_email` | — | Start and the three boxes switched on, and Cancel off, when a test email ends | `ui/tab_send.py:573` | `['start', 'mailbox', 'delay', 'preview'] == ['cancel']` |
| own 12 | `test_run_begun_during_a_test_email` | — | The app forgets that it is sending when a test email ends | `ui/tab_send.py:573` | `is_sending()` says no, although the run is going |

### Part B: the first repair's own faults

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | all 3 | Cancel switched off when the tab is opened | `ui/tab_send.py:460` | `(False, False) == (False, True)`: nobody can stop the run |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | all 3 | Start switched on when the tab is opened, if Outlook is connected | `ui/tab_send.py:460` | `(True, True) == (False, True)`: Start can be clicked in the middle of the run |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | failed client unticked, nobody ticked | Start switched on and Cancel off when a tick changes during a run | `ui/main_window.py:424` | `(True, False) == (False, True)` |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | failed client unticked, ticks unchanged | Start and Cancel go by whether somebody is ticked | `ui/tab_send.py:460` | `(True, True) == (False, True)` |
| 37 | `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list` | nobody ticked | Start and Cancel go by whether somebody is ticked | `ui/tab_send.py:460` | `(False, False) == (False, True)` |
| own 5 | `test_only_who_failed_again_is_retried_a_second_time` | — | The list of failed clients never emptied: who gets the email at a Retry stays in it | `ui/tab_send.py:184, 769, 779` | `↻ Retry 2 Failed` is on offer after the first Retry, not `1` |

### Part D: the saved state

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 21 | `test_names_that_share_one_file` | saved list-a sign, saved list-50 characters | The addresses not written when a saved list is written over | `data/recipient_lists.py:105` | `[1, 2] == [2, 3]`: Load goes by the row numbers and ticks who stands there now |
| 21 | `test_names_that_share_one_file` | saved list-a sign, saved list-50 characters | The addresses of the old list stay when it is written over | `data/recipient_lists.py:106` | `[1] == [2, 3]`: Load ticks the client of the old list |
| 21 | `test_names_that_share_one_file` | saved list-a sign, saved list-50 characters | The addresses of the old list put in front of the new ones | `ui/tab_recipients.py:222` | `[1, 2, 3] == [2, 3]`: Load ticks the client of the old list as well |

### Part E: the author's two tools

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 8 | `test_practice_switches_do_what_they_say` | client fails | A file counts as refused until it has been read, and every reading lasts a quarter of a second | `tests/support/fake_outlook.py:473, 477` | `refused` in the place of `displayed` in the last line, in 15 of 20 runs; in none of 20 with the slow reading alone |

---

## Codex's one pass, steps .7 and .8 (28-12-2026)

36 changes, each planted alone in a throwaway copy of the finished files, looked at through 70 results: 68 red, each for the reason its
line gives, and 2 green because they had to be. The older changes of every check that was changed here, and of the practice window
and the made-up office, were planted once more as well (168 changes, 203 results). All came out as their lines say, but for two lines of
part E: own 3, "The guard set only after T7 has connected", turns both variants red now (before: `Outlook refuses` alone); and own
11, "An email whose file is gone called unfinished", has another old text and place (below). After the one line that came later, on the
word of the checker of step .7, the five other changes of `test_the_very_end_of_a_test_is_watched_too` (32a, 32h, 13e, 13f and the first
own 2 of that check below) were planted again: all red.

### Part A: the fence

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own 12 | `test_look_alikes_come_back_when_they_are_taken_out` | — | The fence can be loaded a second time | `tests/support/fence.py:87` | The refusal is missing: the inner test has loaded the fence anew (ten other results that hang on the same inner run are red as well) |
| own 12 | `test_look_alikes_come_back_when_they_are_taken_out` | — | The second loading refused only at the end of the file, when everything has been reset | `tests/support/fence.py:87, 937` | `'passed' == 'failed'`: the next inner test does not get the look-alikes back, and nothing is noted |
| own (Codex 3) | `test_run_that_would_not_be_drawn_off_screen_is_refused` | — | A run in a program with a Qt application of its own is not refused | `tests/conftest.py:236` | `a test file was loaded`: the run went on, drawn as that program had it |
| 9 | `test_unanswered_question_gets_no_and_fails_its_test` | — | The guard of a test raises an error where it should note a box | `tests/conftest.py:760` | The fence's words about the box are missing; its title alone stands in the lines of code of that error |
| 15 | `test_what_is_left_for_the_end_is_done_before_the_look` | — | The guard of a test raises an error where it should note a box | `tests/conftest.py:760` | The fence's words about the box are missing; its title alone stands in the lines of code of that error |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | The guard of a test raises an error where it should note a box | `tests/conftest.py:760` | The fence's words about the box are missing; its title alone stands in the lines of code of that error |
| own 2 | `test_the_very_end_of_a_test_is_watched_too` | — | What is found at the very end of a test skips it, where it should fail it (`pytest.skip()` in the place of `pytest.fail()`) | `tests/conftest.py:780` | `['test_late_box', …] == []`: seven inner tests end as a skip that holds the fence's words. Before that line came, all 110 were green (found by the checker of step .7) |
| 10 | `test_unanswered_file_chooser_fails_its_test` | — | The guard of a test raises an error where it should note a box | `tests/conftest.py:760` | The fence's words about the file window are missing |
| 26 | `test_t7_switch_lifts_only_the_outlook_block` | on, off | The same for the box of the second inner test alone | `tests/conftest.py:760` | The fence's words about the box are missing; its title alone stands in the lines of code of that error |
| 22 | `test_a_test_that_undoes_its_patches_still_has_a_guard` | — | The guard of the whole run raises an error where it should note a box | `tests/conftest.py:193` | The fence's words about the box are missing; its title alone stands in the lines of code of that error |
| own 24 | `test_worker_nobody_waited_for_counts_for_its_own_test` | — | No worker can be started | `tests/support/fence.py:769` | The fence's words about the box `Who waited?` are missing; the title alone stands in the lines of code of the set-up |

### Part B: the helpers

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own (Codex 4) | `test_made_up_office_writes_nowhere_else` | — | Nobody looks where a path leads | `tests/support/dummy_office.py:298` | `DID NOT RAISE`: the file elsewhere is written over |
| own (Codex 4) | `test_made_up_office_writes_nowhere_else` | — | A path with `..` is taken as it is written | `tests/support/dummy_office.py:298` | `DID NOT RAISE` for `../elsewhere.xlsx` |
| own (Codex 4) | `test_made_up_office_writes_nowhere_else` | — | The look left out in one method, each alone: `write_list()`, `edit_workbook()`, `rewrite_sheet()`, `write_files()` for its folder and for its names, `write_profile()` | `tests/support/dummy_office.py:330, 350, 379, 417, 420, 487` | `DID NOT RAISE`; for the folder of `write_files()` `FileExistsError`: it was about to make a folder there |

### Part B: the send flow

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 22 | `test_letter_changed_after_start` | all 3 | Every email is only shown, never sent | `core/outlook_sender.py:363` | Sent 0 times and shown once, in the place of `1, 0` |
| 23 | `test_setup_replaced_during_a_run` | all 3 | Every email is only shown, never sent | `core/outlook_sender.py:363` | Sent 0 times and shown once, in the place of `1, 0` |
| own 1 | `test_only_ticked_clients_get_an_email` | in one go, cancelled and resumed | Every email is only shown, never sent | `core/outlook_sender.py:363` | Sent 0 times and shown once, in the place of `1, 0` |
| own 7 | `test_mailbox_chosen_after_a_run_is_used` | resume, retry | Every email is only shown, never sent | `core/outlook_sender.py:363` | Sent 0 times and shown once, in the place of `1, 0` |
| own 8 | `test_refresh_offers_a_new_mailbox` | — | Every email is only shown, never sent | `core/outlook_sender.py:363` | `[] == ['asha@example.com', …]`: nobody was sent anything |
| 22 | `test_letter_changed_after_start` | all 3 | Every email is shown as well as sent | `core/outlook_sender.py:363` | Shown once besides: `1, 1` in the place of `1, 0` |
| 23 | `test_setup_replaced_during_a_run` | all 3 | Every email is shown as well as sent | `core/outlook_sender.py:363` | Shown once besides: `1, 1` in the place of `1, 0` |
| own 1 | `test_only_ticked_clients_get_an_email` | in one go, cancelled and resumed | Every email is shown as well as sent | `core/outlook_sender.py:363` | Shown once besides: `1, 1` in the place of `1, 0` |
| own 7 | `test_mailbox_chosen_after_a_run_is_used` | resume, retry | Every email is shown as well as sent | `core/outlook_sender.py:363` | Shown once besides: `1, 1` in the place of `1, 0` |

### Part E: the author's two tools

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| own (Codex 2) | `test_practice_folder_that_is_only_a_link_is_left_alone` | all 3 | No look at the start whether the folder is only a link | `tests/manual/practice_window.py:346` | `the practice window has started all the same`, and its files lie among those of the other folder |
| own (Codex 2) | `test_practice_folder_that_is_only_a_link_is_left_alone` | all 3 | No look before the folder is emptied | `tests/manual/practice_window.py:279` | Other words than those about the link. With the whole folder the document behind it is deleted; `data` and `office` Python itself refuses to empty |
| own (Codex 2) | `test_practice_folder_that_is_only_a_link_is_left_alone` | data, office | Only the practice folder itself is looked at, not the two in it | `tests/manual/practice_window.py:251` | `the practice window has started all the same` |
| own (Codex 2) | `test_practice_folder_that_is_only_a_link_is_left_alone` | all 3 | Only symbolic links count, no junctions | `tests/manual/practice_window.py:252` | `the practice window has started all the same` |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | Outlook refuses, no mailbox | The guard of Send set only when T7 has asked for the connection | `tests/test_office_pc_smoke.py:248, 255` | `DID NOT RAISE`: when T7 is about to connect, an email can still be sent |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | Outlook refuses, no mailbox | Only what `Dispatch` hands out guarded | `tests/test_office_pc_smoke.py:181` | `DID NOT RAISE`, by the first way |
| own 3 | `test_t7_says_in_plain_words_why_it_fails` | Outlook refuses, no mailbox | Only what `EnsureDispatch` hands out guarded | `tests/test_office_pc_smoke.py:181` | `DID NOT RAISE`, by the second way |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | Only the last step of an email counts, as before | `tests/manual/practice_window.py:456` | `…` instead of `refused` for the email with two files, whose second one was taken |
| own 11 | `test_practice_list_tells_what_came_of_each_email` | — | An email whose file is gone called unfinished | `tests/manual/practice_window.py:456` | `…` instead of `refused` |

## Codex's eight checks (`tests/test_breakit_0_1_client_mail.py`)

Row 5 stays green when a saved row number is only looked at for lying beyond the end of the list: whoever repairs G82 looks at
both ends.

| Row | Check | Variants | The change | Where | What the check then said |
|---|---|---|---|---|---|
| 1 | `test_resume_uses_the_other_windows_progress_on_its_own_list` | — | Resume refuses when the saved run was one of another number of clients than the emails held now | `ui/tab_send.py:670` | `Complete` does not come: Resume has refused, with `Resume Failed` |
| 2 | `test_last_refusal_is_counted_but_lost_when_its_own_save_fails` | — | The closing of a run writes down once more who has failed | `data/checkpoint.py:201` | `[7] == []`: the record names the client whose email was refused |
| 3 | `test_retry_takes_the_corrected_file_even_when_its_name_is_unchanged` | — | Retry sends the failed emails as they were put together for the run | `ui/tab_send.py:780` | The file comes from the old folder, `flow_files`, not from `corrected` |
| 4 | `test_document_replaced_under_the_same_name_during_a_run` | — | An email is held back when one of its files was saved again after the click on Start | `core/outlook_sender.py:477, 489` | `Complete with Errors` instead of `Complete`: Bharat's email was held back |
| 5 | `test_negative_row_in_a_damaged_session_sends_the_last_clients_email_twice` | — | Only saved row numbers that stand in the list are ticked | `ui/components/recipient_list.py:404` | `Ready: 1 emails to send` instead of 2 |
| 6 | `test_all_valid_even_when_copies_go_to_unchecked_names` | — | Validate Emails looks at the CC column as well | `ui/tab_excel.py:669` | `Email Validation Issues` comes instead of `Validation Complete` |
| 7 | `test_hiding_html_after_load_profile_sends_the_previous_clients_letter` | — | The HTML box takes over a letter that is loaded while it is open | `ui/components/rich_text_editor.py:440` | The email holds the letter of the profile, not `Asha Traders owes Rs. 7500.` |
| 8 | `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` | — | A list that arrives fills Preview anew while it is in front | `ui/main_window.py:348` | Preview shows Indus Mills, the first client of the new list |
