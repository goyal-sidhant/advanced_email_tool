# Phase 0.1 — The marked checks, sorted by what closes each (28-12-2026)

> **What this file is.** The list the exit gate of 0.1 asks for (plan of 0.1, Section 14, point 6). A marked check writes down a fault
> of version 1.8.0, or another behaviour that a later change replaces. Today it is green. When the repair named here is made it
> turns red, and the test writer of that repair puts a check of the new rule in its place. So this is also the work list of the
> repairs.
>
> **How it was made:** `py -3.14 -B -m pytest -m pins_today --collect-only -q`, on the state of commit a874af2. That command gives the list
> as it is at any time; this file stays as it was at the close. 252 checks, counted with their variants; some stand under more
> than one fault, so there are 286 lines. A question behind a name is the open question the check hangs on.

| Closed by | Lines | Faults |
|---|---|---|
| 1.1 | 53 | G2, G3, G10, G40, G43, G46, G47, G48, G65, G70, G73, G78, G103, G145, G146, G160, G206 |
| 1.2 | 40 | G1, G5, G7, G10, G44, G45, G74, G75, G76, G116, G129, G143, G145 |
| 1.3 | 12 | G71, G201 |
| Change 2 | 4 | G19, G55, G58 |
| Change 3 | 7 | G4, G61 |
| Change 4 | 9 | G7, G22, G77, G97 |
| Change 5 | 5 | G31, G52, G68 |
| Change 6 | 3 | G32 |
| Change 7 | 5 | G6, G89 |
| Change 8 | 8 | G7, G103, G104, G200, G205 |
| Change 9 | 3 | G24, G36, G112 |
| Change 10 | 2 | G26, G67 |
| Change 11 | 19 | G23, G49, G53, G54, G81 |
| Change 12 | 4 | G42 |
| decided (your answer BH… says how; no change of the Brief builds it yet) | 20 | G56, G57, G59, G69, G84, G93, G105, G106, G110 |
| accepted (you have accepted it (G11, G20)) | 4 | G11, G20 |
| not decided (nothing is decided yet) | 88 | G8, G9, G12, G14, G15, G16, G17, G21, G24, G25, G27, G28, G29, G33, G41, G50, G55, G60, G62, G63, G64, G66, G82, G83, G86, G90, G91, G96, G97, G98, G102, G109, G115, G118, G130, G144, G147, G148, G149, G152, G154, G155, G159, G161, G162, G164, G177, G178, G179, G181, G202, G203, G207, G209 |

## 1.1

- G2 · `test_safety_net_record_of_a_run.py::test_today_g2_resume_sends_without_asking`
- G2 · `test_safety_net_record_of_a_run.py::test_today_g2_retry_sends_without_asking`
- G3 · `test_safety_net_record_of_a_run.py::test_today_g3_preview_mode_ticked_while_continuing_a_real_run[resume]`
- G3 · `test_safety_net_record_of_a_run.py::test_today_g3_preview_mode_ticked_while_continuing_a_real_run[retry]`
- G3 · `test_safety_net_record_of_a_run.py::test_today_g3_preview_run_counts_as_sent_and_resume_skips_them`
- G3 · `test_safety_net_record_of_a_run.py::test_today_g75_look_in_preview_mode_forgets_the_failed_clients`
- G10 · `test_safety_net_send_flow.py::test_closing_during_a_run[yes]` · question 4
- G10 · `test_safety_net_support.py::test_restart_and_kill_differ[restart parked]` · question 4
- G10 · `test_safety_net_support.py::test_restart_and_kill_differ[restart with an email in hand]` · question 4
- G40 · `test_safety_net_send_flow.py::test_buttons_in_every_state[cancelling]` · question 2
- G40 · `test_safety_net_send_flow.py::test_buttons_in_every_state[running]` · question 2
- G40 · `test_safety_net_send_flow.py::test_test_email_during_a_run` · question 2
- G43 · `test_safety_net_record_of_a_run.py::test_today_g43_cancel_reaches_only_the_newer_of_two_runs`
- G43 · `test_safety_net_record_of_a_run.py::test_today_g43_resume_during_a_run_sends_waiting_clients_twice`
- G46 · `test_safety_net_record_of_a_run.py::test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[Outlook not connected]`
- G46 · `test_safety_net_record_of_a_run.py::test_today_g46_clients_marked_early_are_never_sent`
- G46 · `test_safety_net_record_of_a_run.py::test_today_g46_resume_before_outlook_connects_marks_clients_failed`
- G46 · `test_safety_net_record_of_a_run.py::test_today_g46_start_becomes_clickable_during_a_run`
- G46 · `test_safety_net_send_flow.py::test_connection_states[start was on]`
- G47 · `test_safety_net_record_of_a_run.py::test_today_g47_leftover_retry_button_sends_new_lists_rows[another file]`
- G47 · `test_safety_net_record_of_a_run.py::test_today_g47_leftover_retry_button_sends_new_lists_rows[another sheet]` · question 8
- G47 · `test_safety_net_record_of_a_run.py::test_today_g47_leftover_retry_button_sends_new_lists_rows[new session]`
- G47 · `test_safety_net_record_of_a_run.py::test_today_g47_leftover_retry_button_sends_new_lists_rows[profile]`
- G47 · `test_safety_net_record_of_a_run.py::test_today_g47_leftover_retry_button_without_such_rows`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_corrected_letter_of_a_profile_is_not_used[resume]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_corrected_letter_of_a_profile_is_not_used[retry]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_corrected_letter_of_a_profile_is_not_used[test email]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_send_tab_opened_while_a_list_is_loading[Resume during the load]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_send_tab_opened_while_a_list_is_loading[Retry during the load]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_send_tab_opened_while_a_list_is_loading[Start after it]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_send_tab_opened_while_a_list_is_loading[Start during the load]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_send_tab_opened_while_a_list_is_loading[test email during the load]`
- G48 · `test_safety_net_record_of_a_run.py::test_today_g48_start_after_load_profile_sends_previous_campaign`
- G65 · `test_safety_net_matching.py::test_emails_put_together_during_a_folder_read` · question 3
- G65 · `test_safety_net_matching.py::test_resume_during_a_folder_read_sends_without_the_files` · question 3
- G65 · `test_safety_net_matching.py::test_retry_and_test_email_during_a_folder_read_go_without_the_files[retry]` · question 3
- G65 · `test_safety_net_matching.py::test_retry_and_test_email_during_a_folder_read_go_without_the_files[test email]` · question 3
- G70 · `test_safety_net_record_of_a_run.py::test_today_g70_after_a_crash_an_older_campaign_continues`
- G70 · `test_safety_net_record_of_a_run.py::test_today_g70_session_not_saved_when_a_run_starts_or_ends`
- G73 · `test_safety_net_record_of_a_run.py::test_today_g73_preview_run_is_reported_as_sent`
- G78 · `test_safety_net_record_of_a_run.py::test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[failed client unticked]`
- G78 · `test_safety_net_record_of_a_run.py::test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[nobody ticked]`
- G78 · `test_safety_net_record_of_a_run.py::test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[ticks unchanged]`
- G103 · `test_safety_net_send_flow.py::test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` · question 2
- G145 · `test_safety_net_record_of_a_run.py::test_today_g145_any_other_start_forgets_the_waiting_clients[preview mode]`
- G145 · `test_safety_net_record_of_a_run.py::test_today_g145_preview_look_after_a_stop_makes_resume_send_twice`
- G146 · `test_safety_net_record_of_a_run.py::test_preview_run_continued_in_the_same_sitting_only_displays`
- G146 · `test_safety_net_record_of_a_run.py::test_today_g146_preview_run_continued_after_a_restart_really_sends`
- G160 · `test_safety_net_send_flow.py::test_letter_changed_after_start[during the run]` · new question
- G160 · `test_safety_net_send_flow.py::test_setup_replaced_during_a_run[another workbook]` · question 1
- G160 · `test_safety_net_send_flow.py::test_setup_replaced_during_a_run[load profile]` · question 1
- G160 · `test_safety_net_send_flow.py::test_setup_replaced_during_a_run[new session]` · question 1
- G206 · `test_safety_net_send_flow.py::test_run_begun_during_a_test_email` · question 2

## 1.2

- G1 · `test_breakit_0_1_client_mail.py::test_resume_uses_the_other_windows_progress_on_its_own_list`
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_clients_with_one_address_change_places[resume]`
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_clients_with_one_address_change_places[retry]`
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_progress_file_of_version_1_8_0_is_continued_by_row_number` · question 1
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_resume_sends_to_same_row_numbers_of_another_list`
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_rows_moved_in_the_same_list[resume]`
- G1 · `test_safety_net_record_of_a_run.py::test_today_g1_rows_moved_in_the_same_list[retry]`
- G5 · `test_safety_net_record_of_a_run.py::test_today_g5_start_after_cancel_sends_everyone_again`
- G7 · `test_safety_net_send_flow.py::test_resume_after_a_restart_goes_from_the_first_mailbox` · question 13
- G10 · `test_safety_net_send_flow.py::test_email_in_hand_when_the_app_dies_goes_out_twice` · question 9
- G44 · `test_safety_net_record_of_a_run.py::test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[after Cancel]`
- G44 · `test_safety_net_record_of_a_run.py::test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[after a restart]`
- G44 · `test_safety_net_record_of_a_run.py::test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[same sitting]`
- G45 · `test_safety_net_record_of_a_run.py::test_today_g45_retry_drops_clients_not_yet_tried[cancelled]`
- G45 · `test_safety_net_record_of_a_run.py::test_today_g45_retry_drops_clients_not_yet_tried[stopped]`
- G45 · `test_safety_net_record_of_a_run.py::test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[Outlook not connected]`
- G45 · `test_safety_net_record_of_a_run.py::test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[emails refused]`
- G74 · `test_safety_net_record_of_a_run.py::test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run[gone from the list]`
- G74 · `test_safety_net_record_of_a_run.py::test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run[no longer ticked]`
- G74 · `test_safety_net_record_of_a_run.py::test_today_g74_resume_with_nobody_waiting_ticked_refuses`
- G75 · `test_breakit_0_1_client_mail.py::test_last_refusal_is_counted_but_lost_when_its_own_save_fails`
- G75 · `test_safety_net_record_of_a_run.py::test_today_g75_failed_clients_forgotten_after_a_restart`
- G75 · `test_safety_net_record_of_a_run.py::test_today_g75_failed_clients_forgotten_when_another_run_starts`
- G75 · `test_safety_net_record_of_a_run.py::test_today_g75_look_in_preview_mode_forgets_the_failed_clients`
- G75 · `test_safety_net_record_of_a_run.py::test_today_g75_retry_of_some_failed_clients_forgets_the_others`
- G75 · `test_safety_net_send_flow.py::test_standard_start_with_errors`
- G76 · `test_safety_net_record_of_a_run.py::test_today_g76_resume_with_only_failed_left_gives_untrue_reason[blank addresses]`
- G76 · `test_safety_net_record_of_a_run.py::test_today_g76_resume_with_only_failed_left_gives_untrue_reason[exactly three]`
- G76 · `test_safety_net_record_of_a_run.py::test_today_g76_resume_with_only_failed_left_gives_untrue_reason[refused]`
- G116 · `test_safety_net_record_of_a_run.py::test_today_g116_resume_and_retry_lines_are_wiped[resume]`
- G116 · `test_safety_net_record_of_a_run.py::test_today_g116_resume_and_retry_lines_are_wiped[retry]`
- G116 · `test_safety_net_record_of_a_run.py::test_today_g116_stopped_run_is_logged_as_completed[cancelled]`
- G116 · `test_safety_net_record_of_a_run.py::test_today_g116_stopped_run_is_logged_as_completed[stopped]`
- G116 · `test_safety_net_send_flow.py::test_standard_start_cancelled`
- G116 · `test_safety_net_send_flow.py::test_standard_start_stopped`
- G129 · `test_safety_net_record_of_a_run.py::test_today_g129_end_message_and_retry_button_disagree`
- G143 · `test_safety_net_record_of_a_run.py::test_today_g143_unreadable_progress_file_is_passed_over` · question 11
- G145 · `test_breakit_0_1_client_mail.py::test_resume_uses_the_other_windows_progress_on_its_own_list`
- G145 · `test_safety_net_record_of_a_run.py::test_today_g145_any_other_start_forgets_the_waiting_clients[a few clients]` · new question
- G145 · `test_safety_net_record_of_a_run.py::test_today_g145_any_other_start_forgets_the_waiting_clients[another list]`

## 1.3

- G71 · `test_breakit_0_1_client_mail.py::test_last_refusal_is_counted_but_lost_when_its_own_save_fails` · 1.2 may cure it first
- G71 · `test_safety_net_contracts.py::test_c8_save_cut_off_half_way_keeps_the_last_good_file[progress]`
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_failed_save_then_cancel_sends_two_clients_twice`
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_failed_saves_to_the_end_offer_the_run_again`
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_first_save_fails[an earlier finished run]` · 1.2 may cure it first
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_first_save_fails[an earlier unfinished run]` · 1.2 may cure it first
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_first_save_fails[no earlier run]` · 1.2 may cure it first
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_one_failed_save_passes_without_a_word[end of the run]` · 1.2 may cure it first
- G71 · `test_safety_net_record_of_a_run.py::test_today_g71_one_failed_save_passes_without_a_word[third client]`
- G71 · `test_safety_net_tools.py::test_practice_switches_do_what_they_say[save fails]`
- G201 · `test_safety_net_send_flow.py::test_letter_changed_after_start[before resume]`
- G201 · `test_safety_net_send_flow.py::test_letter_changed_after_start[before retry]`

## Change 2

- G19 · `test_safety_net_state.py::test_refresh_ticks_everyone_again`
- G55 · `test_safety_net_state.py::test_search_text_decides_who_is_ticked_after_a_reload[refresh]`
- G58 · `test_safety_net_excel_reading.py::test_another_sheet_or_apply_resets_columns_and_ticks[apply]`
- G58 · `test_safety_net_excel_reading.py::test_another_sheet_or_apply_resets_columns_and_ticks[sheet and back]`

## Change 3

- G4 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G4 · `test_safety_net_golden_emails.py::test_preview_shows_neither_cc_nor_bcc[and]`
- G4 · `test_safety_net_golden_emails.py::test_preview_shows_neither_cc_nor_bcc[or]`
- G4 · `test_safety_net_golden_emails.py::test_universal_bcc_after_the_letter[replaced]`
- G4 · `test_safety_net_golden_emails.py::test_universal_bcc_after_the_letter[typed last]`
- G61 · `test_safety_net_golden_emails.py::test_universal_bcc_after_the_letter[emptied]`
- G61 · `test_safety_net_golden_emails.py::test_universal_bcc_after_the_letter[replaced]`

## Change 4

- G7 · `test_safety_net_state.py::test_restore_forgets_the_mailbox[profile]`
- G22 · `test_safety_net_state.py::test_one_of_two_files_for_everyone_is_gone[profile]`
- G22 · `test_safety_net_state.py::test_profile_keeps_earlier_files_and_folder[all missing]`
- G22 · `test_safety_net_state.py::test_profile_keeps_earlier_files_and_folder[none given]`
- G77 · `test_safety_net_state.py::test_profile_with_its_workbook_gone_loses_its_columns`
- G77 · `test_safety_net_state.py::test_profile_without_its_workbook_keeps_the_old_list[cannot be opened]`
- G77 · `test_safety_net_state.py::test_profile_without_its_workbook_keeps_the_old_list[gone]`
- G77 · `test_safety_net_state.py::test_profile_without_its_workbook_keeps_the_old_list[not named]` · open question
- G97 · `test_safety_net_matching.py::test_closed_folder_keeps_the_old_files[profile]`

## Change 5

- G31 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G31 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G52 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G52 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G68 · `test_safety_net_excel_reading.py::test_short_row_without_a_used_range_note_says_missing`

## Change 6

- G32 · `test_safety_net_excel_reading.py::test_codes_shown_with_zeros_lose_them`
- G32 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G32 · `test_safety_net_golden_emails.py::test_golden_emails[or]`

## Change 7

- G6 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G6 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G6 · `test_safety_net_record_of_a_run.py::test_today_g76_resume_with_only_failed_left_gives_untrue_reason[blank addresses]`
- G6 · `test_safety_net_send_flow.py::test_three_blank_addresses_stop_the_run`
- G89 · `test_breakit_0_1_client_mail.py::test_all_valid_even_when_copies_go_to_unchecked_names`

## Change 8

- G7 · `test_safety_net_send_flow.py::test_refused_mailbox_sends_from_the_default_one`
- G7 · `test_safety_net_send_flow.py::test_resume_after_a_restart_goes_from_the_first_mailbox`
- G7 · `test_safety_net_state.py::test_restore_forgets_the_mailbox[session]`
- G7 · `test_safety_net_support.py::test_pretend_outlook_refuses_what_it_is_told_to[mailbox]`
- G103 · `test_safety_net_send_flow.py::test_refresh_between_runs_goes_back_to_the_first_mailbox`
- G104 · `test_safety_net_send_flow.py::test_mailbox_is_taken_by_its_place_in_outlooks_list`
- G200 · `test_safety_net_send_flow.py::test_no_mailbox_found[after a Refresh that failed]`
- G205 · `test_safety_net_send_flow.py::test_mailbox_without_an_address_is_passed_over`

## Change 9

- G24 · `test_safety_net_state.py::test_app_data_lies_beside_the_code`
- G36 · `test_safety_net_state.py::test_app_data_lies_beside_the_code`
- G112 · `test_safety_net_send_flow.py::test_log_lines_of_a_run`

## Change 10

- G26 · `test_safety_net_excel_reading.py::test_repeated_heading_keeps_the_right_hand_value`
- G67 · `test_safety_net_excel_reading.py::test_headings_that_differ_only_in_capitals`

## Change 11

- G23 · `test_safety_net_excel_reading.py::test_only_apply_and_refresh_use_the_boxes[another sheet]`
- G23 · `test_safety_net_excel_reading.py::test_only_apply_and_refresh_use_the_boxes[profile]`
- G23 · `test_safety_net_excel_reading.py::test_only_apply_and_refresh_use_the_boxes[restore]`
- G23 · `test_safety_net_excel_reading.py::test_sheet_chosen_by_hand_is_forgotten[profile]`
- G23 · `test_safety_net_excel_reading.py::test_sheet_chosen_by_hand_is_forgotten[restore]`
- G23 · `test_safety_net_state.py::test_profile_round_trip`
- G23 · `test_safety_net_state.py::test_session_file_holds_exactly_this[client files off]`
- G23 · `test_safety_net_state.py::test_session_file_holds_exactly_this[files for everyone off]`
- G49 · `test_safety_net_excel_reading.py::test_boxes_keep_the_last_workbooks_numbers[another file]`
- G49 · `test_safety_net_excel_reading.py::test_boxes_keep_the_last_workbooks_numbers[new session first]`
- G49 · `test_safety_net_excel_reading.py::test_number_typed_but_not_applied_counts_at_refresh[column]` · new question
- G49 · `test_safety_net_excel_reading.py::test_number_typed_but_not_applied_counts_at_refresh[row]` · new question
- G53 · `test_safety_net_state.py::test_closed_while_the_saved_list_is_read_loses_it`
- G53 · `test_safety_net_state.py::test_profile_with_its_workbook_gone_loses_its_columns`
- G53 · `test_safety_net_state.py::test_workbook_gone_at_restore_drops_columns_and_ticks[cannot be opened]`
- G53 · `test_safety_net_state.py::test_workbook_gone_at_restore_drops_columns_and_ticks[gone]`
- G54 · `test_safety_net_excel_reading.py::test_another_sheet_or_apply_resets_columns_and_ticks[apply]`
- G54 · `test_safety_net_excel_reading.py::test_another_sheet_or_apply_resets_columns_and_ticks[sheet and back]`
- G81 · `test_safety_net_excel_reading.py::test_renamed_heading_is_swapped_for_the_guess_at_refresh`

## Change 12

- G42 · `test_safety_net_excel_reading.py::test_sheet_chosen_by_hand_is_forgotten[profile]`
- G42 · `test_safety_net_excel_reading.py::test_sheet_chosen_by_hand_is_forgotten[restore]`
- G42 · `test_safety_net_excel_reading.py::test_sheet_in_view_is_read_but_the_first_is_shown[apply]`
- G42 · `test_safety_net_excel_reading.py::test_sheet_in_view_is_read_but_the_first_is_shown[refresh]`

## decided

- G56 · `test_safety_net_state.py::test_saved_list_ticks_every_row_with_that_address`
- G57 · `test_safety_net_state.py::test_old_list_without_addresses_ticks_by_row_number`
- G59 · `test_safety_net_matching.py::test_filler_beside_a_real_code[AND]`
- G59 · `test_safety_net_matching.py::test_filler_beside_a_real_code[OR]`
- G59 · `test_safety_net_matching.py::test_filler_in_the_code_cell_brings_other_clients_files[0]`
- G59 · `test_safety_net_matching.py::test_filler_in_the_code_cell_brings_other_clients_files[-]`
- G59 · `test_safety_net_matching.py::test_filler_in_the_code_cell_brings_other_clients_files[.]`
- G59 · `test_safety_net_matching.py::test_filler_in_the_code_cell_brings_other_clients_files[NA]`
- G69 · `test_safety_net_matching.py::test_file_whose_size_cannot_be_read_is_left_out[not ticked]`
- G69 · `test_safety_net_matching.py::test_file_whose_size_cannot_be_read_is_left_out[ticked]`
- G69 · `test_safety_net_matching.py::test_folder_read_that_breaks_off_looks_complete[closed subfolder]`
- G69 · `test_safety_net_matching.py::test_folder_read_that_breaks_off_looks_complete[connection lost]`
- G84 · `test_safety_net_excel_reading.py::test_rows_and_columns_hidden_in_excel_are_loaded[row]`
- G93 · `test_safety_net_state.py::test_answer_no_leaves_the_file_until_the_next_save[automatic save]`
- G93 · `test_safety_net_state.py::test_answer_no_leaves_the_file_until_the_next_save[closing]`
- G105 · `test_safety_net_state.py::test_names_that_share_one_file[template-50 characters]`
- G105 · `test_safety_net_state.py::test_names_that_share_one_file[template-a sign]`
- G106 · `test_safety_net_state.py::test_names_that_share_one_file[saved list-50 characters]`
- G106 · `test_safety_net_state.py::test_names_that_share_one_file[saved list-a sign]`
- G110 · `test_safety_net_golden_emails.py::test_inline_picture[refused]`

## accepted

- G11 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G11 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G11 · `test_safety_net_matching.py::test_code_anywhere_in_the_name_ignoring_capitals`
- G20 · `test_safety_net_state.py::test_restore_ticks_by_row_number`

## not decided

- G8 · `test_safety_net_send_flow.py::test_online_line_is_never_brought_up_to_date`
- G9 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G9 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G12 · `test_safety_net_contracts.py::test_c7_attachments_are_exactly_these[and]`
- G12 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G12 · `test_safety_net_matching.py::test_and_with_one_code_empty_uses_the_other_alone[first empty]`
- G12 · `test_safety_net_matching.py::test_and_with_one_code_empty_uses_the_other_alone[second empty]`
- G12 · `test_safety_net_matching.py::test_answers_given_during_a_rescan_are_kept[two codes with AND]`
- G14 · `test_safety_net_matching.py::test_a_look_during_a_rescan_takes_the_file_away[preview]`
- G14 · `test_safety_net_matching.py::test_a_look_during_a_rescan_takes_the_file_away[test matching]`
- G14 · `test_safety_net_matching.py::test_answers_given_during_a_rescan_are_kept[one code]`
- G14 · `test_safety_net_matching.py::test_answers_given_during_a_rescan_are_kept[two codes with AND]`
- G14 · `test_safety_net_matching.py::test_emails_stay_without_files_after_the_folder_has_been_read`
- G15 · `test_safety_net_matching.py::test_statistics_count_each_code_alone`
- G16 · `test_safety_net_matching.py::test_folder_that_disappears_reads_as_empty`
- G17 · `test_safety_net_matching.py::test_subfolder_tick_counts_only_after_rescan`
- G17 · `test_safety_net_state.py::test_subfolder_tick_without_a_rescan_counts_after_the_next_load[profile]`
- G17 · `test_safety_net_state.py::test_subfolder_tick_without_a_rescan_counts_after_the_next_load[session]`
- G21 · `test_safety_net_state.py::test_restore_question_always_says_custom_and_zero`
- G24 · `test_breakit_0_1_client_mail.py::test_resume_uses_the_other_windows_progress_on_its_own_list` · 1.2 may cure it first
- G24 · `test_safety_net_state.py::test_two_windows_on_one_data_folder_share_everything`
- G25 · `test_safety_net_excel_reading.py::test_wrong_used_range_note_drops_rows`
- G27 · `test_safety_net_excel_reading.py::test_formula[never calculated]`
- G28 · `test_safety_net_excel_reading.py::test_columns_are_guessed_by_these_words[cc first]`
- G28 · `test_safety_net_excel_reading.py::test_columns_are_guessed_by_these_words[no address]`
- G28 · `test_safety_net_excel_reading.py::test_columns_are_guessed_by_these_words[paid]`
- G29 · `test_safety_net_excel_reading.py::test_failed_load_empties_the_reader_but_not_the_tab`
- G33 · `test_safety_net_golden_emails.py::test_golden_emails[and]`
- G33 · `test_safety_net_golden_emails.py::test_golden_emails[or]`
- G41 · `test_safety_net_matching.py::test_file_for_everyone_that_is_gone_still_counts`
- G41 · `test_safety_net_send_flow.py::test_notice_for_everyone_hides_missing_client_files`
- G41 · `test_safety_net_state.py::test_client_folder_gone_at_restore_is_not_mentioned`
- G50 · `test_safety_net_matching.py::test_profile_after_an_earlier_folder_leaves_clients_without_files[after three files]`
- G50 · `test_safety_net_matching.py::test_profile_after_an_earlier_folder_leaves_clients_without_files[before the first file]`
- G55 · `test_safety_net_state.py::test_search_text_decides_who_is_ticked_after_a_reload[another list]`
- G60 · `test_safety_net_matching.py::test_file_dropped_on_test_matching_goes_to_nobody`
- G60 · `test_safety_net_matching.py::test_remove_on_test_matching_changes_nothing`
- G62 · `test_breakit_0_1_client_mail.py::test_hiding_html_after_load_profile_sends_the_previous_clients_letter`
- G63 · `test_safety_net_matching.py::test_folder_chosen_during_a_read_is_never_read`
- G63 · `test_safety_net_matching.py::test_folder_of_a_profile_during_a_read_is_never_read`
- G63 · `test_safety_net_matching.py::test_same_folder_chosen_again_during_a_read_loses_its_first_files`
- G64 · `test_safety_net_matching.py::test_new_session_during_a_folder_read_keeps_its_files`
- G66 · `test_safety_net_excel_reading.py::test_list_asked_for_during_a_load_is_dropped`
- G66 · `test_safety_net_excel_reading.py::test_profile_loaded_during_a_load_mixes_two_campaigns`
- G82 · `test_breakit_0_1_client_mail.py::test_negative_row_in_a_damaged_session_sends_the_last_clients_email_twice`
- G82 · `test_safety_net_state.py::test_shorter_list_at_restore_keeps_ticks_nobody_can_see`
- G83 · `test_safety_net_state.py::test_session_with_nobody_ticked_comes_back_with_everybody`
- G86 · `test_safety_net_matching.py::test_every_kind_of_file_is_taken[lock file]`
- G90 · `test_safety_net_state.py::test_client_folder_gone_at_restore_is_not_mentioned`
- G90 · `test_safety_net_state.py::test_one_of_two_files_for_everyone_is_gone[session]`
- G91 · `test_safety_net_state.py::test_save_writes_over_the_chosen_template`
- G96 · `test_safety_net_state.py::test_text_file_is_imported[UTF-8 with BOM]`
- G97 · `test_safety_net_matching.py::test_closed_folder_keeps_the_old_files[browse]`
- G97 · `test_safety_net_matching.py::test_folder_that_cannot_be_opened_keeps_the_old_files`
- G98 · `test_safety_net_excel_reading.py::test_new_session_during_a_load_brings_the_list_back`
- G102 · `test_safety_net_matching.py::test_client_folder_with_a_long_path[241 characters]`
- G109 · `test_safety_net_contracts.py::test_save_cut_off_half_way_destroys_the_earlier_file[profile]`
- G109 · `test_safety_net_contracts.py::test_save_cut_off_half_way_destroys_the_earlier_file[template]`
- G109 · `test_safety_net_contracts.py::test_save_cut_off_half_way_destroys_the_earlier_file[theme]`
- G115 · `test_safety_net_state.py::test_empty_app_is_offered_for_restore`
- G118 · `test_safety_net_matching.py::test_without_a_code_column_nobody_gets_a_client_file`
- G130 · `test_safety_net_excel_reading.py::test_file_that_cannot_be_loaded[damaged]`
- G130 · `test_safety_net_state.py::test_profile_without_its_workbook_keeps_the_old_list[cannot be opened]`
- G130 · `test_safety_net_state.py::test_workbook_gone_at_restore_drops_columns_and_ticks[cannot be opened]`
- G144 · `test_safety_net_excel_reading.py::test_codes_shown_with_zeros_lose_them`
- G144 · `test_safety_net_matching.py::test_code_shown_with_zeros_brings_other_clients_files`
- G147 · `test_safety_net_excel_reading.py::test_error_cell_is_taken_as_text`
- G148 · `test_safety_net_excel_reading.py::test_merged_cells_count_only_for_their_first_row`
- G149 · `test_safety_net_excel_reading.py::test_rows_and_columns_hidden_in_excel_are_loaded[column]`
- G152 · `test_safety_net_excel_reading.py::test_change_saved_in_excel_counts_only_after_refresh`
- G154 · `test_safety_net_matching.py::test_every_kind_of_file_is_taken[copy]`
- G154 · `test_safety_net_matching.py::test_every_kind_of_file_is_taken[old version in a subfolder]`
- G155 · `test_safety_net_matching.py::test_every_kind_of_file_is_taken[empty file]`
- G159 · `test_safety_net_excel_reading.py::test_row_with_only_a_space_counts_as_a_client`
- G161 · `test_safety_net_state.py::test_save_session_is_no_separate_copy[new session]`
- G161 · `test_safety_net_state.py::test_save_session_is_no_separate_copy[next save]`
- G162 · `test_safety_net_matching.py::test_file_for_everyone_that_is_gone_still_counts`
- G164 · `test_safety_net_state.py::test_profile_for_the_list_on_screen_ticks_everyone`
- G177 · `test_safety_net_matching.py::test_file_in_both_halves_is_attached_twice`
- G178 · `test_safety_net_matching.py::test_every_kind_of_file_is_taken[shortcut]`
- G179 · `test_safety_net_matching.py::test_two_codes_in_one_cell_find_nothing[semicolon]`
- G179 · `test_safety_net_matching.py::test_two_codes_in_one_cell_find_nothing[slash]`
- G181 · `test_breakit_0_1_client_mail.py::test_refresh_preview_keeps_the_old_clients_after_a_profile_load` · 1.1 may cure it first
- G202 · `test_safety_net_state.py::test_profile_that_breaks_off_leaves_half_of_itself`
- G203 · `test_safety_net_excel_reading.py::test_validate_emails_names_the_wrong_excel_row`
- G207 · `test_safety_net_matching.py::test_list_after_a_folder_without_files_is_not_counted[another list]`
- G207 · `test_safety_net_matching.py::test_list_after_a_folder_without_files_is_not_counted[no list]`
- G209 · `test_safety_net_state.py::test_save_without_outlook_forgets_the_mailbox` · matters once Change 8 is built
