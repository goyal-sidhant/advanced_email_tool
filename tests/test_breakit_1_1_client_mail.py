"""
FILE: tests/test_breakit_1_1_client_mail.py

PURPOSE: Check which client gets which email when two events fall close together in the same window.

CONTAINS:
- Closing during a late Outlook answer, and recovering a run after an interrupted read
- What Yes covers, what is saved for recovery and when a restored list can be used
- Failed clients, client documents, Preview and the words shown while work is still going on

DEPENDS ON:
- tests/conftest.py and tests/support/ → the fenced window, made-up office, dialogs and pretend Outlook
- data/checkpoint.py and utils/file_utils.py → one refused read and one slow save of the window position

USED BY:
- pytest, sub-phase 1.1, step .5

CHANGE LOG:
| Date       | Change  | Why                                                        |
|------------|---------|------------------------------------------------------------|
| 02-01-2027 | Created | Catch missing, repeated or unconfirmed mail and lost work |
"""

from pathlib import Path

from support import constants


def test_answer_during_window_save_is_not_cut_off(app, office, outlook, dialogs, monkeypatch):
    """
    Q32, P51 and plan 8.8 allow an immediate exit only while Outlook still has the email.
    If it answers during the last save of the window position, Resume must not send that email twice.
    """
    from utils import file_utils

    app.ready_to_send()
    third = outlook.hold_send(3)
    app.click_start()
    third.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    app.window.close()
    noting_answer = app.hold_next_save()
    save_preference = file_utils.save_preference

    def slow_preference_write(key, value):
        """Outlook returns during the disk write, after the person has already answered the second question."""
        if key == "window_geometry" and not noting_answer.reached:
            third.release()
            noting_answer.wait_until_reached()
        save_preference(key, value)

    with monkeypatch.context() as patch:
        patch.setattr(file_utils, "save_preference", slow_preference_write)
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
        app.fire_close_wait()

    forced = app.ended_at_once
    if forced:
        # The driver finishes the cut-off worker without allowing any later write from it.
        again = app.kill_and_restart("yes")
    else:
        noting_answer.release()
        app.wait_until_closed()
        again = app.restart("yes")
    saved = again.run_record()["sent"]
    again.open_send_tab()
    again.click_resume()
    again.wait_run_end()
    assert noting_answer.reached
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients], (forced, saved)
    assert not forced and saved == [0, 1, 2]


def test_one_refused_read_does_not_consume_the_first_resume(app, outlook, dialogs, data_folder, monkeypatch):
    """
    Plan 8.6 and P62 make Resume read-only until Yes and recover ticked failures on the first real Resume.
    A brief lock on a valid record must not cost Bharat his place behind Retry or his warning at New Session.
    """
    from data import checkpoint

    app.ready_to_send()
    outlook.refuse("bharat@example.com", times=1)
    app.run_cancelled_after(2)
    app = app.restart("yes")
    app.open_send_tab()
    manager = app.send_tab.checkpoint_manager
    record = manager.checkpoint_file
    assert record.is_relative_to(data_folder)
    before = record.read_bytes()
    refused = []

    def open_after_one_refusal(path, *args, **kwargs):
        """Only the first open of this record fails. The file stays intact throughout."""
        if Path(path) == record and not refused:
            refused.append(path)
            raise PermissionError("The progress file is in use")
        return open(path, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(checkpoint, "open", open_after_one_refusal, raising=False)
        dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
        app.click_resume(answer=None)
    first_box = dialogs.shown[-1]
    active_without_yes = manager.is_active
    assert refused and record.read_bytes() == before
    assert app.worker is None and outlook.sent_to() == ["asha@example.com"]

    # Stop again so that both groups are still in this run when we ask who would be left.
    pause = app.park_at_pause(1)
    app.click_resume()
    pause.wait_until_reached()
    app.click_cancel()
    pause.release()
    app.wait_run_end(box=None)
    app.new_session("no")
    assert outlook.sent_to() == ["asha@example.com", "chandra@example.com"]
    assert app.buttons()["retry"]["shown"] and "bharat@example.com" in dialogs.shown[-1].text, (
        first_box.text, active_without_yes, app.send_tab.get_failed_clients(), dialogs.shown[-1].text
    )
    assert not active_without_yes
    assert "Resuming with" not in first_box.text


def test_preview_resume_cannot_turn_into_an_unrecorded_send(app, office, outlook, dialogs):
    """
    C4, C16 and plan 8.6 cover the action confirmed at the click.
    A change to the Preview tick during Confirm Resume must never turn permission to open into permission to send.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    before = app.run_record()
    app.set_preview_mode(True)
    pause = app.park_at_pause(1)
    # Simulate a pending control change delivered in the dialog's event loop.
    dialogs.answer(
        constants.TITLE_CONFIRM_RESUME, "yes", meanwhile=lambda: app.send_tab.preview_check.setChecked(False)
    )
    app.click_resume(answer=None)
    pause.wait_until_reached()
    app.click_cancel()
    pause.release()
    app.wait_run_end(box=None)
    question = dialogs.shown[-1].text
    after_preview = app.run_record()
    already_sent = outlook.sent_to()
    opened = outlook.displayed_to()

    app.set_preview_mode(False)
    app.click_resume()
    app.wait_run_end()
    assert "Nothing is sent" in question
    assert after_preview == before
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients], (question, already_sent, opened)
    assert already_sent == ["asha@example.com", "bharat@example.com"]
    assert opened == ["chandra@example.com"]


def test_crash_restores_the_letter_confirmed_at_the_click(app, outlook, dialogs):
    """
    C31, C33 and plan 8.6 require the start save to match the emails frozen at the click.
    An edit delivered during confirmation must not give the rest of the run a different letter after a crash.
    """
    app.ready_to_send()
    app.tick([0, 1, 2])
    pause = app.park_at_pause(1)

    def pending_edit():
        """Simulate a queued text change while the question is open, without refreshing the Send tab."""
        app.window.tab_compose.subject_input.setText("Next quarter for {Client Name}")

    dialogs.answer(constants.TITLE_CONFIRM_SEND, "yes", meanwhile=pending_edit)
    app.click_start(answer=None)
    pause.wait_until_reached()
    saved_subject = app.session()["subject_template"]
    again = app.kill_and_restart("yes")
    again.open_send_tab()
    again.click_resume()
    again.wait_run_end()
    assert [(item.to, item.subject) for item in outlook.items if item.send_count] == [
        ("asha@example.com", "GST return for Asha Traders"),
        ("bharat@example.com", "GST return for Bharat Steels"),
        ("chandra@example.com", "GST return for Chandra Motors"),
    ], saved_subject
    assert saved_subject == "GST return for {Client Name}"


def test_preview_after_restart_does_not_choose_whose_failures_to_recover(app, office, outlook, dialogs):
    """
    P62, C16 and C7 recover ticked failures at the first real Resume, even after a Preview with different ticks.
    Of two clients sharing a mailbox only the one whose attachment failed should be retried, with that client's file.
    """
    shared = "accounts@example.com"
    pair = "tax@example.com; books@example.com"
    office.write_list(
        constants.FLOW_LIST, ["Client Code", "Client Name", "Email"],
        [(201, "Alpha", shared), (202, "Beta", shared), (203, "Gamma", pair), (204, "Delta", "d@example.com")],
    )
    app.ready_to_send()
    outlook.refuse_attachment("202_GSTR3B.pdf")
    app.run_cancelled_after(2)
    outlook.accept_everything()
    app = app.restart("yes")
    app.tick([2, 3])
    app.open_send_tab()
    app.set_preview_mode(True)
    app.click_resume()
    app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
    assert outlook.displayed_to() == [pair, "d@example.com"]

    app.tick_all()
    app.set_preview_mode(False)
    outlook.refuse(pair, times=1)
    app.click_resume()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    app.new_session("no")
    warning = f"2 clients of the last run have no email yet, because it failed:\n{shared}, {pair}\n"
    assert warning in dialogs.shown[-1].text
    app.click_retry()
    app.wait_run_end()
    assert [
        (item.to, item.subject, [file["name"] for file in item.attachments])
        for item in outlook.items if item.send_count
    ] == [
        (shared, "GST return for Alpha", ["Office_Notice.pdf", "201_GSTR3B.pdf"]),
        ("d@example.com", "GST return for Delta", ["Office_Notice.pdf", "204_GSTR3B.pdf"]),
        (shared, "GST return for Beta", ["Office_Notice.pdf", "202_GSTR3B.pdf"]),
        (pair, "GST return for Gamma", ["Office_Notice.pdf", "203_GSTR3B.pdf"]),
    ]


def test_abandoned_scan_error_cannot_release_retry_or_supply_its_files(app, office, outlook, dialogs, monkeypatch):
    """
    P52, C7 and C31 keep Retry waiting for the chosen folder even if the discarded reader reports an error.
    Identical filenames in the two folders must not hide an attachment from the wrong month.
    """
    app.ready_to_send()
    app.run_with_failures([1])
    outlook.accept_everything()
    name = "202_GSTR3B.pdf"
    new_folder = office.write_files("corrected", [name])
    matcher = app.window.tab_attachments.get_attachment_matcher()
    read_folder = matcher.read_folder
    attempted = []

    def read_with_late_error(directory, *args, **kwargs):
        """Only the worker already superseded by the new request breaks off."""
        attempted.append(Path(directory))
        result = read_folder(directory, *args, **kwargs)
        if Path(directory) == office.flow_folder:
            raise OSError("The earlier drive disconnected")
        return result

    monkeypatch.setattr(matcher, "read_folder", read_with_late_error)
    old = app.hold_next_scan(after_files=2)
    new = app.hold_next_scan()
    app.rescan(wait=False)
    old.wait_until_reached()
    app.browse_folder(new_folder, wait=False)
    old.release()
    new.wait_until_reached()
    app.open_send_tab()
    before = len(outlook.items)
    dialogs.answer(constants.TITLE_PLEASE_WAIT, "ok")
    app.click_retry(answer=None)
    new.release()
    app.wait_for_reads()
    assert attempted == [office.flow_folder, new_folder]
    assert dialogs.shown[-1].title == constants.TITLE_PLEASE_WAIT
    assert len(outlook.items) == before
    app.click_retry()
    app.wait_run_end()
    [retry] = outlook.items[before:]
    assert (retry.to, retry.send_count) == ("bharat@example.com", 1)
    assert [Path(file["path"]) for file in retry.attachments] == [office.notice_file, new_folder / name]


def test_worker_error_does_not_hide_a_failure_from_new_session(app, outlook, dialogs, monkeypatch):
    """
    P63 and Q34 require a warning even before the Send tab is reopened after a worker error.
    The failed client remains behind Retry even if unticked before the error.
    """
    app.ready_to_send()
    outlook.refuse("bharat@example.com", times=1)
    pause = app.park_at_pause(2)
    app.click_start()
    pause.wait_until_reached()
    app.tick([0, 2, 3, 4, 5, 6, 7])

    def worker_error(*args, **kwargs):
        """The worker breaks before handing the next email to Outlook."""
        raise RuntimeError("Worker interrupted")

    with monkeypatch.context() as patch:
        patch.setattr(app.send_tab.outlook_sender, "send_email", worker_error)
        pause.release()
        app.wait_run_end(constants.TITLE_SEND_ERROR)

    app.new_session("no")
    warning = "1 client of the last run has no email yet, because it failed:\nbharat@example.com\n"
    assert warning in dialogs.shown[-1].text
    app.open_send_tab()
    assert app.buttons()["resume"]["shown"] and app.buttons()["retry"]["shown"]
    app.tick_all()
    app.click_retry("no")
    assert dialogs.shown[-1].text.endswith("\n\nbharat@example.com")
    assert outlook.sent_to() == ["asha@example.com"]


def test_restore_waits_for_saved_ticks_before_reporting_ready(app, outlook):
    """
    C31 and plan 8.7 keep the list busy through restoration of the saved ticks.
    A listener told that rows have arrived must not see a ready list with every client ticked in the meantime.
    """
    app.ready_to_send()
    app.tick([1, 5])
    reading = app.hold_next_load()
    app = app.restart("yes")
    reading.wait_until_reached()
    app.open_send_tab()
    tab = app.window.tab_excel
    during = []

    def rows_arrived(columns, rows):
        """Observe the real signal after the recipients table has taken the rows, before restore returns."""
        during.append((tab.is_reading_list(), app.ticked(on_screen=True)))

    tab.data_loaded.connect(rows_arrived)
    reading.release()
    app.wait_for_reads()
    tab.data_loaded.disconnect(rows_arrived)
    assert app.ticked(on_screen=True) == [1, 5] and not tab.is_reading_list()
    app.click_start()
    app.wait_run_end()
    assert outlook.sent_to() == ["bharat@example.com", "farida@example.com"]
    assert during and all(busy or ticks == [1, 5] for busy, ticks in during), during


def test_two_changes_of_mind_after_cancel_do_not_cancel_twice(app, office, outlook, dialogs):
    """
    P65 and plan 8.8 require just one Cancel and a fresh timeout only after each new Yes to closing.
    Both warnings must name the entire To line, and Resume must reach just the next client.
    """
    pair = "tax@example.com; books@example.com"
    office.write_list(
        constants.FLOW_LIST, ["Client Code", "Client Name", "Email"],
        [(201, "Alpha", pair), (202, "Beta", "beta@example.com")],
    )
    app.ready_to_send()
    held = outlook.hold_send(1)
    app.click_start()
    held.wait_until_reached()
    app.click_cancel()
    after_no = []
    for _ in range(2):
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
        app.window.close()
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "no")
        app.fire_close_wait()
        after_no.append((pair in dialogs.shown[-1].text, app.close_wait_runs, app.window.centralWidget().isEnabled()))
    held.release()
    app.wait_run_end(box=None)
    assert after_no == [(True, False, True)] * 2
    assert sum("Cancelling" in line for line in app.progress_lines()) == 1
    assert outlook.sent_to() == [pair]
    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == [pair, "beta@example.com"]


def test_late_worker_error_is_not_an_outlook_hang(app, outlook, dialogs, monkeypatch):
    """
    P51 and plan 8.6–8.8 allow forced exit only while Outlook still has the email.
    A worker that has already returned an error must be allowed to tell the window, even if that signal is queued.
    """
    app.ready_to_send()
    app.set_preview_mode(True)
    sender = app.send_tab.outlook_sender
    display = sender.send_email

    def error_after_display(*args, **kwargs):
        """Outlook has returned from Display when the worker breaks off."""
        display(*args, **kwargs)
        raise RuntimeError("Worker interrupted after Display")

    monkeypatch.setattr(sender, "send_email", error_after_display)
    first = outlook.hold_send(1)
    app.click_start()
    first.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    app.window.close()
    worker = app.worker

    def answer_arrives():
        """Let the thread finish while the window is still handling the second Yes."""
        first.release()
        assert worker.wait(5000)

    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes", meanwhile=answer_arrives)
    app.fire_close_wait()
    if not app.ended_at_once:
        dialogs.answer(constants.TITLE_SEND_ERROR, "ok")
        app.wait_until_closed()
    assert outlook.displayed_to() == ["asha@example.com"] and outlook.sent_to() == []
    assert not app.ended_at_once, "The worker had finished and its error was still waiting for the window"
    assert dialogs.titles()[-1] == constants.TITLE_SEND_ERROR


def test_second_close_waits_for_the_last_box_too(app, outlook, dialogs):
    """
    Plan 8.8 says the second X does nothing and the window closes only after the end box is dismissed.
    This still holds when the last email has gone and the run is no longer marked busy.
    """
    app.ready_to_send()
    app.tick([0])
    held = outlook.hold_send(1)
    app.click_start()
    held.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    app.window.close()
    while_open = []

    def another_close_request():
        """Deliver a second window close request during the final box."""
        while_open.append((app.window.close(), app.has_closed))

    dialogs.answer(constants.TITLE_COMPLETE, "ok", meanwhile=another_close_request)
    held.release()
    assert app.wait_until_closed() == []
    assert outlook.sent_to() == ["asha@example.com"]
    assert while_open == [(False, False)]


def test_broken_preview_still_accounts_for_the_drafts(app, outlook, monkeypatch):
    """
    Plan 7.2, 8.5 and 8.6 require the end of Preview to say how many opened and that nothing was sent.
    A worker error after two drafts and a refusal must leave no progress bar still running.
    """
    app.ready_to_send()
    app.set_preview_mode(True)
    outlook.refuse("bharat@example.com", times=1)
    pause = app.park_at_pause(3)
    app.click_start()
    pause.wait_until_reached()

    def no_next_email(*args, **kwargs):
        """The next handover never starts."""
        raise RuntimeError("Worker stopped between clients")

    monkeypatch.setattr(app.send_tab.outlook_sender, "send_email", no_next_email)
    pause.release()
    box = app.wait_run_end(constants.TITLE_SEND_ERROR)
    assert outlook.displayed_to() == ["asha@example.com", "chandra@example.com"]
    assert outlook.sent_to() == [] and app.run_record() is None
    summaries = (app.status_text(), box.text, "\n".join(app.progress_lines()))
    progress = app.progress_summary(), app.send_tab.progress_log.progress_bar.isHidden()
    assert progress == ("Opened: 2/3", True), summaries
    for text in summaries:
        assert "2 emails were opened in Outlook" in text and "Nothing was sent." in text


def test_new_list_does_not_say_ready_while_a_test_is_in_hand(app, office, outlook):
    """Where the two status rules of plan 8.6 meet, the test email in hand should take precedence over Ready."""
    # SPEC-SILENT Clearing the previous list should not tell staff the app is ready while Outlook still has the test.
    app.ready_to_send()
    held = outlook.hold_send(1)
    app.click_test_email()
    held.wait_until_reached()
    app.window.tab_widget.setCurrentWidget(app.window.tab_excel)
    app.browse_list(office.other_list)
    app.open_send_tab()
    during = app.status_text()
    held.release()
    app.wait_test_email_end()
    assert outlook.sent_to() == [constants.OFFICE_MAILBOX[1]]
    assert app.status_text() == "Ready: 5 emails to send"
    assert during == "Sending test email..."


def test_late_scan_does_not_switch_controls_back_on(app):
    """After a scan under plan 8.4, the client-file controls should still follow the F12 switch."""
    # SPEC-SILENT A finished scan should not offer a report or another scan in a section the person has switched off.
    app.ready_to_send()
    tab = app.window.tab_attachments
    reading = app.hold_next_scan(after_files=2)
    app.rescan(wait=False)
    reading.wait_until_reached()
    app.switch_files(client_files=False)
    reading.release()
    app.wait_for_reads()
    off = (tab.scan_btn.isEnabled(), tab.report_btn.isEnabled())
    app.switch_files(client_files=True)
    assert tab.scan_btn.isEnabled() and tab.report_btn.isEnabled()
    assert off == (False, False)
