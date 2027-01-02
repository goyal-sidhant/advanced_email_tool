"""
FILE: tests/test_regressions_1_1.py

PURPOSE: The coder's own checks: one for each flaw that was found in the finished code of sub-phase 1.1 and repaired there,
         written first and seen red on the code as it was; and a few that say so themselves, which guard what was right
         already and what no check held.

CONTAINS:
- test_tab_keys_do_nothing_while_the_window_waits_to_close — Ctrl+1 to Ctrl+6, Ctrl+Tab and Ctrl+Shift+Tab
- test_line_under_the_folder_says_that_it_is_being_read    — a folder chosen right after New Session
- test_capitals_of_a_sheet_name_make_no_other_list         — Refresh after the sheet was renamed from Clients to CLIENTS
- test_progress_file_that_cannot_be_read_is_said_plainly   — Resume while another program holds the file
- test_nothing_starts_beside_what_began_meanwhile          — something goes out while the question of Start stands open
From Codex's review (`Phase 1.1 Codex code review.md`), by its numbers:
- 1: test_answer_during_the_last_log_line_is_not_cut_off   — Outlook answers in the very last moment of a forced end
- 2: test_new_session_while_a_workbook_is_read_harms_nothing
- 3: test_lock_at_any_read_of_the_progress_file_is_said_plainly
- 4: test_no_to_the_second_question_keeps_the_app_open     — although somebody has asked to close once more meanwhile
- 5: test_each_click_saves_its_own_session
- 6: test_folder_counts_as_being_read_until_its_files_are_taken_over
- 7: test_stopped_preview_run_names_the_button_it_was_begun_with (`start` was right from the beginning)
From the independent checker of step .7:
- test_another_run_in_the_place_of_the_one_asked_about     — with the same clients waiting
From the coder's own sweep (small changes in every line of 1.1 that no check noticed), and from a walk through the sitting:
- test_worksheet_box_still_works_after_a_no                (guards what was right already)
- test_closing_waits_for_a_reading_that_is_only_ending     (the same)
- test_time_left_counts_the_pauses_to_come
- test_each_run_counts_and_names_for_itself                (guards what was right already)
- test_second_resume_after_a_restart_loses_no_failed_client (the same)

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the pretend Outlook, the titles of the boxes
- data/checkpoint.py → some of its reads are refused

USED BY:
- pytest

CHANGE LOG:
| Date       | Change  | Why                                                                                       |
|------------|---------|-------------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Three flaws that the coder's helpers saw while they planted faults (step .3b)             |
| 02-01-2027 | Changed | Step .6: what the repairs after Codex's break-it checks brought, and no check of its held |
| 02-01-2027 | Changed | Step .7: the findings of Codex's review, those of the coder's own sweep, and two small    |
|            |         | points of the independent checker                                                         |
"""

# Group 1: Python standard library
import json
import threading

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants
from support.hold import wait_until

CANNOT_BE_READ = "The saved progress of this run could not be read just now. Please try again in a moment."
LET_THE_THREAD_END_MILLISECONDS = 5000


@pytest.mark.parametrize(
    "key, modifiers",
    [
        pytest.param(Qt.Key_2, Qt.ControlModifier, id="Ctrl+2"),
        pytest.param(Qt.Key_Tab, Qt.ControlModifier, id="Ctrl+Tab"),
        pytest.param(Qt.Key_Backtab, Qt.ControlModifier | Qt.ShiftModifier, id="Ctrl+Shift+Tab"),
    ],
)
def test_tab_keys_do_nothing_while_the_window_waits_to_close(key, modifiers, app, outlook, dialogs):
    """
    Plan of 1.1, 8.8: while the window waits to close its tabs and menus are grey, and the line at the bottom says what it
    waits for. The keys that change the tab still did, and put the hint of the new tab in the place of that line.
    """
    window = app.window
    app.ready_to_send()
    window.show()  # Qt hands such keys only to a window that is shown and in front
    window.activateWindow()
    QApplication.processEvents()
    QTest.keyClick(window, key, modifiers)
    assert window.tab_widget.currentIndex() != 5, "the key does nothing at all in this check"

    app.open_send_tab()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    assert not window.close()
    QTest.keyClick(window, key, modifiers)

    assert window.tab_widget.currentIndex() == 5
    assert app.bottom_line() == "Finishing the email being sent, then the app closes…"
    hold.release()
    assert app.wait_until_closed() == []


def test_line_under_the_folder_says_that_it_is_being_read(app, office):
    """
    Plan of 1.1, 8.4: a folder chosen after New Session, while the folder before is still coming to its end, is read right
    after it. Meanwhile the tab said `No folder selected`, and no bar moved, although a click on Start had to wait.
    """
    tab = app.window.tab_attachments
    reading = app.hold_next_scan(after_files=3)
    app.browse_folder(office.flow_folder)
    app.new_session()
    app.browse_folder(office.other_folder)

    assert tab.is_reading_folder()
    assert (tab.scan_status_label.text(), tab.progress_bar.isHidden(), tab.scan_btn.isEnabled()) == ("Scanning...", False, False)

    reading.release()
    app.wait_for_reads()
    assert tab.scan_status_label.text().startswith("Found 5 files")
    assert tab.progress_bar.isHidden()


def test_capitals_of_a_sheet_name_make_no_other_list(app, office, outlook, dialogs):
    """
    Plan of 1.1, P50 and Q34: a Refresh of the same sheet keeps everything. The app finds a sheet whatever its capitals, but
    took it for another list when only these had changed: Retry Failed went, and nobody had been asked.
    """

    def write_it_in_capitals(workbook):
        """What a person does in Excel. openpyxl would make CLIENTS1 of it in one step."""
        workbook.worksheets[0].title = "for a moment"
        workbook.worksheets[0].title = name_before.upper()

    app.ready_to_send()
    name_before = app.window.tab_excel.sheet_combo.currentText()
    assert name_before != name_before.upper()
    app.run_with_failures()
    boxes_before = len(dialogs.shown)

    office.edit_workbook(office.flow_list, write_it_in_capitals)
    app.refresh_list()
    app.open_send_tab()

    assert dialogs.shown[boxes_before:] == []
    assert app.send_tab.get_failed_clients() == ["bharat@example.com", "eshan@example.com"]
    outlook.accept_everything()
    app.click_retry()
    app.wait_run_end()
    assert sorted(outlook.sent_to()) == sorted(set(outlook.sent_to()))
    assert len(outlook.sent_to()) == 8


def test_progress_file_that_cannot_be_read_is_said_plainly(app, outlook, dialogs, monkeypatch):
    """
    Plan of 1.1, 7.2 and 8.6 (Codex's second finding): another program holds the progress file when Resume is clicked. The box
    says so, and nobody can take it for "there is nothing to resume". A moment later the same click works.
    """
    from data import checkpoint

    app.ready_to_send()
    app.run_cancelled_after(2)

    def refuse(path, *arguments, **named):
        """In the place of Python's open(): Windows refuses to read the file."""
        raise PermissionError(13, "The process cannot access the file because it is being used by another process", path)

    with monkeypatch.context() as patch:
        patch.setattr(checkpoint, "open", refuse, raising=False)
        dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
        app.click_resume(answer=None)
    assert dialogs.shown[-1].text == "The saved progress of this run could not be read just now. Please try again in a moment."
    assert len(outlook.sent_to()) == 2

    app.click_resume()
    app.wait_run_end()
    assert len(outlook.sent_to()) == len(set(outlook.sent_to())) == 8


def test_nothing_starts_beside_what_began_meanwhile(app, outlook, dialogs):
    """
    C30, plan of 1.1, 8.6 (a remark of Codex): one thing at a time also holds when something has begun to go out while the
    question of Start stood open. A person cannot bring that about, for the question blocks the window; this is the second lock.
    """
    app.ready_to_send()
    held = outlook.hold_send(1)

    def begin_a_test_email():
        """The click on Send Test Email First arrives while the question of Start is there."""
        dialogs.answer(constants.TITLE_SEND_TEST_EMAIL, "yes")
        app.send_tab._send_test_email()

    dialogs.answer(constants.TITLE_CONFIRM_SEND, "yes", meanwhile=begin_a_test_email)
    app.click_start(answer=None)
    held.wait_until_reached()
    assert app.worker is None
    assert app.run_record() is None

    held.release()
    app.wait_test_email_end()
    assert outlook.sent_to() == [constants.OFFICE_MAILBOX[1]]


# =============================================================================
# CODEX'S REVIEW (STEP .6), BY ITS NUMBERS
# =============================================================================
def test_answer_during_the_last_log_line_is_not_cut_off(app, office, outlook, dialogs, monkeypatch):
    """
    Review 1 (Q32, P51, P67): Outlook answers while the app, about to end at once, still writes its last line into the log.
    That email is noted all the same, and Resume does not send it again.
    """
    app.ready_to_send()
    third = outlook.hold_send(3)
    app.click_start()
    third.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    assert not app.window.close()
    noting = app.hold_next_save()
    genuine = app.window.logger.warning

    def slow_line(message, *arguments, **named):
        """A slow disk: Outlook is quicker than this one line."""
        if "Outlook was still busy" in message and not noting.reached:
            third.release()
            noting.wait_until_reached()
        genuine(message, *arguments, **named)

    monkeypatch.setattr(app.window.logger, "warning", slow_line)
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    app.fire_close_wait()
    assert not app.ended_at_once, "the program has ended while an email that went was being noted down"

    noting.release()
    app.wait_until_closed()
    app = app.restart("yes")
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients]


@pytest.mark.parametrize("when", ["its rows are being read", "its reading has just ended"])
def test_new_session_while_a_workbook_is_read_harms_nothing(when, app, office, outlook, dialogs, monkeypatch):
    """
    Review 2 (8.7): New Session closes the workbook that is being read, or whose result still waits in the window's queue.
    That result has no sheet any more, and the window broke on it. It counts for nothing now, and the app goes on working.
    (Whether a list that is asked for before New Session should come back at all is G98, which nobody has decided yet.)
    """
    tab = app.window.tab_excel
    if when == "its reading has just ended":
        app.browse_list(office.flow_list, wait=False)
        assert tab._load_worker.wait(LET_THE_THREAD_END_MILLISECONDS)
        app.new_session()
    else:
        genuine, has_read, may_go_on = tab.excel_handler._read_data, threading.Event(), threading.Event()

        def read_slowly(*arguments, **named):
            """A large workbook: its rows are there, and its reading has not ended yet."""
            genuine(*arguments, **named)
            has_read.set()
            assert may_go_on.wait(constants.WAIT_SECONDS)

        with monkeypatch.context() as patch:
            patch.setattr(tab.excel_handler, "_read_data", read_slowly)
            app.browse_list(office.flow_list, wait=False)
            assert has_read.wait(constants.WAIT_SECONDS)
            dialogs.answer(constants.TITLE_NEW_SESSION_QUESTION, "yes")
            app.window._new_session()  # not by the driver, which would wait for the reading to end first
            may_go_on.set()
            assert tab._load_worker.wait(LET_THE_THREAD_END_MILLISECONDS)
    app.wait_for_reads()

    assert dialogs.titles()[1:] == [constants.TITLE_NEW_SESSION_QUESTION]  # the first one is the file window
    assert (tab.file_label.text(), tab.get_file_path(), tab.get_data()) == ("No file selected", None, [])
    assert not tab.is_reading_list()
    assert tab.browse_btn.isEnabled()
    app.ready_to_send()
    app.click_start()
    app.wait_run_end()
    assert len(outlook.sent_to()) == 8


@pytest.mark.parametrize("refused", [(1,), (2,), (3,), (4,), (1, 3), (3, 5), (4, 6)], ids=str)
def test_lock_at_any_read_of_the_progress_file_is_said_plainly(refused, app, office, outlook, dialogs, monkeypatch):
    """
    Review 3 (7.2, 8.6): one click on Resume reads the progress file four times, twice before its question and twice after
    the Yes. Whichever read another program spoils, the box gives the true reason and nothing is sent; the next click works.
    (Two numbers: the file is free for a moment in between. Then the box said that there was nothing to resume.)
    """
    from data import checkpoint

    app.ready_to_send()
    app.run_cancelled_after(2)
    reads = []

    def refuse_one(path, *arguments, **named):
        """In the place of Python's open(): these reads of the progress file are refused."""
        reads.append(path)
        if len(reads) in refused:
            raise PermissionError(13, "The process cannot access the file because it is being used by another process", path)
        return open(path, *arguments, **named)

    with monkeypatch.context() as patch:
        patch.setattr(checkpoint, "open", refuse_one, raising=False)
        dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
        app.click_resume(answer=None if refused[0] <= 2 else "yes")
    assert (dialogs.shown[-1].title, dialogs.shown[-1].text) == (constants.TITLE_RESUME_FAILED, CANNOT_BE_READ)
    assert len(outlook.sent_to()) == 2
    assert not app.send_tab.checkpoint_manager.is_active

    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients]


def test_lock_after_the_yes_forgets_no_failed_client(app, outlook, dialogs, monkeypatch):
    """
    Review 3 and P62: after a restart only the record knows whose email had failed. A Resume that breaks off after its Yes,
    because the file is held by another program, must not use up that one look: Bharat stays behind Retry.
    """
    from data import checkpoint

    app.ready_to_send()
    outlook.refuse("bharat@example.com", times=1)
    app.run_cancelled_after(2)
    app = app.restart("yes")
    app.open_send_tab()
    reads = []

    def refuse_the_fourth(path, *arguments, **named):
        """In the place of Python's open(): the last of the four reads is refused."""
        reads.append(path)
        if len(reads) == 4:
            raise PermissionError(13, "The process cannot access the file because it is being used by another process", path)
        return open(path, *arguments, **named)

    with monkeypatch.context() as patch:
        patch.setattr(checkpoint, "open", refuse_the_fourth, raising=False)
        dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
        app.click_resume()
    app.click_resume()
    app.wait_run_end()
    assert app.buttons()["retry"]["text"] == "↻ Retry 1 Failed" and app.buttons()["retry"]["shown"]
    assert app.send_tab.get_failed_clients() == ["bharat@example.com"]


def test_no_to_the_second_question_keeps_the_app_open(app, outlook, dialogs):
    """
    Review 4 (8.8): Outlook answers while the second question about closing stands open, the box at the end of the run comes
    on top of it, and somebody asks to close once more. That does nothing, and the No that follows counts.
    """
    app.ready_to_send()
    app.tick([0])
    held = outlook.hold_send(1)
    app.click_start()
    held.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    assert not app.window.close()
    has_closed = []

    def the_run_ends():
        """Outlook is done after all."""
        dialogs.answer(constants.TITLE_COMPLETE, "ok", meanwhile=lambda: has_closed.append(app.window.close()))
        held.release()
        wait_until(lambda: has_closed, "the box at the end of the run")

    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "no", meanwhile=the_run_ends)
    app.fire_close_wait()

    assert has_closed == [False]
    assert not app.has_closed
    assert outlook.sent_to() == ["asha@example.com"]
    assert app.window.centralWidget().isEnabled() and app.window.menuBar().isEnabled()


def test_each_click_saves_its_own_session(app, outlook, dialogs):
    """
    Review 5 (C33, P66): another click arrives while the question of Start stands open, with another letter on the screen.
    What is saved for the run is the letter of its own click. (A person cannot bring that about: the question blocks the
    window.)
    """
    app.ready_to_send()

    def another_letter_and_another_click():
        """The letter changes, and Send Test Email First is clicked and answered with No."""
        app.window.tab_compose.subject_input.setText("Next quarter for {Client Name}")
        dialogs.answer(constants.TITLE_SEND_TEST_EMAIL, "no")
        app.send_tab._send_test_email()

    dialogs.answer(constants.TITLE_CONFIRM_SEND, "yes", meanwhile=another_letter_and_another_click)
    pause = app.park_at_pause(1)
    app.click_start(answer=None)
    pause.wait_until_reached()
    assert app.session()["subject_template"] == "GST return for {Client Name}"
    pause.release()
    app.wait_run_end()
    assert outlook.items[-1].subject == "GST return for Harsha Pharma"


def test_folder_counts_as_being_read_until_its_files_are_taken_over(app, office, monkeypatch):
    """
    Review 6 (8.4): is_reading_folder() says yes until the files of the new folder count. It said no a moment before, so a click
    in that moment would have gone out without the clients' files.
    """
    tab = app.window.tab_attachments
    matcher, seen = tab.get_attachment_matcher(), []
    genuine = matcher.take_over

    def look_and_take_over(reading):
        """What a click in this very moment would be told."""
        seen.append(tab.is_reading_folder())
        return genuine(reading)

    monkeypatch.setattr(matcher, "take_over", look_and_take_over)
    app.browse_folder(office.other_folder)
    assert seen == [True]
    assert not tab.is_reading_folder()


@pytest.mark.parametrize("button, its_name", [("start", "Start Sending"), ("resume", "Resume Previous"), ("retry", "Retry")])
def test_stopped_preview_run_names_the_button_it_was_begun_with(button, its_name, app, outlook, dialogs):
    """
    Review 7 (7.1 no. 17; C16): three emails in a row could not be opened. Whoever had clicked Resume Previous was told to
    click Start Sending again, and that opens everybody's email, also of those who have theirs already.
    """
    app.ready_to_send()
    if button == "resume":
        app.run_cancelled_after(2)
    elif button == "retry":
        app.run_with_failures([1, 3, 5])
    for address in ("chandra@example.com", "deepak@example.com", "eshan@example.com") if button == "resume" else (
        ("bharat@example.com", "deepak@example.com", "farida@example.com") if button == "retry"
        else ("asha@example.com", "bharat@example.com", "chandra@example.com")
    ):
        outlook.refuse(address)
    app.set_preview_mode(True)
    {"start": app.click_start, "resume": app.click_resume, "retry": app.click_retry}[button]()
    box = app.wait_run_end(constants.TITLE_PREVIEW_STOPPED)
    assert box.text == (
        "Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. Nothing was sent.\n\n"
        f"Please check Outlook, then click {its_name} again."
    )


def test_another_run_in_the_place_of_the_one_asked_about(app, office, outlook, dialogs):
    """
    P68 (the independent checker): while the question of Resume stands open, another PC puts a run of its own in the place of
    the one it speaks of, with the same clients waiting. Nothing is sent into that record; the next click asks anew.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    record = app.send_tab.checkpoint_manager.checkpoint_file

    def another_run_takes_its_place():
        """The other PC has saved."""
        other = json.loads(record.read_text(encoding="utf-8"))
        other["session_id"] = "20270102_000000"
        record.write_text(json.dumps(other), encoding="utf-8")

    dialogs.answer(constants.TITLE_CONFIRM_RESUME, "yes", meanwhile=another_run_takes_its_place)
    dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
    app.click_resume(answer=None)
    assert len(outlook.sent_to()) == 2

    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients]


# =============================================================================
# THE CODER'S OWN SWEEP
# =============================================================================
def test_worksheet_box_still_works_after_a_no(app, office, outlook, dialogs):
    """
    8.7, Q34: after a No to message 14 the Worksheet box names the sheet on the screen again, and it is not deaf: the same
    choice once more, answered with Yes, opens the other sheet. (No check noticed when the box stayed deaf.)
    """

    def add_a_sheet(workbook):
        """What a person does in Excel."""
        sheet = workbook.create_sheet("Second")
        for row in (("Client Code", "Client Name", "Email"), (301, "Kiran Oils", "kiran@example.org")):
            sheet.append(row)

    office.edit_workbook(office.flow_list, add_a_sheet)
    app.ready_to_send()
    app.run_with_failures()
    outlook.accept_everything()
    first_sheet = app.window.tab_excel.sheet_combo.currentText()

    app.choose_sheet("Second", answer="no")
    assert app.window.tab_excel.sheet_combo.currentText() == first_sheet
    app.choose_sheet("Second", answer="yes")
    assert [row["Client Name"] for row in app.window.tab_excel.get_data()] == ["Kiran Oils"]


@pytest.mark.parametrize("mode", ["real", "preview"])
def test_time_left_counts_the_pauses_to_come(mode, app):
    """
    Change 1 (l): with a pause of 10 seconds the line said "about 0s left" during the whole first pause, although seven
    pauses were still to come. (Older than 1.1; seen on a walk through the steps of the sitting.)
    """
    app.ready_to_send()
    app.set_preview_mode(mode == "preview")
    app.send_tab.interval_spin.setValue(10)
    pause = app.park_at_pause(1)
    app.click_start()
    pause.wait_until_reached()
    wait_until(lambda: "left" in app.status_text(), "the time left")
    words, seconds = app.status_text().rsplit(" ", 2)[0], int(app.status_text().split("about ")[1].split("s")[0])
    assert words == f"{'Opening' if mode == 'preview' else 'Sending'}: 1/8 — about"
    assert 70 <= seconds <= 84  # seven pauses, and a little for the emails themselves
    pause.release()
    app.wait_run_end(constants.TITLE_COMPLETE if mode == "real" else constants.TITLE_COMPLETE_IN_PREVIEW_MODE)


@pytest.mark.parametrize("what", ["workbook", "folder"])
def test_closing_waits_for_a_reading_that_is_only_ending(what, app, office):
    """
    P61: the thread of a reading has told its result and runs on for a moment when the window is closed. The window waits for
    it: Qt ends the whole program when a thread that still runs loses its object. (For a run there is a check already.)
    """
    app.hold_after_result(what).release_soon()
    if what == "workbook":
        app.browse_list(office.flow_list, wait=False)
        wait_until(lambda: app.window.tab_excel.get_data() != [], "the window to take the list in")
    else:
        app.browse_folder(office.flow_folder, wait=False)
        wait_until(lambda: not app.window.tab_attachments.is_reading_folder(), "the window to take the files in")
    assert app.window.close()
    assert app.wait_until_closed() == []


@pytest.mark.parametrize("end", ["stopped", "broken off"])
def test_each_run_counts_and_names_for_itself(end, app, outlook, monkeypatch):
    """
    7.2, 8.6: a run in Preview mode begun with Start, after a real run that was continued with Resume. Its box names its own
    button, and its numbers are its own. (No check noticed when either was left over from the run before.)
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.click_resume()
    app.wait_run_end()

    app.set_preview_mode(True)
    if end == "stopped":
        for address in ("asha@example.com", "bharat@example.com", "chandra@example.com"):
            outlook.refuse(address)
        app.click_start()
        box = app.wait_run_end(constants.TITLE_PREVIEW_STOPPED)
        assert box.text.endswith("Please check Outlook, then click Start Sending again.")
        return
    pause = app.park_at_pause(1)
    app.click_start()
    pause.wait_until_reached()

    def break_off(*arguments, **named):
        """The next email is never handed over."""
        raise RuntimeError("made-up error between two emails")

    monkeypatch.setattr(app.send_tab.outlook_sender, "send_email", break_off)
    pause.release()
    box = app.wait_run_end(constants.TITLE_SEND_ERROR)
    assert box.text.endswith("\n\n1 email was opened in Outlook. Nothing was sent.")


def test_second_resume_after_a_restart_loses_no_failed_client(app, outlook):
    """
    P62: after a restart the first Resume takes the clients whose email had failed from the record. From then on the tab knows
    them by itself: Bharat is not ticked any more at the second Resume of this run, and stays behind Retry all the same.
    """
    app.ready_to_send()
    outlook.refuse("bharat@example.com", times=1)
    app.run_cancelled_after(2)
    app = app.restart("yes")
    app.open_send_tab()

    pause = app.park_at_pause(1)
    app.click_resume()
    pause.wait_until_reached()
    app.click_cancel()
    pause.release()
    app.wait_run_end(box=None)
    app.tick([0, 2, 3, 4, 5, 6, 7])
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()

    assert app.send_tab.get_failed_clients() == ["bharat@example.com"]
    assert app.buttons()["retry"]["text"] == "↻ Retry 1 Failed" and app.buttons()["retry"]["shown"]
