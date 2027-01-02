"""
FILE: tests/test_regressions_1_1.py

PURPOSE: One check for each flaw that was found in the finished code of sub-phase 1.1 and repaired there. Each was written
         first and seen red on the code as it was.

CONTAINS:
- test_tab_keys_do_nothing_while_the_window_waits_to_close — Ctrl+1 to Ctrl+6, Ctrl+Tab and Ctrl+Shift+Tab
- test_line_under_the_folder_says_that_it_is_being_read    — a folder chosen right after New Session
- test_capitals_of_a_sheet_name_make_no_other_list         — Refresh after the sheet was renamed from Clients to CLIENTS
- test_progress_file_that_cannot_be_read_is_said_plainly   — Resume while another program holds the file
- test_nothing_starts_beside_what_began_meanwhile          — something goes out while the question of Start stands open

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the pretend Outlook, the titles of the boxes
- data/checkpoint.py → one of its reads is refused

USED BY:
- pytest

CHANGE LOG:
| Date       | Change  | Why                                                                                       |
|------------|---------|-------------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Three flaws that the coder's helpers saw while they planted faults (step .3b)             |
| 02-01-2027 | Changed | Step .6: what the repairs after Codex's break-it checks brought, and no check of its held |
"""

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants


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
