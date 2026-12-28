"""
FILE: tests/test_safety_net_state.py

PURPOSE: Writes down what version 1.8.0 keeps between two starts, and what it brings back: the session, profiles, saved
         lists, templates and preferences (T5; plan of 0.1, Section 10.10).

CONTAINS:
- what several checks need: the full set-up, what the emails say, a client put on top of the list
- the checks of Section 10.10, in its order: the session and its restore; New Session, Refresh and the search box; saved
  lists and templates; a text file and a picture in the letter; profiles; what the app remembers, and where it lies
- checks the plan does not name: sound behaviour beside these rows, and three faults met on the way

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `data_folder`
- tests/support/    → the driver of the window, the made-up office, the letter as plain text, the titles of the boxes
- the app itself    → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- app.restart("yes") closes the window normally, which saves the session, starts the app again on the same data folder,
  and answers `Restore Previous Session?` with Yes. app.set_up() is everything a person has set up, as it stands in the
  window.
- Where a check says that a choice comes back, the choice differs from what a new window has: otherwise the check could
  not fail.
- A marker pins_today says that the check writes down a known fault of today, and what closes it.

CHANGE LOG:
| Date       | Change  | Why                                        |
|------------|---------|--------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part D: the saved state, T5 |
| 28-12-2026 | Changed | A list saved twice is loaded (point 185)   |
"""

# Group 1: Python standard library
import importlib.util
import json
import shutil
from datetime import datetime, timedelta
from pathlib import Path

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QImage

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness
from support.fake_outlook import plain_text
from support.fence import fingerprint
from support.hold import wait_until

pins_today = pytest.mark.pins_today

RESTORE_QUESTION = constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION
OFFICE_ADDRESS, SECOND_ADDRESS = constants.OFFICE_MAILBOX[1], constants.SECOND_MAILBOX[1]
HEADINGS = ("Client Code", "Client Name", "Email")
ALL_EIGHT = list(range(8))
ALL_TEN = list(range(10))
FLOW_ADDRESSES = [
    "asha@example.com",
    "bharat@example.com",
    "chandra@example.com",
    "deepak@example.com",
    "eshan@example.com",
    "farida@example.com",
    "gopal@example.com",
    "harsha@example.com",
]
NOT_A_WORKBOOK = "this is no workbook"  # any other damage would give another message (plan, 9.4)
FILE_WINDOWS = ("open file", "open files", "folder", "save file")  # noted by the guard too, but no boxes (plan, 10.1)

# The columns of the full set-up: apart from To, a window chooses none of them by itself
FULL_COLUMNS = {
    "to": "Email",
    "cc": "CC",
    "bcc": "BCC",
    "identifier": "Return Type",
    "identifier2": "Client Code",
    "identifier_logic": "AND",
}
TICKED_IN_THE_FULL_SET_UP = [0, 2, 4, 5, 6, 7, 8, 9]  # everyone but rows 1 and 3
SWITCHES = ("files for everyone off", "client files off")


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
def full_set_up(app, office, off):
    """The golden campaign with everything chosen by hand, and one of the two switches for files taken off."""
    app.connect_outlook()
    app.load_list(office.golden_list, FULL_COLUMNS)
    app.compose(office.golden_subject, office.golden_body, office.golden_bcc)
    app.set_attachments([office.golden_notice], office.golden_folder, recursive=True)
    app.tick(TICKED_IN_THE_FULL_SET_UP)
    app.switch_files(everyone=off != "files for everyone off", client_files=off != "client files off")


def boxes(dialogs):
    """Every box so far, in order, without the windows in which a file or a folder is chosen."""
    return [box for box in dialogs.shown if box.kind not in FILE_WINDOWS]


def titles(dialogs):
    """The titles of these boxes."""
    return [box.title for box in boxes(dialogs)]


def said(dialogs):
    """The title and the text of these boxes."""
    return [(box.title, box.text) for box in boxes(dialogs)]


def texts_that_name(dialogs, *words):
    """The texts of the boxes in which one of these words stands, capitals ignored: none, where "no box says so"."""
    return [box.text for box in boxes(dialogs) if any(word.lower() in box.text.lower() for word in words)]


def what_the_emails_say(app):
    """Every email the Send tab holds, by the row of its client; its files by name, because the app sorts nothing."""
    return {
        email.row_index: {
            "to": email.to,
            "cc": email.cc,
            "bcc": email.bcc,
            "subject": email.subject,
            "letter": plain_text(email.body_html),
            "files": sorted(app.file_names(email.row_index)),
        }
        for email in app.emails()
    }


def put_a_client_on_top(office):
    """The office adds a client above all others in the flow list's workbook, and saves it."""

    def add_the_client(book):
        book.active.insert_rows(2)
        for column, value in enumerate((209, "Neel Garments", "neel@example.com"), start=1):
            book.active.cell(2, column, value)

    office.edit_workbook(office.flow_list, add_the_client)


def search_for(app, text, rows):
    """Types into the search box of the Recipients tab, and waits until the table shows exactly these rows."""
    recipients = app.window.tab_recipients.recipient_list
    recipients.search_input.setText(text)
    wait_until(lambda: rows_in_the_table(app) == rows, f"the search for `{text}`")


def rows_in_the_table(app):
    """The rows of the list that the Recipients tab shows now."""
    table = app.window.tab_recipients.recipient_list.table
    return [table.item(line, 0).data(Qt.UserRole) for line in range(table.rowCount())]


def save_template_as(app, dialogs, name):
    """A click on Save As… on the Compose tab, with this name typed into its box."""
    dialogs.answer(constants.TITLE_SAVE_TEMPLATE, name)
    app.window.tab_compose.save_as_btn.click()


def import_file(app, dialogs, file):
    """A click on Import File… on the Compose tab, with this file chosen in its window."""
    dialogs.answer_file(constants.TITLE_IMPORT_FILE, [file])
    app.window.tab_compose.import_btn.click()


def entries(box):
    """What a drop-down box offers."""
    return [box.itemText(place) for place in range(box.count())]


def names_in(folder):
    """The names of everything in a folder."""
    return sorted(path.name for path in folder.iterdir())


# =============================================================================
# THE SESSION, AND WHAT A RESTORE BRINGS BACK
# =============================================================================
@pins_today(gap="G23", closes_in="Change 11")
@pytest.mark.parametrize("off", SWITCHES)
def test_session_file_holds_exactly_this(off, app, office):
    """
    Pins today's behaviour — G23; change only through the Brief. Feature F20: these twelve keys and `_metadata` are all
    that Save Session keeps, so nothing says which sheet, row or column the list was read from.
    """
    import config

    full_set_up(app, office, off)
    before = datetime.now()
    app.save_session()
    after = datetime.now()

    assert app.bottom_line() == "Session saved"
    saved = app.session()
    metadata, letter = saved.pop("_metadata"), saved.pop("body_template")
    assert saved == {
        "excel_file_path": office.golden_list.as_posix(),
        "column_mapping": FULL_COLUMNS,
        "subject_template": office.golden_subject,
        "universal_bcc": "records@example.com",
        "static_attachments": [office.golden_notice.as_posix()],
        "attachment_folder": office.golden_folder.as_posix(),
        "attachment_recursive": True,
        "enable_static_attachments": off != "files for everyone off",
        "enable_dynamic_attachments": off != "client files off",
        "selected_recipients": TICKED_IN_THE_FULL_SET_UP,
        "selected_account": OFFICE_ADDRESS,
    }
    assert plain_text(letter) == plain_text(office.golden_body)
    assert set(metadata) == {"saved_at", "version"}
    assert metadata["version"] == config.APP_VERSION
    assert before <= datetime.fromisoformat(metadata["saved_at"]) <= after


@pytest.mark.parametrize("off", SWITCHES)
def test_restore_brings_back_the_whole_set_up(off, app, office, dialogs):
    """Feature F20, C12: after a restart with Yes everything that was set up is there, and the emails are the same."""
    full_set_up(app, office, off)
    app.open_send_tab()
    set_up, emails = app.set_up(), what_the_emails_say(app)
    assert list(emails) == TICKED_IN_THE_FULL_SET_UP

    app = app.restart("yes")
    app.open_send_tab()

    assert titles(dialogs) == [RESTORE_QUESTION]
    assert app.set_up() == set_up
    assert what_the_emails_say(app) == emails


@pins_today(gap="G21", closes_in="not decided")
def test_restore_question_always_says_custom_and_zero(app, dialogs):
    """
    Pins today's behaviour — G21; change only through the Brief. The question names no template and no ticked client,
    although a saved template was chosen and six clients were ticked.
    """
    import config

    app.ready_to_send()
    save_template_as(app, dialogs, "Monthly GST")
    assert app.window.tab_compose.template_combo.currentText() == "Monthly GST"
    app.tick(range(6))
    app.save_session()
    session_file = config.SESSIONS_DIR / config.SESSION_FILE
    saved = json.loads(session_file.read_text(encoding="utf-8"))
    saved["_metadata"]["saved_at"] = (datetime.now() - timedelta(hours=2, minutes=30)).isoformat()
    session_file.write_text(json.dumps(saved), encoding="utf-8")

    app.kill_and_restart("no")  # a normal close would write the time anew

    question = dialogs.shown[-1]
    assert question.title == RESTORE_QUESTION
    assert [line for line in question.text.splitlines() if ": " in line] == [
        "📁 File: clients_flow.xlsx",
        "📝 Template: Custom",
        "👥 Recipients: 0 selected",
        "🕐 Last saved: 2 hour(s) ago",
    ]


@pins_today(gap="G20", closes_in="accepted")
def test_restore_ticks_by_row_number(app, office, dialogs):
    """
    Pins today's behaviour — G20; change only through the Brief. Asha and Chandra were ticked; a client was added on top
    of the list; after the restore the new client and Bharat are ticked, and no box says so.
    """
    app.ready_to_send()
    app.tick([0, 2])
    put_a_client_on_top(office)

    app = app.restart("yes")
    app.open_send_tab()

    assert app.ticked() == [0, 2]
    assert [email.to for email in app.emails()] == [["neel@example.com"], ["bharat@example.com"]]
    assert titles(dialogs) == [RESTORE_QUESTION]


@pins_today(gap="G82", closes_in="not decided")
def test_shorter_list_at_restore_keeps_ticks_nobody_can_see(app, office, dialogs):
    """
    Pins today's behaviour — G82; change only through the Brief. A tick is kept for a row that the shorter list does not
    have any more: the tab counts it, no box shows it, and the next save keeps it.
    """
    app.ready_to_send()
    app.tick([0, 7])
    office.edit_workbook(office.flow_list, lambda book: book.active.delete_rows(6, 4))  # clients 205 to 208

    app = app.restart("yes")
    app.open_send_tab()
    app.save_session()

    assert titles(dialogs) == [RESTORE_QUESTION]
    assert app.window.tab_recipients.summary_label.text() == "2 of 4 recipients selected"
    assert rows_in_the_table(app) == [0, 1, 2, 3]
    assert app.ticked(on_screen=True) == [0]
    assert app.status_text() == "Ready: 1 emails to send"
    assert [email.to for email in app.emails()] == [["asha@example.com"]]
    assert app.session()["selected_recipients"] == [0, 7]


@pytest.mark.parametrize(
    "how",
    [
        pytest.param("session", marks=pins_today(gap="G7", closes_in="Change 8")),
        pytest.param("profile", marks=pins_today(gap="G7", closes_in="Change 4")),
    ],
)
def test_restore_forgets_the_mailbox(how, app, office, outlook, dialogs):
    """
    Pins today's behaviour — G7; change only through the Brief. The mailbox chosen in "Send from" stands in the saved
    file, but neither a restore nor a profile chooses it again: everything goes from the first one, and no box says so.
    """
    outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    if how == "session":
        app = app.restart("yes")
        saved_address = app.session()["selected_account"]  # at once: from 1.1 on a Start saves the session as well
        boxes_that_came = [RESTORE_QUESTION]
    else:
        profile = office.folder / "monthly.json"
        app.save_profile(profile)
        app.choose_mailbox(OFFICE_ADDRESS)
        app.load_profile(profile)
        saved_address = json.loads(profile.read_text(encoding="utf-8"))["send"]["selected_account"]
        boxes_that_came = [
            constants.TITLE_PROFILE_SAVED,
            constants.TITLE_LOAD_PROFILE_QUESTION,
            constants.TITLE_PROFILE_LOADED,
        ]
    assert saved_address == SECOND_ADDRESS

    app.open_send_tab()
    assert app.buttons()["mailbox"]["text"] == "office@example.com (Office)"
    app.click_start()
    assert app.wait_run_end().text == "Successfully sent 8 emails!"

    assert [item.account for item in outlook.items] == [OFFICE_ADDRESS] * 8
    assert outlook.sent_to() == FLOW_ADDRESSES
    assert titles(dialogs) == [*boxes_that_came, constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert texts_that_name(dialogs, "mailbox", "account", "@") == []


@pins_today(gap="G83", closes_in="not decided")
def test_session_with_nobody_ticked_comes_back_with_everybody(app):
    """
    Pins today's behaviour — G83; change only through the Brief. The session says that nobody was ticked; after the
    restore everybody is.
    """
    app.ready_to_send()
    app.tick([])

    app = app.restart("yes")

    assert app.session()["selected_recipients"] == []
    assert app.ticked() == ALL_EIGHT


@pins_today(gap="G93", closes_in="decided")
@pytest.mark.parametrize("next_save", ["closing", "automatic save"])
def test_answer_no_leaves_the_file_until_the_next_save(next_save, app, office):
    """
    Pins today's behaviour — G93; change only through the Brief. After No the saved session is still there; the next
    save, also that of the timer, writes the empty window over it.
    """
    empty_window = app.set_up()
    app.ready_to_send()

    app = app.restart("no")

    assert app.set_up() == empty_window
    of_the_campaign = {
        "excel_file_path": office.flow_list.as_posix(),
        "subject_template": office.flow_subject,
        "static_attachments": [office.notice_file.as_posix()],
        "attachment_folder": office.flow_folder.as_posix(),
        "selected_recipients": ALL_EIGHT,
    }
    saved = app.session()
    assert {part: saved[part] for part in of_the_campaign} == of_the_campaign

    if next_save == "closing":
        assert app.close_normally()
    else:
        app.fire_auto_save()

    saved = app.session()
    assert {part: saved[part] for part in of_the_campaign} == {
        "excel_file_path": "",
        "subject_template": "",
        "static_attachments": [],
        "attachment_folder": "",
        "selected_recipients": [],
    }


@pins_today(gap="G53", closes_in="Change 11")
@pytest.mark.parametrize(
    "why", ["gone", pytest.param("cannot be opened", marks=pins_today(gap="G130", closes_in="not decided"))]
)
def test_workbook_gone_at_restore_drops_columns_and_ticks(why, app, office, dialogs):
    """
    Pins today's behaviour — G53, G130; change only through the Brief. The workbook of the session cannot be read: the
    column choices and ticks are dropped without a word, and the next save writes the app's guess over them.
    """
    app.ready_to_send()
    chosen = constants.USUAL_COLUMNS | {"cc": "Client Name", "identifier2": "Client Name", "identifier_logic": "AND"}
    app.choose_columns(cc="Client Name", identifier2="Client Name", identifier_logic="AND")
    app.tick([0, 2])
    assert app.columns() == chosen
    saved_place = office.flow_list.as_posix()
    renamed = office.flow_list.rename(office.folder / "clients_flow_january.xlsx")
    if why == "gone":
        title, text = constants.TITLE_EXCEL_FILE_NOT_FOUND, (
            f"The Excel file from your last session was not found:\n{saved_place}\n\n"
            "Click Browse on the Excel tab to reselect it."
        )
    else:
        office.flow_list.write_text(NOT_A_WORKBOOK, encoding="utf-8")
        title, text = constants.TITLE_ERROR_LOADING_FILE, "Error loading file: File is not a zip file"
    dialogs.answer(title, "ok")

    app = app.restart("yes")

    assert titles(dialogs) == [RESTORE_QUESTION, title]
    assert dialogs.shown[-1].text == text
    assert app.bottom_line() == "Session restored"
    now, saved = app.set_up(), app.session()
    assert (saved["column_mapping"], saved["selected_recipients"]) == (chosen, [0, 2])
    assert (now["workbook"], now["rows"], now["ticked"]) == (None, [], [])
    assert (now["subject"], now["body_text"]) == (office.flow_subject, plain_text(office.flow_body))
    assert (now["everyone"], now["client_folder"]) == ([office.notice_file.as_posix()], office.flow_folder.as_posix())

    app.browse_list(renamed)

    assert app.columns() == constants.USUAL_COLUMNS
    assert app.ticked() == ALL_EIGHT
    assert titles(dialogs) == [RESTORE_QUESTION, title]
    app.fire_auto_save()
    saved = app.session()
    assert (saved["column_mapping"], saved["selected_recipients"]) == (constants.USUAL_COLUMNS, ALL_EIGHT)


@pins_today(gap="G90", closes_in="not decided")
@pins_today(gap="G41", closes_in="not decided")
def test_client_folder_gone_at_restore_is_not_mentioned(app, office, dialogs):
    """
    Pins today's behaviour — G90, G41; change only through the Brief. The client folder of the session is not there any
    more: nobody says so, every client gets the notice alone, and the next save forgets the folder.
    """
    app.ready_to_send()
    office.flow_folder.rename(office.folder / "flow_files_moved")

    app = app.restart("yes")
    app.open_send_tab()

    assert titles(dialogs) == [RESTORE_QUESTION]
    now = app.set_up()
    assert (now["rows"], now["everyone"]) == (office.flow_clients, [office.notice_file.as_posix()])
    assert now["client_folder"] == ""
    assert [app.file_names(row) for row in ALL_EIGHT] == [["Office_Notice.pdf"]] * 8
    assert app.before_sending()[2] == "✓ All have attachments"
    assert app.session()["attachment_folder"] == office.flow_folder.as_posix()
    app.fire_auto_save()
    assert app.session()["attachment_folder"] == ""


@pins_today(gap="G17", closes_in="not decided")
@pytest.mark.parametrize("how", ["session", "profile"])
def test_subfolder_tick_without_a_rescan_counts_after_the_next_load(how, app, office, dialogs):
    """
    Pins today's behaviour — G17; change only through the Brief. "Include subfolders" is ticked, but the folder is not
    read again: the tick counts only after the next restore or profile, and then a client gets one more file without a
    word.
    """
    app.ready_to_send()
    office.write_files(constants.FLOW_FOLDER, ["old/201_old.pdf"])
    subfolders = app.window.tab_attachments.recursive_check
    subfolders.click()
    app.wait_for_reads()
    app.open_send_tab()
    assert subfolders.isChecked()
    assert app.file_names(0) == ["Office_Notice.pdf", "201_GSTR3B.pdf"]
    set_up = app.set_up()

    if how == "session":
        app = app.restart("yes")
    else:
        profile = office.folder / "monthly.json"
        app.save_profile(profile)
        app.load_profile(profile)
    app.open_send_tab()

    assert app.set_up() == set_up
    assert app.window.tab_attachments.recursive_check.isChecked()
    assert app.file_names(0)[0] == "Office_Notice.pdf"
    assert sorted(app.file_names(0)[1:]) == ["201_GSTR3B.pdf", "201_old.pdf"]
    assert texts_that_name(dialogs, "subfolder", "201_old") == []


@pins_today(gap="G115", closes_in="not decided")
def test_empty_app_is_offered_for_restore(app, dialogs):
    """
    Pins today's behaviour — G115; change only through the Brief. An app that was opened and closed untouched is offered
    for restore at the next start, with nothing behind `File:`.
    """
    app.restart("no")

    assert "📁 File: " in dialogs.shown[-1].text.splitlines()


def test_auto_save_every_three_minutes_but_not_during_a_run(app):
    """R39: the timer saves the session every three minutes, not while a run is going; a normal close saves it too."""
    import config

    session_file = config.SESSIONS_DIR / config.SESSION_FILE
    app.ready_to_send()
    timer = app.window.auto_save_manager._timer
    assert (timer.isActive(), timer.isSingleShot(), timer.interval()) == (True, False, 180_000)
    assert app.session() is None
    app.fire_auto_save()
    assert app.session() is not None, "the timer has saved nothing"

    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    session_file.unlink()  # here and not before the Start, which saves the session itself from 1.1 on
    app.fire_auto_save()
    assert app.session() is None, "the timer has saved during the run"

    park.release()
    app.wait_run_end()
    session_file.unlink(missing_ok=True)
    assert app.close_normally()
    assert app.session() is not None, "the close has saved nothing"


# =============================================================================
# NEW SESSION, REFRESH AND THE SEARCH BOX
# =============================================================================
@pytest.mark.parametrize("answer", ["yes", "no"])
def test_new_session_clears_the_first_four_tabs(answer, app, office, dialogs, data_folder):
    """Feature F20: File › New Session asks; Yes empties the first four tabs, No leaves everything as it is."""
    empty_window = app.set_up()
    app.ready_to_send()
    app.compose(universal_bcc="records@example.com")
    app.choose_columns(cc="Client Name", identifier_logic="AND")
    app.set_attachments([office.notice_file], office.flow_folder, recursive=True)
    app.save_session()
    set_up, saved = app.set_up(), fingerprint(data_folder / "sessions")
    # All but the two switches for files, which New Session does not touch (G119): what is empty already proves nothing
    assert [part for part in set_up if set_up[part] == empty_window[part]] == ["everyone_on", "client_files_on"]
    assert app.window.tab_widget.currentWidget() is app.send_tab

    app.new_session(answer)

    assert titles(dialogs) == [constants.TITLE_NEW_SESSION_QUESTION]
    if answer == "no":
        assert app.set_up() == set_up
        assert app.window.tab_widget.currentWidget() is app.send_tab
        assert fingerprint(data_folder / "sessions") == saved
        return
    assert app.set_up() == empty_window
    assert app.window.tab_recipients.summary_label.text() == "No data loaded"
    assert app.window.tab_widget.currentWidget() is app.window.tab_excel
    assert app.bottom_line() == "New session started"


@pins_today(gap="G161", closes_in="not decided")
@pytest.mark.parametrize("then", ["new session", "next save"])
def test_save_session_is_no_separate_copy(then, app, office, dialogs, data_folder):
    """
    Pins today's behaviour — G161; change only through the Brief. Save Session writes the one file of the automatic
    save: New Session deletes it without saying so, and the next save writes another list over it.
    """
    app.ready_to_send()
    app.save_session()
    assert names_in(data_folder / "sessions") == ["current_session.json"]
    assert app.session()["excel_file_path"] == office.flow_list.as_posix()

    if then == "new session":
        app.new_session()
        [question] = boxes(dialogs)
        assert question.text == "This will clear all current data. Continue?"
        assert names_in(data_folder / "sessions") == []
        return
    app.browse_list(office.other_list)
    app.fire_auto_save()
    assert names_in(data_folder / "sessions") == ["current_session.json"]
    assert app.session()["excel_file_path"] == office.other_list.as_posix()
    assert titles(dialogs) == []


@pins_today(gap="G19", closes_in="Change 2")
def test_refresh_ticks_everyone_again(app):
    """
    Pins today's behaviour — G19; change only through the Brief. Two clients were ticked, and the workbook has not
    changed: after Refresh all eight are ticked.
    """
    app.ready_to_send()
    app.tick([0, 2])

    app.refresh_list()

    assert app.bottom_line() == "Refreshed — 8 rows reloaded from file"
    assert app.ticked() == ALL_EIGHT


@pytest.mark.parametrize(
    "then",
    [
        pytest.param("refresh", marks=pins_today(gap="G55", closes_in="Change 2")),
        pytest.param("another list", marks=pins_today(gap="G55", closes_in="not decided")),
    ],
)
def test_search_text_decides_who_is_ticked_after_a_reload(then, app, office, dialogs):
    """
    Pins today's behaviour — G55; change only through the Brief. A text was left in the search box of the Recipients
    tab: when the list is read again, or another one, only the clients the search shows are ticked.
    """
    app.load_list(office.flow_list)
    if then == "refresh":
        app.tick([])
        search_for(app, "asha", rows=[0])
        app.refresh_list()
        assert app.ticked() == [0]
        assert titles(dialogs) == []
        return

    assert app.ticked() == ALL_EIGHT
    search_for(app, "jaya", rows=[])
    app.browse_list(office.other_list)
    assert app.bottom_line() == "Loaded 5 rows from Excel"
    assert app.window.tab_excel.get_data() == office.other_clients
    assert app.window.tab_recipients.recipient_list.selection_label.text() == "1 of 5 selected (showing 1)"
    assert rows_in_the_table(app) == app.ticked() == [1]
    app.open_send_tab()
    assert [email.to for email in app.emails()] == [["jaya@example.org"]]

    search_for(app, "", rows=[0, 1, 2, 3, 4])
    assert app.ticked(on_screen=True) == app.ticked() == [1]
    assert titles(dialogs) == []


# =============================================================================
# SAVED LISTS AND TEMPLATES
# =============================================================================
@pins_today(gap="G56", closes_in="decided")
def test_saved_list_ticks_every_row_with_that_address(app, office, dialogs):
    """
    Pins today's behaviour — G56; change only through the Brief. A saved list of one client ticks another one as well,
    who has the same address and never was in it; no box says so.
    """
    clients = [
        (201, "Asha Traders", "asha@example.com"),
        (202, "Bharat Steels", "Asha@example.com "),
        (203, "Chandra Motors", "chandra@example.com"),
    ]
    app.load_list(office.write_list("one_address.xlsx", HEADINGS, clients))
    app.tick([0])
    app.save_ticked_as("Demand notices")
    app.tick([2])

    app.load_saved_list("Demand notices")

    assert app.ticked() == [0, 1]
    assert app.window.tab_recipients.lists_combo.currentText() == "Demand notices (1)"
    assert app.window.tab_recipients.summary_label.text() == "2 of 3 recipients selected"
    assert titles(dialogs) == [constants.TITLE_SAVE_RECIPIENT_LIST]


def test_saved_list_looks_at_the_whole_to_cell(app, office, dialogs):
    """C9 with R2, a limit of today: a client whose two addresses change places is not found, and the box names it."""
    clients = [
        (201, "Asha Traders", "asha@example.com; asha.two@example.com"),
        (202, "Bharat Steels", "bharat@example.com"),
    ]
    workbook = office.write_list("pairs.xlsx", HEADINGS, clients)
    app.load_list(workbook)
    app.tick([0])
    app.save_ticked_as("Pairs")
    app.tick([])  # so that nobody who is ticked is missing after the Refresh: from Change 2 on the app would say so

    def exchange_the_addresses(book):
        book.active["C2"] = "asha.two@example.com; asha@example.com"

    office.edit_workbook(workbook, exchange_the_addresses)
    app.refresh_list()
    app.tick_all()  # whatever Refresh has left (G19): that nobody is ticked can then only come from Load
    dialogs.answer(constants.TITLE_PARTIAL_LOAD, "ok")

    app.load_saved_list("Pairs")

    assert app.ticked() == []
    assert titles(dialogs) == [constants.TITLE_SAVE_RECIPIENT_LIST, constants.TITLE_PARTIAL_LOAD]
    assert dialogs.shown[-1].text == (
        "1 saved recipient(s) are not in the current Excel data and were skipped:\n\n"
        "• asha@example.com; asha.two@example.com"
    )


@pins_today(gap="G57", closes_in="decided")
def test_old_list_without_addresses_ticks_by_row_number(app, office, dialogs, data_folder):
    """
    Pins today's behaviour — G57; change only through the Brief. A list saved before 5 July 2026 holds row numbers
    alone: it ticks whoever stands there now, leaves out a row that is not there any more, and says nothing.
    """
    app.ready_to_send()
    as_it_was_written_then = {
        "name": "Quarterly filers",
        "selected_indices": [0, 2, 9],
        "count": 3,
        "description": "",
        "source_file": "",
        "created_at": "2026-03-16T11:20:00",
        "modified_at": "2026-03-16T11:20:00",
    }
    old_list = data_folder / "recipient_lists" / "Quarterly filers.json"
    old_list.write_text(json.dumps(as_it_was_written_then, indent=2), encoding="utf-8")
    app = app.restart("no")  # the box Saved Lists is filled when a window is built
    put_a_client_on_top(office)
    app.load_list(office.flow_list)
    app.tick([])

    app.load_saved_list("Quarterly filers")

    assert app.ticked() == [0, 2]
    rows = app.window.tab_excel.get_data()
    assert [rows[row]["Client Name"] for row in app.ticked()] == ["Neel Garments", "Bharat Steels"]
    assert titles(dialogs) == [RESTORE_QUESTION]


# Of every kind that is kept: letters, digits, spaces, "-" and "_"
FIFTY_CHARACTERS = "GSTR-3B_2026 letter for clients who have not filed"


@pytest.mark.parametrize(
    "first, second, file_name",
    [
        pytest.param("GST/Reminder", "GSTReminder", "GSTReminder.json", id="a sign"),
        pytest.param(
            f"{FIFTY_CHARACTERS} - May", f"{FIFTY_CHARACTERS} - June", f"{FIFTY_CHARACTERS}.json", id="50 characters"
        ),
    ],
)
@pytest.mark.parametrize(
    "what",
    [
        pytest.param("template", marks=pins_today(gap="G105", closes_in="decided")),
        pytest.param("saved list", marks=pins_today(gap="G106", closes_in="decided")),
    ],
)
def test_names_that_share_one_file(what, first, second, file_name, app, dialogs, data_folder):
    """
    Pins today's behaviour — G105, G106; change only through the Brief. R21: only letters, digits, spaces, `-` and `_`
    count, and 50 of them. So two names can be one file; the question names the new one, and Yes loses the other.
    """
    assert len(FIFTY_CHARACTERS) == 50
    app.ready_to_send()
    dialogs.answer(constants.TITLE_OVERWRITE_QUESTION, "yes")
    if what == "template":
        folder, box = data_folder / "templates", app.window.tab_compose.template_combo
        for number, name in enumerate((first, second), start=1):
            app.compose(subject=f"Letter {number}")
            save_template_as(app, dialogs, name)
        question, key, of_the_second = f"Template '{second}' already exists. Overwrite?", "subject", "Letter 2"
        offered = ["-- New Template --", second]
    else:
        folder, box = data_folder / "recipient_lists", app.window.tab_recipients.lists_combo
        for rows, name in (([0], first), ([1, 2], second)):
            app.tick(rows)
            app.save_ticked_as(name)
        question, key, of_the_second = f"List '{second}' already exists. Overwrite?", "selected_indices", [1, 2]
        offered = ["-- Select Saved List --", f"{second} (2)"]

    assert names_in(folder) == [file_name]
    assert [box.text for box in boxes(dialogs) if box.title == constants.TITLE_OVERWRITE_QUESTION] == [question]
    saved = json.loads((folder / file_name).read_text(encoding="utf-8"))
    assert (saved["name"], saved[key]) == (second, of_the_second)
    assert entries(box) == offered
    if what == "saved list":  # Load finds the clients by their addresses, not by the rows compared above
        put_a_client_on_top(app.office)
        app.load_list(app.office.flow_list)
        app.tick([])
        app.load_saved_list(second)
        assert app.ticked() == [2, 3]


def test_template_save_load_delete(app, dialogs, data_folder):
    """Feature F8: a template is saved under its name, brings back subject and letter but no BCC, and can be deleted."""
    tab, folder = app.window.tab_compose, data_folder / "templates"
    app.ready_to_send()
    app.compose("First subject", "<p>First letter</p>", "first@example.com")
    save_template_as(app, dialogs, "Monthly GST")
    assert dialogs.shown[-1].text == "Enter template name:"
    assert app.bottom_line() == "Template saved as 'Monthly GST'"
    assert names_in(folder) == ["Monthly GST.json"]
    saved = json.loads((folder / "Monthly GST.json").read_text(encoding="utf-8"))
    assert (saved["name"], saved["subject"]) == ("Monthly GST", "First subject")
    assert plain_text(saved["body"]) == "First letter"
    assert tab.template_combo.currentText() == "Monthly GST"

    app.compose("Second subject", "<p>Second letter</p>", "second@example.com")
    tab.load_btn.click()
    letter = app.set_up()
    assert (letter["subject"], letter["body_text"]) == ("First subject", "First letter")
    assert letter["universal_bcc"] == "second@example.com"
    assert app.bottom_line() == "Template 'Monthly GST' loaded"

    dialogs.answer(constants.TITLE_DELETE_TEMPLATE_QUESTION, "yes")
    tab.delete_btn.click()
    assert dialogs.shown[-1].text == "Are you sure you want to delete 'Monthly GST'?"
    assert names_in(folder) == []
    assert entries(tab.template_combo) == ["-- New Template --"]
    assert tab.template_combo.currentText() == "-- New Template --"
    assert app.bottom_line() == "Template 'Monthly GST' deleted"
    assert app.set_up() == letter
    assert titles(dialogs) == [constants.TITLE_SAVE_TEMPLATE, constants.TITLE_DELETE_TEMPLATE_QUESTION]


# =============================================================================
# A TEXT FILE AND A PICTURE IN THE LETTER
# =============================================================================
LINES_OF_THE_FILE = ("Dear Müller – 50 €", "second line", "", "Regards")
UTF_8 = "\r\n".join(LINES_OF_THE_FILE).encode("utf-8")
# For each way in which Notepad can save it: the bytes of the file, and the first line of the letter
TEXT_FILES = {
    "UTF-8": (UTF_8, "Dear Müller – 50 €"),
    "UTF-8 with BOM": (b"\xef\xbb\xbf" + UTF_8, "\ufeffDear Müller – 50 €"),
    "Windows": ("\r\n".join(LINES_OF_THE_FILE).encode("cp1252"), "Dear Müller – 50 €"),
    "Latin-1": (b"Dear M\xfcller \x90 50\r\nsecond line\r\n\r\nRegards", "Dear Müller \x90 50"),
}


@pytest.mark.parametrize(
    "encoding",
    [
        "UTF-8",
        pytest.param("UTF-8 with BOM", marks=pins_today(gap="G96", closes_in="not decided")),
        "Windows",
        "Latin-1",
    ],
)
def test_text_file_is_imported(encoding, app, office, dialogs):
    """
    `UTF-8 with BOM` pins today's behaviour — G96; change only through the Brief: the letter begins with an invisible
    sign. Feature F7: Import File… puts a text file in the place of the letter, whichever of the four encodings it has.
    """
    content, first_line = TEXT_FILES[encoding]
    text_file = office.folder / "letter.txt"
    text_file.write_bytes(content)
    app.ready_to_send()
    dialogs.answer(constants.TITLE_IMPORT_CONTENT, "yes")

    import_file(app, dialogs, text_file)

    assert app.set_up()["body_text"].splitlines() == [first_line, "second line", "Regards"]
    assert app.bottom_line() == "Content imported"
    assert titles(dialogs) == [constants.TITLE_IMPORT_CONTENT]


@pytest.mark.parametrize("how", ["session", "profile", "template"])
def test_picture_in_the_letter_is_kept(how, app, office, outlook, dialogs):
    """Features F8, F20, F21: a picture in the letter comes back with it, and the email that goes out shows it."""
    picture = office.folder / "stamp.png"
    drawing = QImage(12, 8, QImage.Format_RGB32)
    drawing.fill(QColor("navy"))
    assert drawing.save(str(picture))
    app.ready_to_send()
    dialogs.answer_file(constants.TITLE_SELECT_IMAGE, [picture])
    # Qt itself opens the menu of this button, past every guard: so its entry is chosen without a click (plan, F7)
    menu = app.window.tab_compose.body_editor.insert_image_btn.menu()
    [from_file] = [action for action in menu.actions() if action.text() == "From File..."]
    from_file.trigger()

    if how == "session":
        app = app.restart("yes")
    elif how == "profile":
        profile = office.folder / "with_a_picture.json"
        app.save_profile(profile)
        app.compose(body_html="<p>Another letter</p>")
        app.load_profile(profile)
    else:
        save_template_as(app, dialogs, "With a picture")
        app.compose(body_html="<p>Another letter</p>")
        app.window.tab_compose.load_btn.click()
    app.tick([0])
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    [email] = outlook.items
    assert "Your return is attached. Client code: 201." in email.body_text
    shown = email.attachments[0]
    assert shown["data"] == picture.read_bytes()
    assert f'src="cid:{shown["content_id"]}"' in email.html_body
    assert "data:image" not in email.html_body
    assert [file["name"] for file in email.attachments[1:]] == ["Office_Notice.pdf", "201_GSTR3B.pdf"]


# =============================================================================
# PROFILES
# =============================================================================
LOADED = "Profile loaded successfully!"


def question_for(profile):
    """What `Load Profile?` says about this file."""
    return f"Load profile from:\n{profile.name}\n\nThis will replace your current settings.\nContinue?"


@pins_today(gap="G23", closes_in="Change 11")
def test_profile_round_trip(app, office, dialogs):
    """
    Pins today's behaviour — G23; change only through the Brief. Feature F21: a profile holds the whole set-up but the
    ticks, and brings it back over another campaign; it does not hold the sheet, the row and the column.
    """
    import config

    full_set_up(app, office, "files for everyone off")
    app.tick_all()
    app.open_send_tab()
    emails = what_the_emails_say(app)
    assert list(emails) == ALL_TEN
    app.tick(TICKED_IN_THE_FULL_SET_UP)
    set_up, profile = app.set_up(), office.folder / "golden.json"
    before = datetime.now()
    app.save_profile(profile)
    after = datetime.now()

    written = json.loads(profile.read_text(encoding="utf-8"))
    metadata, letter = written.pop("_profile_metadata"), written["compose"].pop("body_template")
    assert written == {
        "excel": {
            "file_path": office.golden_list.as_posix(),
            "file_name": "clients_golden.xlsx",
            "column_mapping": FULL_COLUMNS,
        },
        "compose": {"subject_template": office.golden_subject, "universal_bcc": "records@example.com"},
        "attachments": {
            "static_attachments": [office.golden_notice.as_posix()],
            "attachment_folder": office.golden_folder.as_posix(),
            "attachment_recursive": True,
            "enable_static": False,
            "enable_dynamic": True,
        },
        "send": {"selected_account": OFFICE_ADDRESS},
    }
    assert plain_text(letter) == plain_text(office.golden_body)
    assert set(metadata) == {"version", "created_at", "description"}
    assert (metadata["version"], metadata["description"]) == (config.APP_VERSION, "Email Tool Profile")
    assert before <= datetime.fromisoformat(metadata["created_at"]) <= after

    app.ready_to_send("other")
    app.compose(universal_bcc="audit@example.com")
    app.switch_files(everyone=True, client_files=False)
    in_between = app.set_up()
    assert [part for part in set_up if in_between[part] == set_up[part]] == []

    app.load_profile(profile)
    app.open_send_tab()

    assert app.set_up() == set_up | {"ticked": ALL_TEN}
    assert [email.row_index for email in app.emails()] == ALL_TEN
    assert what_the_emails_say(app) == emails
    assert said(dialogs) == [
        (
            constants.TITLE_PROFILE_SAVED,
            "Profile saved to:\ngolden.json\n\nYou can share this file with others or use it to quickly restore your "
            "email settings.",
        ),
        (constants.TITLE_LOAD_PROFILE_QUESTION, question_for(profile)),
        (constants.TITLE_PROFILE_LOADED, LOADED),
    ]


@pins_today(gap="G22", closes_in="Change 4")
@pytest.mark.parametrize("files", ["none given", "all missing"])
def test_profile_keeps_earlier_files_and_folder(files, app, office, outlook, dialogs):
    """
    Pins today's behaviour — G22; change only through the Brief. A profile without files, or with files that are not
    there, leaves the earlier notice and client folder in place: the new letter goes out with last month's files.
    """
    app.ready_to_send()
    next_month = office.folder / "clients_next_month.xlsx"
    shutil.copyfile(office.flow_list, next_month)
    gone = {"everyone": [office.folder / "Gone.pdf"], "client_folder": office.folder / "gone_files"}
    profile = office.write_profile(
        "next_month.json",
        workbook=next_month,
        subject=office.other_subject,
        body=office.other_body,
        **(gone if files == "all missing" else {}),
    )
    in_between = []
    if files == "all missing":
        in_between = [
            (
                constants.TITLE_SOME_ATTACHMENTS_MISSING,
                "1 static attachment(s) were not found and will be skipped.",
            ),
            (
                constants.TITLE_ATTACHMENT_FOLDER_NOT_FOUND,
                f"The attachment folder was not found:\n{gone['client_folder'].as_posix()}",
            ),
        ]
    for title, _ in in_between:
        dialogs.answer(title, "ok")

    app.load_profile(profile)

    assert said(dialogs) == [
        (constants.TITLE_LOAD_PROFILE_QUESTION, question_for(profile)),
        *in_between,
        (constants.TITLE_PROFILE_LOADED, LOADED),
    ]
    now = app.set_up()
    assert now["workbook"] == next_month.as_posix()
    assert (now["everyone"], now["client_folder"]) == ([office.notice_file.as_posix()], office.flow_folder.as_posix())
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()
    assert [
        (item.to, item.subject, item.body_text, [file["name"] for file in item.attachments]) for item in outlook.items
    ] == [
        (
            client["Email"],
            f"Audit papers for {client['Client Name']}",
            f"Dear {client['Client Name']},\nPlease send the audit papers. Client code: {client['Client Code']}.",
            ["Office_Notice.pdf", f"{client['Client Code']}_GSTR3B.pdf"],
        )
        for client in office.flow_clients
    ]
    assert outlook.sent_to() == FLOW_ADDRESSES


@pytest.mark.parametrize(
    "how",
    [
        pytest.param("session", marks=pins_today(gap="G90", closes_in="not decided")),
        pytest.param("profile", marks=pins_today(gap="G22", closes_in="Change 4")),
    ],
)
def test_one_of_two_files_for_everyone_is_gone(how, app, office, dialogs):
    """
    Pins today's behaviour — G90, G22; change only through the Brief. A restore brings back a file that is not there any
    more, and says so by its colour alone; a profile leaves it out and says how many are missing, but not which.
    """
    app.ready_to_send()
    office.write_files(".", ["Keep.pdf", "Gone.pdf"])
    keep, gone = office.folder / "Keep.pdf", office.folder / "Gone.pdf"
    app.set_attachments([keep, gone])
    if how == "session":
        gone.unlink()
        app = app.restart("yes")
        there, boxes_that_came = ["Keep.pdf", "Gone.pdf"], [RESTORE_QUESTION]
    else:
        profile = office.folder / "two_files.json"
        app.save_profile(profile)
        gone.unlink()
        app.set_attachments([office.notice_file])
        dialogs.answer(constants.TITLE_SOME_ATTACHMENTS_MISSING, "ok")
        app.load_profile(profile)
        there, boxes_that_came = ["Keep.pdf"], [
            constants.TITLE_PROFILE_SAVED,
            constants.TITLE_LOAD_PROFILE_QUESTION,
            constants.TITLE_SOME_ATTACHMENTS_MISSING,
            constants.TITLE_PROFILE_LOADED,
        ]
        assert boxes(dialogs)[2].text == "1 static attachment(s) were not found and will be skipped."
    app.open_send_tab()

    assert titles(dialogs) == boxes_that_came
    assert app.set_up()["everyone"] == [(office.folder / name).as_posix() for name in there]
    lines = app.window.tab_attachments.static_file_list.list_widget
    assert [lines.item(line).foreground().color() == QColor(Qt.red) for line in range(lines.count())] == [
        name == "Gone.pdf" for name in there
    ]
    assert [app.file_names(row) for row in ALL_EIGHT] == [[*there, f"{201 + row}_GSTR3B.pdf"] for row in ALL_EIGHT]


@pytest.mark.parametrize(
    "workbook",
    [
        pytest.param("gone", marks=pins_today(gap="G77", closes_in="Change 4")),
        pytest.param(
            "cannot be opened",
            marks=[pins_today(gap="G77", closes_in="Change 4"), pins_today(gap="G130", closes_in="not decided")],
        ),
        pytest.param("not named", marks=pins_today(gap="G77", closes_in="Change 4", note="open question")),
    ],
)
def test_profile_without_its_workbook_keeps_the_old_list(workbook, app, office, outlook, dialogs):
    """
    Pins today's behaviour — G77, G130; change only through the Brief. The profile's own list cannot be read: the
    earlier list and its ticks stay, the app says that the profile was loaded, and the new letter goes to the earlier
    clients.
    """
    app.ready_to_send()
    app.tick([0, 2])
    named = {
        "gone": office.folder / "gone.xlsx",
        "cannot be opened": office.folder / "damaged.xlsx",
        "not named": None,
    }[workbook]
    if workbook == "cannot be opened":
        named.write_text(NOT_A_WORKBOOK, encoding="utf-8")
    profile = office.write_profile("other.json", workbook=named, subject=office.other_subject, body=office.other_body)
    expected = [
        (constants.TITLE_LOAD_PROFILE_QUESTION, question_for(profile)),
        (constants.TITLE_PROFILE_LOADED, LOADED),
    ]
    if workbook == "gone":
        text = (
            f"The Excel file in the profile was not found:\n{named.as_posix()}\n\n"
            "Please load the Excel file manually."
        )
        expected.insert(1, (constants.TITLE_EXCEL_FILE_NOT_FOUND, text))
        dialogs.answer(constants.TITLE_EXCEL_FILE_NOT_FOUND, "ok")
    elif workbook == "cannot be opened":
        expected.append((constants.TITLE_ERROR_LOADING_FILE, "Error loading file: File is not a zip file"))
        dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")

    app.load_profile(profile)

    assert said(dialogs) == expected
    now = app.set_up()
    assert (now["workbook"], now["rows"]) == (office.flow_list.as_posix(), office.flow_clients)
    assert now["ticked"] == [0, 2]
    app.open_send_tab()
    app.click_start()
    assert app.wait_run_end().text == "Successfully sent 2 emails!"
    assert outlook.sent_to() == ["asha@example.com", "chandra@example.com"]
    assert [(item.subject, item.body_text.splitlines()[1]) for item in outlook.items] == [
        ("Audit papers for Asha Traders", "Please send the audit papers. Client code: 201."),
        ("Audit papers for Chandra Motors", "Please send the audit papers. Client code: 203."),
    ]


@pins_today(gap="G53", closes_in="Change 11")
@pins_today(gap="G77", closes_in="Change 4")
def test_profile_with_its_workbook_gone_loses_its_columns(app, office, dialogs):
    """
    Pins today's behaviour — G53, G77; change only through the Brief. The workbook of a profile is not there yet: the
    rest is taken over, and when the list is chosen by hand the profile's columns are forgotten without a word.
    """
    place = office.folder / "clients_april.xlsx"
    profile = office.write_profile(
        "april.json",
        workbook=place,
        mapping=FULL_COLUMNS,
        subject=office.golden_subject,
        body=office.golden_body,
        client_folder=office.golden_folder,
    )
    dialogs.answer(constants.TITLE_EXCEL_FILE_NOT_FOUND, "ok")
    app.load_profile(profile)
    boxes_that_came = [
        constants.TITLE_LOAD_PROFILE_QUESTION,
        constants.TITLE_EXCEL_FILE_NOT_FOUND,
        constants.TITLE_PROFILE_LOADED,
    ]
    assert titles(dialogs) == boxes_that_came
    now = app.set_up()
    assert (now["subject"], now["client_folder"]) == (office.golden_subject, office.golden_folder.as_posix())

    shutil.copyfile(office.golden_list, place)
    app.browse_list(place)
    app.open_send_tab()

    assert app.columns() == constants.USUAL_COLUMNS
    assert titles(dialogs) == boxes_that_came
    # The date in the last name holds Asha's code 101 as well; with AND a file has to hold the Return Type too
    assert sorted(app.file_names(0)) == ["1010_GSTR3B.pdf", "101_GSTR3B.pdf", "Challan_20261010.pdf"]
    bharat = app.emails()[1]
    assert (bharat.to, bharat.cc) == (["bharat@example.com"], [])


@pins_today(gap="G164", closes_in="not decided")
def test_profile_for_the_list_on_screen_ticks_everyone(app, office, dialogs):
    """
    Pins today's behaviour — G164; change only through the Brief. A profile that names the list on the screen ticks all
    its clients again, and neither box says so.
    """
    app.ready_to_send()
    app.tick([0, 1, 2])
    profile = office.write_profile("same_list.json", workbook=office.flow_list, subject=office.flow_subject)

    app.load_profile(profile)

    assert app.ticked() == ALL_EIGHT
    assert said(dialogs) == [
        (constants.TITLE_LOAD_PROFILE_QUESTION, question_for(profile)),
        (constants.TITLE_PROFILE_LOADED, LOADED),
    ]


@pytest.mark.parametrize("content", ["other json", "broken json"])
def test_files_that_are_no_profile(content, app, office, dialogs):
    """Feature F21: a file that is no profile is refused with a box, before any question, and nothing changes."""
    app.ready_to_send()
    app.tick([0, 2])
    set_up = app.set_up()
    no_profile = office.folder / "no_profile.json"
    if content == "other json":
        no_profile.write_text("{}", encoding="utf-8")
        title, text = constants.TITLE_INVALID_PROFILE, "This file does not appear to be a valid email profile."
    else:
        no_profile.write_text("{", encoding="utf-8")
        with pytest.raises(json.JSONDecodeError) as in_pythons_words:
            json.loads("{")
        title, text = constants.TITLE_LOAD_ERROR, f"Invalid JSON file:\n{in_pythons_words.value}"
    dialogs.answer(title, "ok")

    app.load_profile(no_profile, answer=None)

    assert said(dialogs) == [(title, text)]
    assert app.set_up() == set_up


@pins_today(gap="G202", closes_in="not decided")
def test_profile_that_breaks_off_leaves_half_of_itself(app, office, dialogs):
    """
    Pins today's behaviour — G202; change only through the Brief. One part of the profile is faulty: the app says that
    it could not be loaded, but the new list and letter are in place, beside the notice and the folder of before.
    """
    app.ready_to_send()
    faulty = office.folder / "audit_changed_by_hand.json"
    sound = json.loads(office.other_profile.read_text(encoding="utf-8"))
    faulty.write_text(json.dumps(sound | {"attachments": None}), encoding="utf-8")
    with pytest.raises(AttributeError) as in_pythons_words:
        None.get("static_attachments")
    dialogs.answer_file(constants.TITLE_LOAD_PROFILE, [faulty])
    dialogs.answer(constants.TITLE_LOAD_PROFILE_QUESTION, "yes")
    dialogs.answer(constants.TITLE_LOAD_ERROR, "ok")

    app.choose_in_menu(constants.MENU_LOAD_PROFILE)
    app.open_send_tab()

    assert said(dialogs) == [
        (constants.TITLE_LOAD_PROFILE_QUESTION, question_for(faulty)),
        (constants.TITLE_LOAD_ERROR, f"Could not load profile:\n{in_pythons_words.value}"),
    ]
    now = app.set_up()
    assert (now["rows"], now["ticked"]) == (office.other_clients, [0, 1, 2, 3, 4])
    assert (now["subject"], now["body_text"]) == (office.other_subject, plain_text(office.other_body))
    assert (now["everyone"], now["client_folder"]) == ([office.notice_file.as_posix()], office.flow_folder.as_posix())
    assert [email.subject for email in app.emails()] == [
        f"Audit papers for {client['Client Name']}" for client in office.other_clients
    ]
    assert [app.file_names(row) for row in range(5)] == [["Office_Notice.pdf"]] * 5


@pytest.mark.parametrize(
    "step", ["load profile", "replace template", "replace saved list", "delete template", "delete saved list"]
)
def test_answer_no_changes_nothing(step, app, office, dialogs, data_folder):
    """Features F8, F14, F21: each of these five questions, answered No, leaves the set-up and the saved files alone."""
    letters, lists = app.window.tab_compose, app.window.tab_recipients
    app.ready_to_send()
    save_template_as(app, dialogs, "Monthly GST")
    app.tick([0, 2])
    app.save_ticked_as("Demand notices")
    app.compose("Another subject", "<p>Another letter</p>")
    app.tick([1, 3, 5])
    lists.lists_combo.setCurrentText("Demand notices (2)")
    assert letters.template_combo.currentText() == "Monthly GST"
    set_up = app.set_up()
    templates, saved_lists = (data_folder / name for name in ("templates", "recipient_lists"))
    saved = fingerprint(templates), fingerprint(saved_lists)
    assert [list(files) for files in saved] == [["Monthly GST.json"], ["Demand notices.json"]]

    if step == "load profile":
        app.load_profile(office.other_profile, answer="no")
    elif step == "replace template":
        dialogs.answer(constants.TITLE_OVERWRITE_QUESTION, "no")
        save_template_as(app, dialogs, "Monthly GST")
    elif step == "replace saved list":
        dialogs.answer(constants.TITLE_OVERWRITE_QUESTION, "no")
        app.save_ticked_as("Demand notices")
    elif step == "delete template":
        dialogs.answer(constants.TITLE_DELETE_TEMPLATE_QUESTION, "no")
        letters.delete_btn.click()
    else:
        dialogs.answer(constants.TITLE_DELETE_LIST_QUESTION, "no")
        lists.delete_list_btn.click()

    assert app.set_up() == set_up
    assert (fingerprint(templates), fingerprint(saved_lists)) == saved


# =============================================================================
# WHAT THE APP REMEMBERS, AND WHERE IT LIES
# =============================================================================
def test_two_preference_writers_keep_each_others_keys(app, qapp):
    """T5: the last folder and the theme stand in one file, written in two ways; neither loses what the other saved."""
    import config
    from utils.file_utils import save_preference
    from utils.theme_manager import ThemeManager

    # `app` is asked for because its start makes the data folder: without that folder neither way saves anything
    def written():
        return json.loads(config.PREFERENCES_FILE.read_text(encoding="utf-8"))

    save_preference("last_dir/excel", "C:/one")
    ThemeManager(qapp).save_preference("dark")
    assert written() == {"last_dir/excel": "C:/one", "theme": "dark"}
    save_preference("last_dir/excel", "C:/two")
    assert written() == {"last_dir/excel": "C:/two", "theme": "dark"}


def test_window_size_and_last_folders_are_remembered(app, office, dialogs):
    """Feature F22, R44: the next window has the size of the last, and each file window opens where it was used last."""
    assert (app.window.width(), app.window.height()) == (1100, 750)
    assert (app.window.minimumWidth(), app.window.minimumHeight()) == (900, 600)
    app.ready_to_send()
    app.window.resize(1000, 700)
    app.browse_list(office.flow_list)
    app.browse_folder(office.flow_folder)

    app = app.restart("no")

    assert (app.window.width(), app.window.height()) == (1000, 700)
    for title, tab, place in (
        (constants.TITLE_SELECT_EXCEL_FILE, app.window.tab_excel, office.folder),
        (constants.TITLE_SELECT_ATTACHMENTS_FOLDER, app.window.tab_attachments, office.flow_folder),
    ):
        dialogs.answer_file(title, [])
        tab.browse_btn.click()
        assert (dialogs.shown[-1].title, dialogs.shown[-1].text) == (title, place.as_posix())


@pins_today(gap="G24", closes_in="Change 9")
@pins_today(gap="G36", closes_in="Change 9")
def test_app_data_lies_beside_the_code():
    """
    Pins today's behaviour — G24, G36; change only through the Brief. R42: as shipped, all saved data lies in
    `.app_data` beside the code. So all PCs that start the app from the one folder on the server share one session, one
    progress file and one log.
    """
    import config

    # The fence has moved the names of the real module (F2), so its file is run once more under another name
    recipe = importlib.util.spec_from_file_location("config_as_shipped", config.__file__)
    shipped = importlib.util.module_from_spec(recipe)
    recipe.loader.exec_module(shipped)

    folder = Path(config.__file__).parent / ".app_data"
    names = {
        "USER_DATA_DIR": folder,
        "TEMPLATES_DIR": folder / "templates",
        "SESSIONS_DIR": folder / "sessions",
        "LOGS_DIR": folder / "logs",
        "RECIPIENT_LISTS_DIR": folder / "recipient_lists",
        "CHECKPOINTS_DIR": folder / "checkpoints",
        "PREFERENCES_FILE": folder / "preferences.json",
    }
    assert {name: getattr(shipped, name) for name in names} == names
    assert not folder.exists()


@pins_today(gap="G24", closes_in="not decided")
def test_two_windows_on_one_data_folder_share_everything(app, office, outlook, dialogs, monkeypatch):
    """
    Pins today's behaviour — G24; change only through the Brief. A second window on the same data folder is offered the
    run that is going in the first one, hands its waiting clients a second time, and writes over its session.
    """
    app.ready_to_send()
    app.save_session()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    assert app.session()["selected_recipients"] == ALL_EIGHT

    second = AppHarness.start(office, outlook, dialogs, monkeypatch)
    second.ready_to_send()
    assert second.buttons()["resume"]["shown"]
    assert "⚠ Found incomplete session: 2/8 sent" in second.progress_lines()
    second.tick([0])
    second.fire_auto_save()
    assert app.session()["selected_recipients"] == [0]

    second.tick_all()
    second.open_send_tab()
    second.click_resume()
    assert second.wait_run_end().text == "Successfully sent 6 emails!"
    assert app.worker.isRunning()
    park.release()
    assert app.wait_run_end().text == "Successfully sent 8 emails!"
    assert outlook.sent_to() == FLOW_ADDRESSES + FLOW_ADDRESSES[2:]


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# First sound behaviour beside the rows above, in code that the decided changes of the Brief (4, 8, 9, 11) and the
# repairs of saved lists and templates will touch: nobody would notice if it were lost on the way. Three write down
# faults: Save on the Compose tab, and the last two.
# =============================================================================
@pytest.mark.parametrize("what", ["session", "saved list"])
def test_save_that_fails_is_told(what, app, dialogs, data_folder):
    """Features F14, F20: another program holds the file: a box says that the save has failed, and the file stays."""
    app.ready_to_send()
    if what == "session":
        app.save_session()
        file = data_folder / "sessions" / "current_session.json"
        title, beginning = constants.TITLE_WARNING, "Could not save session."
    else:
        app.save_ticked_as("Demand notices")
        file = data_folder / "recipient_lists" / "Demand notices.json"
        title, beginning = constants.TITLE_ERROR, "Error saving list: "  # what follows are Windows' own words
        dialogs.answer(constants.TITLE_OVERWRITE_QUESTION, "yes")
    saved = file.read_bytes()
    app.tick([0, 2])
    dialogs.answer(title, "ok")

    with file.open("rb"):  # Windows then lets nobody put another file in its place
        if what == "session":
            app.save_session()
        else:
            app.save_ticked_as("Demand notices")

    assert titles(dialogs)[-1:] == [title]
    assert dialogs.shown[-1].text.startswith(beginning)
    assert file.read_bytes() == saved


def test_saved_list_can_be_deleted(app, dialogs, data_folder):
    """Feature F14: Delete asks; after Yes this list alone is gone, and none is chosen: Load and Delete do nothing."""
    tab = app.window.tab_recipients
    app.ready_to_send()
    app.tick([1])
    app.save_ticked_as("Quarterly filers")
    app.tick([0, 2])
    app.save_ticked_as("Demand notices")
    assert app.bottom_line() == "List 'Demand notices' saved with 2 recipients"
    assert entries(tab.lists_combo) == ["-- Select Saved List --", "Demand notices (2)", "Quarterly filers (1)"]
    tab.lists_combo.setCurrentText("Demand notices (2)")
    dialogs.answer(constants.TITLE_DELETE_LIST_QUESTION, "yes")

    tab.delete_list_btn.click()

    assert dialogs.shown[-1].text == "Are you sure you want to delete 'Demand notices'?"
    assert names_in(data_folder / "recipient_lists") == ["Quarterly filers.json"]
    assert entries(tab.lists_combo) == ["-- Select Saved List --", "Quarterly filers (1)"]
    assert app.bottom_line() == "List 'Demand notices' deleted"
    assert tab.lists_combo.currentText() == "-- Select Saved List --"
    came_before = titles(dialogs)
    tab.load_list_btn.click()
    tab.delete_list_btn.click()
    assert titles(dialogs) == came_before
    assert app.ticked() == [0, 2]


@pytest.mark.parametrize("what", ["saved list", "template"])
def test_list_or_template_that_is_gone_is_told(what, app, dialogs, data_folder):
    """Features F8, F14: the box still offers it, but somebody else has deleted its file: Load says so in a box."""
    app.ready_to_send()
    if what == "saved list":
        app.save_ticked_as("Demand notices")
        (data_folder / "recipient_lists" / "Demand notices.json").unlink()
        app.tick([0, 2])
    else:
        save_template_as(app, dialogs, "Monthly GST")
        (data_folder / "templates" / "Monthly GST.json").unlink()
        app.compose("Another subject", "<p>Another letter</p>")
    set_up = app.set_up()
    dialogs.answer(constants.TITLE_ERROR, "ok")

    if what == "saved list":
        app.load_saved_list("Demand notices")
        text = "Could not load list 'Demand notices'."
    else:
        app.window.tab_compose.load_btn.click()
        text = "Could not load template 'Monthly GST'."

    assert said(dialogs)[1:] == [(constants.TITLE_ERROR, text)]
    assert app.set_up() == set_up


def test_nobody_ticked_saves_no_list(app, dialogs, data_folder):
    """Feature F14: with nobody ticked Save Selection… refuses, before it asks for a name."""
    app.ready_to_send()
    app.tick([])
    dialogs.answer(constants.TITLE_ERROR, "ok")

    app.window.tab_recipients.save_list_btn.click()

    assert said(dialogs) == [(constants.TITLE_ERROR, "No recipients selected to save.")]
    assert names_in(data_folder / "recipient_lists") == []


def test_delete_and_save_while_no_template_is_chosen(app, dialogs, data_folder):
    """Feature F8: after New Session no template is chosen: Delete then does nothing, and Save asks for a name."""
    tab, folder = app.window.tab_compose, data_folder / "templates"
    app.ready_to_send()
    save_template_as(app, dialogs, "Monthly GST")
    app.new_session()
    assert tab.template_combo.currentText() == "-- New Template --"
    app.compose("Another subject", "<p>Another letter</p>", "records@example.com")
    set_up, saved = app.set_up(), fingerprint(folder)
    came_before = titles(dialogs)

    tab.delete_btn.click()
    dialogs.answer(constants.TITLE_SAVE_TEMPLATE, "cancel")
    tab.save_btn.click()

    assert titles(dialogs) == [*came_before, constants.TITLE_SAVE_TEMPLATE]
    assert fingerprint(folder) == saved
    assert app.set_up() == set_up


@pins_today(gap="G91", closes_in="not decided")
def test_save_writes_over_the_chosen_template(app, dialogs, data_folder):
    """
    Pins today's behaviour — G91; change only through the Brief. Feature F8: Save puts what stands on the screen into
    the template that the box shows, without asking; its name, and the day on which it was made, stay.
    """
    app.ready_to_send()
    save_template_as(app, dialogs, "Monthly GST")
    template_file = data_folder / "templates" / "Monthly GST.json"
    before = json.loads(template_file.read_text(encoding="utf-8"))
    app.compose("Another subject", "<p>Another letter</p>")

    app.window.tab_compose.save_btn.click()

    after = json.loads(template_file.read_text(encoding="utf-8"))
    assert (after["name"], after["subject"]) == ("Monthly GST", "Another subject")
    assert plain_text(after["body"]) == "Another letter"
    assert after["created_at"] == before["created_at"]
    assert app.bottom_line() == "Template 'Monthly GST' saved"
    assert titles(dialogs) == [constants.TITLE_SAVE_TEMPLATE]


def test_new_session_empties_the_search_box(app, office):
    """Feature F20: a search of the campaign before does not decide who is ticked in the next one (compare G55)."""
    app.load_list(office.flow_list)
    search_for(app, "jaya", rows=[])

    app.new_session()
    app.browse_list(office.other_list)

    assert app.ticked() == [0, 1, 2, 3, 4]


@pytest.mark.parametrize("kind", ["session", "profile"])
def test_older_file_without_the_switches_turns_them_on(kind, app, office, data_folder):
    """Features F12, F20, F21: a file from before the two switches for files existed: both kinds of files go along."""
    app.ready_to_send()
    if kind == "session":
        app.save_session()
        file = data_folder / "sessions" / "current_session.json"
        names = "enable_static_attachments", "enable_dynamic_attachments"
    else:
        file = office.folder / "older.json"
        app.save_profile(file)
        names = "enable_static", "enable_dynamic"
    saved = json.loads(file.read_text(encoding="utf-8"))
    holds_the_switches = saved if kind == "session" else saved["attachments"]
    for name in names:
        del holds_the_switches[name]
    file.write_text(json.dumps(saved), encoding="utf-8")

    if kind == "session":
        app = app.kill_and_restart("yes")  # a normal close would write the file anew
    else:
        app.switch_files(everyone=False, client_files=False)
        app.load_profile(file)

    now = app.set_up()
    assert now["workbook"] == office.flow_list.as_posix()
    assert (now["everyone_on"], now["client_files_on"]) == (True, True)


@pytest.mark.parametrize("answer", ["no", "cancel"])
def test_text_file_goes_behind_the_letter_or_nowhere(answer, app, office, dialogs):
    """Feature F7: at `Import Content` No puts the file behind the letter, and Cancel leaves the letter alone."""
    text_file = office.folder / "letter.txt"
    text_file.write_bytes(UTF_8)
    app.ready_to_send()
    set_up = app.set_up()
    dialogs.answer(constants.TITLE_IMPORT_CONTENT, answer)

    import_file(app, dialogs, text_file)

    if answer == "cancel":
        assert app.set_up() == set_up
        assert app.bottom_line() != "Content imported"
        return
    assert [line for line in app.set_up()["body_text"].splitlines() if line] == [
        *set_up["body_text"].splitlines(), "Dear Müller – 50 €", "second line", "Regards"
    ]
    assert app.bottom_line() == "Content imported"


@pytest.mark.parametrize("ending", ["html", "pdf"])
def test_page_is_imported_and_a_pdf_refused(ending, app, office, dialogs):
    """Feature F7: of an HTML file what stands in its body becomes the letter; a kind the app cannot read is named."""
    page = "<html><head><title>Not this</title></head><body><p>Dear client,</p><p>Regards</p></body></html>"
    file = office.folder / f"letter.{ending}"
    file.write_text(page, encoding="utf-8")
    app.ready_to_send()
    set_up = app.set_up()
    if ending == "html":
        dialogs.answer(constants.TITLE_IMPORT_CONTENT, "yes")
    else:
        dialogs.answer(constants.TITLE_UNSUPPORTED, "ok")

    import_file(app, dialogs, file)

    if ending == "html":
        assert app.set_up() == set_up | {"body_text": "Dear client,\nRegards"}
        return
    assert said(dialogs) == [(constants.TITLE_UNSUPPORTED, "File type '.pdf' is not supported.")]
    assert app.set_up() == set_up


def test_profile_gets_its_ending(app, office, dialogs):
    """Feature F21: a profile whose name was typed without `.json` gets it, and the box names the file as it is."""
    app.ready_to_send()

    app.save_profile(office.folder / "monthly")

    assert not (office.folder / "monthly").exists()
    assert "_profile_metadata" in json.loads((office.folder / "monthly.json").read_text(encoding="utf-8"))
    assert dialogs.shown[-1].text.splitlines()[:2] == ["Profile saved to:", "monthly.json"]
    assert app.bottom_line() == "Profile saved: monthly.json"


def test_damaged_session_does_not_disturb_the_start(app, office, data_folder):
    """Feature F20: a session file the app cannot read: it starts empty and without the question, and works as ever."""
    empty_window = app.set_up()
    app.ready_to_send()
    app.save_session()
    session_file = data_folder / "sessions" / "current_session.json"
    session_file.write_bytes(session_file.read_bytes()[:200])  # as after a copy that broke off

    app = app.kill_and_restart(None)  # None: the restore question must not come

    assert app.set_up() == empty_window
    app.load_list(office.flow_list)
    app.save_session()
    assert app.session()["excel_file_path"] == office.flow_list.as_posix()


@pins_today(gap="G53", closes_in="Change 11")
def test_closed_while_the_saved_list_is_read_loses_it(app, office):
    """
    Pins today's behaviour — G53; change only through the Brief. The window is closed before the list of the restored
    session has been read: the session is saved without list, columns and ticks; only letter and files are still there.
    """
    app.ready_to_send()
    app.tick([0, 2])
    app.hold_next_load()

    app = app.restart("yes")
    assert app.window.tab_excel.row_count_label.text() == "Loading clients_flow.xlsx…"
    saved = app.session()
    assert (saved["excel_file_path"], saved["selected_recipients"]) == (office.flow_list.as_posix(), [0, 2])
    assert app.close_normally()

    saved = app.session()
    assert (saved["excel_file_path"], saved["selected_recipients"]) == ("", [])
    assert saved["column_mapping"] == dict.fromkeys(constants.USUAL_COLUMNS) | {"identifier_logic": "OR"}
    assert saved["subject_template"] == office.flow_subject
    assert saved["attachment_folder"] == office.flow_folder.as_posix()


@pins_today(gap="G209", closes_in="not decided", note="matters once Change 8 is built")
def test_save_without_outlook_forgets_the_mailbox(app, outlook):
    """
    Pins today's behaviour — G209; change only through the Brief. The session names the second mailbox; a window that
    could not connect to Outlook saves the session, and then it names none.
    """
    outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    outlook.refuse_connection()

    app = app.restart("yes")
    assert app.online_text() == "⚠ Outlook not available — click Refresh to retry"
    assert app.session()["selected_account"] == SECOND_ADDRESS
    app.fire_auto_save()

    assert app.session()["selected_account"] == ""
