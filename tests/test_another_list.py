"""
FILE: tests/test_another_list.py

PURPOSE: What becomes of the last run on the Send tab, and of the clients whose email failed, when another list, a
         profile or a new session is opened; and that no send button starts anything while the list or the client folder
         is still being read (plan of 1.1, Section 10.6).

CONTAINS:
- the words of that plan, Section 7, which these checks need, typed in full
- a workbook that holds both lists; the ways to leave the list on the screen; what stands in the window
- the checks of Section 10.6, in its order: another list, then a reading. Three more say that they are not in its list

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `data_folder`
- tests/support/    → the driver of the window, the pretend Outlook, the made-up office, the titles of the boxes

USED BY:
- pytest; sub-phase 1.1, step .3, No. 5 of its locked order

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. The other list, the audit campaign, has five clients. A row is the place of a client in the list,
  counted from 0.
- "Failed clients left" is a run in which the emails to Bharat and Eshan (rows 1 and 4) failed, and Outlook would take
  them now. "Waiting" is a run that was cancelled after two emails.
- The steps on the Excel tab begin with a click on that tab, as a person makes them. Load Profile and New Session stand
  in the menus, so there the Send tab stays in front.
- A box that nobody has announced fails its check by itself (tests/conftest.py).
- The marker pins_today stands where a check leans on a known fault that a later repair takes away: then it changes too.

CHANGE LOG:
| Date       | Change  | Why                                                                                       |
|------------|---------|-------------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1, step .2: a button left over from one list must never send to another (G47, |
|            |         | G48), and no client goes without the own files because a folder is half read (G65)        |
| 02-01-2027 | Changed | The coverage pass: what the Send tab shows straight after the step; a profile whose       |
|            |         | workbook is gone; a list read from another column; the first list of a window             |
"""

# Group 1: Python standard library
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any, NamedTuple

# Group 2: Third-party libraries
import pytest
from PyQt5.QtWidgets import QWidget

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness
from support.dialog_guard import DialogGuard
from support.dummy_office import DummyOffice
from support.fake_outlook import FakeMailItem, FakeOutlook

pins_today = pytest.mark.pins_today

# =============================================================================
# THE WORDS (plan of 1.1, Section 7)
# =============================================================================
# 14, and its form behind the questions of the other two ways
BEFORE_ANOTHER_LIST = (
    "2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\n"
    "If you open another list, the app can no longer offer them for Retry. Open it anyway?"
)
BEFORE_A_PROFILE = (
    "Load profile from:\naudit.json\n\nThis will replace your current settings.\nContinue?\n\n"
    "2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\n"
    "If you go on, the app can no longer offer them for Retry."
)
BEFORE_A_NEW_SESSION = (
    "This will clear all current data. Continue?\n\n"
    "2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\n"
    "If you go on, the app can no longer offer them for Retry."
)

# 6 and 7; the first sentence of each stands in the status line of the Send tab meanwhile
LIST_IS_BEING_READ = "The Excel file is still being read."
LIST_IS_BEING_READ_MESSAGE = "The Excel file is still being read. Please try again in a moment."
FOLDER_IS_BEING_READ = "The client folder is still being read."
FOLDER_IS_BEING_READ_MESSAGE = (
    "The client folder is still being read. Please try again in a moment, so that no client's file is missing."
)

RESUME = "Resume Previous"
RETRY_BOTH = "↻ Retry 2 Failed"

# =============================================================================
# THE TWO CAMPAIGNS, AND THE EMAIL EACH CLIENT GETS (plan of 0.1, 9.1 and 9.2)
# =============================================================================
ALL_EIGHT = range(8)  # the rows of the flow list
FAILED = [1, 4]  # Bharat and Eshan
NOT_FAILED = [0, 2, 3, 5, 6, 7]

HEADINGS = ("Client Code", "Client Name", "Email")
OTHER_SHEET = "Audit"  # where a workbook holds the clients of the other list on a sheet of their own
START_BELOW = 11  # the row of their headings where they stand below the eight clients and an empty row


class Handed(NamedTuple):
    """One email as Outlook was handed it, and as the client finds it."""

    to: str
    subject: str
    letter: str
    files: list[str]


def flow_emails(office: DummyOffice, rows: Iterable[int], own_files: Iterable[str] = ("GSTR3B",)) -> list[Handed]:
    """What these rows of the flow list get: the own letter, the notice for everyone, the own files of these kinds."""
    emails = []
    for client in (office.flow_clients[row] for row in rows):
        name, code = client["Client Name"], client["Client Code"]
        letter = f"Dear {name},\nYour return is attached. Client code: {code}."
        files = [constants.NOTICE_FILE, *(f"{code}_{kind}.pdf" for kind in own_files)]
        emails.append(Handed(client["Email"], f"GST return for {name}", letter, files))
    return emails


def other_emails(office: DummyOffice) -> list[Handed]:
    """What the five clients of the other list get in its own campaign."""
    emails = []
    for client in office.other_clients:
        name, code = client["Client Name"], client["Client Code"]
        letter = f"Dear {name},\nPlease send the audit papers. Client code: {code}."
        files = [constants.OTHER_NOTICE, f"{code}_Audit.pdf"]
        emails.append(Handed(client["Email"], f"Audit papers for {name}", letter, files))
    return emails


def as_the_client_finds_it(item: FakeMailItem) -> Handed:
    """One email of the pretend Outlook, without what no client sees."""
    return Handed(item.to, item.subject, item.body_text, [file["name"] for file in item.attachments])


def handed(outlook: FakeOutlook) -> list[Handed]:
    """Every email that was really sent, in the order in which the app made them; one sent twice stands there twice."""
    return [as_the_client_finds_it(item) for item in outlook.items for _ in range(item.send_count)]


def displayed(outlook: FakeOutlook) -> list[Handed]:
    """The same for the emails that were only opened (Preview mode): no client gets them."""
    return [as_the_client_finds_it(item) for item in outlook.items for _ in range(item.display_count)]


# =============================================================================
# WHAT SEVERAL CHECKS DO
# =============================================================================
def add_the_other_clients(office: DummyOffice, where: str) -> None:
    """
    The office keeps both lists in the workbook of the flow list: the other clients stand on a sheet of their own,
    `behind` the first one or `in front` of it, or `below` the eight, with headings of their own. Excel was left with
    the eight in view.
    """
    clients = [tuple(client.values()) for client in office.other_clients]

    def add(book: Any) -> None:
        """WHAT: The change in Excel. CALLED BY: DummyOffice.edit_workbook(). RETURNS: Nothing."""
        flow_sheet = book.active
        if where == "below":
            sheet, rows = flow_sheet, [(), HEADINGS, *clients]  # () leaves one row empty
        else:
            sheet, rows = book.create_sheet(OTHER_SHEET, 0 if where == "in front" else 1), [HEADINGS, *clients]
        for row in rows:
            sheet.append(row)
        book.active = flow_sheet

    office.edit_workbook(office.flow_list, add)


def leave_failed_clients(app: AppHarness, office: DummyOffice, step: str = "") -> None:
    """Failed clients left, in a workbook that also holds what this step needs."""
    where = {"another sheet": "behind", "another start": "below"}.get(step)
    if where is not None:
        add_the_other_clients(office, where)
    app.ready_to_send()
    if where == "below":  # read from row 1, whoever stands below is a client as well
        app.tick(ALL_EIGHT)
        app.open_send_tab()
    app.run_with_failures(FAILED)
    app.outlook.accept_everything()


def go_to(app: AppHarness, tab: QWidget) -> None:
    """A click on the name of this tab."""
    app.window.tab_widget.setCurrentWidget(tab)


def profile_without_its_workbook(office: DummyOffice) -> Path:
    """A profile with the letter and the files of the flow campaign, whose workbook is not there any more."""
    return office.write_profile(
        "flow.json",
        workbook=office.folder / "gone.xlsx",
        subject=office.flow_subject,
        body=office.flow_body,
        everyone=[office.notice_file],
        client_folder=office.flow_folder,
    )


def open_another_list(app: AppHarness, office: DummyOffice, step: str, answer: str) -> None:
    """One of the ways to leave the list on the screen; `answer` is for the question about the failed clients."""
    if "profile" not in step and step != "new session":
        go_to(app, app.window.tab_excel)
    if step == "another file":
        app.browse_list(office.other_list, answer=answer)
    elif step == "the same file chosen again":
        app.browse_list(office.flow_list, answer=answer)
    elif step == "dropped file":
        app.load_list(office.other_list, wait=False, answer=answer)
        app.wait_for_reads()
    elif step == "another sheet":
        app.choose_sheet(OTHER_SHEET, answer=answer)
    elif step == "another start":
        app.apply_start(START_BELOW, answer=answer)
    elif step == "another column":
        app.apply_start(1, 2, answer=answer)
    elif step == "profile":
        app.load_profile(office.other_profile, answer=answer)
    elif step == "profile without its workbook":  # the list on the screen stays
        app.dialogs.answer(constants.TITLE_EXCEL_FILE_NOT_FOUND, "ok")
        app.load_profile(profile_without_its_workbook(office), answer=answer)
    else:
        app.new_session(answer)


# The boxes each way brings, in their order, as title and text; a file window without its text
ASKED_BEFORE_ANOTHER_LIST = (constants.TITLE_FAILED_EMAILS_LEFT, BEFORE_ANOTHER_LIST)
BOXES_OF_A_STEP = {
    "another file": [(constants.TITLE_SELECT_EXCEL_FILE, ""), ASKED_BEFORE_ANOTHER_LIST],
    "dropped file": [ASKED_BEFORE_ANOTHER_LIST],
    "another sheet": [ASKED_BEFORE_ANOTHER_LIST],
    "another start": [ASKED_BEFORE_ANOTHER_LIST],
    "another column": [ASKED_BEFORE_ANOTHER_LIST],
    "profile": [(constants.TITLE_LOAD_PROFILE, ""), (constants.TITLE_LOAD_PROFILE_QUESTION, BEFORE_A_PROFILE)],
    "new session": [(constants.TITLE_NEW_SESSION_QUESTION, BEFORE_A_NEW_SESSION)],
}


# =============================================================================
# WHAT SEVERAL CHECKS READ
# =============================================================================
def boxes_since(dialogs: DialogGuard, already: int) -> list[tuple[str, str]]:
    """Title and text of every box that has come since `already` of them had; of a file window the title alone."""
    return [(box.title, "" if box.kind == "open file" else box.text) for box in dialogs.shown[already:]]


def on_offer(app: AppHarness) -> list[str]:
    """Which of Resume Previous and Retry Failed a person could click on the Send tab, by the words on them."""
    buttons = app.buttons()
    return [button["text"] for button in (buttons["resume"], buttons["retry"]) if button["shown"] and button["enabled"]]


def lines_about_a_run(app: AppHarness) -> list[str]:
    """What stands in the progress list, but for the line that says that Outlook is connected."""
    return [line for line in app.progress_lines() if line != "✓ Outlook connected"]


def saved(data_folder: Path) -> dict[str, bytes]:
    """The saved session and the record of the run, byte for byte; a file that is not there is left out."""
    files = [file for folder in ("sessions", "checkpoints") for file in sorted((data_folder / folder).glob("*"))]
    return {file.name: file.read_bytes() for file in files}


def what_stands(app: AppHarness, data_folder: Path) -> dict[str, Any]:
    """
    All that a No must leave as it was: the set-up, the Worksheet box and what can be used beside it, the Send tab, the
    saved files.
    """
    tab = app.window.tab_excel
    controls = tab.browse_btn, tab.reload_btn, tab.sheet_combo, tab.apply_offset_btn, tab.validate_btn
    return {
        **app.set_up(),
        "sheet": tab.sheet_combo.currentText(),
        "can be used": [control.isEnabled() for control in controls],
        "workbooks read so far": len(app.threads("workbook")),
        "tab in front": app.window.tab_widget.currentIndex(),
        "emails": app.emails(),
        "numbers": app.before_sending(),
        "status line": app.status_text(),
        "lines": [*app.progress_lines(), app.progress_summary()],
        "on offer": on_offer(app),
        "saved": saved(data_folder),
    }


# =============================================================================
# ANOTHER LIST, AND WHAT IS LEFT OF THE LAST RUN
# =============================================================================
@pytest.mark.parametrize(
    "step",
    [
        "another file",
        "the same file chosen again",
        "another sheet",
        "another start",
        "profile",
        "profile without its workbook",  # not in the plan's row; 8.8: after the Yes they go, whatever it brings
        "new session",
    ],
)
def test_leftovers_go_with_their_list(step, app, office, outlook, dialogs):
    """
    C31, Q34, Q35 (G47, G48): once another list is there, the Send tab shows nothing of the run before, neither Retry
    nor an email, a line or a number, and Start reaches the clients of the new list.
    """
    leave_failed_clients(app, office, step)
    numbers_of_the_last_run = app.progress_summary()

    open_another_list(app, office, step, "yes")
    # Nobody has opened the Send tab since (8.6, clear_leftovers)
    assert (app.emails(), on_offer(app), app.progress_lines()) == ([], [], [])
    assert (app.status_text(), app.before_sending()[0]) == ("Ready", "Recipients: 0")
    assert app.progress_summary() != numbers_of_the_last_run
    if step == "new session":
        app.load_list(office.other_list)
    is_flow_list = step in ("the same file chosen again", "profile without its workbook")
    if "profile" not in step and not is_flow_list:
        app.compose(office.other_subject, office.other_body)
        app.set_attachments([office.other_notice], office.other_folder)
    app.open_send_tab()

    emails = flow_emails(office, ALL_EIGHT) if is_flow_list else other_emails(office)
    count = len(emails)
    assert on_offer(app) == []
    assert app.progress_lines() == []
    assert app.before_sending() == [f"Recipients: {count}", f"With attachments: {count}", "✓ All have attachments"]
    assert app.status_text() == f"Ready: {count} emails to send"

    already = len(dialogs.shown)
    app.click_start()
    app.wait_run_end()
    assert boxes_since(dialogs, already) == [
        (constants.TITLE_CONFIRM_SEND, f"Are you sure you want to send {count} emails?"),
        (constants.TITLE_COMPLETE, f"Successfully sent {count} emails!"),
    ]
    assert handed(outlook) == flow_emails(office, NOT_FAILED) + emails


@pins_today(gap="G75", closes_in="1.2")
def test_left_clients_never_come_back(app, office, outlook, dialogs):
    """
    Q34, 8.6: the failed clients were left with a Yes. Neither a look at the other list in Preview mode nor the first
    list itself brings their Retry back, and nobody is asked about them a second time. (Pins today's behaviour in
    passing — G75; change only through the Brief: from 1.2 on the failed clients are remembered with their list.)
    """
    leave_failed_clients(app, office)
    app.ready_to_send("other", answer="yes")
    assert on_offer(app) == []

    app.set_preview_mode(True)
    app.click_start()
    app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
    assert displayed(outlook) == other_emails(office)
    assert on_offer(app) == []

    app.ready_to_send()
    assert app.set_up()["rows"] == office.flow_clients
    assert on_offer(app) == []
    assert dialogs.titles().count(constants.TITLE_FAILED_EMAILS_LEFT) == 1


def test_refresh_keeps_everything(app, office, outlook, dialogs):
    """
    Q35, P50: Refresh, and Apply with the numbers that hold already, read the same place again. Nobody is asked, the
    lines of the run stay, and Retry reaches both failed clients.
    """
    leave_failed_clients(app, office)
    lines, already = app.progress_lines(), len(dialogs.shown)

    go_to(app, app.window.tab_excel)
    app.refresh_list()
    app.apply_start(1, 1)
    app.open_send_tab()

    assert boxes_since(dialogs, already) == []
    assert app.progress_lines() == lines
    assert on_offer(app) == [RETRY_BOTH]
    app.click_retry()
    app.wait_run_end()
    assert handed(outlook) == flow_emails(office, NOT_FAILED) + flow_emails(office, FAILED)


@pytest.mark.parametrize(
    "what",
    [
        pytest.param("another sheet", marks=pins_today(gap="G42", closes_in="Change 12")),
        pytest.param(
            "a number typed and not applied", marks=pins_today(gap="G49", closes_in="Change 11", note="new question")
        ),
    ],
)
def test_refresh_that_reads_another_place_is_another_list(what, app, office, dialogs):
    """
    Q35, P50: Refresh reads the sheet that the Worksheet box names, also where the clients on the screen come from
    another one, and it reads from a row that was typed but never applied. Then it asks, and after a Yes the leftovers
    go, as with every other list. (Pins today's behaviour in passing — G42, G49; change only through the Brief: once
    Refresh always reads the place on the screen, there is nothing to ask.)
    """
    if what == "another sheet":
        add_the_other_clients(office, "in front")
        app.ready_to_send()
        # The app reads the sheet that was in view, and the box names the first one (G42)
        assert app.set_up()["rows"] == office.flow_clients
        assert app.window.tab_excel.sheet_combo.currentText() == OTHER_SHEET
        app.run_with_failures(FAILED)
    else:
        leave_failed_clients(app, office, "another start")
    go_to(app, app.window.tab_excel)
    if what == "a number typed and not applied":
        app.window.tab_excel.start_row_spin.setValue(START_BELOW)
    already = len(dialogs.shown)

    app.refresh_list(answer="yes")

    assert boxes_since(dialogs, already) == [ASKED_BEFORE_ANOTHER_LIST]
    assert app.set_up()["rows"] == office.other_clients
    app.open_send_tab()
    assert on_offer(app) == []
    assert app.progress_lines() == []
    assert app.status_text() == "Ready: 5 emails to send"


@pins_today(gap="G75", closes_in="1.2")
@pytest.mark.parametrize("answer", ["yes", "no"])
@pytest.mark.parametrize(
    "step",
    ["another file", "dropped file", "another sheet", "another start", "another column", "profile", "new session"],
)
def test_asks_before_failed_clients_are_left(step, answer, app, office, outlook, dialogs, data_folder):
    """
    Q34 (G47): one question names the clients who have no email yet, before anything is opened. A No leaves everything
    as it was, the Worksheet box included, and Retry still reaches both; after a Yes the new list is there. (Pins
    today's behaviour in passing — G75; change only through the Brief: the question says that the app forgets these
    clients, and that ends with 1.2.)
    """
    leave_failed_clients(app, office, step)
    if step not in ("profile", "new session"):
        go_to(app, app.window.tab_excel)
    before, already = what_stands(app, data_folder), len(dialogs.shown)

    open_another_list(app, office, step, answer)

    its_last_box = [(constants.TITLE_PROFILE_LOADED, "Profile loaded successfully!")]
    assert boxes_since(dialogs, already) == BOXES_OF_A_STEP[step] + (
        its_last_box if (step, answer) == ("profile", "yes") else []
    )
    if answer == "yes":
        names_and_addresses = [(client["Client Name"], client["Email"]) for client in office.flow_clients]
        its_rows = {
            "new session": [],
            "another column": [{"Client Name": name, "Email": address} for name, address in names_and_addresses],
        }
        assert app.set_up()["rows"] == its_rows.get(step, office.other_clients)
        return
    assert what_stands(app, data_folder) == before
    app.open_send_tab()
    app.click_retry()
    app.wait_run_end()
    assert handed(outlook) == flow_emails(office, NOT_FAILED) + flow_emails(office, FAILED)


@pytest.mark.parametrize("story", ["no run", "a complete run", "waiting only", "failed and then sent"])
def test_nobody_is_asked_without_failed_clients(story, app, office, outlook, dialogs):
    """
    Q34, 8.6: nobody has an email that failed, so the other list is opened without a question; the lines and the buttons
    of the last run go all the same.
    """
    app.ready_to_send()
    if story == "a complete run":
        app.click_start()
        app.wait_run_end()
    elif story == "waiting only":
        app.run_cancelled_after(2)
    elif story == "failed and then sent":
        app.run_with_failures(FAILED)
        outlook.accept_everything()
        app.click_retry()
        app.wait_run_end()
    go_to(app, app.window.tab_excel)
    already = len(dialogs.shown)

    app.browse_list(office.other_list)

    assert boxes_since(dialogs, already) == [(constants.TITLE_SELECT_EXCEL_FILE, "")]
    assert app.set_up()["rows"] == office.other_clients
    assert (lines_about_a_run(app), on_offer(app)) == ([], [])


def test_first_list_of_a_window_takes_nothing_away(app, office):
    """
    8.7 (not in the plan's list): the first list after a start is no other list. At a restart the app connects and reads
    the list at the same time, and the line about Outlook must not vanish because the list came second.
    """
    app.connect_outlook()
    app.load_list(office.flow_list)
    app.open_send_tab()
    assert app.progress_lines() == ["✓ Outlook connected"]


@pins_today(gap="G66", closes_in="not decided")
def test_nobody_is_asked_while_a_list_is_being_read(app, office, dialogs):
    """
    8.7 (not in the plan's list): a file that is dropped while a Refresh is still reading is passed over, so nobody is
    asked about the failed clients either, and they stay on offer. (Pins today's behaviour in passing — G66; change only
    through the Brief: nobody is told that the file was passed over.)
    """
    leave_failed_clients(app, office)
    go_to(app, app.window.tab_excel)
    reading = app.hold_next_load()
    app.refresh_list(wait=False)
    reading.wait_until_reached()
    already = len(dialogs.shown)

    app.load_list(office.other_list, wait=False)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert boxes_since(dialogs, already) == []
    assert app.set_up()["rows"] == office.flow_clients
    assert on_offer(app) == [RETRY_BOTH]


def test_list_that_cannot_be_opened_leaves_everything(app, office, outlook, dialogs, data_folder):
    """
    Q34, 8.7: Eshan is not ticked any more, and is named all the same. After the Yes the file turns out to be no
    workbook: the list, the ticks and the last run stay, a Refresh still counts as one of the same list, and Retry
    reaches both failed clients.
    """
    leave_failed_clients(app, office)
    app.tick([0, 1, 2, 3, 5, 6, 7])
    damaged = office.folder / "damaged.xlsx"
    damaged.write_text("this is no workbook", encoding="utf-8")
    go_to(app, app.window.tab_excel)
    before, already = what_stands(app, data_folder), len(dialogs.shown)

    dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")
    app.browse_list(damaged, answer="yes")

    *first_two, error = boxes_since(dialogs, already)
    assert first_two == BOXES_OF_A_STEP["another file"]
    assert error[0] == constants.TITLE_ERROR_LOADING_FILE
    one_more_try = {"workbooks read so far": before["workbooks read so far"] + 1}
    assert what_stands(app, data_folder) == before | one_more_try

    app.refresh_list()
    app.tick_all()  # today Refresh does that by itself (G19), and this check is not about it
    app.open_send_tab()
    app.click_retry()
    app.wait_run_end()
    assert handed(outlook) == flow_emails(office, NOT_FAILED) + flow_emails(office, FAILED)


def test_unfinished_run_survives_another_list(app, office, outlook, dialogs):
    """
    C5, 8.6: six clients are waiting when a profile brings the other list, and nobody is asked about them, because their
    record stays. Back on the first list Resume is offered, its question names them, and they get their email.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.load_profile(office.other_profile)
    app.open_send_tab()
    app.ready_to_send()
    assert on_offer(app) == [RESUME]
    already = len(dialogs.shown)

    app.click_resume()
    app.wait_run_end()

    assert dialogs.titles()[already:] == [constants.TITLE_CONFIRM_RESUME, constants.TITLE_COMPLETE]
    question = dialogs.shown[already].text.splitlines()
    assert question[0] == "Send 6 emails to the clients who are still waiting?"
    assert question[-1] == "Next: chandra@example.com, deepak@example.com, eshan@example.com and 3 more"
    assert handed(outlook) == flow_emails(office, ALL_EIGHT)


@pytest.mark.parametrize("start", ["from the send tab", "from tab 3"])
def test_load_profile_ends_on_tab_1(start, app, office):
    """
    Q36 (G48): after Load Profile tab 1 is in front, whichever tab was; and the Send tab, opened again, holds the new
    campaign.
    """
    app.ready_to_send()
    if start == "from tab 3":
        go_to(app, app.window.tab_attachments)

    app.load_profile(office.other_profile)

    assert app.window.tab_widget.currentIndex() == 0
    app.open_send_tab()
    assert app.status_text() == "Ready: 5 emails to send"
    new = other_emails(office)
    assert [(email.to, email.subject) for email in app.emails()] == [([email.to], email.subject) for email in new]
    assert [app.file_names(row) for row in range(5)] == [email.files for email in new]


# =============================================================================
# NOTHING IS SENT WHILE THE LIST OR THE CLIENT FOLDER IS BEING READ
# =============================================================================
def prepare(app: AppHarness, button: str) -> tuple[Callable[..., None], list[int]]:
    """Brings the Send tab to the moment in which this button can be used. Returns its click, and whom it reaches."""
    if button == "resume":
        app.run_cancelled_after(2)
        return app.click_resume, [2, 3, 4, 5, 6, 7]
    if button == "retry":
        app.run_with_failures(FAILED)
        app.outlook.accept_everything()
        return app.click_retry, FAILED
    return (app.click_start, list(ALL_EIGHT)) if button == "start" else (app.click_test_email, [0])


@pytest.mark.parametrize("reading", ["list", "client folder", "client folder switched off"])
@pytest.mark.parametrize("button", ["start", "resume", "retry", "test email"])
def test_send_buttons_wait(button, reading, app, office, outlook, dialogs, data_folder):
    """
    C31, Q30 (G48, G65): while a Refresh or a Rescan is reading, each send button only says so, also when the clients'
    files have been switched off meanwhile. Afterwards the same click works, with the files that were read.
    """
    app.ready_to_send()
    click, rows = prepare(app, button)
    if reading == "list":
        hold = app.hold_next_load()
        app.refresh_list(wait=False)
        line, message, own_files = LIST_IS_BEING_READ, LIST_IS_BEING_READ_MESSAGE, ["GSTR3B"]
    else:
        # One new file for everybody: so it shows whether the emails know what this Rescan has found
        codes = [client["Client Code"] for client in office.flow_clients]
        office.write_files(constants.FLOW_FOLDER, [f"{code}_Annexure.pdf" for code in codes])
        hold = app.hold_next_scan()
        app.rescan(wait=False)
        line, message, own_files = FOLDER_IS_BEING_READ, FOLDER_IS_BEING_READ_MESSAGE, ["Annexure", "GSTR3B"]
    hold.wait_until_reached()
    if reading == "client folder switched off":
        app.switch_files(client_files=False)
        own_files = []
    app.open_send_tab()
    assert app.status_text() == line
    already, sent_before = len(dialogs.shown), handed(outlook)
    before = on_offer(app), app.worker, saved(data_folder)

    dialogs.answer(constants.TITLE_PLEASE_WAIT, "ok")
    click(answer=None)

    assert boxes_since(dialogs, already) == [(constants.TITLE_PLEASE_WAIT, message)]
    assert handed(outlook) == sent_before
    assert (on_offer(app), app.worker, saved(data_folder)) == before  # no run has begun, and nothing was saved
    assert app.status_text() == line

    hold.release()
    app.wait_for_reads()
    click()
    if button == "test email":
        app.wait_test_email_end()
        [own] = flow_emails(office, rows, own_files)
        expected = [own._replace(to=constants.OFFICE_MAILBOX[1], subject=f"[TEST] {own.subject}")]
    else:
        app.wait_run_end()
        expected = flow_emails(office, rows, own_files)
    assert handed(outlook)[len(sent_before) :] == expected


def test_profile_is_waited_for_until_both_are_read(app, office, outlook, dialogs):
    """
    8.8 (not in the plan's list; G50, G65): a profile brings its list and its folder at once. The status line and a
    click on Start name the list first and the folder second; then the new campaign goes out, with everybody's own file.
    """
    app.ready_to_send()
    loading, scanning = app.hold_next_load(), app.hold_next_scan()
    app.load_profile(office.other_profile, wait=False)
    loading.wait_until_reached()
    scanning.wait_until_reached()
    app.open_send_tab()
    already = len(dialogs.shown)
    dialogs.answer(constants.TITLE_PLEASE_WAIT, "ok", times=2)

    assert app.status_text() == LIST_IS_BEING_READ
    app.click_start(answer=None)
    loading.release()
    app.wait_for_list(office.other_list)
    assert app.status_text() == FOLDER_IS_BEING_READ
    app.click_start(answer=None)
    scanning.release()
    app.wait_for_reads()

    assert boxes_since(dialogs, already) == [
        (constants.TITLE_PLEASE_WAIT, LIST_IS_BEING_READ_MESSAGE),
        (constants.TITLE_PLEASE_WAIT, FOLDER_IS_BEING_READ_MESSAGE),
    ]
    assert app.status_text() == "Ready: 5 emails to send"
    app.click_start()
    app.wait_run_end()
    assert handed(outlook) == other_emails(office)
