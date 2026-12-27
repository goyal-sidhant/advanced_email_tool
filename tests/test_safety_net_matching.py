"""
FILE: tests/test_safety_net_matching.py

PURPOSE: Writes down which client gets which files in version 1.8.0, known faults included (plan of 0.1, T4,
         Section 10.9).

CONTAINS:
- what several checks need: small lists, what a client gets, the lines of the Attachments tab, and what a person does
  there that the driver has no name for (a drop, a right click, the Enter key)
- the checks of Section 10.9, in its order: which names belong to a client; two codes for one client; the match line;
  a reading of the folder that is still going; a folder that cannot be read; cells that hold no plain code; which
  files are taken; the files for everyone; Test Matching; the match report and the size of the files
- checks the plan does not name

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the made-up office, the titles of the boxes
- the app itself, nearly always through its window: core/attachment_matcher.py, core/email_builder.py,
  utils/file_utils.py, ui/tab_attachments.py, ui/components/file_list.py. Its modules are loaded inside a test

USED BY:
- pytest

HOW TO READ IT:
- A check begins with an empty window and sets up only what its row in the plan names; "Office ready" is
  app.ready_to_send(). A row is the place of a client in the list, counted from 0.
- "Gets" is what stands in the email the Send tab holds for a client, "handed" what the pretend Outlook was given.
- A client's own files are compared sorted, because the app does not sort them, and as lists, never as sets, because a
  name that stands there twice must be seen.
- A box nobody has announced fails its test by itself (the fence). Where a row says "no box", the check says so too.
- A check with the marker pins_today writes down a known fault. The change that repairs it replaces the check.

CHANGE LOG:
| Date       | Change  | Why                                                                     |
|------------|---------|-------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part D: a later change must not move a file to another   |
|            |         | client, or away from its own, without anybody noticing                  |
"""

# Group 1: Python standard library
import contextlib
import ctypes
import os
import shutil
from ctypes import wintypes
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5.QtCore import QMimeData, QPoint, QPointF, Qt, QUrl
from PyQt5.QtGui import QContextMenuEvent, QDragEnterEvent, QDropEvent
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants
from support.fake_outlook import plain_text
from support.hold import wait_until

pins_today = pytest.mark.pins_today

HEADINGS = ("Client Code", "Client Name", "Email")
HEADINGS_WITH_TYPE = ("Client Code", "Return Type", "Client Name", "Email")
BOTH_CODES = {"identifier2": "Return Type", "identifier_logic": "AND"}  # Identifier 1 stays the Client Code

ALL_EIGHT = range(8)
OWN_FILE = {row: [f"{201 + row}_GSTR3B.pdf"] for row in ALL_EIGHT}  # the flow list with the flow folder
NO_FILE = {row: [] for row in ALL_EIGHT}
NOTICE = constants.NOTICE_FILE

# The letter of a check whose row names none (plan, 10.1)
SUBJECT = "Reminder"
LETTER = "<p>Please reply.</p>"

# What Windows is told by CreateFileW and SetFileAttributesW (its own numbers)
GENERIC_READ = 0x80000000
SHARED_WITH_NOBODY = 0
OPEN_EXISTING = 3
HIDDEN = 2

SIGN_OF_A_LONG_PATH = "\\\\?\\"  # what Windows wants in front of a path that is longer than it usually allows
SIZE_LIMIT_BYTES = 1000  # in the place of the app's 25 MB

NO_BOXES = ("open file", "open files", "folder", "save file", "menu")  # what the guard notes besides (plan, 10.1)


# =============================================================================
# WHAT SEVERAL CHECKS NEED: LISTS AND FILES
# =============================================================================
def one_client(office, code):
    """A list of one client, Asha Traders, with this in the cell of the code."""
    return office.write_list("one_client.xlsx", HEADINGS, [(code, "Asha Traders", "asha@example.com")])


def list_of_101_and_abc77(office):
    """A code that is a number, and one in small letters with a space before and behind it."""
    rows = [(101, "Asha Traders", "asha@example.com"), (" abc77 ", "Gopal Agencies", "gopal@example.com")]
    return office.write_list("two_codes.xlsx", HEADINGS, rows)


FILES_OF_101 = ["101_a.pdf", "Challan_20261010.pdf", "X101.PDF"]
WITH_THE_OLD_ONE = ["101_a.pdf", "101_old.pdf", "Challan_20261010.pdf", "X101.PDF"]  # that lies in the subfolder old


def folder_of_101_and_abc77(office, *more):
    """Three files with 101 in their names, one with ABC77, one with 77 alone; and those named besides."""
    return office.write_files("two_codes", [*FILES_OF_101, "ABC77_b.PDF", "77.pdf", *more])


def without_207_and_208(office):
    """The flow folder without the files of the last two clients. Returns it."""
    for row in (6, 7):
        (office.flow_folder / OWN_FILE[row][0]).unlink()
    return office.flow_folder


def files_in(folder, with_subfolders=False):
    """The paths of the files that lie in this folder."""
    return [path for path in (folder.rglob("*") if with_subfolders else folder.iterdir()) if path.is_file()]


# =============================================================================
# WHAT SEVERAL CHECKS NEED: WHAT CAN BE SEEN
# =============================================================================
def gets(app, everyone=0):
    """
    The names of the files in the email the Send tab holds for each row: the first `everyone` of them as they stand
    there, because they are those for everyone, and the client's own sorted.
    """
    files = {email.row_index: app.file_names(email.row_index) for email in app.emails()}
    return {row: [*names[:everyone], *sorted(names[everyone:])] for row, names in files.items()}


def handed(app, begin=0):
    """
    The names of the files handed to Outlook for each row, from the email number `begin` on; a client is known by the
    address. Fails when an email went out more than once or not at all, or when a client has two.
    """
    items = app.outlook.items[begin:]
    assert [item.send_count for item in items] == [1] * len(items)
    row_of = {client["Email"]: row for row, client in enumerate(app.window.tab_excel.get_data())}
    files = {row_of[item.to]: [file["name"] for file in item.attachments] for item in items}
    assert len(files) == len(items)
    return files


def with_the_notice(files):
    """The same files of each client, with the notice for everyone in front."""
    return {row: [NOTICE, *names] for row, names in files.items()}


def folder_line(app):
    """The line under the Folder box."""
    return app.window.tab_attachments.scan_status_label.text()


def found(count, files):
    """That line after a reading that has taken in so many files; the size is what these files need on the disk."""
    size = sum(file.stat().st_size for file in files)
    assert size < 1024  # above that the app writes KB
    return f"Found {count} files ({size} B). Use 'Rescan' to refresh."


def match_line(app):
    """The line that says how many of the codes have a file."""
    return app.window.tab_attachments.stats_label.text()


def all_matched(count):
    """The match line when every code has a file."""
    return f"<b>{count}/{count}</b> identifiers matched (100%) ✓"


def red_line(app):
    """The red line about codes without a file; None while a person does not see it."""
    tab = app.window.tab_attachments
    return tab.unmatched_label.text() if tab.unmatched_label.isVisibleTo(tab) else None


def boxes(dialogs):
    """The titles of the boxes so far, without file windows and menus."""
    return [box.title for box in dialogs.shown if box.kind not in NO_BOXES]


def last_box(dialogs):
    """The title and the text of the box that came last."""
    return dialogs.shown[-1].title, dialogs.shown[-1].text


def warnings_in_the_log(app):
    """The lines of the app's log that are a warning or an error."""
    return [line for line in app.app_log() if " - WARNING - " in line or " - ERROR - " in line]


def matched_files(app):
    """The list of Test Matching: its title as a person reads it, its lines, and the count beside the title."""
    shown = app.window.tab_attachments.matched_files_list
    lines = [shown.list_widget.item(line).text() for line in range(shown.list_widget.count())]
    return plain_text(shown.title_label.text()), lines, shown.count_label.text()


def sheet_of(workbook, title):
    """One sheet of a saved report, row by row."""
    return [[cell.value for cell in row] for row in openpyxl.load_workbook(workbook)[title].iter_rows()]


# =============================================================================
# WHAT SEVERAL CHECKS NEED: WHAT A PERSON DOES ON THE ATTACHMENTS TAB
# =============================================================================
def click(app, button):
    """A click on a button or box of the Attachments tab, after a look whether a person could make it now."""
    assert button.isVisibleTo(app.window.tab_attachments), f"`{button.text()}` is not shown"
    assert button.isEnabled(), f"`{button.text()}` is greyed out"
    button.click()


def view_list(app, dialogs):
    """A click on View List beside the red line. Returns the lines of the box it opens."""
    dialogs.answer(constants.TITLE_UNMATCHED_IDENTIFIERS, "ok")
    click(app, app.window.tab_attachments.view_unmatched_btn)
    title, text = last_box(dialogs)
    assert title == constants.TITLE_UNMATCHED_IDENTIFIERS
    return text.splitlines()


def drop(path, file_list):
    """Drops a file from Explorer on a list of files. Asks first whether the list takes it, as Qt does."""
    files = QMimeData()  # kept in hand here: neither event owns it
    files.setUrls([QUrl.fromLocalFile(str(path))])
    question = QDragEnterEvent(QPoint(5, 5), Qt.CopyAction, files, Qt.LeftButton, Qt.NoModifier)
    file_list.dragEnterEvent(question)
    assert file_list.acceptDrops() and question.isAccepted(), "the list takes no files"
    file_list.dropEvent(QDropEvent(QPointF(5, 5), Qt.CopyAction, files, Qt.LeftButton, Qt.NoModifier))


def right_click(app, name, entry):
    """A right click on this file in the list of Test Matching, and a click on this entry of the menu that opens."""
    lines = app.window.tab_attachments.matched_files_list.list_widget
    [line] = [line for line in map(lines.item, range(lines.count())) if Path(line.data(Qt.UserRole)).name == name]
    lines.setCurrentItem(line)
    app.dialogs.answer_menu(entry)
    place = lines.visualItemRect(line).center()
    event = QContextMenuEvent(QContextMenuEvent.Mouse, place, lines.viewport().mapToGlobal(place))
    QApplication.sendEvent(lines.viewport(), event)


def match_by_enter(app, code):
    """Types a code into Test Matching and presses Enter."""
    box = app.window.tab_attachments.test_input
    box.setText(code)
    QTest.keyClick(box, Qt.Key_Return)


@contextlib.contextmanager
def held_by_another_program(path):
    """Holds a file open for itself alone, as Excel holds a workbook: nobody else can open it meanwhile."""
    windows = ctypes.WinDLL("kernel32", use_last_error=True)
    windows.CreateFileW.restype = wintypes.HANDLE
    windows.CloseHandle.argtypes = [wintypes.HANDLE]
    handles = []

    def is_held():
        handle = windows.CreateFileW(str(path), GENERIC_READ, SHARED_WITH_NOBODY, None, OPEN_EXISTING, 0, None)
        if handle != wintypes.HANDLE(-1).value:
            handles.append(handle)
        return bool(handles)

    wait_until(is_held, f"{path.name}, which somebody else has open")  # such as the PC's virus scanner, for a moment
    try:
        yield
    finally:
        windows.CloseHandle(*handles)


# =============================================================================
# WHICH NAMES BELONG TO A CLIENT
# =============================================================================
@pins_today(gap="G11", closes_in="accepted")
def test_code_anywhere_in_the_name_ignoring_capitals(app, office):
    """
    Pins today's behaviour — G11; change only through the Brief. R22: a file belongs to a client whose code stands
    anywhere in its name, whatever the capitals; so 101 picks up a date as well. Spaces around the code do not count.
    """
    app.load_list(list_of_101_and_abc77(office))
    assert app.window.tab_excel.get_data()[1]["Client Code"] == " abc77 "
    app.set_attachments(client_folder=folder_of_101_and_abc77(office))
    app.open_send_tab()

    assert gets(app) == {0: FILES_OF_101, 1: ["ABC77_b.PDF"]}


def test_folder_names_never_count(app, office):
    """R22: a file does not belong to a client because it lies in a folder named after the code."""
    app.load_list(one_client(office, 101))
    folder = office.write_files("named_after_clients", ["101/summary.pdf"])
    app.set_attachments(client_folder=folder, recursive=True)
    app.open_send_tab()

    assert folder_line(app) == found(1, [folder / "101" / "summary.pdf"])  # so the file was read
    assert gets(app) == {0: []}


@pytest.mark.parametrize("ticked", ["off", "on"])
def test_subfolders_only_when_ticked(ticked, app, office):
    """R24: files in subfolders are read only while "Include subfolders" is ticked, which it is not at the start."""
    folder, box = folder_of_101_and_abc77(office, "old/101_old.pdf"), app.window.tab_attachments.recursive_check
    app.load_list(list_of_101_and_abc77(office))
    assert not box.isChecked()
    if ticked == "on":
        click(app, box)
    app.browse_folder(folder)
    app.open_send_tab()

    if ticked == "off":
        assert folder_line(app) == found(5, files_in(folder))
        assert gets(app)[0] == FILES_OF_101
    else:
        assert folder_line(app) == found(6, files_in(folder, with_subfolders=True))
        assert gets(app)[0] == WITH_THE_OLD_ONE


@pytest.mark.parametrize(
    "path",
    [
        "240 characters",
        pytest.param("241 characters", marks=pins_today(gap="G102", closes_in="not decided")),
        "on a server",
    ],
)
def test_client_folder_with_a_long_path(path, app, office, outlook, tmp_path):
    """
    R28: the app puts the sign Windows wants in front of a folder's path of more than 240 characters. (`241 characters`
    pins today's behaviour — G102; change only through the Brief: Outlook is handed the path in that form.)
    """
    from utils.file_utils import ensure_extended_path

    if path == "on a server":  # the function alone: no server is contacted
        server = "\\\\server\\share\\"
        at_the_limit, above_it = (server + "d" * (length - len(server)) for length in (240, 241))
        with_the_sign = "\\\\?\\UNC\\server\\share\\" + "d" * (241 - len(server))
        assert ensure_extended_path(at_the_limit) == at_the_limit
        assert ensure_extended_path(above_it) == with_the_sign
        assert ensure_extended_path(with_the_sign) == with_the_sign
        return

    is_long = path == "241 characters"
    # ASSUMPTION(28-12-2026): the folder pytest gives this test has a path of at most 238 characters
    folder = tmp_path / ("d" * ((241 if is_long else 240) - len(str(tmp_path)) - 1))
    folder.mkdir()
    file = f"{folder}\\201_{'long_' * 10 if is_long else ''}GSTR3B.pdf"
    Path(SIGN_OF_A_LONG_PATH + file).write_text("made-up", encoding="utf-8")
    assert (len(str(folder)), len(file) > 260) == ((241, True) if is_long else (240, False))

    app.load_list(office.flow_list)
    app.compose(office.flow_subject, office.flow_body)
    app.tick([0])
    app.browse_folder(folder)
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    [item] = outlook.items
    assert (item.to, item.send_count) == ("asha@example.com", 1)
    assert [file["path"] for file in item.attachments] == [SIGN_OF_A_LONG_PATH + file if is_long else file]


@pins_today(gap="G17", closes_in="not decided")
def test_subfolder_tick_counts_only_after_rescan(app, office):
    """
    Pins today's behaviour — G17; change only through the Brief. The tick taken away changes nothing until Rescan: a
    file from a subfolder still goes out, although the box says that subfolders are left out.
    """
    folder, box = folder_of_101_and_abc77(office, "old/101_old.pdf"), app.window.tab_attachments.recursive_check
    app.load_list(list_of_101_and_abc77(office))
    app.set_attachments(client_folder=folder, recursive=True)

    click(app, box)
    app.wait_for_reads()
    app.open_send_tab()
    assert not box.isChecked()
    assert folder_line(app) == found(6, files_in(folder, with_subfolders=True))
    assert gets(app)[0] == WITH_THE_OLD_ONE

    app.rescan()
    app.open_send_tab()
    assert folder_line(app) == found(5, files_in(folder))
    assert gets(app)[0] == FILES_OF_101


def test_file_added_after_the_read_needs_a_rescan(app, office, dialogs):
    """Feature F11, R24: the folder is read once; a file put into it later goes along only after Rescan."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    office.write_files(constants.FLOW_FOLDER, ["201_late.pdf"])
    app.open_send_tab()
    assert gets(app)[0] == ["201_GSTR3B.pdf"]
    assert boxes(dialogs) == []

    app.rescan()
    app.open_send_tab()
    assert gets(app)[0] == ["201_GSTR3B.pdf", "201_late.pdf"]


# =============================================================================
# TWO CODES FOR ONE CLIENT, AND THE MATCH LINE
# =============================================================================
@pins_today(gap="G12", closes_in="not decided")
@pytest.mark.parametrize("empty", ["second empty", "first empty"])
def test_and_with_one_code_empty_uses_the_other_alone(empty, app, office):
    """
    Pins today's behaviour — G12; change only through the Brief. R23: with AND, a client with one empty code gets every
    file that holds the other one; with only a Return Type these are the files of other clients.
    """
    clients = [
        (201, "GSTR3B", "Asha Traders", "asha@example.com"),
        (203, None, "Chandra Motors", "chandra@example.com"),
        (None, "GSTR1", "Isha Stores", "isha@example.com"),
    ]
    files = ["201_GSTR3B.pdf", "201_GSTR1.pdf", "202_GSTR1.pdf", "203_GSTR3B.pdf", "203_GSTR1.pdf"]
    app.load_list(office.write_list("with_type.xlsx", HEADINGS_WITH_TYPE, clients), BOTH_CODES)
    app.set_attachments(client_folder=office.write_files("with_type", files))
    app.open_send_tab()

    assert gets(app)[0] == ["201_GSTR3B.pdf"]  # so AND is in force: with OR the other two would get the same as here
    if empty == "second empty":
        assert gets(app)[1] == ["203_GSTR1.pdf", "203_GSTR3B.pdf"]
    else:
        assert gets(app)[2] == ["201_GSTR1.pdf", "202_GSTR1.pdf", "203_GSTR1.pdf"]


@pins_today(gap="G15", closes_in="not decided")
def test_statistics_count_each_code_alone(app, office):
    """
    Pins today's behaviour — G15; change only through the Brief. The match line counts three codes, not two clients, and
    says 100% although one client gets no file.
    """
    clients = [(101, "GST", "Asha Traders", "asha@example.com"), (202, "GST", "Bharat Steels", "bharat@example.com")]
    app.load_list(office.write_list("with_type.xlsx", HEADINGS_WITH_TYPE, clients), BOTH_CODES)
    app.set_attachments(client_folder=office.write_files("with_type", ["101_GST.pdf", "202_ITR.pdf"]))
    app.open_send_tab()

    assert match_line(app) == all_matched(3)
    assert gets(app) == {0: ["101_GST.pdf"], 1: []}


@pytest.mark.parametrize("files", ["all", "two missing"])
def test_match_line_and_its_list(files, app, office, dialogs):
    """Feature F11: how many codes have a file; and when some have none, a red line with their list."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder if files == "all" else without_207_and_208(office))

    if files == "all":
        assert match_line(app) == all_matched(8)
        assert red_line(app) is None
    else:
        assert match_line(app).startswith("<b>6/8</b> identifiers matched (75%)")
        assert match_line(app).endswith("2 unmatched</span>")
        assert red_line(app) == "2 identifier(s) have NO matching files"
        assert view_list(app, dialogs) == ["Identifiers with NO matching files:", "", "1. 207", "2. 208"]


@pins_today(gap="G118", closes_in="not decided")
def test_without_a_code_column_nobody_gets_a_client_file(app, office, tmp_path):
    """
    Pins today's behaviour — G118; change only through the Brief. Once no column of codes is chosen, nobody gets a file
    of the own, but the match line and the report go on as if everybody did.
    """
    app.ready_to_send()
    app.choose_columns(identifier=None)
    app.open_send_tab()
    assert gets(app, everyone=1) == with_the_notice(NO_FILE)
    assert match_line(app) == all_matched(8)

    report = tmp_path / "match_report.xlsx"
    app.match_report(report)
    lines = sheet_of(report, "Match Details")[1:]
    assert [(code, count, names) for code, count, _size, names in lines] == [
        (str(201 + row), 1, OWN_FILE[row][0]) for row in ALL_EIGHT
    ]


# =============================================================================
# A READING OF THE FOLDER THAT IS STILL GOING
# =============================================================================
@pins_today(gap="G14", closes_in="not decided")
@pytest.mark.parametrize(
    "codes", ["one code", pytest.param("two codes with AND", marks=pins_today(gap="G12", closes_in="not decided"))]
)
def test_answers_given_during_a_rescan_are_kept(codes, app, office):
    """
    Pins today's behaviour — G14; change only through the Brief. Whoever looks for a client's files during a Rescan
    finds none, and the app remembers that when the folder has been read to its end. (With AND an answer for two codes
    together is not remembered, but one for a single code is: G12.)
    """
    if codes == "one code":
        app.load_list(office.flow_list)
        folder, own_files = office.flow_folder, OWN_FILE
    else:
        clients = [(201, "GST", "Asha Traders", "asha@example.com"), (202, None, "Bharat Steels", "bharat@example.com")]
        app.load_list(office.write_list("with_type.xlsx", HEADINGS_WITH_TYPE, clients), BOTH_CODES)
        folder = office.write_files("with_type", ["201_GST.pdf", "202_GST.pdf"])
        own_files = {0: ["201_GST.pdf"], 1: ["202_GST.pdf"]}
    app.set_attachments(client_folder=folder)

    reading = app.hold_next_scan()
    app.rescan()
    app.open_send_tab()
    assert gets(app) == {row: [] for row in own_files}

    reading.release()
    app.wait_for_reads()
    app.open_send_tab()
    assert folder_line(app) == found(len(own_files), files_in(folder))
    if codes == "one code":
        assert match_line(app).startswith("<b>0/8</b> identifiers matched (0%)")
        assert gets(app) == NO_FILE
    else:
        assert gets(app) == {0: ["201_GST.pdf"], 1: []}

    app.rescan()
    app.open_send_tab()
    assert gets(app) == own_files


FIRST_THREE = {row: OWN_FILE[row] if row < 3 else [] for row in ALL_EIGHT}  # as far as the held reading has come


def begin_to_read_the_flow_folder(app, office):
    """
    The flow list, Outlook, the notice for everyone; then the first reading of the flow folder, held after the files of
    201 to 203, and the Send tab. Returns the hold.
    """
    app.load_list(office.flow_list)
    app.compose(SUBJECT, LETTER)
    app.connect_outlook()
    app.set_attachments([office.notice_file])
    reading = app.hold_next_scan(after_files=3)
    app.browse_folder(office.flow_folder)
    app.open_send_tab()
    return reading


@pins_today(gap="G65", closes_in="1.1", note="question 3")
def test_emails_put_together_during_a_folder_read(app, office):
    """
    Pins today's behaviour — G65; change only through the Brief. A run can be started while the client folder is being
    read: the clients whose files were not read yet get their email without them, and the box says `Complete`.
    """
    begin_to_read_the_flow_folder(app, office)
    app.click_start()
    app.wait_run_end()

    assert folder_line(app) == "Scanning..."
    assert handed(app) == with_the_notice(FIRST_THREE)


@pins_today(gap="G14", closes_in="not decided")
def test_emails_stay_without_files_after_the_folder_has_been_read(app, office):
    """
    Pins today's behaviour — G14; change only through the Brief. The same when the run is started after the reading:
    what was found while it was going is remembered, also when the Send tab is opened again.
    """
    reading = begin_to_read_the_flow_folder(app, office)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert match_line(app).startswith("<b>3/8</b> identifiers matched (38%)")
    assert handed(app) == with_the_notice(FIRST_THREE)


@pins_today(gap="G65", closes_in="1.1", note="question 3")
def test_resume_during_a_folder_read_sends_without_the_files(app):
    """
    Pins today's behaviour — G65; change only through the Brief. After a restart the client folder is read again;
    Resume does not wait for it, and all it sends goes without the clients' own files.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.hold_next_scan()
    app = app.restart("yes")
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()

    assert folder_line(app) == "Scanning..."
    assert handed(app, begin=2) == {row: [NOTICE] for row in range(2, 8)}


@pins_today(gap="G50", closes_in="not decided")
@pytest.mark.parametrize(
    "after_files", [pytest.param(0, id="before the first file"), pytest.param(3, id="after three files")]
)
def test_profile_after_an_earlier_folder_leaves_clients_without_files(after_files, app, office):
    """
    Pins today's behaviour — G50; change only through the Brief. A profile brings a list and a folder at once. When the
    list comes first and an earlier folder was read before, the clients whose files are still to be read go without.
    """
    app.set_attachments(client_folder=office.flow_folder)
    loading, reading = app.hold_next_load(), app.hold_next_scan(after_files)
    app.load_profile(office.other_profile, wait=False)
    reading.wait_until_reached()
    loading.release()
    app.wait_for_list(office.other_list)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert folder_line(app) == found(5, files_in(office.other_folder))
    assert gets(app, everyone=1) == {
        row: [constants.OTHER_NOTICE, *([f"{301 + row}_Audit.pdf"] if row < after_files else [])] for row in range(5)
    }


@pins_today(gap="G63", closes_in="not decided")
def test_folder_chosen_during_a_read_is_never_read(app, office):
    """
    Pins today's behaviour — G63; change only through the Brief. The Folder box shows the folder chosen last, but the
    files in use are those of the one that was being read.
    """
    app.load_list(office.flow_list)
    reading = app.hold_next_scan()
    app.browse_folder(office.flow_folder)
    app.browse_folder(office.other_folder)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert app.set_up()["client_folder"] == office.other_folder.as_posix()
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE


@pins_today(gap="G63", closes_in="not decided")
def test_same_folder_chosen_again_during_a_read_loses_its_first_files(app, office):
    """
    Pins today's behaviour — G63; change only through the Brief. The folder that is being read is chosen once more: what
    had been read by then is thrown away and not read again.
    """
    app.load_list(office.flow_list)
    reading = app.hold_next_scan(after_files=3)
    app.browse_folder(office.flow_folder)
    app.browse_folder(office.flow_folder)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert folder_line(app) == found(5, files_in(office.flow_folder))  # five files, with the size of all eight
    assert gets(app) == {row: OWN_FILE[row] if row >= 3 else [] for row in ALL_EIGHT}


@pins_today(gap="G64", closes_in="not decided")
def test_new_session_during_a_folder_read_keeps_its_files(app, office):
    """
    Pins today's behaviour — G64; change only through the Brief. New Session empties the Folder box, but the reading
    goes on: the next list gets the files of a folder nobody has chosen, and Rescan does not take them away.
    """
    app.load_list(office.flow_list)
    reading = app.hold_next_scan()
    app.browse_folder(office.flow_folder)
    app.new_session()
    reading.release()
    app.wait_for_reads()
    app.load_list(office.flow_list)
    app.open_send_tab()
    assert app.set_up()["client_folder"] == ""
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE

    app.rescan()
    app.open_send_tab()
    assert folder_line(app) == "No directory set. Use 'Rescan' to refresh."
    assert gets(app) == OWN_FILE


# =============================================================================
# A FOLDER THAT CANNOT BE READ
# =============================================================================
@pins_today(gap="G97", closes_in="not decided")
def test_folder_that_cannot_be_opened_keeps_the_old_files(app, office, dialogs):
    """
    Pins today's behaviour — G97; change only through the Brief. The Folder box shows a folder the app could not open,
    while the clients go on getting the files of the one before.
    """
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    nowhere = office.folder / "nowhere"
    dialogs.answer(constants.TITLE_ERROR, "ok")
    app.browse_folder(nowhere)
    app.open_send_tab()

    assert last_box(dialogs) == (constants.TITLE_ERROR, "Cannot access directory: Path does not exist")
    assert app.set_up()["client_folder"] == nowhere.as_posix()
    assert not app.window.tab_attachments.scan_btn.isEnabled()
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE


@pins_today(gap="G16", closes_in="not decided")
def test_folder_that_disappears_reads_as_empty(app, office, dialogs):
    """
    Pins today's behaviour — G16; change only through the Brief. A folder that is not there any more counts as one
    without files, and every client goes without its own.
    """
    app.load_list(office.flow_list)
    app.set_attachments([office.notice_file], office.flow_folder)
    shutil.rmtree(office.flow_folder)
    app.rescan()
    app.open_send_tab()

    assert folder_line(app) == "Found 0 files (0 B). Use 'Rescan' to refresh."
    assert boxes(dialogs) == []
    assert gets(app, everyone=1) == with_the_notice(NO_FILE)


def answer_for_one_folder(monkeypatch, name, folder, answer):
    """In the place of a function of `os` that looks into a folder: hands this one to `answer`, all others to Python."""
    genuine = getattr(os, name)

    def look_into(path="."):
        return answer(genuine, path) if Path(path) == folder else genuine(path)

    monkeypatch.setattr(os, name, look_into)


def refuse(_genuine, path):
    """
    As Windows answers for a folder this person may not open.
    ASSUMPTION: with this error. A checker of the bug hunt saw it come from a real rule of Windows (G97).
    """
    raise PermissionError(13, "Access is denied", str(path))


def break_off_at_the_fourth(genuine_scandir, path):
    """
    The files come by their names, and in the place of the fourth an error, as when the way to a server is lost.
    ASSUMPTION: Python then raises a plain OSError. No real server was tried.
    """
    with genuine_scandir(path) as entries:
        files = sorted(entries, key=lambda entry: entry.name)
    yield from files[:3]
    raise OSError("The specified network name is no longer available")


@pins_today(gap="G69", closes_in="decided")
@pytest.mark.parametrize("how", ["closed subfolder", "connection lost"])
def test_folder_read_that_breaks_off_looks_complete(how, app, office, dialogs, monkeypatch):
    """
    Pins today's behaviour — G69; change only through the Brief. What could not be read is left out, and neither the
    line, nor a box, nor the log says so.
    """
    if how == "closed subfolder":
        clients = [tuple(client.values()) for client in office.flow_clients[:3]]
        files = ["open/201_a.pdf", "open/202_a.pdf", "closed/201_b.pdf", "closed/203_b.pdf"]
        workbook, folder = office.write_list("three.xlsx", HEADINGS, clients), office.write_files("shared", files)
        answer_for_one_folder(monkeypatch, "scandir", folder / "closed", refuse)
        read, own_files = files_in(folder / "open"), {0: ["201_a.pdf"], 1: ["202_a.pdf"], 2: []}
    else:
        workbook, folder, own_files = office.flow_list, office.flow_folder, FIRST_THREE
        read = [folder / name for names in FIRST_THREE.values() for name in names]
        answer_for_one_folder(monkeypatch, "scandir", folder, break_off_at_the_fourth)
    app.load_list(workbook)
    app.set_attachments([office.notice_file], folder, recursive=how == "closed subfolder")
    app.open_send_tab()

    assert folder_line(app) == found(len(read), read)
    assert gets(app, everyone=1) == with_the_notice(own_files)
    assert boxes(dialogs) == []
    assert warnings_in_the_log(app) == []


# =============================================================================
# CELLS THAT HOLD NO PLAIN CODE
# =============================================================================
@pins_today(gap="G59", closes_in="decided")
@pytest.mark.parametrize("filler", ["-", "NA", 0, "."])
def test_filler_in_the_code_cell_brings_other_clients_files(filler, app, office):
    """
    Pins today's behaviour — G59; change only through the Brief. Whatever stands in the cell counts as a code: a sign
    that means "none" brings every file that holds it, and the match line calls it matched.
    """
    files = [f"{code}_GSTR-3B_Final.pdf" for code in (201, 202, 203)]
    app.load_list(one_client(office, filler))
    app.set_attachments(client_folder=office.write_files("three_clients", files))
    app.open_send_tab()

    assert gets(app) == {0: files}
    assert match_line(app) == all_matched(1)


@pins_today(gap="G144", closes_in="not decided")
def test_code_shown_with_zeros_brings_other_clients_files(app, office):
    """
    Pins today's behaviour — G144; change only through the Brief. Excel shows 001 to 003, the cells hold 1 to 3, and the
    app goes by these: the third client gets every file whose name holds a 3.
    """
    def show_zeros(book):
        for cell in ("A2", "A3", "A4"):
            book.active[cell].number_format = "000"

    clients = [(row + 1, *list(client.values())[1:]) for row, client in enumerate(office.flow_clients[:3])]
    files = ["001_GSTR3B.pdf", "002_GSTR3B.pdf", "003_GSTR3B.pdf"]
    app.load_list(office.edit_workbook(office.write_list("shown_with_zeros.xlsx", HEADINGS, clients), show_zeros))
    app.set_attachments(client_folder=office.write_files("with_zeros", files))
    app.open_send_tab()

    assert gets(app) == {0: files[:1], 1: files[1:2], 2: files}


@pins_today(gap="G179", closes_in="not decided")
@pytest.mark.parametrize(
    "cell", [pytest.param("201; 202", id="semicolon"), pytest.param("GST/101", id="slash")]
)
def test_two_codes_in_one_cell_find_nothing(cell, app, office, dialogs):
    """
    Pins today's behaviour — G179; change only through the Brief. The whole text of the cell is the code, and no file
    name holds it. The red line says that there is none, but not why.
    """
    app.load_list(one_client(office, cell))
    folder = office.write_files("several_codes", ["201_a.pdf", "202_a.pdf", "GST-101_a.pdf"])
    app.set_attachments(client_folder=folder)
    app.open_send_tab()

    assert gets(app) == {0: []}
    assert red_line(app) == "1 identifier(s) have NO matching files"
    assert view_list(app, dialogs)[2:] == [f"1. {cell}"]


# =============================================================================
# WHICH FILES ARE TAKEN
# =============================================================================
def not_decided(gap):
    """The marker of a fault nobody has decided about yet."""
    return pins_today(gap=gap, closes_in="not decided")


@pytest.mark.parametrize(
    "name",
    [
        pytest.param("~$201_a.xlsx", id="lock file", marks=not_decided("G86")),
        pytest.param("201_b.pdf", id="empty file", marks=not_decided("G155")),
        pytest.param("201_a.pdf - Shortcut.lnk", id="shortcut", marks=not_decided("G178")),
        pytest.param("201_a (1).pdf", id="copy", marks=not_decided("G154")),
        pytest.param("old/201_a.pdf", id="old version in a subfolder", marks=not_decided("G154")),
    ],
)
def test_every_kind_of_file_is_taken(name, app, office, dialogs):
    """
    Pins today's behaviour — G86, G155, G178, G154; change only through the Brief. Any file whose name holds the code
    goes to the client, whatever it is, and nothing is said about it.
    """
    folder = office.write_files("of_201", ["201_a.pdf", name])
    if name == "201_b.pdf":
        (folder / name).write_bytes(b"")
    elif name == "~$201_a.xlsx":
        assert ctypes.windll.kernel32.SetFileAttributesW(str(folder / name), HIDDEN)  # as Office leaves it
    app.load_list(one_client(office, 201))
    app.set_attachments(client_folder=folder, recursive="/" in name)
    app.open_send_tab()

    # Places, not names: in the last variant both files have the same name
    [email] = app.emails()
    places = [Path(path).relative_to(folder).as_posix() for path in email.attachments]
    assert sorted(places) == sorted(["201_a.pdf", name])
    assert boxes(dialogs) == []
    assert match_line(app) == all_matched(1)
    assert app.before_sending()[2] == "✓ All have attachments"


# =============================================================================
# THE FILES FOR EVERYONE
# =============================================================================
@pins_today(gap="G177", closes_in="not decided")
def test_file_in_both_halves_is_attached_twice(app, office):
    """
    Pins today's behaviour — G177; change only through the Brief. A file that is chosen for everyone and lies in the
    client folder as well goes to its own client twice.
    """
    app.load_list(office.flow_list)
    [name] = OWN_FILE[0]
    app.set_attachments([office.flow_folder / name], office.flow_folder)
    app.open_send_tab()

    assert gets(app, everyone=1) == {row: [name, *OWN_FILE[row]] for row in ALL_EIGHT}


def test_static_file_edits_reach_every_client(app, office, dialogs):
    """Feature F10, R25, C7: every change of the list "Static Files" reaches every email, in the order of the list."""
    clients = [tuple(client.values()) for client in office.flow_clients[:2]]
    app.load_list(office.write_list("two_clients.xlsx", HEADINGS, clients))
    app.set_attachments(client_folder=office.flow_folder)
    folder = office.write_files("for_everyone", ["Z.pdf", "A.pdf", "M.pdf"])
    files = app.window.tab_attachments.static_file_list

    def add(*names):
        dialogs.answer_file(constants.TITLE_SELECT_FILES_TO_ADD, [folder / name for name in names])
        click(app, files.add_btn)

    def everyone_gets(*names):
        app.open_send_tab()
        assert [app.file_names(row) for row in (0, 1)] == [[*names, *OWN_FILE[row]] for row in (0, 1)]
        lines = [files.list_widget.item(line).text() for line in range(files.list_widget.count())]
        assert [line.split("  (")[0] for line in lines] == [*names]  # and the list on the screen says the same

    add("Z.pdf", "A.pdf")
    everyone_gets("Z.pdf", "A.pdf")
    drop(folder / "M.pdf", files)
    everyone_gets("Z.pdf", "A.pdf", "M.pdf")
    add("Z.pdf")
    everyone_gets("Z.pdf", "A.pdf", "M.pdf")
    files.list_widget.setCurrentRow(0)
    click(app, files.remove_btn)
    everyone_gets("A.pdf", "M.pdf")
    click(app, files.clear_btn)
    everyone_gets()


@pins_today(gap="G162", closes_in="not decided")
@pins_today(gap="G41", closes_in="not decided")
def test_file_for_everyone_that_is_gone_still_counts(app, office):
    """
    Pins today's behaviour — G162, G41; change only through the Brief. The Send tab says that all have attachments,
    although the only file is gone; then nothing goes out, and the box at the stop does not name the file.
    """
    app.load_list(office.flow_list)
    app.compose(office.flow_subject, office.flow_body)
    app.connect_outlook()
    app.set_attachments([office.notice_file])
    office.notice_file.rename(office.folder / "renamed.pdf")
    app.open_send_tab()
    assert [email.attachments for email in app.emails()] == [[office.notice_file.as_posix()]] * 8
    assert app.before_sending()[1:] == ["With attachments: 8", "✓ All have attachments"]

    app.click_start()
    stopped = app.wait_run_end(constants.TITLE_SENDING_STOPPED)
    reason = f"Not sent - could not attach: {NOTICE} (file may be open, moved, or renamed)"
    failed = [line for line in app.progress_lines() if line.startswith("✗ Failed: ")]
    assert failed == [f"✗ Failed: {client['Email']} - {reason}" for client in office.flow_clients[:3]]
    assert app.outlook.sent_to() == []
    assert NOTICE not in stopped.text


# =============================================================================
# TEST MATCHING
# =============================================================================
@pytest.mark.parametrize("what", ["nothing typed", "no folder", "match", "no match"])
def test_test_matching_box(what, app, office):
    """Feature F11: what the box Test Matching says, asked by its button and by Enter."""
    code = {"nothing typed": "", "no match": "999"}.get(what, "201")
    if what != "no folder":
        app.set_attachments(client_folder=office.flow_folder)
    size = (office.flow_folder / "201_GSTR3B.pdf").stat().st_size
    answer = {
        "nothing typed": ("Enter an identifier to test", []),
        "no folder": ("Scan a folder first (Browse… above)", []),
        "match": ("Matched Files for: 201", [f"201_GSTR3B.pdf  ({size} B)"]),
        "no match": ('No files match "999"', []),
    }[what]

    for ask in (app.test_matching, lambda code: match_by_enter(app, code)):
        shown = app.window.tab_attachments.matched_files_list
        shown.clear()  # otherwise the second way would find the answer of the first
        shown.set_title("Matched Files")
        ask(code)
        assert matched_files(app)[:2] == answer


FILES_WITH_101 = ["1010_a.pdf", "101_a.pdf"]  # the first belongs to another client


def ask_test_matching_for_101(app, office):
    """The client 101, a folder with these two files, and the list of Test Matching, which shows both."""
    app.load_list(one_client(office, 101))
    app.set_attachments(client_folder=office.write_files("with_101", FILES_WITH_101))
    app.test_matching("101")
    assert matched_files(app)[2] == "2 files"


@pins_today(gap="G60", closes_in="not decided")
def test_remove_on_test_matching_changes_nothing(app, office):
    """
    Pins today's behaviour — G60; change only through the Brief. Remove takes the file of another client off the list,
    so it looks done; the email still holds it.
    """
    ask_test_matching_for_101(app, office)
    right_click(app, "1010_a.pdf", "Remove")
    app.open_send_tab()

    assert matched_files(app)[2] == "1 file"
    assert gets(app) == {0: FILES_WITH_101}


@pins_today(gap="G60", closes_in="not decided")
def test_file_dropped_on_test_matching_goes_to_nobody(app, office):
    """
    Pins today's behaviour — G60; change only through the Brief. The list takes a file that is dropped on it, and shows
    it; no email ever holds it.
    """
    ask_test_matching_for_101(app, office)
    drop(office.notice_file, app.window.tab_attachments.matched_files_list)
    app.open_send_tab()

    assert matched_files(app)[2] == "3 files"
    assert gets(app) == {0: FILES_WITH_101}


# =============================================================================
# THE MATCH REPORT, AND THE SIZE OF THE FILES
# =============================================================================
@pytest.mark.parametrize("how", ["saved", "cannot be saved"])
def test_match_report(how, app, office, tmp_path):
    """Feature F11: the report names each code with its files; one that cannot be written is not called saved."""
    folder, report = without_207_and_208(office), tmp_path / "match_report.xlsx"
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=folder)

    if how == "cannot be saved":
        report.write_text("an older report")
        with held_by_another_program(report):
            box = app.match_report(report, box=constants.TITLE_REPORT_NOT_SAVED)
        assert box.text == "Could not save the report.\n\nIf the file is open in Excel, close it and try again."
        assert report.read_text() == "an older report"
        return

    assert app.match_report(report).text == f"Match report saved to:\n{report.as_posix()}"
    assert openpyxl.load_workbook(report).sheetnames == ["Summary", "Match Details", "Unmatched"]
    sizes = {file.name: file.stat().st_size for file in files_in(folder)}
    title, _blank, generated_at, *summary = sheet_of(report, "Summary")
    assert title == ["Match Report Summary", None]
    assert generated_at[0] == "Generated At"
    assert datetime.fromisoformat(generated_at[1])
    assert summary == [
        ["Directory", folder.as_posix()],
        ["Recursive Search", "False"],
        ["Total Files Scanned", 6],
        ["Total Size Scanned", f"{sum(sizes.values())} B"],
        [None, None],
        ["Identifiers Processed", 8],
        ["Identifiers with Matches", 6],
        ["Identifiers without Matches", 2],
        ["Match Percentage", "75.0%"],
    ]
    assert sheet_of(report, "Match Details") == [
        ["Identifier", "File Count", "Total Size", "Filenames"],
        *([str(201 + row), 1, f"{sizes[OWN_FILE[row][0]]} B", OWN_FILE[row][0]] for row in range(6)),
        ["207", 0, "0 B", None],
        ["208", 0, "0 B", None],
    ]
    assert sheet_of(report, "Unmatched") == [["Unmatched Identifiers"], ["207"], ["208"]]


@pytest.mark.parametrize("how_much", ["approaching", "over"])
def test_size_warnings(how_much, app, tmp_path, monkeypatch):
    """R26: the files for everyone together: a warning above 80% of the limit, and another one above the limit."""
    import config

    monkeypatch.setattr(config, "MAX_ATTACHMENT_SIZE_BYTES", SIZE_LIMIT_BYTES)
    if how_much == "approaching":
        warnings = {800: "", 801: "⚠ Static attachments (801 B) approaching 25MB limit"}
    else:
        warnings = {
            1000: "⚠ Static attachments (1000 B) approaching 25MB limit",
            1001: "⚠ Static attachments (1001 B) exceed 25MB limit!",
        }
    first = tmp_path / "first.pdf"
    first.write_bytes(b"x" * 300)
    for size, warning in warnings.items():
        second = tmp_path / f"second_{size}.pdf"
        second.write_bytes(b"x" * (size - 300))
        app.set_attachments([first, second])
        assert app.window.tab_attachments.size_warning_label.text() == warning, f"{size} bytes together"
    app.set_attachments()
    assert app.window.tab_attachments.size_warning_label.text() == ""


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# First what goes right in an everyday story and could be lost when somebody repairs the faults above; then further
# ways into the same faults, so that a repair does not forget them; and one fault nobody had written down.
# =============================================================================
def test_another_folder_takes_the_place_of_the_first(app, office):
    """R24, R25: a folder of the next month, with the same codes: from then on its files go out and no older one."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    app.open_send_tab()
    assert gets(app) == OWN_FILE

    of_may = {row: [f"{201 + row}_GSTR3B_May.pdf"] for row in range(7)}  # there is none yet for the last client
    next_month = office.write_files("next_month", [name for names in of_may.values() for name in names])
    app.browse_folder(next_month)
    app.open_send_tab()
    assert folder_line(app) == found(7, files_in(next_month))
    assert red_line(app) == "1 identifier(s) have NO matching files"
    assert gets(app) == NO_FILE | of_may


def test_match_line_follows_the_list(app, office):
    """Feature F11: a list that comes after the folder is counted anew, each code once, an empty cell not at all."""
    app.set_attachments(client_folder=office.flow_folder)
    app.load_list(office.flow_list)
    assert match_line(app) == all_matched(8)

    clients = [
        (201, "Asha Traders", "asha@example.com"),
        (201, "Asha Traders, Pune", "asha.pune@example.com"),
        (None, "Isha Stores", "isha@example.com"),
        (999, "Jaya Mills", "jaya@example.com"),
    ]
    app.load_list(office.write_list("branches.xlsx", HEADINGS, clients))
    app.open_send_tab()
    assert match_line(app).startswith("<b>1/2</b> identifiers matched (50%)")
    assert red_line(app) == "1 identifier(s) have NO matching files"
    assert gets(app) == {0: OWN_FILE[0], 1: OWN_FILE[0], 2: [], 3: []}

    app.load_list(office.flow_list)
    assert (match_line(app), red_line(app)) == (all_matched(8), None)
    app.load_list(one_client(office, None))
    assert (match_line(app), red_line(app)) == ("", None)


def test_client_file_gone_since_the_read_holds_its_email_back(app, office, outlook):
    """C1, R27: when the own file of a client was moved away after the folder was read, no email goes without it."""
    app.load_list(office.flow_list)
    app.compose(SUBJECT, LETTER)
    app.connect_outlook()
    app.set_attachments(client_folder=office.flow_folder)
    (office.flow_folder / OWN_FILE[2][0]).unlink()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)

    reason = "Not sent - could not attach: 203_GSTR3B.pdf (file may be open, moved, or renamed)"
    failed = [line for line in app.progress_lines() if line.startswith("✗ ")]
    assert failed == [f"✗ Failed: chandra@example.com - {reason}"]
    assert outlook.sent_to() == [client["Email"] for row, client in enumerate(office.flow_clients) if row != 2]


def test_browse_cancelled_changes_nothing(app, office, dialogs):
    """Feature F11: a folder window that is left by Cancel leaves the folder and its files as they are."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    before = app.set_up()
    dialogs.answer_file(constants.TITLE_SELECT_ATTACHMENTS_FOLDER, [])
    click(app, app.window.tab_attachments.browse_btn)
    app.wait_for_reads()
    app.open_send_tab()

    assert app.set_up() == before
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE


def test_folder_line_and_buttons_follow_the_reading(app, office, dialogs):
    """Feature F11: what stands under the Folder box, and when Rescan and Generate Report can be clicked."""
    tab = app.window.tab_attachments

    def now():
        return folder_line(app), tab.scan_btn.isEnabled(), tab.report_btn.isEnabled()

    assert now() == ("No folder selected", False, False)
    app.browse_folder(office.write_files("nothing_yet", []))
    assert now() == (found(0, []), True, False)
    reading = app.hold_next_scan()
    app.browse_folder(office.flow_folder)
    assert now() == ("Scanning...", False, False)
    reading.release()
    app.wait_for_reads()
    assert now() == (found(8, files_in(office.flow_folder)), True, True)

    dialogs.answer(constants.TITLE_ERROR, "ok")
    click(app, tab.report_btn)  # but there is no list yet
    assert last_box(dialogs) == (constants.TITLE_ERROR, "No identifiers available. Load Excel data first.")


def test_new_session_forgets_the_files(app, office):
    """The counterpart of G64, with no reading going on: the next list gets no file from the folder of the last one."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    app.test_matching("201")
    app.new_session()
    assert (app.set_up()["client_folder"], folder_line(app), match_line(app)) == ("", "No folder selected", "")
    assert not app.window.tab_attachments.scan_btn.isEnabled()
    assert matched_files(app)[1:] == ([], "0 files")

    app.load_list(office.flow_list)
    app.open_send_tab()
    assert gets(app) == NO_FILE
    assert match_line(app) == ""
    app.browse_folder(office.flow_folder)
    app.open_send_tab()
    assert gets(app) == OWN_FILE


def test_next_answer_of_test_matching_replaces_the_last(app, office):
    """Feature F11: no file of the code asked for before stays in the list (but when nothing is typed: G204)."""
    app.set_attachments(client_folder=office.flow_folder)
    app.test_matching("201")
    assert matched_files(app)[2] == "1 file"
    app.test_matching("999")
    assert matched_files(app) == ('No files match "999"', [], "0 files")


def test_switches_grey_out_their_half(app, office):
    """Feature F12: a half that is switched off takes nothing; on again, Rescan and the report still want a folder."""
    tab = app.window.tab_attachments
    of_the_folder = tab.folder_input, tab.browse_btn, tab.recursive_check, tab.test_input, tab.test_btn

    def usable():
        """The list for everyone; the five parts about the client folder; Rescan; Generate Report."""
        [folder_parts] = {part.isEnabled() for part in of_the_folder}  # all five alike
        return tab.static_file_list.isEnabled(), folder_parts, tab.scan_btn.isEnabled(), tab.report_btn.isEnabled()

    app.switch_files(everyone=False, client_files=False)
    assert usable() == (False, False, False, False)
    app.switch_files()
    assert usable() == (True, True, False, False)
    app.set_attachments(client_folder=office.flow_folder)
    app.switch_files(client_files=False)
    assert usable() == (True, False, False, False)
    app.switch_files()
    assert usable() == (True, True, True, True)


@pins_today(gap="G59", closes_in="decided")
@pytest.mark.parametrize("logic", ["OR", "AND"])
def test_filler_beside_a_real_code(logic, app, office):
    """
    Pins today's behaviour — G59; change only through the Brief. In the second column a sign that means "none" counts as
    a code as well: with OR it brings the files of others, with AND not even the own one comes, and the match line says
    100% both times.
    """
    files = ["201_GSTR3B.pdf", "202_GSTR-1.pdf", "203_GSTR-1.pdf"]
    workbook = office.write_list("with_type.xlsx", HEADINGS_WITH_TYPE, [(201, "-", "Asha Traders", "asha@example.com")])
    app.load_list(workbook, BOTH_CODES | {"identifier_logic": logic})
    app.set_attachments(client_folder=office.write_files("with_type", files))
    app.open_send_tab()

    assert gets(app) == {0: files if logic == "OR" else []}
    assert match_line(app) == all_matched(2)


@pins_today(gap="G65", closes_in="1.1", note="question 3")
@pytest.mark.parametrize("button", ["retry", "test email"])
def test_retry_and_test_email_during_a_folder_read_go_without_the_files(button, app, outlook):
    """
    Pins today's behaviour — G65; change only through the Brief. The other two buttons that send do not wait for the
    reading either: the failed clients get their email without their own file, and the test email shows none.
    """
    app.ready_to_send()
    if button == "retry":
        app.run_with_failures()
        outlook.accept_everything()
    app.hold_next_scan()
    app.rescan()
    app.open_send_tab()
    before = len(outlook.items)
    if button == "retry":
        app.click_retry()
        app.wait_run_end()
        assert handed(app, begin=before) == {1: [NOTICE], 4: [NOTICE]}
    else:
        app.click_test_email()
        app.wait_test_email_end()
        [test_email] = outlook.items
        assert [file["name"] for file in test_email.attachments] == [NOTICE]
    assert folder_line(app) == "Scanning..."


@pins_today(gap="G14", closes_in="not decided")
@pytest.mark.parametrize("where", ["preview", "test matching"])
def test_a_look_during_a_rescan_takes_the_file_away(where, app, office):
    """
    Pins today's behaviour — G14; change only through the Brief. One look at a client during a Rescan is enough, in
    Preview or by Test Matching: that client goes without the own file, and all others get theirs.
    """
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    reading = app.hold_next_scan()
    app.rescan()
    if where == "preview":
        assert app.preview(0)["files"] == []
    else:
        assert app.test_matching("201") == ('No files match "201"', [])
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE | {0: []}


@pins_today(gap="G63", closes_in="not decided")
def test_folder_of_a_profile_during_a_read_is_never_read(app, office):
    """
    Pins today's behaviour — G63; change only through the Brief. The same when the second folder comes from a profile,
    not by Browse…: its list, letter and file for everyone are there, but none of its clients gets the own file.
    """
    reading = app.hold_next_scan()
    app.browse_folder(office.flow_folder)
    app.load_profile(office.other_profile)
    reading.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert app.set_up()["client_folder"] == office.other_folder.as_posix()
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app, everyone=1) == {row: [constants.OTHER_NOTICE] for row in range(5)}


@pytest.mark.parametrize(
    "way",
    [
        pytest.param("browse", marks=pins_today(gap="G97", closes_in="not decided")),
        pytest.param("profile", marks=pins_today(gap="G97", closes_in="Change 4")),
    ],
)
def test_closed_folder_keeps_the_old_files(way, app, office, dialogs, monkeypatch):
    """
    Pins today's behaviour — G97; change only through the Brief. The same with a folder that is there, but that this
    person may not open. After Browse… a box says so; when the folder comes from a profile, nobody does.
    """
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    closed = office.write_files("next_month", ["201_GSTR3B_May.pdf"])
    answer_for_one_folder(monkeypatch, "listdir", closed, refuse)
    if way == "browse":
        dialogs.answer(constants.TITLE_ERROR, "ok")
        app.browse_folder(closed)
        assert last_box(dialogs) == (constants.TITLE_ERROR, "Cannot access directory: Permission denied")
    else:
        app.load_profile(office.write_profile("next_month.json", workbook=office.flow_list, client_folder=closed))
        assert boxes(dialogs) == [constants.TITLE_LOAD_PROFILE_QUESTION, constants.TITLE_PROFILE_LOADED]
    app.open_send_tab()

    assert app.set_up()["client_folder"] == closed.as_posix()
    assert folder_line(app) == found(8, files_in(office.flow_folder))
    assert gets(app) == OWN_FILE


@pins_today(gap="G69", closes_in="decided")
@pytest.mark.parametrize("subfolders", ["not ticked", "ticked"])
def test_file_whose_size_cannot_be_read_is_left_out(subfolders, app, office, dialogs, monkeypatch):
    """
    Pins today's behaviour — G69; change only through the Brief. The third way to a reading that is not complete: of one
    file Windows tells the name, but not the size. The file is passed over, and nobody says so.
    """
    silent = office.flow_folder / OWN_FILE[2][0]

    def say_nothing(*_arguments):
        raise OSError("The specified network name is no longer available")

    def entries_of(genuine_scandir, path):
        with genuine_scandir(path) as entries:
            for entry in entries:
                stat = say_nothing if entry.name == silent.name else entry.stat
                yield SimpleNamespace(name=entry.name, path=entry.path, is_file=entry.is_file, stat=stat)

    if subfolders == "not ticked":
        answer_for_one_folder(monkeypatch, "scandir", office.flow_folder, entries_of)
    else:
        genuine_getsize = os.path.getsize
        monkeypatch.setattr(
            os.path, "getsize", lambda path: (say_nothing if Path(path) == silent else genuine_getsize)(path)
        )
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder, recursive=subfolders == "ticked")
    app.open_send_tab()

    others = [office.flow_folder / names[0] for row, names in OWN_FILE.items() if row != 2]
    assert folder_line(app) == found(7, others)
    assert gets(app) == OWN_FILE | {2: []}
    assert boxes(dialogs) == []
    assert warnings_in_the_log(app) == []


@pins_today(gap="G207", closes_in="not decided")
@pytest.mark.parametrize("before", ["no list", "another list"])
def test_list_after_a_folder_without_files_is_not_counted(before, app, office, dialogs):
    """
    Pins today's behaviour — G207; change only through the Brief. A folder without files counts as no folder: when a
    list comes after it, nobody says that all its clients go without, or the red line still speaks of the list before.
    """
    if before == "another list":
        app.load_list(office.other_list)
    app.set_attachments(client_folder=office.write_files("nothing_yet", []))
    app.load_list(office.flow_list)

    assert folder_line(app) == found(0, [])
    if before == "no list":
        assert (match_line(app), red_line(app)) == ("", None)
    else:
        assert red_line(app) == "5 identifier(s) have NO matching files"
        assert view_list(app, dialogs)[2:] == ["1. 301", "2. 302", "3. 303", "4. 304", "5. 305"]
    app.rescan()
    assert red_line(app) == "8 identifier(s) have NO matching files"
