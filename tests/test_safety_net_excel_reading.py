"""
FILE: tests/test_safety_net_excel_reading.py

PURPOSE: Writes down how version 1.8.0 reads a list of clients from an Excel workbook, its known faults included
         (the approved test T3; plan of 0.1, Section 10.8).

CONTAINS:
- the small workbooks of the plan's Section 9.4 (b) and (c), and what several checks read from the window
- the checks of Section 10.8, in its order
- checks the plan does not name, for what its rows leave open of rules R10, R11, R13 and R14 and of the Excel tab's own
  features (F1, F2, F4 and its part of F5, F13 and F20)

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the made-up clients, the titles of the boxes, the usual columns
- the app itself    → through its window; two checks load a module of it inside the test (core/excel_handler.py,
  utils/file_utils.py)

USED BY:
- pytest

HOW TO READ IT:
- A check begins with an empty window: no list, no letter, no files, nobody ticked, Outlook not connected. Only one
  says Office ready (app.ready_to_send()).
- "The tab" is the Excel tab. A row is the place of a client in the loaded list, counted from 0; a row of Excel is
  counted from 1.
- A box that nobody has announced fails its check by itself (tests/conftest.py). Where the app keeps silent about
  something, the check says so by the boxes that did come and by the line at the bottom of the window.
- The marker pins_today stands on what is a known fault: such a check turns red on purpose when the fault is repaired.

CHANGE LOG:
| Date       | Change  | Why                                                                                         |
|------------|---------|---------------------------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part D (T3): which clients a workbook brings must not change by accident     |
"""

# Group 1: Python standard library
import contextlib
import ctypes
import re
import shutil
from ctypes import wintypes
from datetime import datetime

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5.QtCore import Qt

# Group 3: This project's modules
from support import constants
from support.fake_outlook import plain_text
from support.hold import wait_until

pins_today = pytest.mark.pins_today

ALL_EIGHT = list(range(8))
HEADINGS = ("Client Code", "Client Name", "Email")
HEADINGS_OF_TWO_SHEETS = ("Client Code", "Client Name", "Accounts Email", "Email", "Return Type")
SMALL_LIST = "small.xlsx"  # the one workbook of a check that needs no other
LETTER = "<p>Please reply.</p>"  # where a check needs one and its row names none (plan of 0.1, 10.1)
KINDS_OF_FILE_WINDOWS = ("open file", "open files", "folder", "save file")

# What Windows is asked for, for the one check of a file that another program holds (winnt.h, fileapi.h)
GENERIC_READ = 0x80000000
SHARED_WITH_NOBODY = 0
OPEN_EXISTING = 3
ORDINARY_FILE = 0x80
INVALID_HANDLE = wintypes.HANDLE(-1).value


# =============================================================================
# THE SMALL WORKBOOKS
# =============================================================================
def client(office, code):
    """Code, name and address of a client of 9.1 or 9.2, as one row of a small list."""
    return next(tuple(one.values()) for one in office.flow_clients + office.other_clients if one["Client Code"] == code)


def add_sheet(office, workbook, name, table):
    """One more sheet, behind the others; None in the place of a row leaves it blank."""

    def add(book):
        sheet = book.create_sheet(name)
        for row in table:
            sheet.append(row or ())

    return office.edit_workbook(workbook, add)


def save_with_sheet_in_view(office, workbook, name):
    """What a person does in Excel without noticing: goes to this sheet, and saves."""
    return office.edit_workbook(workbook, lambda book: setattr(book, "active", book[name]))


def write_two_sheets(office):
    """
    two_sheets.xlsx of 9.4 (b): clients 201 to 203 on `Clients`, which is first and in view; 301 and 302 on `Second`.
    `Accounts Email` stands left of `Email`, so that the app's own guess for To is wrong.
    """

    def rows(*codes):
        clients = [client(office, code) for code in codes]
        return [(code, name, f"accounts.{code}@example.net", address, "GSTR1") for code, name, address in clients]

    workbook = office.write_list("two_sheets.xlsx", HEADINGS_OF_TWO_SHEETS, rows(201, 202, 203))
    return add_sheet(office, workbook, "Second", [HEADINGS_OF_TWO_SHEETS, *rows(301, 302)])


def write_months(office):
    """months.xlsx of 9.4 (b): Asha Traders on `Jan`, Indus Mills on `Feb`; saved with `Feb` in view."""
    workbook = office.write_list("months.xlsx", HEADINGS, [client(office, 201)], sheet="Jan")
    add_sheet(office, workbook, "Feb", [HEADINGS, client(office, 301)])
    return save_with_sheet_in_view(office, workbook, "Feb")


def write_lower(office):
    """
    lower.xlsx of 9.4 (c): a title in A1, row 2 empty, the headings in row 3 from column B on, a remark in column A of
    each client. `Clients` holds 201 to 203, `Second` 301 and 302.
    """

    def below_the_title(*codes):
        return [None, (None, *HEADINGS), *(("call first", *client(office, code)) for code in codes)]

    workbook = office.write_list("lower.xlsx", ["Reminders 2026"], below_the_title(201, 202, 203))
    return add_sheet(office, workbook, "Second", [("Reminders 2027",), *below_the_title(301, 302)])


def without_the_note(xml):
    """The XML of a sheet without its used-range note, as some other programs write one (for rewrite_sheet())."""
    return re.sub(r"<dimension [^>]*/>", "", xml)


def write_damaged(office):
    """A damaged workbook as 9.4 means it: other damage gives other messages."""
    path = office.folder / "damaged.xlsx"
    path.write_text("this is no workbook", encoding="utf-8")
    return path


@contextlib.contextmanager
def held_by_another_program(path):
    """
    Inside `with`, this file is open for itself alone, and Windows refuses it to everybody else. Python's own open()
    cannot ask for that, so Windows is asked itself; again and again, for it refuses that too while somebody else, such
    as a virus scanner, is still looking at the new file.
    """
    windows = ctypes.WinDLL("kernel32")  # an object of its own: what is set here holds for nobody else
    number, text, nothing = wintypes.DWORD, wintypes.LPCWSTR, ctypes.c_void_p
    windows.CreateFileW.argtypes = [text, number, number, nothing, number, number, wintypes.HANDLE]
    windows.CreateFileW.restype = wintypes.HANDLE
    windows.CloseHandle.argtypes = [wintypes.HANDLE]
    handles = []

    def is_held():
        handles.append(
            windows.CreateFileW(str(path), GENERIC_READ, SHARED_WITH_NOBODY, None, OPEN_EXISTING, ORDINARY_FILE, None)
        )
        return handles[-1] != INVALID_HANDLE

    wait_until(is_held, f"a hold on {path.name} for one program alone")
    try:
        yield
    finally:
        windows.CloseHandle(handles[-1])


# =============================================================================
# WHAT THE CHECKS READ FROM THE WINDOW
# =============================================================================
def table_on_the_tab(app):
    """The Data Preview of the Excel tab as a person reads it: the headings, then a line for each client."""

    def text(cell):
        return None if cell is None else cell.text()

    table = app.window.tab_excel.preview_table
    lines, columns = range(table.rowCount()), range(table.columnCount())
    headings = [text(table.horizontalHeaderItem(column)) for column in columns]
    return [headings] + [[text(table.item(line, column)) for column in columns] for line in lines]


def as_the_table_shows(clients):
    """These clients as table_on_the_tab() gives them."""
    return [list(clients[0])] + [[str(value) for value in one.values()] for one in clients]


def codes_on_the_tab(app):
    """The client codes of the loaded list."""
    return [one["Client Code"] for one in app.window.tab_excel.get_data()]


def number_of_rows(app):
    """The words about the number of rows, such as `8 rows`."""
    return app.window.tab_excel.row_count_label.text()


def shown_sheet(app):
    """What the Worksheet box says."""
    return app.window.tab_excel.sheet_combo.currentText()


def offered_in(box):
    """Every entry of a drop-down box, in its order."""
    return [box.itemText(place) for place in range(box.count())]


def start_boxes(app):
    """What stands in the two boxes of "Data starts at": row and column."""
    tab = app.window.tab_excel
    return tab.start_row_spin.value(), tab.start_col_spin.value()


def what_the_tab_says(app):
    """All that stands on the tab about the list that is loaded: to compare before and after."""
    tab = app.window.tab_excel
    return {
        "file": tab.file_label.text(),
        "number of rows": number_of_rows(app),
        "addresses": tab.validation_label.text(),
        "sheets": offered_in(tab.sheet_combo),
        "columns": app.columns(),
        "table": table_on_the_tab(app),
    }


def what_can_be_used(app):
    """The controls of the tab that a person could use now; those left out read no list."""
    tab = app.window.tab_excel
    controls = {
        "Browse...": tab.browse_btn,
        "Refresh": tab.reload_btn,
        "Worksheet": tab.sheet_combo,
        "Apply": tab.apply_offset_btn,
        "Validate Emails": tab.validate_btn,
    }
    return [name for name, control in controls.items() if control.isEnabled()]


ALL_CONTROLS = ["Browse...", "Refresh", "Worksheet", "Apply", "Validate Emails"]


def boxes(dialogs, since=0):
    """The titles of the boxes that came since then; the file windows, which the guard notes too, are left out."""
    return [box.title for box in dialogs.shown[since:] if box.kind not in KINDS_OF_FILE_WINDOWS]


def usual_columns_but(**choices):
    """All six column choices: the usual ones (To = Email, Identifier 1 = Client Code, OR), and these in their place."""
    return constants.USUAL_COLUMNS | choices


# =============================================================================
# CHOOSING A LIST, AND WHERE IT IS READ
# =============================================================================
@pytest.mark.parametrize("kind", ["workbook", "macro workbook"])
def test_list_chosen_with_browse(kind, app, office):
    """Features F1, F3 and F22, R8: eight clients, each ticked; .xlsm counts too, whatever its capitals."""
    from utils.file_utils import load_preference

    workbook = office.flow_list
    if kind == "macro workbook":
        workbook = office.folder / "CLIENTS.XLSM"
        shutil.copyfile(office.flow_list, workbook)

    app.browse_list(workbook)

    tab = app.window.tab_excel
    assert app.bottom_line() == "Loaded 8 rows from Excel"
    assert tab.file_label.text() == workbook.name
    assert number_of_rows(app) == "8 rows"
    assert tab.validation_label.text() == "✓ All 8 emails valid"
    assert tab.get_columns() == list(HEADINGS)
    assert tab.get_data() == office.flow_clients
    assert table_on_the_tab(app) == as_the_table_shows(office.flow_clients)
    assert app.ticked() == app.ticked(on_screen=True) == ALL_EIGHT
    assert load_preference("last_dir/excel") == office.folder.as_posix()


def test_apply_reads_from_the_chosen_row_and_column(app, office):
    """R10: with 3 and 2 in "Data starts at", nothing above the headings and nothing left of them is read."""
    boxes_of_the_start = app.window.tab_excel.start_row_spin, app.window.tab_excel.start_col_spin
    assert [(box.value(), box.minimum(), box.maximum()) for box in boxes_of_the_start] == [(1, 1, 1000), (1, 1, 100)]
    app.browse_list(write_lower(office))
    app.apply_start(3, 2)

    assert app.bottom_line() == "Reloaded starting from row 3, column 2"
    assert app.window.tab_excel.get_columns() == list(HEADINGS)
    assert app.window.tab_excel.get_data() == office.flow_clients[:3]
    assert table_on_the_tab(app) == as_the_table_shows(office.flow_clients[:3])


@pins_today(gap="G23", closes_in="Change 11")
@pytest.mark.parametrize("then", ["another sheet", "restore", "profile"])
def test_only_apply_and_refresh_use_the_boxes(then, app, office, dialogs):
    """
    Pins today's behaviour — G23; change only through the Brief. Any other reading takes row 1 for the headings, so the
    title becomes one, the real headings become a client and the column choices are lost (the limit of C12).
    """
    app.browse_list(write_lower(office))
    app.apply_start(3, 2)
    app.choose_columns(identifier2="Client Name")
    assert app.columns() == usual_columns_but(identifier2="Client Name")
    so_far = len(dialogs.shown)

    title, clients = "Reminders 2026", office.flow_clients[:3]
    if then == "another sheet":
        app.choose_sheet("Second")
        title, clients = "Reminders 2027", office.other_clients[:2]
        expected_boxes = []
    elif then == "restore":
        app.save_session()
        app = app.restart("yes")
        expected_boxes = [constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION]
    else:
        app.save_profile(office.folder / "lower.json")
        app.load_profile(office.folder / "lower.json")
        assert dialogs.shown[-1].text == "Profile loaded successfully!"
        expected_boxes = [
            constants.TITLE_PROFILE_SAVED, constants.TITLE_LOAD_PROFILE_QUESTION, constants.TITLE_PROFILE_LOADED
        ]

    headings = [title, "Column_2", "Column_3", "Column_4"]
    rows = [("", *HEADINGS), *(("call first", *one.values()) for one in clients)]
    assert app.window.tab_excel.get_columns() == headings
    assert app.window.tab_excel.get_data() == [dict(zip(headings, row)) for row in rows]
    assert app.columns() == usual_columns_but(to=title, identifier=None)
    assert start_boxes(app) == ((1, 1) if then == "restore" else (3, 2))
    assert boxes(dialogs, so_far) == expected_boxes


@pins_today(gap="G23", closes_in="Change 11")
@pins_today(gap="G42", closes_in="Change 12")
@pytest.mark.parametrize("by", ["restore", "profile"])
def test_sheet_chosen_by_hand_is_forgotten(by, app, office, dialogs):
    """
    Pins today's behaviour — G23, G42; change only through the Brief. A restore and a profile read the sheet that was in
    view in Excel, whatever the person had chosen; the ticks and the columns land on its clients, and the Worksheet box
    names the first sheet.
    """
    app.browse_list(save_with_sheet_in_view(office, write_two_sheets(office), "Second"))
    assert (shown_sheet(app), codes_on_the_tab(app)) == ("Clients", [301, 302])
    app.choose_sheet("Second")
    app.choose_sheet("Clients")
    assert codes_on_the_tab(app) == [201, 202, 203]
    choices = {"to": "Email", "cc": "Accounts Email", "identifier2": "Return Type", "identifier_logic": "AND"}
    app.choose_columns(**choices)
    app.tick([1])
    so_far = len(dialogs.shown)

    if by == "restore":
        app.save_session()
        app = app.restart("yes")
        ticked, addresses = [1], [["jaya@example.org"]]
        expected_boxes = [constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION]
    else:
        app.save_profile(office.folder / "two_sheets.json")
        app.load_profile(office.folder / "two_sheets.json")
        ticked, addresses = [0, 1], [["indus@example.org"], ["jaya@example.org"]]
        assert dialogs.shown[-1].text == "Profile loaded successfully!"
        expected_boxes = [
            constants.TITLE_PROFILE_SAVED, constants.TITLE_LOAD_PROFILE_QUESTION, constants.TITLE_PROFILE_LOADED
        ]
    app.open_send_tab()

    assert (shown_sheet(app), codes_on_the_tab(app)) == ("Clients", [301, 302])
    assert app.columns() == usual_columns_but(**choices)
    assert app.ticked() == ticked
    assert [email.to for email in app.emails()] == addresses
    assert boxes(dialogs, so_far) == expected_boxes


@pins_today(gap="G49", closes_in="Change 11")
@pytest.mark.parametrize("before", ["another file", "new session first"])
def test_boxes_keep_the_last_workbooks_numbers(before, app, office, dialogs):
    """
    Pins today's behaviour — G49; change only through the Brief. The next list is read from row 1 while the boxes still
    say 3 and 2; Refresh then goes by the boxes, and the first two clients are gone.
    """
    app.browse_list(write_lower(office))
    app.apply_start(3, 2)
    if before == "new session first":
        app.new_session()
    app.browse_list(office.flow_list)
    assert app.window.tab_excel.get_data() == office.flow_clients
    assert start_boxes(app) == (3, 2)
    so_far = len(dialogs.shown)

    app.refresh_list()

    assert app.bottom_line() == "Refreshed — 6 rows reloaded from file"
    assert boxes(dialogs, so_far) == []
    headings = ["Bharat Steels", "bharat@example.com"]
    assert app.window.tab_excel.get_columns() == headings
    assert app.window.tab_excel.get_data() == [
        dict(zip(headings, (one["Client Name"], one["Email"]))) for one in office.flow_clients[2:]
    ]


@pytest.mark.parametrize(
    "row, column",
    [
        pytest.param(50, 1, id="row"),
        pytest.param(1, 9, id="column"),
        pytest.param(10, 1, id="first row past the end"),  # the list ends in row 9 of Excel
    ],
)
def test_start_past_the_end_gives_an_empty_list(row, column, app, office, dialogs):
    """R10: no error, only an empty list, and the line at the bottom that every Apply writes."""
    app.browse_list(office.flow_list)
    app.apply_start(row, column)

    assert app.bottom_line() == f"Reloaded starting from row {row}, column {column}"
    assert number_of_rows(app) == "0 rows"
    assert (app.window.tab_excel.get_columns(), app.window.tab_excel.get_data()) == ([], [])
    assert (table_on_the_tab(app), app.window.tab_excel.validation_label.text()) == ([[]], "")
    assert app.columns() == usual_columns_but(to=None, identifier=None)
    assert app.window.tab_recipients.recipient_list.table.rowCount() == 0
    assert app.ticked() == []
    assert boxes(dialogs) == []


# =============================================================================
# HEADINGS
# =============================================================================
# For each variant: the cell in the place of the heading, and what the app makes of it
HEADING_CELLS = {
    "empty": (None, "Column_3"),
    "zero": (0, "Column_3"),
    "number": (2026, "2026"),
    "space": (" ", " "),
    "date": (datetime(2026, 4, 1), "2026-04-01 00:00:00"),
}


@pytest.mark.parametrize("cell", HEADING_CELLS)
def test_heading_cells(cell, app, office):
    """R11: a heading that is no text; `Column_3` is counted from column B, the first one read."""
    in_the_sheet, heading = HEADING_CELLS[cell]
    headings = ["Remark", "Client Code", "Email", in_the_sheet, "Client Name"]
    row = ["call first", 201, "asha@example.com", "its own value", "Asha Traders"]
    app.browse_list(office.write_list(SMALL_LIST, headings, [row]))
    app.apply_start(1, 2)

    assert app.window.tab_excel.get_columns() == ["Client Code", "Email", heading, "Client Name"]
    assert app.window.tab_excel.get_data() == [
        {"Client Code": 201, "Email": "asha@example.com", heading: "its own value", "Client Name": "Asha Traders"}
    ]


@pins_today(gap="G26", closes_in="Change 10")
def test_repeated_heading_keeps_the_right_hand_value(app, office, dialogs):
    """
    Pins today's behaviour — G26; change only through the Brief. Of two columns `Amount` the left one is lost, also
    where the right one is empty; both are offered, and nothing says so.
    """
    rows = [(*client(office, 201), 100, 900), (*client(office, 202), 200, None)]
    app.browse_list(office.write_list(SMALL_LIST, [*HEADINGS, "Amount", "Amount"], rows))
    assert app.bottom_line() == "Loaded 2 rows from Excel"
    app.compose("Amount due: {Amount}", LETTER)
    app.open_send_tab()

    tab = app.window.tab_excel
    for box in (tab.to_combo, tab.cc_combo, tab.bcc_combo, tab.identifier_combo, tab.identifier2_combo):
        assert offered_in(box).count("Amount") == 2
    assert [one["Amount"] for one in tab.get_data()] == [900, ""]
    assert [line[-2:] for line in table_on_the_tab(app)] == [["Amount", "Amount"], ["900", "900"], ["", ""]]
    assert [email.subject for email in app.emails()] == ["Amount due: 900", "Amount due: "]
    assert boxes(dialogs) == []


@pins_today(gap="G67", closes_in="Change 10")
def test_headings_that_differ_only_in_capitals(app, office, outlook, dialogs):
    """
    Pins today's behaviour — G67; change only through the Brief. To = `EMAIL`, chosen by the app itself, stands in the
    box and in Preview; the email goes to the address under `Email`. Refresh then moves the choice without a word.
    """
    row = (201, "left@example.com", "right@example.com")
    app.browse_list(office.write_list(SMALL_LIST, ["Client Code", "Email", "EMAIL"], [row]))
    assert app.columns()["to"] == "EMAIL"
    app.compose("Reminder", LETTER)
    assert app.preview(0)["to"] == "right@example.com"

    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()
    assert outlook.sent_to() == ["left@example.com"]
    assert app.columns()["to"] == "EMAIL"

    app.refresh_list()
    assert app.bottom_line() == "Refreshed — 1 rows reloaded from file"
    assert app.columns()["to"] == "Email"
    assert boxes(dialogs) == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]


# =============================================================================
# ROWS AND CELLS
# =============================================================================
def test_blank_rows_are_skipped_and_blank_cells_stay_blank(app, office):
    """R12: a wholly blank row is no client and leaves no gap in the count; an empty cell is an empty text."""
    rows = [client(office, 201), None, client(office, 202), (203, "Chandra Motors", None)]
    app.browse_list(office.write_list(SMALL_LIST, HEADINGS, rows))

    without_an_address = {"Client Code": 203, "Client Name": "Chandra Motors", "Email": ""}
    assert app.window.tab_excel.get_data() == [*office.flow_clients[:2], without_an_address]
    assert app.ticked() == [0, 1, 2]


def test_blank_row_is_judged_by_the_columns_read(app, office):
    """R10, R12: with column A left out, a client who has only a remark there is no client; 0 and FALSE are values."""
    rows = [("call first", None, None), (None, 0, None), (None, False, None), (None, 201, "asha@example.com")]
    app.browse_list(office.write_list(SMALL_LIST, ["Remark", "Client Code", "Email"], rows))
    assert number_of_rows(app) == "4 rows"

    app.apply_start(1, 2)

    assert number_of_rows(app) == "3 rows"
    assert app.ticked() == [0, 1, 2]
    # Python takes 0 and False for equal, so their kinds are compared too
    codes = [(type(code), code) for code in codes_on_the_tab(app)]
    assert codes == [(int, 0), (bool, False), (int, 201)]
    assert [one["Email"] for one in app.window.tab_excel.get_data()] == ["", "", "asha@example.com"]


@pins_today(gap="G159", closes_in="not decided")
def test_row_with_only_a_space_counts_as_a_client(app, office):
    """Pins today's behaviour — G159; change only through the Brief. A row that looks empty is loaded and ticked."""
    app.browse_list(office.write_list(SMALL_LIST, HEADINGS, [client(office, 201), (" ", None, None)]))

    only_a_space = {"Client Code": " ", "Client Name": "", "Email": ""}
    assert app.window.tab_excel.get_data() == [office.flow_clients[0], only_a_space]
    assert app.ticked() == [0, 1]
    assert number_of_rows(app) == "2 rows"
    assert app.window.tab_excel.validation_label.text() == "✓ All 2 emails valid"


@pytest.mark.parametrize(
    "result", [pytest.param("never calculated", marks=pins_today(gap="G27", closes_in="not decided")), "saved value"]
)
def test_formula(result, app, office):
    """
    R9: of a formula the app reads the result that Excel has saved. (`never calculated` pins today's behaviour — G27;
    change only through the Brief: a list made by another program holds no result, and the cell reads as empty.)
    """
    row = (1, "Asha Traders", "asha@example.com", '=TEXT(A2,"000")')
    workbook = office.write_list(SMALL_LIST, [*HEADINGS, "Code shown"], [row])
    if result == "saved value":
        cell = '<c r="D2" t="str"><f>TEXT(A2,"000")</f><v>001</v></c>'  # as Excel itself writes it
        workbook = office.rewrite_sheet(workbook, lambda xml: re.sub(r'<c r="D2".*?</c>', cell, xml))
    app.browse_list(workbook)

    as_read = "001" if result == "saved value" else ""
    assert app.window.tab_excel.get_data() == [dict(zip([*HEADINGS, "Code shown"], [*row[:3], as_read]))]


@pins_today(gap="G25", closes_in="not decided")
def test_wrong_used_range_note_drops_rows(app, office, dialogs):
    """
    Pins today's behaviour — G25; change only through the Brief. The sheet's own note says that it ends at C4: the five
    clients below are not read, and nothing says so.
    """
    note = '<dimension ref="A1:C4"'
    workbook = office.rewrite_sheet(office.flow_list, lambda xml: re.sub(r'<dimension ref="[^"]*"', note, xml))
    app.browse_list(workbook)

    assert app.bottom_line() == "Loaded 3 rows from Excel"
    assert number_of_rows(app) == "3 rows"
    assert app.window.tab_excel.get_data() == office.flow_clients[:3]
    assert boxes(dialogs) == []
    assert [line for line in app.app_log() if " - WARNING - " in line or " - ERROR - " in line] == []


@pins_today(gap="G68", closes_in="Change 5")
def test_short_row_without_a_used_range_note_says_missing(app, office, outlook, dialogs):
    """
    Pins today's behaviour — G68; change only through the Brief. Without the note the app reads a row only as far as its
    last filled cell, and a client whose last cell is empty is sent {MISSING}. With the note the place stays empty.
    """
    rows = [(*client(office, 201), "first reminder"), (*client(office, 202), None)]
    with_note = office.write_list(SMALL_LIST, [*HEADINGS, "Remark"], rows)
    without_note = office.rewrite_sheet(with_note, without_the_note)
    app.compose("Reminder: {Remark}", "<p>Our note: {Remark}</p>")
    app.connect_outlook()

    for workbook, instead_of_nothing in ((without_note, "{MISSING}"), (with_note, "")):
        so_far = len(dialogs.shown)
        app.browse_list(workbook)
        app.open_send_tab()
        app.click_start()
        app.wait_run_end()

        asha, bharat = outlook.items[-2:]
        assert (asha.subject, asha.body_text) == ("Reminder: first reminder", "Our note: first reminder")
        assert bharat.to == "bharat@example.com"
        assert bharat.subject == f"Reminder: {instead_of_nothing}"
        assert bharat.body_text == f"Our note: {instead_of_nothing}"
        assert boxes(dialogs, so_far) == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert outlook.sent_to() == ["asha@example.com", "bharat@example.com"] * 2


# =============================================================================
# WORKBOOKS WITH SEVERAL SHEETS
# =============================================================================
@pins_today(gap="G42", closes_in="Change 12")
@pytest.mark.parametrize("then", ["refresh", "apply"])
def test_sheet_in_view_is_read_but_the_first_is_shown(then, app, office, dialogs):
    """
    Pins today's behaviour — G42; change only through the Brief. The Worksheet box says `Jan` while February's client is
    listed; Refresh and Apply go by the box, and the list changes to January's without a word.
    """
    app.browse_list(write_months(office))
    assert (shown_sheet(app), codes_on_the_tab(app)) == ("Jan", [301])

    if then == "refresh":
        app.refresh_list()
        assert app.bottom_line() == "Refreshed — 1 rows reloaded from file"
    else:
        app.apply_start(1, 1)
        assert app.bottom_line() == "Reloaded starting from row 1, column 1"

    assert (shown_sheet(app), codes_on_the_tab(app)) == ("Jan", [201])
    assert boxes(dialogs) == []


@pins_today(gap="G54", closes_in="Change 11")
@pins_today(gap="G58", closes_in="Change 2")
@pytest.mark.parametrize("by", ["sheet and back", "apply"])
def test_another_sheet_or_apply_resets_columns_and_ticks(by, app, office, dialogs):
    """
    Pins today's behaviour — G54, G58; change only through the Brief. The columns chosen by hand go back to the app's
    guess, which is wrong here, and everyone is ticked again; only AND stays. Nothing says so.
    """
    choices = {"to": "Email", "cc": "Accounts Email", "identifier2": "Return Type", "identifier_logic": "AND"}
    app.browse_list(write_two_sheets(office))
    assert app.columns() == usual_columns_but(to="Accounts Email")
    app.choose_columns(**choices)
    app.tick([0, 2])
    assert app.columns() == usual_columns_but(**choices)

    if by == "sheet and back":
        app.choose_sheet("Second")
        assert codes_on_the_tab(app) == [301, 302]
        app.choose_sheet("Clients")
    else:
        app.apply_start(1, 1)

    assert codes_on_the_tab(app) == [201, 202, 203]
    assert app.columns() == usual_columns_but(to="Accounts Email", identifier_logic="AND")
    assert app.ticked() == [0, 1, 2]
    assert boxes(dialogs) == []


def test_sheet_names_ignore_capitals(office):
    """R13: asked of the app's reader itself, in both of its ways to read; a name nobody has is an error."""
    from core.excel_handler import ExcelHandler

    # Neither of the two sheets asked for is the one that would be read without a name
    workbook = add_sheet(office, write_two_sheets(office), "Third", [HEADINGS, client(office, 303)])
    workbook = str(save_with_sheet_in_view(office, workbook, "Third"))
    reader = ExcelHandler()

    assert reader.load_file(workbook, "CLIENTS") == (True, "")
    assert [one["Client Code"] for one in reader.get_data()] == [201, 202, 203]
    assert reader.load_file(workbook, "March") == (False, "Sheet 'March' not found")
    assert reader.load_file_with_offset(workbook, "second") == (True, "")
    assert [one["Client Code"] for one in reader.get_data()] == [301, 302]
    assert reader.load_file_with_offset(workbook, "March") == (False, "Sheet 'March' not found")


# =============================================================================
# LISTS THAT CANNOT BE LOADED
# =============================================================================
@pytest.mark.parametrize(
    "why",
    ["old format", "gone", pytest.param("damaged", marks=pins_today(gap="G130", closes_in="not decided")), "locked"],
)
def test_file_that_cannot_be_loaded(why, app, office, dialogs):
    """
    R8: one box says why, and the list that was there stays. (`damaged` pins today's behaviour — G130; change only
    through the Brief: these words tell nobody what is wrong or what to do.)
    """
    app.browse_list(office.flow_list)
    before = what_the_tab_says(app)
    assert (before["file"], before["number of rows"]) == ("clients_flow.xlsx", "8 rows")
    dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")
    if why == "old format":
        # A good workbook under this name: the ending alone decides
        app.browse_list(shutil.copyfile(office.other_list, office.folder / "clients.xls"))
        words = "File must be .xlsx or .xlsm format"
    elif why == "gone":
        office.flow_list.rename(office.folder / "renamed.xlsx")
        app.refresh_list()
        words = f"File not found: {office.flow_list.as_posix()}"
    elif why == "damaged":
        app.browse_list(write_damaged(office))
        words = "Error loading file: File is not a zip file"
    else:
        with held_by_another_program(office.other_list):
            app.browse_list(office.other_list)
        words = "Permission denied - file may be open in another program"

    box = dialogs.shown[-1]
    assert (box.kind, box.title, box.text) == ("critical", constants.TITLE_ERROR_LOADING_FILE, words)
    assert what_the_tab_says(app) == before | {"number of rows": ""}
    assert what_can_be_used(app) == ALL_CONTROLS
    assert app.window.tab_excel.get_data() == office.flow_clients
    assert app.ticked() == ALL_EIGHT


@pins_today(gap="G29", closes_in="not decided")
def test_failed_load_empties_the_reader_but_not_the_tab(app, office, dialogs):
    """
    Pins today's behaviour — G29; change only through the Brief. After a load that failed, the clients still stand on
    the tab, but Validate Emails looks at nobody and calls the wrong address right.
    """
    rows = [*(client(office, code) for code in range(201, 208)), (208, "Harsha Pharma", "harsha.example.com")]
    app.browse_list(office.write_list(SMALL_LIST, HEADINGS, rows))
    clients = app.window.tab_excel.get_data()
    found = app.validate_emails(constants.TITLE_EMAIL_VALIDATION_ISSUES)
    assert found.text == "Found 1 issue(s):\n\nRow 9: harsha.example.com: Missing @ symbol"

    dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")
    app.browse_list(write_damaged(office))

    assert app.window.tab_excel.get_data() == clients
    assert len(clients) == 8
    assert app.validate_emails(constants.TITLE_VALIDATION_COMPLETE).text == "All 8 email addresses are valid!"


# =============================================================================
# CELLS THAT SHOW MORE IN EXCEL THAN THE APP READS
# =============================================================================
@pins_today(gap="G147", closes_in="not decided")
def test_error_cell_is_taken_as_text(app, office, outlook, dialogs):
    """
    Pins today's behaviour — G147; change only through the Brief. A formula that has failed in Excel is sent to the
    client as `#N/A`, and nothing warns.
    """
    workbook = office.write_list(SMALL_LIST, [*HEADINGS, "Balance"], [(*client(office, 201), "#N/A")])
    assert openpyxl.load_workbook(workbook).active["D2"].data_type == "e", "openpyxl has not saved it as an error"
    app.browse_list(workbook)
    app.compose("Balance {Balance}", "<p>Your balance is Rs. {Balance}</p>")
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    [email] = outlook.items
    assert (email.subject, email.body_text) == ("Balance #N/A", "Your balance is Rs. #N/A")
    assert outlook.sent_to() == ["asha@example.com"]
    assert boxes(dialogs) == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert [line for line in app.app_log() if " - WARNING - " in line or " - ERROR - " in line] == []


@pins_today(gap="G148", closes_in="not decided")
def test_merged_cells_count_only_for_their_first_row(app, office, dialogs):
    """
    Pins today's behaviour — G148; change only through the Brief. Code and name are merged over two partners of one
    firm: the second one's letter has a gap, and the firm's file is missing.
    """

    def merge_code_and_name(book):
        book.active.merge_cells("A2:A3")
        book.active.merge_cells("B2:B3")

    rows = [client(office, 201), (None, None, "partner@example.com")]
    app.browse_list(office.edit_workbook(office.write_list(SMALL_LIST, HEADINGS, rows), merge_code_and_name))
    app.compose("Return for {Client Name}", LETTER)
    app.set_attachments(client_folder=office.flow_folder)
    app.open_send_tab()

    partner = {"Client Code": "", "Client Name": "", "Email": "partner@example.com"}
    assert app.window.tab_excel.get_data() == [office.flow_clients[0], partner]
    assert app.ticked() == [0, 1]
    assert [email.subject for email in app.emails()] == ["Return for Asha Traders", "Return for "]
    assert [app.file_names(row) for row in (0, 1)] == [["201_GSTR3B.pdf"], []]
    assert boxes(dialogs) == []


@pins_today(gap="G144", closes_in="not decided")
@pins_today(gap="G32", closes_in="Change 6")
def test_codes_shown_with_zeros_lose_them(app, office):
    """
    Pins today's behaviour — G144, G32; change only through the Brief. Excel shows 001 and 002 for the numbers 1 and 2;
    the table on the tab and the letter have lost the zeros. A code that is a text keeps them.
    """

    def show_three_digits(book):
        for cell in ("A2", "A3"):
            book.active[cell].number_format = "000"

    rows = [(1, *client(office, 201)[1:]), (2, *client(office, 202)[1:]), ("003", *client(office, 203)[1:])]
    app.browse_list(office.edit_workbook(office.write_list(SMALL_LIST, HEADINGS, rows), show_three_digits))
    app.compose("Code {Client Code}", LETTER)
    app.open_send_tab()

    assert [line[0] for line in table_on_the_tab(app)] == ["Client Code", "1", "2", "003"]
    assert [email.subject for email in app.emails()] == ["Code 1", "Code 2", "Code 003"]


# =============================================================================
# SOMETHING ELSE IS ASKED FOR WHILE A LIST IS LOADING
# =============================================================================
@pins_today(gap="G66", closes_in="not decided")
def test_list_asked_for_during_a_load_is_dropped(app, office, dialogs):
    """
    Pins today's behaviour — G66; change only through the Brief. A file dropped on the tab while another one is loading
    is never read, and nothing says so.
    """
    hold = app.hold_next_load()
    app.browse_list(office.flow_list)
    assert hold.reached
    app.load_list(office.other_list, wait=False)  # as a file dropped on the tab does: Browse… is greyed out meanwhile
    assert number_of_rows(app) == "Loading clients_flow.xlsx…"
    assert not app.window.tab_excel.browse_btn.isEnabled()

    hold.release()
    app.wait_for_reads()

    assert app.bottom_line() == "Loaded 8 rows from Excel"
    assert app.window.tab_excel.file_label.text() == "clients_flow.xlsx"
    assert number_of_rows(app) == "8 rows"
    assert app.window.tab_excel.get_data() == office.flow_clients
    assert len(app.threads("workbook")) == 1
    assert boxes(dialogs) == []


@pins_today(gap="G66", closes_in="not decided")
def test_profile_loaded_during_a_load_mixes_two_campaigns(app, office, dialogs):
    """
    Pins today's behaviour — G66; change only through the Brief. The profile's own workbook is never read, but its
    letter and files are taken over: the clients of one campaign get the letter of the other.
    """
    app.ready_to_send()
    readings_before = len(app.threads("workbook"))
    hold = app.hold_next_load()
    app.refresh_list(wait=False)
    hold.wait_until_reached()
    app.load_profile(office.other_profile, wait=False)
    assert (dialogs.shown[-1].title, dialogs.shown[-1].text) == ("Profile Loaded", "Profile loaded successfully!")

    hold.release()
    app.wait_for_reads()
    app.open_send_tab()

    assert len(app.threads("workbook")) == readings_before + 1
    assert app.window.tab_excel.get_data() == office.flow_clients
    names = [one["Client Name"] for one in office.flow_clients]
    assert [email.subject for email in app.emails()] == [f"Audit papers for {name}" for name in names]
    letter = "Dear Asha Traders,\nPlease send the audit papers. Client code: 201."
    assert plain_text(app.emails()[0].body_html) == letter
    assert [app.file_names(row) for row in ALL_EIGHT] == [["Audit_Checklist.pdf"]] * 8


@pins_today(gap="G98", closes_in="not decided")
def test_new_session_during_a_load_brings_the_list_back(app, office, dialogs):
    """
    Pins today's behaviour — G98; change only through the Brief. New Session empties the window, but does not stop the
    load that is going: the old list comes back by itself, with everyone ticked.
    """
    hold = app.hold_next_load()
    app.browse_list(office.flow_list)
    assert hold.reached
    app.new_session()
    assert app.bottom_line() == "New session started"
    assert app.window.tab_excel.file_label.text() == "No file selected"
    assert app.ticked() == []

    hold.release()
    app.wait_for_reads()

    assert app.bottom_line() == "Loaded 8 rows from Excel"
    assert app.window.tab_excel.file_label.text() == "clients_flow.xlsx"
    assert app.window.tab_excel.get_data() == office.flow_clients
    assert app.ticked() == ALL_EIGHT
    assert boxes(dialogs) == [constants.TITLE_NEW_SESSION_QUESTION]


# =============================================================================
# THE COLUMNS THE APP CHOOSES BY ITSELF, AND A LIST THAT IS READ AGAIN
# =============================================================================
WRONG_GUESS = pins_today(gap="G28", closes_in="not decided")


@pytest.mark.parametrize(
    "headings, to, identifier",
    [
        pytest.param(("Client Code", "Email"), "Email", "Client Code", id="plain"),
        pytest.param(("To Address", "Client Code", "Email"), "Email", "Client Code", id="email before to"),
        pytest.param(("CC Email", "Client Mail"), "CC Email", "Client Mail", id="cc first", marks=WRONG_GUESS),
        pytest.param(("Paid", "Client Code", "Email"), "Email", "Paid", id="paid", marks=WRONG_GUESS),
        pytest.param(("Name", "Code", "Phone"), "Name", "Code", id="no address", marks=WRONG_GUESS),
    ],
)
def test_columns_are_guessed_by_these_words(headings, to, identifier, app, office):
    """
    R14: To and Identifier 1 are guessed by words in the headings, the others never. (The last three pin today's
    behaviour — G28; change only through the Brief: a copy column for To, `Paid` for the word `id` in it, and simply the
    first column where no heading speaks of an address.)
    """
    app.browse_list(office.write_list(SMALL_LIST, headings, [["x"] * len(headings)]))

    assert app.columns() == usual_columns_but(to=to, identifier=identifier)


@pins_today(gap="G152", closes_in="not decided")
def test_change_saved_in_excel_counts_only_after_refresh(app, office, dialogs):
    """
    Pins today's behaviour — G152; change only through the Brief. The app does not notice that the workbook was saved
    again. (Feature F1: Refresh brings the change, and keeps the columns chosen by hand.)
    """
    app.browse_list(office.flow_list)
    app.choose_columns(identifier2="Client Name")
    office.edit_workbook(office.flow_list, lambda book: book.active.cell(2, 3, "asha.new@example.com"))
    app.open_send_tab()
    assert app.emails()[0].to == ["asha@example.com"]
    assert app.progress_lines() == boxes(dialogs) == []

    app.refresh_list()
    app.open_send_tab()

    assert app.emails()[0].to == ["asha.new@example.com"]
    assert app.columns() == usual_columns_but(identifier2="Client Name")


@pins_today(gap="G81", closes_in="Change 11")
def test_renamed_heading_is_swapped_for_the_guess_at_refresh(app, office, dialogs):
    """
    Pins today's behaviour — G81; change only through the Brief. The heading chosen for To has another name now: the app
    takes its own guess, the column of the copies, and says nothing.
    """
    row = (201, "accounts@example.com", "asha@example.com")
    workbook = office.write_list(SMALL_LIST, ["Client Code", "CC Email", "Client Mail"], [row])
    app.browse_list(workbook)
    app.choose_columns(to="Client Mail")
    assert app.columns()["to"] == "Client Mail"

    office.edit_workbook(workbook, lambda book: book.active.cell(1, 3, "Mail of client"))
    app.refresh_list()

    assert app.bottom_line() == "Refreshed — 1 rows reloaded from file"
    assert app.window.tab_excel.get_columns() == ["Client Code", "CC Email", "Mail of client"]
    assert app.columns()["to"] == "CC Email"
    assert boxes(dialogs) == []


@pytest.mark.parametrize(
    "hidden",
    [
        pytest.param("row", marks=pins_today(gap="G84", closes_in="decided")),
        pytest.param("column", marks=pins_today(gap="G149", closes_in="not decided")),
    ],
)
def test_rows_and_columns_hidden_in_excel_are_loaded(hidden, app, office, dialogs):
    """
    Pins today's behaviour — G84 (`row`), G149 (`column`); change only through the Brief. The app does not look what is
    hidden: a client filtered out in Excel is ticked, and To can be a column nobody sees there.
    """
    if hidden == "row":
        workbook = office.write_list(SMALL_LIST, HEADINGS, [client(office, 201), client(office, 202)])
        office.edit_workbook(workbook, lambda book: setattr(book.active.row_dimensions[3], "hidden", True))
        app.browse_list(workbook)
        assert app.bottom_line() == "Loaded 2 rows from Excel"
        assert app.window.tab_excel.get_data() == office.flow_clients[:2]
        assert app.ticked() == [0, 1]
    else:
        row = (201, "asha.old@example.com", "asha@example.com")
        workbook = office.write_list(SMALL_LIST, ["Client Code", "Old Email", "Email"], [row])
        office.edit_workbook(workbook, lambda book: setattr(book.active.column_dimensions["B"], "hidden", True))
        app.browse_list(workbook)
        assert app.bottom_line() == "Loaded 1 rows from Excel"
        assert app.columns() == usual_columns_but(to="Old Email")
    assert boxes(dialogs) == []


# =============================================================================
# VALIDATE EMAILS
# =============================================================================
def test_validate_emails_button(app, office):
    """R1 to R4: the tab marks and counts wrong addresses, not missing ones; the button names both, and known slips."""
    addresses = [
        None,
        "ashaexample.com",
        "a@@example.com",
        "a@example",
        "a@example.com, b@example.com",
        "asha@gmial.com",  # the one address that is not made for examples: R3 needs it, and it is only looked at
        "harsha@example.com",
    ]
    rows = [(code, f"Client {code}", address) for code, address in enumerate(addresses, start=201)]
    app.browse_list(office.write_list(SMALL_LIST, HEADINGS, rows))

    tab = app.window.tab_excel
    assert tab.validation_label.text() == "⚠ 4 invalid email(s)"
    cells = [tab.preview_table.item(line, 2) for line in range(7)]
    marks = [(cell.toolTip(), cell.background().style() != Qt.NoBrush) for cell in cells]
    assert marks == [("", False), *[("Invalid email format", True)] * 4, ("", False), ("", False)]
    assert app.validate_emails(constants.TITLE_EMAIL_VALIDATION_ISSUES).text.splitlines() == [
        "Found 6 issue(s):",
        "",
        "Row 2: Empty email",
        "Row 3: ashaexample.com: Missing @ symbol",
        "Row 4: a@@example.com: Multiple @ symbols",
        "Row 5: a@example: Invalid domain (missing dot)",
        "Row 6: a@example.com, b@example.com: Multiple @ symbols",
        "Row 7: Did you mean asha@gmail.com? (currently: asha@gmial.com)",
    ]


@pins_today(gap="G203", closes_in="not decided")
def test_validate_emails_names_the_wrong_excel_row(app, office):
    """
    Pins today's behaviour — G203; change only through the Brief. The client stands in row 6 of Excel; the button says
    row 3, where the headings are: it counts neither what lies above them nor empty rows.
    """
    rows = [None, HEADINGS, client(office, 201), None, (202, "Bharat Steels", "bad")]
    workbook = office.write_list(SMALL_LIST, ["Reminders 2026"], rows)
    assert openpyxl.load_workbook(workbook).active["C6"].value == "bad"
    app.browse_list(workbook)
    app.apply_start(3, 1)

    found = app.validate_emails(constants.TITLE_EMAIL_VALIDATION_ISSUES)
    assert found.text == "Found 1 issue(s):\n\nRow 3: bad: Missing @ symbol"


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# =============================================================================
@pytest.mark.parametrize("sheet", ["with a used-range note", "without one"])
def test_cell_beside_the_list_does_not_stop_the_load(sheet, app, office, dialogs):
    """R11: a remark right of the last heading makes one more column; without the note it is passed over."""
    rows = [(*client(office, 201), "call first"), client(office, 202)]
    workbook = office.write_list(SMALL_LIST, HEADINGS, rows)
    if sheet == "without one":
        workbook = office.rewrite_sheet(workbook, without_the_note)
    app.browse_list(workbook)

    clients = office.flow_clients[:2]
    if sheet == "with a used-range note":
        clients = [clients[0] | {"Column_4": "call first"}, clients[1] | {"Column_4": ""}]
    assert app.window.tab_excel.get_columns() == list(clients[0])
    assert app.window.tab_excel.get_data() == clients
    assert boxes(dialogs) == []


def test_every_word_of_the_guess_counts_in_its_order(app, office):
    """R14: every word the app looks for, the most telling first, wherever its heading stands."""
    to_words = ["Email", "E-mail", "Mail", "To", "Recipient"]
    identifier_words = ["Identifier", "ID", "Code", "PAN", "GSTIN", "Client"]

    for gone, identifier in enumerate(identifier_words):
        to_words_left = to_words[min(gone, len(to_words) - 1) :]  # one of them stays to the end
        headings = ["Phone", *reversed(to_words_left), *reversed(identifier_words[gone:])]
        app.browse_list(office.write_list(f"without_{gone}.xlsx", headings, [["x"] * len(headings)]))
        assert app.columns() == usual_columns_but(to=to_words_left[0], identifier=identifier), headings


def test_refresh_reads_the_same_sheet_from_the_same_start(app, office):
    """R10, R13: Apply reads the sheet that was chosen; Refresh reads the same part anew, and keeps the columns."""
    workbook = write_lower(office)
    app.browse_list(workbook)
    app.choose_sheet("Second")
    app.apply_start(3, 2)
    assert app.window.tab_excel.get_data() == office.other_clients[:2]
    app.choose_columns(identifier2="Client Name")

    office.edit_workbook(workbook, lambda book: book["Second"].append(("call first", *client(office, 303))))
    app.refresh_list()

    assert app.bottom_line() == "Refreshed — 3 rows reloaded from file"
    assert app.window.tab_excel.get_data() == office.other_clients[:3]
    assert (shown_sheet(app), start_boxes(app)) == ("Second", (3, 2))
    assert app.columns() == usual_columns_but(identifier2="Client Name")


@pins_today(gap="G49", closes_in="Change 11", note="new question")
@pytest.mark.parametrize("box", ["row", "column"])
def test_number_typed_but_not_applied_counts_at_refresh(box, app, office, dialogs):
    """
    Pins today's behaviour — G49; change only through the Brief. Its other route, which needs no earlier list: a 2 typed
    into a box of "Data starts at", Apply not clicked. A repair that only sets the boxes back leaves this as it is.
    """
    app.browse_list(office.flow_list)
    tab = app.window.tab_excel
    {"row": tab.start_row_spin, "column": tab.start_col_spin}[box].setValue(2)

    app.refresh_list()

    if box == "row":
        assert app.bottom_line() == "Refreshed — 7 rows reloaded from file"
        assert tab.get_columns() == ["201", "Asha Traders", "asha@example.com"]
    else:
        assert app.bottom_line() == "Refreshed — 8 rows reloaded from file"
        assert tab.get_columns() == ["Client Name", "Email"]
    assert boxes(dialogs) == []


def test_worksheet_box_offers_the_sheets_of_this_workbook(app, office, dialogs):
    """R13: all of them, in Excel's order; those of the workbook before are gone, so Refresh finds the one it names."""
    box = app.window.tab_excel.sheet_combo
    app.browse_list(write_months(office))
    assert offered_in(box) == ["Jan", "Feb"]

    app.browse_list(office.flow_list)
    app.refresh_list()

    assert offered_in(box) == ["Clients"]
    assert app.bottom_line() == "Refreshed — 8 rows reloaded from file"
    assert boxes(dialogs) == []


def test_tab_is_greyed_out_while_a_list_is_loading(app, office):
    """Feature F1, C11: meanwhile nothing on the tab can ask for another reading. Before the first list Browse… can."""
    assert what_can_be_used(app) == ["Browse..."]
    app.browse_list(office.flow_list)
    assert what_can_be_used(app) == ALL_CONTROLS

    hold = app.hold_next_load()
    app.refresh_list()
    assert hold.reached
    assert what_can_be_used(app) == []
    hold.release()
    app.wait_for_reads()
    assert what_can_be_used(app) == ALL_CONTROLS


TWO_FILES, ALL_THREE = ["201_GSTR1.pdf", "201_GSTR3B.pdf"], ["201_GSTR1.pdf", "201_GSTR3B.pdf", "Asha Traders.pdf"]


@pytest.mark.parametrize(
    "box, first, then",
    [
        # What is chosen, and what Asha's email then holds: straight after Browse…, and once more after a Refresh
        ("to", ("Email", ["asha@example.com"]), ("Accounts Email", ["accounts.201@example.net"])),
        ("cc", ("Email", ["asha@example.com"]), ("Accounts Email", ["accounts.201@example.net"])),
        ("bcc", ("Email", ["asha@example.com"]), ("Accounts Email", ["accounts.201@example.net"])),
        ("identifier", ("Client Name", ["Asha Traders.pdf"]), ("Client Code", TWO_FILES)),
        ("identifier2", ("Client Name", ALL_THREE), (None, TWO_FILES)),
        ("identifier_logic", ("AND", ["201_GSTR1.pdf"]), ("OR", TWO_FILES)),
    ],
    ids=["To", "CC", "BCC", "Identifier 1", "Identifier 2", "AND and OR"],
)
def test_column_chosen_by_hand_counts_for_the_emails(box, first, then, app, office):
    """Feature F2: every one of the six choices, made alone in its own box, reaches the emails."""
    app.browse_list(write_two_sheets(office))
    app.set_attachments(client_folder=office.write_files("small", ALL_THREE))
    if box == "identifier_logic":
        app.choose_columns(identifier2="Return Type")  # without a second code AND and OR are the same

    def what_ashas_email_holds():
        app.open_send_tab()
        return sorted(app.file_names(0)) if box.startswith("identifier") else getattr(app.emails()[0], box)

    app.choose_columns(**{box: first[0]})
    assert what_ashas_email_holds() == first[1]
    app.refresh_list()
    assert what_ashas_email_holds() == first[1]
    app.choose_columns(**{box: then[0]})
    assert what_ashas_email_holds() == then[1]


def test_refresh_keeps_every_column_choice(app, office):
    """Feature F1: none of the six is what the app would choose; `-- None --` for Identifier 1 is a choice as well."""
    choices = {
        "to": "Email",
        "cc": "Accounts Email",
        "bcc": "Client Name",
        "identifier": None,
        "identifier2": "Return Type",
        "identifier_logic": "AND",
    }
    app.browse_list(write_two_sheets(office))
    assert app.columns() == usual_columns_but(to="Accounts Email")
    app.choose_columns(**choices)

    app.refresh_list()

    assert app.columns() == choices


def test_blank_template_is_read_as_it_is_meant(app, office, dialogs):
    """Feature F4: the app's own blank list, exported and then chosen with Browse…, needs no choice of columns."""
    blank = office.folder / "blank.xlsx"
    dialogs.answer_file(constants.TITLE_SAVE_EXCEL_TEMPLATE, [blank])
    dialogs.answer(constants.TITLE_TEMPLATE_EXPORTED, "ok")
    app.window.tab_excel.export_template_btn.click()
    assert dialogs.shown[-1].text == f"Template saved to:\n{blank.as_posix()}"

    app.browse_list(blank)

    assert app.window.tab_excel.get_columns() == ["Name", "Email", "CC", "Identifier", "Custom1", "Custom2"]
    assert (app.columns()["to"], app.columns()["identifier"]) == ("Email", "Identifier")
    addresses = [one["Email"] for one in app.window.tab_excel.get_data()]
    assert addresses == ["john@example.com", "jane@example.com"]


def test_new_session_leaves_nothing_on_the_excel_tab(app, office):
    """Feature F20, as far as this tab goes: it says what it says in a window that has just been opened."""
    in_a_new_window = what_the_tab_says(app)
    app.browse_list(write_two_sheets(office))
    app.choose_columns(identifier2="Return Type", identifier_logic="AND")
    assert [name for name, now in what_the_tab_says(app).items() if now == in_a_new_window[name]] == []

    app.new_session()

    assert what_the_tab_says(app) == in_a_new_window
    # That Apply and Validate Emails can still be clicked is G111, which stays unwritten on purpose (plan, 10.14)
    assert {"Refresh", "Worksheet"}.isdisjoint(what_can_be_used(app))


def test_headings_of_the_list_reach_the_compose_tab(app, office):
    """Feature F5: they are offered for the subject and for the letter, and the line under the letter goes by them."""
    compose = app.window.tab_compose
    app.compose("GST return for {Client Name}", "<p>Your balance is Rs. {Balance}</p>")

    def offered():  # the first entry of each box only says what the box is for
        return offered_in(compose.subject_var_combo)[1:], offered_in(compose.body_editor.var_combo)[1:]

    app.browse_list(office.flow_list)
    assert offered() == (list(HEADINGS), list(HEADINGS))
    assert compose.var_info_label.text() == "⚠ Missing columns: Balance"

    app.browse_list(office.write_list(SMALL_LIST, [*HEADINGS, "Balance"], [(*client(office, 201), 900)]))
    assert offered() == ([*HEADINGS, "Balance"], [*HEADINGS, "Balance"])
    assert compose.var_info_label.text().startswith("✓ Using 2 variable(s): ")  # behind it both names, in any order


def test_recipients_tab_puts_the_chosen_columns_first(app, office):
    """Features F2 and F13: To and Identifier 1 as they are chosen now, then the others."""
    table = app.window.tab_recipients.recipient_list.table

    def headings():
        return [table.horizontalHeaderItem(column).text() for column in range(1, table.columnCount())]

    app.browse_list(write_two_sheets(office))
    assert headings() == ["Accounts Email", "Client Code", "Client Name", "Email", "Return Type"]

    app.choose_columns(to="Email", identifier="Client Name")

    assert headings() == ["Email", "Client Name", "Client Code", "Accounts Email", "Return Type"]
