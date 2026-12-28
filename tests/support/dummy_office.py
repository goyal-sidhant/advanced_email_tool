"""
FILE: tests/support/dummy_office.py

PURPOSE: The made-up office: its lists of clients, client folders, notices, letters and one profile, written into a
         folder of the test's own (plan of 0.1, Section 9).

CONTAINS:
- DummyOffice      — the office: build(), its places and texts, and what a check adds to it: write_list(),
                     edit_workbook(), rewrite_sheet(), write_files(), write_profile()
- whole_mapping()  — the six column choices, of which a check names only those that differ
- main()           — writes the office into a folder of your own, for the office-PC checks

DEPENDS ON:
- openpyxl                    → writes the workbooks, always in its ordinary way
- config.py                   → the version that stands in a profile
- tests/support/constants.py  → the names of the files, the usual columns

USED BY:
- tests/conftest.py             → the fixture `office`
- tests/support/app_harness.py  → ready_to_send(), load_list()
- the tests; tests/manual/practice_window.py (part E)

RULES FOR THIS FILE:
- Made-up clients only: addresses of example.com, example.org and example.net, which no mail can reach.
- Nothing is written outside the office's folder: every method asks _inside() for its path first.
- Written the ordinary way, never openpyxl's write-only way: that leaves out the empty cells at the end of a row, and
  the app then says {MISSING} for them.
- tests/test_safety_net_support.py holds the tables of Section 9 a second time, typed anew. A change here needs one
  there, and one in the plan.

CHANGE LOG:
| Date       | Change  | Why                                                                     |
|------------|---------|-------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B: every check works on the same made-up clients    |
| 28-12-2026 | Changed | A file also holds the name of its folder; one description (plan of 0.1, |
|            |         | 16.8, point 124)                                                        |
| 28-12-2026 | Changed | What Codex found (step .7): nothing is written outside its folder       |
"""

# Group 1: Python standard library
import json
import sys
import zipfile
from collections.abc import Callable, Iterable
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, Any

# Group 2: Third-party libraries. openpyxl is loaded only where a workbook is written. In a test run that spares
# nothing: the app's own core/excel_handler.py loads it as soon as tests/conftest.py loads the app.
if TYPE_CHECKING:
    import openpyxl

# Group 3: This project's modules
from support import constants

# =============================================================================
# THE THREE LISTS (plan of 0.1, 9.1 to 9.3). None is an empty cell; None in the place of a client is a blank row
# =============================================================================
_HEADINGS = ("Client Code", "Client Name", "Email")

_FLOW_ROWS = (
    (201, "Asha Traders", "asha@example.com"),
    (202, "Bharat Steels", "bharat@example.com"),
    (203, "Chandra Motors", "chandra@example.com"),
    (204, "Deepak Textiles", "deepak@example.com"),
    (205, "Eshan Foods", "eshan@example.com"),
    (206, "Farida Exports", "farida@example.com"),
    (207, "Gopal Agencies", "gopal@example.com"),
    (208, "Harsha Pharma", "harsha@example.com"),
)
_FLOW_SUBJECT = "GST return for {Client Name}"
_FLOW_BODY = "<p>Dear {Client Name},</p><p>Your return is attached. Client code: {Client Code}.</p>"

_OTHER_ROWS = (
    (301, "Indus Mills", "indus@example.org"),
    (302, "Jaya Prints", "jaya@example.org"),
    (303, "Kiran Tools", "kiran@example.org"),
    (304, "Lotus Papers", "lotus@example.org"),
    (305, "Mohan Cables", "mohan@example.org"),
)
_OTHER_SUBJECT = "Audit papers for {Client Name}"
_OTHER_BODY = "<p>Dear {Client Name},</p><p>Please send the audit papers. Client code: {Client Code}.</p>"

_GOLDEN_HEADINGS = (
    "Client Code", "Client Name", "Email", "CC", "BCC", "Return Type", "Amount", "Rate", "Due Date", "Remark"
)
_DUE = datetime(2026, 4, 20)
_GOLDEN_ROWS = (
    (101, "Asha Traders", "asha@example.com", None, None, "GSTR3B", 150000, 0.18, _DUE, "first reminder"),
    (1010, "Bharat & Sons <Exports>", "bharat@example.com", "accounts@example.com", None, "GSTR3B", 1234.56, 0.05, _DUE,
     None),
    (202, "Chandra Motors", "chandra@example.com ; chandra.two@example.com;", None, "records@example.com", "GSTR1", 0,
     0.12, _DUE, None),
    (303, "Deepak Textiles", "deepak@example.com, deepak.two@example.com", None, "Records@example.com", "GSTR3B", 99.5,
     0.28, _DUE, None),
    None,  # wholly blank on purpose, Excel's row 6: the app skips it, so the next client is row 4 as the app counts
    (404, "Eshan Foods", None, None, None, "GSTR3B", 10, 0.18, _DUE, None),
    (505, "Farida Exports", "farida@example.com", "farida.cc@example.com; farida.two@example.com", None, None, 20, 0.18,
     _DUE, None),
    ("abc77", "Gopal Agencies", "gopal@example.com", None, None, "GSTR1", 30, 0.18, _DUE, None),
    (606, "Harsha Pharma", "harsha@example.com", None, None, "GSTR3B", 40, 0.18, _DUE, None),
    (None, "Isha Stores", "isha@example.com", None, None, "GSTR1", 50, 0.18, _DUE, None),
    (707, "Jaya Mills", "asha@example.com", None, None, "GSTR3B", 60, 0.18, _DUE, None),
)
_GOLDEN_FORMATS = {"Amount": "#,##0.00", "Rate": "0%", "Due Date": "DD-MM-YYYY"}  # as staff format these columns
_GOLDEN_FILES = (
    "101_GSTR3B.pdf",
    "1010_GSTR3B.pdf",
    "202_GSTR1.pdf",
    "303_GSTR3B.pdf",
    "404_GSTR3B.pdf",
    "505_GSTR3B.pdf",
    "505_GSTR1.pdf",
    "ABC77_GSTR1.PDF",
    "707_GSTR3B.pdf",
    "Challan_20261010.pdf",
    "old/101_GSTR3B_2025.pdf",
    "303/GSTR3B_summary.pdf",
)
_GOLDEN_SUBJECT = "{Return Type} for {Client Name} - Rs. {Amount}"
_GOLDEN_BODY = (
    "<p>Dear {Client Name},</p><p>Amount {Amount}, rate {Rate}, due {Due Date}. Code {Client Code}.</p>"
    "<p>[{client name}] [{ Client Name }] [{Remark}] [{NoSuchColumn}]</p>"
)
_GOLDEN_BCC = "records@example.com"


# =============================================================================
# SMALL HELPERS
# =============================================================================
def whole_mapping(mapping: dict[str, str | None] | None) -> dict[str, str | None]:
    """
    WHAT:
        The six column choices of the Excel tab: the usual ones, with those of `mapping` in their place.

    WHY ADDED:
        A check names only what differs from To = Email, Identifier 1 = Client Code, nothing else, OR.

    CALLED BY:
        → self → DummyOffice.write_profile()
        → tests/support/app_harness.py → load_list()

    EDGE CASES HANDLED:
        - A key the app does not know, such as "identifier_2" → AssertionError: the app would pass over it

    PARAMETERS:
        mapping (dict | None): some of the app's keys to, cc, bcc, identifier, identifier2 and identifier_logic (OR
            or AND); None in the place of a heading is `-- None --`.

    RETURNS:
        dict[str, str | None]: all six.
    """
    unknown = set(mapping or {}) - set(constants.USUAL_COLUMNS)
    assert not unknown, f"No column choice of the app has this name: {sorted(unknown)}"
    return constants.USUAL_COLUMNS | (mapping or {})


def _clients(headings: tuple[str, ...], rows: Iterable[tuple[Any, ...] | None]) -> list[dict[str, Any]]:
    """
    WHAT: The clients of a list as the app holds them once it is loaded: without blank rows, an empty cell as "".
    CALLED BY: DummyOffice.build()
    RETURNS: One dictionary for each client, by heading, in the order of the list.
    """
    return [
        {heading: "" if value is None else value for heading, value in zip(headings, row, strict=True)}
        for row in rows
        if row is not None
    ]


@dataclass
class DummyOffice:
    """
    The made-up office: where its files lie, and what stands in them.

    folder                                          everything below lies in it
    flow_list, other_list, golden_list              the workbooks
    flow_folder, other_folder, golden_folder        the client folders
    notice_file, other_notice, golden_notice        the file for everyone of each
    other_profile                                   a profile of the other list's campaign, audit.json
    flow_clients, other_clients, golden_clients     one dictionary for each client, exactly as tab_excel.get_data()
                                                    holds them: the place in this list is the row number
    flow_subject, flow_body, other_..., golden_...  the letters
    golden_bcc                                      the Universal BCC of the golden campaigns
    """

    folder: Path
    flow_list: Path
    other_list: Path
    golden_list: Path
    flow_folder: Path
    other_folder: Path
    golden_folder: Path
    notice_file: Path
    other_notice: Path
    golden_notice: Path
    other_profile: Path
    flow_clients: list[dict[str, Any]]
    other_clients: list[dict[str, Any]]
    golden_clients: list[dict[str, Any]]
    flow_subject: str = _FLOW_SUBJECT
    flow_body: str = _FLOW_BODY
    other_subject: str = _OTHER_SUBJECT
    other_body: str = _OTHER_BODY
    golden_subject: str = _GOLDEN_SUBJECT
    golden_body: str = _GOLDEN_BODY
    golden_bcc: str = _GOLDEN_BCC

    @classmethod
    def build(cls, folder: Path, keep: bool = False) -> "DummyOffice":
        """
        WHAT:
            Writes the files of Sections 9.1 to 9.3 into a folder, and says where they are.

        CALLED BY:
            → tests/conftest.py → the fixture `office`
            → self → main(); tests/manual/practice_window.py (part E), with keep=True

        CALLS:
            → self → write_list(), write_files(), write_profile()

        EDGE CASES HANDLED:
            - The folder is not there yet → it is made
            - keep → a file that is already there stays as it is, also one the person has changed or has open in Excel;
              only what is missing is written

        PARAMETERS:
            folder (Path): best one of the test's own, such as tmp_path / "office".
            keep (bool): for the practice window, whose folder stays between two starts.

        RETURNS:
            DummyOffice
        """
        folder = Path(folder).resolve()
        folder.mkdir(parents=True, exist_ok=True)
        office = cls(
            folder=folder,
            flow_list=folder / constants.FLOW_LIST,
            other_list=folder / constants.OTHER_LIST,
            golden_list=folder / constants.GOLDEN_LIST,
            flow_folder=folder / constants.FLOW_FOLDER,
            other_folder=folder / constants.OTHER_FOLDER,
            golden_folder=folder / constants.GOLDEN_FOLDER,
            notice_file=folder / constants.NOTICE_FILE,
            other_notice=folder / constants.OTHER_NOTICE,
            golden_notice=folder / constants.GOLDEN_NOTICE,
            other_profile=folder / constants.OTHER_PROFILE,
            flow_clients=_clients(_HEADINGS, _FLOW_ROWS),
            other_clients=_clients(_HEADINGS, _OTHER_ROWS),
            golden_clients=_clients(_GOLDEN_HEADINGS, _GOLDEN_ROWS),
        )

        def is_wanted(path: Path) -> bool:
            """WHAT: Whether this file is to be written. RETURNS: False only for one that is kept."""
            return not (keep and path.exists())

        if is_wanted(office.flow_list):
            office.write_list(constants.FLOW_LIST, _HEADINGS, _FLOW_ROWS)
        if is_wanted(office.other_list):
            office.write_list(constants.OTHER_LIST, _HEADINGS, _OTHER_ROWS)
        if is_wanted(office.golden_list):
            office.write_list(constants.GOLDEN_LIST, _GOLDEN_HEADINGS, _GOLDEN_ROWS)
            office.edit_workbook(office.golden_list, _format_the_golden_list)

        files = {
            constants.FLOW_FOLDER: [f"{row[0]}_GSTR3B.pdf" for row in _FLOW_ROWS],
            constants.OTHER_FOLDER: [f"{row[0]}_Audit.pdf" for row in _OTHER_ROWS],
            constants.GOLDEN_FOLDER: _GOLDEN_FILES,
            ".": (constants.NOTICE_FILE, constants.OTHER_NOTICE, constants.GOLDEN_NOTICE),
        }
        for place, names in files.items():
            office.write_files(place, [name for name in names if is_wanted(folder / place / name)])

        if is_wanted(office.other_profile):
            office.write_profile(
                constants.OTHER_PROFILE,
                workbook=office.other_list,
                subject=office.other_subject,
                body=office.other_body,
                everyone=[office.other_notice],
                client_folder=office.other_folder,
            )
        return office

    # -------------------------------------------------------------------------
    # What a check adds to it
    # -------------------------------------------------------------------------
    def _inside(self, path: Path | str) -> Path:
        """
        WHAT: A path in the office's folder.
        WHY ADDED: A whole path, or one with "..", may name a real document, and the methods below would write over it.
        CALLED BY: every method below, before it opens or makes anything
        RETURNS: The path. Raises AssertionError when it leads out of the folder.
        """
        place = self.folder / path
        if not place.resolve().is_relative_to(self.folder):
            raise AssertionError(f"This does not lie in the made-up office: {place}")
        return place

    def write_list(
        self, name: str, headings: Iterable[Any], rows: Iterable[Iterable[Any] | None], sheet: str = "Clients"
    ) -> Path:
        """
        WHAT:
            One more small workbook in the office's folder: the headings in row 1, the rows below.

        CALLED BY:
            → self → build(); the tests, for the small lists of Section 9.4

        EDGE CASES HANDLED:
            - None in the place of a row → that row of the sheet stays blank
            - None in the place of a value → that cell stays empty
            - A list of this name exists → it is replaced, as when the office saves it again. The app holds no
              workbook open, so this works while it has the list

        PARAMETERS:
            name (str): with its ending, such as "small.xlsx".
            headings (Iterable): the cells of row 1; None is an empty one.
            rows (Iterable): a number stays a number and a date a date, so write a code as 201, not as "201", where the
                office would.
            sheet (str): the name of its one sheet.

        RETURNS:
            Path: the workbook.
        """
        import openpyxl

        path = self._inside(name)
        book = openpyxl.Workbook()
        book.active.title = sheet
        for row_number, row in enumerate([headings, *rows], start=1):
            for column_number, value in enumerate(row or (), start=1):
                if value is not None:
                    book.active.cell(row_number, column_number, value)
        book.save(path)
        return path

    def edit_workbook(self, workbook: Path, change: Callable[[openpyxl.Workbook], Any]) -> Path:
        """
        WHAT: What a person does in Excel: opens the workbook, changes it and saves it in its place.
        CALLED BY: self → build(); the tests: a second sheet, the sheet in view, merged cells, a cell format, a hidden
                   row or column, a change saved while the app has the list
        PARAMETERS: change (Callable): gets the openpyxl workbook; what it gives back is not used.
        RETURNS: The same path. What a formula had as its saved result is gone: openpyxl never writes one.
        """
        import openpyxl

        workbook = self._inside(workbook)
        book = openpyxl.load_workbook(workbook)
        change(book)
        book.save(workbook)
        return workbook

    def rewrite_sheet(self, workbook: Path, change: Callable[[str], str]) -> Path:
        """
        WHAT:
            A copy of the workbook, beside it, whose first sheet went through `change` as the text it is on the disk.

        WHY ADDED:
            Two things openpyxl cannot write: a formula with its saved result, and a wrong used-range note (9.4).

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - `change` gives the text back as it was → AssertionError: the old text was not found, and the check would
              be green for nothing. openpyxl writes `<v></v>` where the package lxml is installed and `<v />` where it
              is not, so find it by a pattern

        PARAMETERS:
            workbook (Path): one that openpyxl has written.
            change (Callable[[str], str]): from the XML of the sheet to the new XML.

        RETURNS:
            Path: the copy, with `_rewritten` added to its name.
        """
        workbook = self._inside(workbook)
        copy = workbook.with_stem(workbook.stem + constants.REWRITTEN)
        with zipfile.ZipFile(workbook) as old, zipfile.ZipFile(copy, "w", zipfile.ZIP_DEFLATED) as new:
            for part in old.infolist():
                content = old.read(part)
                if part.filename == constants.FIRST_SHEET_IN_A_WORKBOOK:
                    before = content.decode("utf-8")
                    after = change(before)
                    assert after != before, f"Nothing was changed in the sheet: {before[:300]}"
                    content = after.encode("utf-8")
                new.writestr(part, content)
        return copy

    def write_files(self, folder_name: str, names: Iterable[str]) -> Path:
        """
        WHAT:
            One more client folder in the office's folder, with small files of these names.

        CALLED BY:
            → self → build(); the tests

        EDGE CASES HANDLED:
            - "/" in a name → a subfolder is made for it
            - No names → the folder is made, and is empty
            - The folder is there already → the files are added to it

        ASSUMPTIONS:
            - No file is empty, and none is a real document: the app never looks into one. Each holds the name of its
              folder and its own, so no two of them have the same bytes. No check may count on a size: it reads it from
              the disk.

        PARAMETERS:
            folder_name (str): inside the office's folder.
            names (Iterable[str]): such as ["201_a.pdf", "old/201_b.pdf"].

        RETURNS:
            Path: the folder.
        """
        folder = self._inside(folder_name)
        folder.mkdir(parents=True, exist_ok=True)
        for name in names:
            path = self._inside(folder / name)
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(f"Made-up file of the made-up office: {folder_name}/{name}\n", encoding="utf-8")
        return folder

    def write_profile(
        self,
        name: str,
        workbook: Path | None = None,
        mapping: dict[str, str | None] | None = None,
        subject: str = "",
        body: str = "",
        universal_bcc: str = "",
        everyone: Iterable[Path] = (),
        client_folder: Path | None = None,
        recursive: bool = False,
        enable_static: bool = True,
        enable_dynamic: bool = True,
        account: str = "",
    ) -> Path:
        """
        WHAT:
            A profile file in the app's own layout ([Data] 4.6), with every key.

        CALLED BY:
            → self → build(); the tests, for profiles the window itself would not write (a workbook that is gone)

        CALLS:
            → self → whole_mapping()

        EDGE CASES HANDLED:
            - A path or a text is left out → written as an empty text, as the app writes one. (For a letter the app
              itself writes the page Qt makes of an empty one; loaded, both are the same empty letter: tried)
            - The name has no ending → `.json` is added, as the app does

        PARAMETERS:
            name (str): the file, in the office's folder.
            mapping (dict | None): only what differs from the usual columns, as in AppHarness.load_list().
            everyone (Iterable[Path]): the files for everyone. No path needs to exist.
            The others have the names of the app's own keys.

        RETURNS:
            Path: the file.
        """
        import config

        profile = {
            "_profile_metadata": {
                "version": config.APP_VERSION,
                "created_at": datetime.now().isoformat(),
                "description": "Email Tool Profile",
            },
            "excel": {
                "file_path": _as_the_app_writes_it(workbook),
                "file_name": Path(workbook).name if workbook else "",
                "column_mapping": whole_mapping(mapping),
            },
            "compose": {"subject_template": subject, "body_template": body, "universal_bcc": universal_bcc},
            "attachments": {
                "static_attachments": [_as_the_app_writes_it(path) for path in everyone],
                "attachment_folder": _as_the_app_writes_it(client_folder),
                "attachment_recursive": recursive,
                "enable_static": enable_static,
                "enable_dynamic": enable_dynamic,
            },
            "send": {"selected_account": account},
        }
        path = self._inside(name)
        if path.suffix.lower() != ".json":
            path = path.with_name(path.name + ".json")
        path.write_text(json.dumps(profile, indent=2, ensure_ascii=False), encoding="utf-8")
        return path


def _as_the_app_writes_it(path: Path | None) -> str:
    """WHAT: A path with "/", as Qt hands it to the app; "" for none. CALLED BY: write_profile(). RETURNS: The text."""
    return Path(path).as_posix() if path else ""


def _format_the_golden_list(book: openpyxl.Workbook) -> None:
    """
    WHAT: Gives three columns of the golden list the formats staff use: Excel then shows 150,000.00, 18% and 20-04-2026.
    CALLED BY: DummyOffice.build()
    RETURNS: Nothing. Only cells that hold something get one, so the blank row stays wholly blank.
    """
    sheet = book.active
    for heading, number_format in _GOLDEN_FORMATS.items():
        column = _GOLDEN_HEADINGS.index(heading) + 1
        for row in range(2, sheet.max_row + 1):
            if sheet.cell(row, column).value is not None:
                sheet.cell(row, column).number_format = number_format


# =============================================================================
# FOR THE OFFICE-PC CHECKS: the same files in a folder of your own
# =============================================================================
def main(arguments: list[str]) -> int:
    """
    WHAT:
        `py -3.14 -B -m support.dummy_office <folder>`, started in the folder `tests`: writes the made-up office there.

    WHY ADDED:
        The office-PC checks need the same made-up lists and files, without any test.

    CALLED BY:
        → the person at the command line

    EDGE CASES HANDLED:
        - Started so, Python finds `support` but not the app's config.py → the project folder is added for it
        - No folder is named → one line that says how, and exit code 2

    PARAMETERS:
        arguments (list[str]): the words of the command line behind the name of this file.

    RETURNS:
        int: the exit code.
    """
    if len(arguments) != 1:
        print("Say into which folder: py -3.14 -B -m support.dummy_office <folder>", file=sys.stderr)
        return 2
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
    office = DummyOffice.build(Path(arguments[0]))
    print(f"The made-up office lies in {office.folder}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
