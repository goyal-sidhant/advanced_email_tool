"""
FILE: tests/test_client_folder_reading.py

PURPOSE: Holds the rule that one reading of a client folder counts as a whole (plan of 1.1, P52): until it has ended the
         files read before go on counting, from then on those of the folder that is shown, all of them and no others.

CONTAINS:
- what several checks need: what a matcher finds, and what a person sees on the Attachments, Preview and Send tabs
- the fourteen checks of Section 10.3, in its order: the matcher alone; a look, or a new file, during a Rescan; a
  profile, another folder or New Session during a reading; the tabs 5 and 6 once it has ended; the moments between a
  thread and its result; a reading that fails

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `dialogs`
- tests/support/    → the driver of the window, the made-up office, the titles of the boxes
- the app itself    → core/attachment_matcher.py, alone and through the window; loaded inside a fixture or a check

USED BY:
- pytest
- the coder of 1.1, in the locked order of its plan (Section 6):
    No. 2, core/attachment_matcher.py → the six checks without a window
    No. 3, ui/tab_attachments.py      → those that look at tab 3 alone: test_folder_chosen_during_a_reading_is_read,
                                        test_look_during_a_rescan_finds_the_files[test matching] and
                                        test_moment_between_a_thread_and_its_result[folder-another request]
    No. 5, the files of the window    → all others

HOW TO READ IT:
- "Held" means that the reading stands still at a point the check has chosen. The files of a held reading come by their
  names, so its first three are those of 201 to 203.
- "In use" are the files by which the app goes for the clients. A person can list them: Test Matching finds every file
  whose name holds the text, and each name here holds ".pdf".
- A row is the place of a client in the list, counted from 0. A client's own files are compared as sorted lists, because
  the app does not sort them, and never as sets: a name that stands there twice must be seen.
- app.preview() opens the Preview tab afresh, and app.open_send_tab() the Send tab. Where a tab has to follow by itself,
  neither is called after the release.

CHANGE LOG:
| Date       | Change  | Why                                                                                         |
|------------|---------|---------------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1, step .2: nobody's own file may be missing because a folder was being read    |
|            |         | (G14, G50, G63, G64, G65), and tab 5 and tab 6 must not stay as they were meanwhile (G181)  |
| 02-01-2027 | Changed | The coverage pass: a profile's folder that cannot be opened; a list that cannot be read; the |
|            |         | Send tab after a reading that failed. One check went to tests/test_another_list.py, which    |
|            |         | had it already                                                                              |
"""

# Group 1: Python standard library
import os
from collections.abc import Iterator
from datetime import datetime
from pathlib import Path
from typing import Any

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import QThread

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness
from support.dialog_guard import DialogGuard
from support.hold import wait_until

HEADINGS = ("Client Code", "Client Name", "Email")
ALL_EIGHT = range(8)  # the rows of the flow list
ALL_FIVE = range(5)  # those of the other list
OWN_FILE = {row: [f"{201 + row}_GSTR3B.pdf"] for row in ALL_EIGHT}  # the flow list with the flow folder
NO_FILE = {row: [] for row in ALL_EIGHT}
FILES_OF_THE_OTHER_LIST = {row: [constants.OTHER_NOTICE, f"{301 + row}_Audit.pdf"] for row in ALL_FIVE}
FIRST_THREE = ["201_GSTR3B.pdf", "202_GSTR3B.pdf", "203_GSTR3B.pdf"]  # so far a reading held after three has come
HARSHA = 7  # the last row, 208: no held reading of these checks has come to this client's file

MADE_UP_ERROR = "made-up loss of the server"
EXCEL_IS_BEING_READ = "The Excel file is still being read."
FOLDER_IS_BEING_READ = "The client folder is still being read."
LET_THE_THREAD_END_MILLISECONDS = 5000  # so long the check waits for a thread in Qt's own way; mostly no time at all


# =============================================================================
# WHAT SEVERAL CHECKS NEED: THE MATCHER ALONE
# =============================================================================
@pytest.fixture
def matcher() -> Any:
    """A matcher that knows no folder yet, as the one in a new window."""
    from core.attachment_matcher import AttachmentMatcher

    return AttachmentMatcher()


def files_in(folder: Path) -> list[Path]:
    """The files that lie in this folder now, by their names."""
    return sorted(path for path in folder.iterdir() if path.is_file())


def as_read(folder: Path) -> list[tuple[str, str, int]]:
    """The same as a reading has to give them: path, name and size of each."""
    return [(str(path), path.name, path.stat().st_size) for path in files_in(folder)]


def size_of(folder: Path) -> int:
    """The bytes of all files of this folder together."""
    return sum(size for _path, _name, size in as_read(folder))


def read_folder(matcher: Any, folder: Path) -> tuple[int, str]:
    """Sets this folder and reads it to its end, as scan() does for whoever calls it. Gives what scan() gives."""
    assert matcher.set_directory(str(folder)) == (True, "")
    return matcher.scan()


def found_for(matcher: Any, code: str) -> list[str]:
    """The names of the files the matcher gives for this code, sorted."""
    return sorted(name for _path, name, _size in matcher.match_identifier(code))


def inside(matcher: Any) -> dict[str, str]:
    """Everything a matcher holds, as text: to see that nothing of it was changed, whatever its fields are called."""
    return {name: repr(value) for name, value in vars(matcher).items()}


def said_about_readings() -> list[str]:
    """What the app's log of this check says when a reading begins and when it counts, without time, name and level."""
    import config

    lines = (config.LOGS_DIR / config.LOG_FILE_NAME).read_text(encoding="utf-8").splitlines()
    messages = (line.split(" - ", 3)[-1] for line in lines)
    return [message for message in messages if message.startswith(("Scanning directory: ", "Found "))]


# =============================================================================
# WHAT SEVERAL CHECKS NEED: WHAT A PERSON SEES
# =============================================================================
def folder_line(app: AppHarness) -> str:
    """The line under the Folder box."""
    return app.window.tab_attachments.scan_status_label.text()


def found(folder: Path) -> str:
    """That line after a reading that has taken in exactly what lies in this folder now."""
    return f"Found {len(files_in(folder))} files ({size_of(folder)} B). Use 'Rescan' to refresh."


def match_line(app: AppHarness) -> str:
    """The line that says how many of the codes have a file."""
    return app.window.tab_attachments.stats_label.text()


def all_matched(count: int) -> str:
    """The match line when every code has a file."""
    return f"<b>{count}/{count}</b> identifiers matched (100%) ✓"


def says_that_files_are_missing(app: AppHarness) -> bool:
    """Whether the red line about codes without a file is shown."""
    tab = app.window.tab_attachments
    return tab.unmatched_label.isVisibleTo(tab)


def is_bar_moving(app: AppHarness) -> bool:
    """Whether the bar of a reading that goes is shown."""
    return not app.window.tab_attachments.progress_bar.isHidden()


def files_in_use(app: AppHarness) -> list[str]:
    """The names of all files by which the app goes for the clients, sorted: Test Matching, asked for ".pdf"."""
    _title, lines = app.test_matching(".pdf")
    return sorted(line.split("  (")[0] for line in lines)


def as_listed(path: Path) -> str:
    """A client's own file as the list of Test Matching shows it: its name, and its size on the disk."""
    return f"{path.name}  ({path.stat().st_size} B)"


def gets(app: AppHarness, everyone: int = 0) -> dict[int, list[str]]:
    """
    The names of the files in the email the Send tab holds for each row: the first `everyone` of them as they stand
    there, because they are those for everyone, and the client's own sorted.
    """
    files = {email.row_index: app.file_names(email.row_index) for email in app.emails()}
    return {row: [*names[:everyone], *sorted(names[everyone:])] for row, names in files.items()}


def seen_in_preview(app: AppHarness) -> tuple[str, list[str]]:
    """The address and the files on the Preview tab as it stands now, without opening it again."""
    tab = app.window.tab_preview
    return tab.to_display.text(), [tab.attachment_list.item(line).text() for line in range(tab.attachment_list.count())]


def last_box(dialogs: DialogGuard) -> tuple[str, str]:
    """The title and the text of the box that came last."""
    return dialogs.shown[-1].title, dialogs.shown[-1].text


# =============================================================================
# THE MATCHER ALONE
# =============================================================================
def test_reading_changes_nothing_until_it_is_taken_over(matcher, office):
    """P52, 8.3, C7: while another folder is being read, every code finds the files read before; then the new ones."""
    april = office.write_files("april", ["201_April.pdf", "202_April.pdf"])
    may = office.write_files("may", ["201_May.pdf", "201_May_2.pdf", "202_May.pdf", "203_May.pdf"])
    read_folder(matcher, april)
    before, began = inside(matcher), datetime.now()

    reading = matcher.read_folder(str(may), recursive=False)

    assert (sorted(reading.files), reading.total_size, reading.error) == (as_read(may), size_of(may), "")
    assert inside(matcher) == before
    # Codes nobody has asked for before: an answer given earlier would prove nothing
    assert (found_for(matcher, "201"), found_for(matcher, "203")) == (["201_April.pdf"], [])

    whole = f"Found 4 files ({size_of(may)} B)"
    assert matcher.take_over(reading) == (4, whole)
    assert (found_for(matcher, "201"), found_for(matcher, "203")) == (["201_May.pdf", "201_May_2.pdf"], ["203_May.pdf"])
    assert (matcher.total_files, matcher.total_size) == (4, size_of(may))
    assert matcher.scan_time >= began
    assert said_about_readings()[-2:] == [f"Scanning directory: {may}", whole]


def test_take_over_forgets_every_answer(matcher, office):
    """P52, C7 (G14, G50): no answer outlives its files: with a file or without, for one code, for two by OR or AND."""
    questions = {
        "201": lambda: matcher.match_identifier("201"),
        "203": lambda: matcher.match_identifier("203"),
        "202 or 203": lambda: matcher.match_multiple_identifiers(["202", "203"]),
        "201 and GST": lambda: matcher.match_identifiers_and(["201", "GST"]),
        "202 and GST": lambda: matcher.match_identifiers_and(["202", "GST"]),
    }

    def answers() -> dict[str, list[str]]:
        """What the matcher gives for each of them now."""
        return {asked: sorted(name for _path, name, _size in ask()) for asked, ask in questions.items()}

    read_folder(matcher, office.write_files("april", ["201_GST.pdf", "202_ITR.pdf"]))
    assert answers() == {
        "201": ["201_GST.pdf"], "203": [], "202 or 203": ["202_ITR.pdf"], "201 and GST": ["201_GST.pdf"],
        "202 and GST": [],
    }

    matcher.take_over(matcher.read_folder(str(office.write_files("may", ["202_GST.pdf", "203_GST.pdf"])), False))

    assert answers() == {
        "201": [], "203": ["203_GST.pdf"], "202 or 203": ["202_GST.pdf", "203_GST.pdf"], "201 and GST": [],
        "202 and GST": ["202_GST.pdf"],
    }


def test_given_up_reading_stops_at_its_next_file(matcher, office, monkeypatch):
    """P52: a reading nobody wants any more ends at once, and not only when a big folder has been gone through."""
    from core import attachment_matcher

    handed_out, asked = [], []  # the files the folder has given so far; one entry for each time somebody asked

    def one_after_the_other(*_arguments: Any) -> Iterator[tuple[str, str, int]]:
        """In the place of the folder itself: notes each file it has to hand out."""
        for file in as_read(office.flow_folder):
            handed_out.append(file)
            yield file

    def is_given_up() -> bool:
        """No before the first file, no before the second, and yes from then on."""
        asked.append("asked")
        return len(asked) > 2

    monkeypatch.setattr(attachment_matcher, "scan_directory", one_after_the_other)
    reading = matcher.read_folder(str(office.flow_folder), False, is_given_up=is_given_up)

    assert reading.files == as_read(office.flow_folder)[:2]
    assert len(handed_out) <= 3


def test_error_in_the_middle_keeps_what_was_found(matcher, office, monkeypatch):
    """8.3, as today (G69): a reading that breaks off says so and gives 0; what it has found until then counts."""
    from core import attachment_matcher

    two = as_read(office.flow_folder)[:2]

    def break_off(*_arguments: Any) -> Iterator[tuple[str, str, int]]:
        """Two files, and then an error, as when the way to a server is lost."""
        yield from two
        raise OSError(MADE_UP_ERROR)

    monkeypatch.setattr(attachment_matcher, "scan_directory", break_off)
    assert read_folder(matcher, office.flow_folder) == (0, f"Error scanning: {MADE_UP_ERROR}")
    assert [found_for(matcher, code) for code in ("201", "202", "203")] == [["201_GSTR3B.pdf"], ["202_GSTR3B.pdf"], []]

    assert matcher.set_directory(str(office.flow_folder)) == (True, "")
    assert found_for(matcher, "201") == []
    reading = matcher.read_folder(str(office.flow_folder), False)
    assert (reading.files, reading.error) == (two, f"Error scanning: {MADE_UP_ERROR}")
    assert matcher.take_over(reading) == (0, f"Error scanning: {MADE_UP_ERROR}")
    assert [found_for(matcher, code) for code in ("201", "202", "203")] == [["201_GSTR3B.pdf"], ["202_GSTR3B.pdf"], []]


def test_counts_go_with_their_folder(matcher, office):
    """8.3 (G50): number and size of the files go with the folder that is set; until it has been read they are 0."""
    assert read_folder(matcher, office.flow_folder) == (8, f"Found 8 files ({size_of(office.flow_folder)} B)")
    assert (matcher.total_files, matcher.total_size) == (8, size_of(office.flow_folder))

    assert matcher.set_directory(str(office.other_folder)) == (True, "")
    assert (matcher.total_files, matcher.total_size) == (0, 0)

    matcher.scan()
    assert (matcher.total_files, matcher.total_size) == (5, size_of(office.other_folder))


def test_scan_without_a_folder_changes_nothing(matcher, office):
    """8.3, as today (G64): where no folder is set nothing is read, and above all not the one before."""
    read_folder(matcher, office.flow_folder)
    matcher.clear()

    assert matcher.scan() == (0, "No directory set")

    assert found_for(matcher, "201") == []
    assert (matcher.total_files, matcher.total_size) == (0, 0)


# =============================================================================
# DURING A RESCAN OF THE SAME FOLDER
# =============================================================================
@pytest.mark.parametrize("where", ["preview", "test matching"])
def test_look_during_a_rescan_finds_the_files(where, app, office):
    """P52, C7 (G14): whoever looks at a client while the folder is read again finds the file, and nobody loses it."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    line = as_listed(office.flow_folder / "208_GSTR3B.pdf")
    the_file = {"preview": [f"🔗 {line}"], "test matching": ("Matched Files for: 208", [line])}[where]

    def look() -> Any:
        """What stands there for Harsha."""
        return app.preview(HARSHA)["files"] if where == "preview" else app.test_matching("208")

    reading = app.hold_next_scan(after_files=3)
    app.rescan()
    assert (app.files_taken_in(), folder_line(app)) == (FIRST_THREE, "Scanning...")
    assert look() == the_file

    reading.release()
    app.wait_for_reads()
    assert folder_line(app) == found(office.flow_folder)
    assert look() == the_file
    assert match_line(app) == all_matched(8)
    if where == "preview":
        app.open_send_tab()
        assert gets(app) == OWN_FILE


def test_file_added_before_a_rescan_counts_after_it(app, office):
    """P52, R24: a file put into the folder counts from the end of the Rescan on, in Preview and in the email."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    office.write_files(constants.FLOW_FOLDER, ["201_late.pdf"])
    first, late = (f"🔗 {as_listed(office.flow_folder / name)}" for name in ("201_GSTR3B.pdf", "201_late.pdf"))

    reading = app.hold_next_scan(after_files=3)
    app.rescan()
    assert "201_late.pdf" in app.files_taken_in()  # it has been read already, but the reading has not ended
    assert app.preview(0)["files"] == [first]
    app.open_send_tab()
    assert gets(app) == OWN_FILE

    reading.release()
    app.wait_for_reads()
    assert sorted(app.preview(0)["files"]) == sorted([first, late])
    app.open_send_tab()
    assert gets(app) == OWN_FILE | {0: ["201_GSTR3B.pdf", "201_late.pdf"]}


# =============================================================================
# SOMETHING ELSE IS ASKED FOR DURING A READING
# =============================================================================
@pytest.mark.parametrize(
    "after_files", [pytest.param(0, id="before the first file"), pytest.param(3, id="after three files")]
)
def test_profile_after_an_earlier_folder_gives_everybody_their_files(after_files, app, office):
    """P52, C7 (G50): the list of a profile may come before its folder has been read: all clients get their files."""
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    loading, reading = app.hold_next_load(), app.hold_next_scan(after_files)
    app.load_profile(office.other_profile, wait=False)
    reading.wait_until_reached()
    loading.release()
    app.wait_for_list(office.other_list)
    was_told_too_early = says_that_files_are_missing(app)  # nobody can know that before the folder has been read

    reading.release()
    app.wait_for_reads()
    assert folder_line(app) == found(office.other_folder)
    assert match_line(app) == all_matched(5)
    app.open_send_tab()
    assert gets(app, everyone=1) == FILES_OF_THE_OTHER_LIST
    assert not was_told_too_early


@pytest.mark.parametrize(
    "choice",
    [
        "another folder",
        "the same folder",
        "by a profile",
        "twice another one",
        "one that cannot be opened",
        # Three variants the plan's row does not name, but its rules (8.4): a profile says nothing about such a folder;
        # and every other request ends with a reading of the folder that is shown
        "a profile's that cannot be opened",
        "Rescan",
        "another folder after New Session",
    ],
)
def test_folder_chosen_during_a_reading_is_read(choice, app, office, dialogs, monkeypatch):
    """
    P52, 8.4, C7 (G63): the folder asked for last is read to its end; in use are the files that lie there now. One that
    cannot be opened stops nothing: the reading goes on and counts (G97).
    """
    flow_folder = office.flow_folder
    reading = app.hold_next_scan(after_files=3)
    app.browse_folder(flow_folder)
    assert app.files_taken_in() == FIRST_THREE
    if choice in ("the same folder", "Rescan"):  # otherwise the files of the first reading would look right
        (flow_folder / "203_GSTR3B.pdf").unlink()
        office.write_files(constants.FLOW_FOLDER, ["201_late.pdf"])

    shown = flow_folder
    if choice.startswith("another folder"):
        shown = office.other_folder
        if choice.endswith("New Session"):
            app.new_session()
        app.browse_folder(shown)
    elif choice == "the same folder":
        app.browse_folder(flow_folder)
    elif choice == "by a profile":
        shown = office.other_folder
        app.load_profile(office.other_profile)
    elif choice == "twice another one":
        app.browse_folder(office.other_folder)
        shown = office.write_files("next_month", ["201_GSTR3B_May.pdf", "204_GSTR3B_May.pdf"])
        app.browse_folder(shown)
    elif choice == "one that cannot be opened":
        dialogs.answer(constants.TITLE_ERROR, "ok")
        app.browse_folder(office.folder / "nowhere")
        assert last_box(dialogs) == (constants.TITLE_ERROR, "Cannot access directory: Path does not exist")
    elif choice == "a profile's that cannot be opened":
        closed, genuine = office.write_files("next_month", ["201_GSTR3B_May.pdf"]), os.listdir

        def listdir(path: str = ".") -> list[str]:
            """In the place of Python's own: Windows lets this person look into every folder but one."""
            if Path(path) == closed:
                raise PermissionError(13, "Access is denied", path)
            return genuine(path)

        monkeypatch.setattr(os, "listdir", listdir)
        app.load_profile(office.write_profile("closed.json", client_folder=closed))
        assert dialogs.titles()[-2:] == [constants.TITLE_LOAD_PROFILE_QUESTION, constants.TITLE_PROFILE_LOADED]
        assert app.set_up()["client_folder"] == closed.as_posix()
    else:
        app.switch_files(client_files=False)  # switched on again, Rescan can be clicked although the reading goes on
        app.switch_files()
        app.rescan()
    reading.release()
    app.wait_for_reads()

    assert files_in_use(app) == [path.name for path in files_in(shown)]
    assert folder_line(app) == found(shown)
    assert not is_bar_moving(app)
    if not choice.endswith("cannot be opened"):  # then the Folder box names that one, as today (G97)
        assert app.set_up()["client_folder"] == shown.as_posix()
    if choice == "by a profile":
        assert match_line(app) == all_matched(5)


def test_new_session_during_a_reading_leaves_no_file(app, office):
    """P52, 8.4 (G64): New Session gives the reading up, and no file of the folder before ever comes to another list."""
    tab = app.window.tab_attachments

    def on_the_tab() -> tuple[str, str, bool, bool]:
        """The Folder box, the line under it, whether the bar is shown, and whether Rescan can be clicked."""
        return app.set_up()["client_folder"], folder_line(app), is_bar_moving(app), tab.scan_btn.isEnabled()

    nothing = ("", "No folder selected", False, False)
    app.load_list(office.flow_list)
    reading = app.hold_next_scan(after_files=3)
    app.browse_folder(office.flow_folder)
    app.new_session()
    assert on_the_tab() == nothing
    assert not tab.is_reading_folder()  # so nobody has to wait for it, although its thread is still there

    reading.release()
    app.wait_for_reads()
    assert app.files_taken_in() == FIRST_THREE  # it has stopped at its next file
    assert on_the_tab() == nothing
    clients = [(201 + row, f"Client {row + 1}", f"client.{row + 1}@example.net") for row in ALL_EIGHT]
    app.load_list(office.write_list("next_quarter.xlsx", HEADINGS, clients))
    app.open_send_tab()
    assert gets(app) == NO_FILE
    assert match_line(app) == ""
    assert on_the_tab() == nothing


# =============================================================================
# TABS 5 AND 6 WHEN A READING HAS ENDED
# =============================================================================
@pytest.mark.parametrize("what", ["folder", "list"])
@pytest.mark.parametrize("where", ["send tab", "preview tab"])
def test_numbers_follow_the_reading(where, what, app, office):
    """P58, C31 (G65, G48, G181): a tab that was opened during a reading says so, and holds the new files at its end."""
    own_file = f"🔗 {as_listed(office.flow_folder / '201_GSTR3B.pdf')}"
    if what == "folder":
        app.load_list(office.flow_list)
        app.set_attachments(client_folder=office.other_folder)
        reading = app.hold_next_scan()
        app.browse_folder(office.flow_folder)
    else:
        app.load_list(office.other_list)
        app.set_attachments(client_folder=office.flow_folder)
        reading = app.hold_next_load()
        app.browse_list(office.flow_list)
    assert reading.reached

    if where == "preview tab":
        assert app.preview(0)["files"] == []
        reading.release()
        app.wait_for_reads()
        assert seen_in_preview(app) == ("asha@example.com", [own_file])
        return

    app.open_send_tab()
    assert app.status_text() == (FOLDER_IS_BEING_READ if what == "folder" else EXCEL_IS_BEING_READ)
    reading.release()
    app.wait_for_reads()
    assert app.status_text() == "Ready: 8 emails to send"
    assert app.before_sending() == ["Recipients: 8", "With attachments: 8", "✓ All have attachments"]
    assert [email.to for email in app.emails()] == [[client["Email"]] for client in office.flow_clients]
    assert gets(app) == OWN_FILE


# =============================================================================
# BETWEEN A THREAD AND ITS RESULT
# =============================================================================
def newest_reading(app: AppHarness, what: str) -> QThread:
    """The thread of the newest reading of the client folder, or of the list."""
    return app.window.tab_attachments._scan_worker if what == "folder" else app.window.tab_excel._load_worker


@pytest.mark.parametrize("then", ["click on Start", "another request"])
@pytest.mark.parametrize("what", ["folder", "list"])
def test_moment_between_a_thread_and_its_result(what, then, app, office, dialogs):
    """P61, C31, 8.4, 8.7: that a thread runs, or has ended, never stands for what the window has taken in."""
    if then == "click on Start":  # the thread has ended, and its result still waits in the window's queue
        app.ready_to_send()
        if what == "folder":
            office.write_files(constants.FLOW_FOLDER, ["201_late.pdf"])
            app.rescan(wait=False)
        else:
            app.browse_list(office.other_list, wait=False)
        assert newest_reading(app, what).wait(LET_THE_THREAD_END_MILLISECONDS)

        dialogs.answer(constants.TITLE_PLEASE_WAIT, "ok")
        app.click_start(answer=None)

        assert last_box(dialogs) == (
            constants.TITLE_PLEASE_WAIT,
            {
                "folder": "The client folder is still being read. Please try again in a moment, so that no client's "
                          "file is missing.",
                "list": "The Excel file is still being read. Please try again in a moment.",
            }[what],
        )
        assert (app.worker, app.outlook.items) == (None, [])
        if what == "folder":  # its thread exchanges no files: until the window does, the earlier ones count
            assert app.test_matching("201")[1] == [as_listed(office.flow_folder / "201_GSTR3B.pdf")]
        app.wait_for_reads()
        assert app.status_text() == f"Ready: {8 if what == 'folder' else 5} emails to send"
        return

    # The thread goes on for a moment after its result. It is let go by itself: a window that waits for it stands still,
    # and this check with it
    app.hold_after_result({"folder": "folder", "list": "workbook"}[what]).release_soon()
    if what == "folder":
        app.browse_folder(office.flow_folder, wait=False)
        wait_until(lambda: folder_line(app) == found(office.flow_folder), "the window to take the files in")
        first = newest_reading(app, what)
        app.browse_folder(office.other_folder, wait=False)
    else:
        app.browse_list(office.flow_list, wait=False)
        wait_until(lambda: app.set_up()["rows"] == office.flow_clients, "the window to take the list in")
        first = newest_reading(app, what)
        app.browse_list(office.other_list, wait=False)
    # In the office Qt ends the whole program when a thread that still runs loses its object
    was_thrown_away = newest_reading(app, what) is not first and first.isRunning()

    app.wait_for_reads()
    if what == "folder":
        assert folder_line(app) == found(office.other_folder)
        assert files_in_use(app) == [path.name for path in files_in(office.other_folder)]
    else:
        assert app.set_up()["rows"] == office.other_clients
    assert not was_thrown_away


# =============================================================================
# A READING THAT FAILS
# =============================================================================
@pytest.mark.parametrize("what", ["folder", "list"])
def test_scan_error_ends_the_waiting(what, app, office, dialogs, monkeypatch):
    """
    8.4, 8.7, C31: a reading that fails has ended as well. A box tells it, and nobody goes on waiting for it: neither
    the status line of the Send tab, which was opened meanwhile, nor Start. (`list` is not in the plan's table.)
    """
    app.ready_to_send()
    if what == "folder":
        from core.attachment_matcher import AttachmentMatcher

        genuine = AttachmentMatcher.read_folder

        def read_and_fail(*arguments: Any, **named: Any) -> None:
            """In the place of the reading: an error nobody has foreseen."""
            genuine(*arguments, **named)
            raise RuntimeError(MADE_UP_ERROR)

        monkeypatch.setattr(AttachmentMatcher, "read_folder", read_and_fail)
        reading = app.hold_next_scan()
        app.rescan(wait=False)
    else:
        reading = app.hold_next_load()
        app.refresh_list(wait=False)
    reading.wait_until_reached()
    app.open_send_tab()
    assert app.status_text() == (FOLDER_IS_BEING_READ if what == "folder" else EXCEL_IS_BEING_READ)

    if what == "list":
        office.flow_list.unlink()
    title = constants.TITLE_SCAN_ERROR if what == "folder" else constants.TITLE_ERROR_LOADING_FILE
    dialogs.answer(title, "ok")
    reading.release()
    app.wait_for_reads()
    if what == "folder":
        assert last_box(dialogs) == (title, MADE_UP_ERROR)
        assert folder_line(app) == f"Error: {MADE_UP_ERROR}"
        assert not is_bar_moving(app)
    else:
        assert last_box(dialogs)[0] == title
    assert app.status_text() == "Ready: 8 emails to send"
    assert gets(app, everyone=1) == {row: [constants.NOTICE_FILE, *OWN_FILE[row]] for row in ALL_EIGHT}

    app.click_start("no")
    assert last_box(dialogs) == (constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?")
