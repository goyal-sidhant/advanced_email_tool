"""
FILE: tests/test_safety_net_contracts.py

PURPOSE: The promises of the Brief (contracts C1 to C14) that no other check proves from end to end, through the real
         window, as version 1.8.0 kept them (plan of 0.1, Section 10.7; the approved T1).

CONTAINS:
- the checks of Section 10.7, in its order. Which contract has its checks elsewhere stands in the plan, Section 10.12;
  those that came with sub-phase 1.1 (C4 extended, C16, C18, C30, C31, C33) in the plan of 1.1, Section 10
- next_save_cut_off() — a save of the app breaks off in the middle of the write, for the two checks about C8

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `data_folder`
- tests/support/    → the driver of the window, the pretend Outlook, the made-up office, the fingerprint of a folder
- the app itself    → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- A check without the marker pins_today writes down a promise: every later version must keep it.

CHANGE LOG:
| Date       | Change  | Why                                                                        |
|------------|---------|----------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part C: several contracts had no check that could fail      |
| 02-01-2027 | Changed | Sub-phase 1.1: what Start asks before a run in Preview mode (Q37)          |
"""

# Group 1: Python standard library
import contextlib
import json
import os
import shutil
import tempfile
import threading
from pathlib import Path
from types import SimpleNamespace

# Group 2: Third-party libraries
import pytest

# Group 3: This project's modules
from support import constants
from support.fake_outlook import NEVER_ASSIGNED, plain_text
from support.fence import fingerprint
from support.hold import let_the_window_work, wait_until

pins_today = pytest.mark.pins_today

HEADINGS = ["Client Code", "Client Name", "Email"]
SECOND_ADDRESS = constants.SECOND_MAILBOX[1]


def addresses_of(clients):
    """The addresses of these clients, in the order of the list."""
    return [client["Email"] for client in clients]


# =============================================================================
# C1 TO C4: WHAT IS HANDED OVER, AND HOW OFTEN
# =============================================================================
@pytest.mark.parametrize("how_many", ["one file", "two files"])
def test_c1_file_that_cannot_be_attached_holds_the_email_back(how_many, app, office, outlook):
    """C1, R27: the email stays here, its files are named, and Retry hands it over with all of them."""
    one_more = ["203_a.pdf"] if how_many == "two files" else []
    office.write_files(constants.FLOW_FOLDER, one_more)
    app.ready_to_send()
    notice, *own_files = app.file_names(2)
    assert sorted(own_files) == ["203_GSTR3B.pdf", *one_more]
    for name in own_files:
        outlook.refuse_attachment(name)
    app.click_start()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)

    everybody = addresses_of(office.flow_clients)
    assert outlook.sent_to() == [address for address in everybody if address != "chandra@example.com"]
    assert [line for line in app.progress_lines() if line.startswith("✗")] == [
        f"✗ Failed: chandra@example.com - Not sent - could not attach: {', '.join(own_files)} "
        "(file may be open, moved, or renamed)"
    ]
    assert app.buttons()["retry"] == {"shown": True, "enabled": True, "text": "↻ Retry 1 Failed"}

    outlook.accept_everything()
    app.click_retry()
    app.wait_run_end()
    assert sorted(outlook.sent_to()) == sorted(everybody)
    assert outlook.items[-1].to == "chandra@example.com"
    assert [(file["name"], file["refused"]) for file in outlook.items[-1].attachments] == [
        (name, False) for name in (notice, *own_files)
    ]


def test_c2_workbook_and_client_files_stay_byte_for_byte(app, office, outlook, data_folder, tmp_path, monkeypatch):
    """C2, R9: the office's own files are only read, never held open; what the app deletes or replaces is its own."""
    of_the_app = [data_folder.resolve(), Path(tempfile.gettempdir()).resolve()]
    before = fingerprint(office.folder)
    genuine_replace, touched = os.replace, []

    def noted(genuine):
        def carry_out(*paths, **options):
            touched.extend(Path(path).resolve() for path in paths)  # of a replacing both ends: what goes and where to
            return genuine(*paths, **options)

        return carry_out

    for name in ("remove", "unlink", "rmdir", "rename", "replace"):
        monkeypatch.setattr(os, name, noted(getattr(os, name)))

    def save_it_again(path):
        """The office saves this file again, byte for byte the same. The replacing is the test's own, so not noted."""
        same = tmp_path / f"same_{path.name}"
        shutil.copyfile(path, same)

        def take_its_place():
            with contextlib.suppress(PermissionError):  # Windows refuses it while anybody holds the file open
                genuine_replace(same, path)
            return not same.exists()

        wait_until(take_its_place, f"{path.name} to be let go")  # a virus scanner holds it for a moment only

    app.browse_list(office.flow_list)
    save_it_again(office.flow_list)
    app.refresh_list()
    app.compose(office.flow_subject, office.flow_body)
    app.set_attachments([office.notice_file])
    app.browse_folder(office.flow_folder)
    app.rescan()
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()
    for file in (office.notice_file, office.flow_folder / "201_GSTR3B.pdf"):
        save_it_again(file)
    assert app.test_matching("201")[1] != []
    report = tmp_path / "report.xlsx"
    app.match_report(report)
    app.new_session()
    assert app.close_normally()

    assert len(outlook.sent_to()) == 8
    assert report.exists()
    assert fingerprint(office.folder) == before
    assert [path for path in touched if not any(path.is_relative_to(place) for place in of_the_app)] == []
    assert any(path.is_relative_to(data_folder.resolve()) for path in touched)


def test_c3_each_client_once_over_cancel_resume_and_retry(app, office, outlook):
    """C3: a run that is cancelled, resumed, cancelled again, resumed and retried hands each email over once."""
    everybody = addresses_of(office.flow_clients)
    app.ready_to_send()
    app.run_cancelled_after(2)
    outlook.refuse(everybody[3])
    outlook.refuse(everybody[6])

    park = app.park_at_pause(2, next_run=True)
    app.click_resume()
    park.wait_until_reached()
    app.click_cancel()
    park.release()
    app.wait_run_end(box=None)
    assert outlook.sent_to() == everybody[:3]

    app.click_resume()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    assert outlook.sent_to() == [everybody[row] for row in (0, 1, 2, 4, 5, 7)]
    assert app.buttons()["retry"] == {"shown": True, "enabled": True, "text": "↻ Retry 2 Failed"}

    outlook.accept_everything()
    app.click_retry()
    app.wait_run_end()
    assert outlook.sent_to() == [everybody[row] for row in (0, 1, 2, 4, 5, 7, 3, 6)]


@pytest.mark.parametrize(
    "action, title, question",
    [
        pytest.param(
            "send", constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?", id="send"
        ),
        pytest.param(
            "display",
            constants.TITLE_CONFIRM_DISPLAY,
            "Open 8 emails in Outlook? Nothing is sent.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="display",
        ),
    ],
)
def test_c4_start_asks_and_no_changes_nothing(action, title, question, app, outlook, dialogs):
    """
    C4, R29, Q37: the question says how many emails, and before a run in Preview mode that nothing is sent; after No
    nothing has happened, neither here nor in Outlook.
    """

    def what_a_person_sees():
        return app.status_text(), app.progress_lines(), app.progress_summary(), app.buttons(), app.ticked()

    app.ready_to_send()
    app.set_preview_mode(action == "display")
    before = what_a_person_sees()
    app.click_start(answer="no")
    let_the_window_work()

    assert [(box.kind, box.title, box.text) for box in dialogs.shown] == [("question", title, question)]
    assert app.worker is None, "a run was started"
    assert outlook.items == []
    assert app.run_record() is None
    assert what_a_person_sees() == before


# =============================================================================
# C7: WHO GETS WHICH FILES
# The three clients and four files of the plan's 9.4 (a)
# =============================================================================
NOTICE = [constants.NOTICE_FILE]
THREE_CLIENTS = [
    [201, "GSTR3B", "Asha Traders", "asha@example.com"],
    [202, "GSTR1", "Bharat Steels", "bharat@example.com"],
    [203, None, "Chandra Motors", "chandra@example.com"],
]
FOUR_FILES = ["201_GSTR3B.pdf", "201_GSTR1.pdf", "202_GSTR1.pdf", "203_GSTR3B.pdf"]
BY_THE_CLIENT_CODE = [["201_GSTR1.pdf", "201_GSTR3B.pdf"], ["202_GSTR1.pdf"], ["203_GSTR3B.pdf"]]
BOTH_CODES = {"identifier": "Client Code", "identifier2": "Return Type"}
SECOND_CODE_ONLY = {"identifier": None, "identifier2": "Client Code"}
NOTHING_FOR_ANYBODY = [[], [], []]

# For each variant: the column choices, the two switches, the files for everyone, and each client's own, sorted
WHO_GETS_WHAT = {
    "or one code": ({}, {}, NOTICE, BY_THE_CLIENT_CODE),
    "or two codes": (
        BOTH_CODES,
        {},
        NOTICE,
        [["201_GSTR1.pdf", "201_GSTR3B.pdf", "203_GSTR3B.pdf"], ["201_GSTR1.pdf", "202_GSTR1.pdf"], ["203_GSTR3B.pdf"]],
    ),
    "and": (
        BOTH_CODES | {"identifier_logic": "AND"},
        {},
        NOTICE,
        [["201_GSTR3B.pdf"], ["202_GSTR1.pdf"], ["203_GSTR3B.pdf"]],
    ),
    "everyone off": ({}, {"everyone": False}, [], BY_THE_CLIENT_CODE),
    "client files off": ({}, {"client_files": False}, NOTICE, NOTHING_FOR_ANYBODY),
    "both off": ({}, {"everyone": False, "client_files": False}, [], NOTHING_FOR_ANYBODY),
    "second code only or": (SECOND_CODE_ONLY, {}, NOTICE, BY_THE_CLIENT_CODE),
    "second code only and": (SECOND_CODE_ONLY | {"identifier_logic": "AND"}, {}, NOTICE, BY_THE_CLIENT_CODE),
}


@pytest.mark.parametrize(
    "choice",
    [
        pytest.param(choice, marks=pins_today(gap="G12", closes_in="not decided")) if choice == "and" else choice
        for choice in WHO_GETS_WHAT
    ],
)
def test_c7_attachments_are_exactly_these(choice, app, office):
    """
    C7, R23, R25: each client gets the files for everyone first and then exactly their own, and Preview shows the same.
    (`and` pins today's behaviour — G12; change only through the Brief: the client whose second code is empty gets the
    files of the first code alone.)
    """
    columns, switches, for_everyone, own_files = WHO_GETS_WHAT[choice]
    workbook = office.write_list("three.xlsx", ["Client Code", "Return Type", "Client Name", "Email"], THREE_CLIENTS)
    app.load_list(workbook, columns)
    app.set_attachments([office.notice_file], office.write_files("four_files", FOUR_FILES))
    app.switch_files(**switches)

    seen = [app.preview(row)["files"] for row in range(3)]
    app.open_send_tab()

    in_the_emails = [app.file_names(row) for row in range(3)]
    first = len(for_everyone)
    assert [names[:first] for names in in_the_emails] == [for_everyone] * 3
    assert [sorted(names[first:]) for names in in_the_emails] == own_files  # the app does not sort them itself
    assert [[line.rpartition("  (")[0] for line in lines] for lines in seen] == [
        [f"📎 {name}" for name in names[:first]] + [f"🔗 {name}" for name in names[first:]] for names in in_the_emails
    ]


# =============================================================================
# C8: A SAVE THAT BREAKS OFF IN THE MIDDLE OF THE WRITE
# =============================================================================
ROOM = 40  # so many characters still fit; one save is made of dozens of small writes
DISK_IS_FULL = "made-up: no room is left on the disk"


class CutOffFile:
    """A file that takes the first 40 characters of all that is written into it, and then fails as on a full disk."""

    def __init__(self, file):
        self._file = file
        self._room = ROOM

    def write(self, text):
        self._file.write(text[: self._room])
        self._room -= len(text)
        if self._room < 0:
            raise OSError(DISK_IS_FULL)

    def __enter__(self):
        return self

    def __exit__(self, *_error):
        self._file.close()


@contextlib.contextmanager
def next_save_cut_off(monkeypatch, *modules):
    """Inside it, whatever one of these modules of the app opens for writing is cut off; reading goes on as always."""

    def open_and_cut_off(path, mode="r", *arguments, **named):
        file = open(path, mode, *arguments, **named)
        return CutOffFile(file) if "w" in mode else file

    with monkeypatch.context() as patch:
        for module in modules:
            patch.setattr(module, "open", open_and_cut_off, raising=False)
        yield


def is_cut_off(file):
    """Whether this file holds the first 40 characters of a save, and so is no JSON."""
    text = file.read_text(encoding="utf-8")
    with contextlib.suppress(ValueError):
        json.loads(text)
        return False
    return len(text) == ROOM


def log_lines():
    """The lines of the app's log of this test."""
    import config

    log = config.LOGS_DIR / config.LOG_FILE_NAME
    return log.read_text(encoding="utf-8").splitlines() if log.exists() else []


def saves_of(what):
    """
    Two saves by the app's own class or function: the file, the two saves, what somebody who reads it afresh finds after
    the first one, what the broken one answers, and how its line in the log begins.
    """
    import config
    from data.checkpoint import CheckpointManager
    from data.recipient_lists import RecipientListStorage
    from data.session_manager import SessionManager
    from utils import file_utils

    if what == "session":
        sessions = SessionManager()

        def read_the_session():
            saved = SessionManager().load_session()
            return saved["excel_file_path"], saved["subject_template"]

        return SimpleNamespace(
            file=config.SESSIONS_DIR / config.SESSION_FILE,
            first=lambda: sessions.save_session({"excel_file_path": "C:/first.xlsx", "subject_template": "First"}),
            second=lambda: sessions.save_session({"excel_file_path": "C:/second.xlsx", "subject_template": "Second"}),
            read=read_the_session,
            found=("C:/first.xlsx", "First"),
            answer=False,
            log="Error saving session: ",
        )
    if what == "progress":
        progress = CheckpointManager()
        return SimpleNamespace(
            file=config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE,
            first=lambda: (progress.start_session([0, 1, 2]), progress.record_success(0, "asha@example.com")),
            second=lambda: progress.record_success(1, "bharat@example.com"),
            read=lambda: CheckpointManager().resume_session(),
            found=(True, "Resuming with 2 remaining", [1, 2]),
            answer=None,
            log="Error saving checkpoint: ",
        )
    if what == "saved list":
        lists = RecipientListStorage()

        def read_the_list():
            saved = RecipientListStorage().load_list("March")
            return saved["selected_indices"], saved["recipient_emails"]

        return SimpleNamespace(
            file=config.RECIPIENT_LISTS_DIR / "March.json",
            first=lambda: lists.save_list("March", [0], recipient_emails=["asha@example.com"]),
            second=lambda: lists.save_list("March", [1, 2], recipient_emails=["b@example.com", "c@example.com"]),
            read=read_the_list,
            found=([0], ["asha@example.com"]),
            answer=(False, f"Error saving list: {DISK_IS_FULL}"),
            log="Error saving list: ",
        )
    return SimpleNamespace(
        file=config.PREFERENCES_FILE,
        first=lambda: file_utils.save_preference("last_dir/excel", "C:/made-up/the first folder"),
        second=lambda: file_utils.save_preference("last_dir/excel", "C:/made-up/the second folder"),
        read=lambda: file_utils.load_preference("last_dir/excel"),
        found="C:/made-up/the first folder",
        answer=None,
        log=None,
    )


@pytest.mark.parametrize(
    "what",
    [
        "session",
        pytest.param("progress", marks=pins_today(gap="G71", closes_in="1.3")),
        "saved list",
        "preferences",
    ],
)
def test_c8_save_cut_off_half_way_keeps_the_last_good_file(what, monkeypatch):
    """
    C8, R41: the file is as it was before the save that broke off, and reads as the earlier state, whole. The next good
    save puts a new file in its place, and never writes into the old one. (`progress` pins today's behaviour in passing
    — G71; change only through the Brief: that a save has failed stands in the log alone, and whoever records an email
    is told nothing.)
    """
    from utils import file_utils

    saves = saves_of(what)
    saves.first()
    good, lines_before = saves.file.read_bytes(), len(log_lines())
    assert saves.read() == saves.found

    with next_save_cut_off(monkeypatch, file_utils):
        answer = saves.second()

    assert saves.file.read_bytes() == good
    assert saves.read() == saves.found
    assert answer == saves.answer
    errors = [line for line in log_lines()[lines_before:] if " - ERROR - " in line]
    if saves.log is None:
        assert errors == []  # nobody hears of a preference that was not saved
    else:
        assert [line.partition(" - ERROR - ")[2] for line in errors] == [saves.log + DISK_IS_FULL]
    assert is_cut_off(saves.file.with_name(saves.file.name + ".tmp"))

    # ASSUMPTION(28-12-2026): the temporary folder lies on a disk where every file has a number of its own (NTFS)
    old_file = saves.file.stat().st_ino
    saves.second()
    assert saves.file.read_bytes() != good
    assert saves.file.stat().st_ino != old_file, "written into the old file, which a crash would have cut off"


@pins_today(gap="G109", closes_in="not decided")
@pytest.mark.parametrize("what", ["template", "profile", "theme"])
def test_save_cut_off_half_way_destroys_the_earlier_file(what, app, office, dialogs, qapp, monkeypatch):
    """
    Pins today's behaviour — G109; change only through the Brief. R41: a template, a profile and the theme are written
    straight into their file, so a save that breaks off leaves nothing of the earlier one.
    """
    import config
    from data import template_storage
    from ui import main_window
    from utils import file_utils, theme_manager

    if what == "template":
        file = config.TEMPLATES_DIR / "Monthly GST.json"
        app.compose("The first letter", "<p>Hello</p>")
        dialogs.answer(constants.TITLE_SAVE_TEMPLATE, "Monthly GST")
        app.window.tab_compose.save_as_btn.click()
        assert json.loads(file.read_text(encoding="utf-8"))["subject"] == "The first letter"

        app.compose(subject="The second letter")
        dialogs.answer(constants.TITLE_ERROR, "ok")
        with next_save_cut_off(monkeypatch, template_storage, file_utils):
            app.window.tab_compose.save_btn.click()
        assert is_cut_off(file)
        assert dialogs.shown[-1].text == f"Error saving template: {DISK_IS_FULL}"

        app = app.restart("no")
        templates = app.window.tab_compose.template_combo
        assert [templates.itemText(place) for place in range(templates.count())] == ["-- New Template --"]
    elif what == "profile":
        file = office.folder / "monthly.json"
        app.compose("The first letter", "<p>Hello</p>")
        app.save_profile(file)
        assert json.loads(file.read_text(encoding="utf-8"))["compose"]["subject_template"] == "The first letter"

        app.compose(subject="The second letter")
        with next_save_cut_off(monkeypatch, main_window, file_utils):
            app.save_profile(file, box=constants.TITLE_SAVE_ERROR)
        assert is_cut_off(file)
        assert dialogs.shown[-1].text == f"Could not save profile:\n{DISK_IS_FULL}"

        dialogs.answer(constants.TITLE_LOAD_ERROR, "ok")
        app.load_profile(file, answer=None)
        assert dialogs.shown[-1].text.startswith("Invalid JSON file:\n")
    else:
        file, themes = config.PREFERENCES_FILE, theme_manager.ThemeManager(qapp)
        themes.save_preference(config.THEME_LIGHT)
        file_utils.save_preference("last_dir/excel", "C:/made-up/lists")
        assert json.loads(file.read_text()) == {"theme": "light", "last_dir/excel": "C:/made-up/lists"}

        log_before = app.app_log()
        with next_save_cut_off(monkeypatch, theme_manager, file_utils):
            themes.save_preference(config.THEME_DARK)
        assert is_cut_off(file)
        assert (dialogs.shown, app.app_log()) == ([], log_before)
        assert file_utils.load_preference("last_dir/excel") is None
        assert themes.load_preference() == config.THEME_SYSTEM

        file_utils.save_preference("last_dir/attachments_folder", "C:/made-up/files")
        assert json.loads(file.read_text()) == {"last_dir/attachments_folder": "C:/made-up/files"}


# =============================================================================
# C9 TO C14
# =============================================================================
def test_c9_saved_list_follows_clients_and_names_the_missing_one(app, office, dialogs):
    """C9: a saved list finds its clients by their address, wherever their rows are now, and names who is gone."""
    app.load_list(office.flow_list)
    app.tick([0, 2, 5])
    app.save_ticked_as("March")
    turned_round = [list(client.values()) for client in reversed(office.flow_clients) if client["Client Code"] != 206]
    office.write_list(constants.FLOW_LIST, HEADINGS, turned_round)
    app.refresh_list()
    app.tick_all()  # whatever Refresh has left (G19): the right ticks can only come from Load

    dialogs.answer(constants.TITLE_PARTIAL_LOAD, "ok")
    app.load_saved_list("March")

    assert app.ticked() == app.ticked(on_screen=True) == [4, 6]
    assert [app.window.tab_excel.get_data()[row]["Client Name"] for row in (4, 6)] == ["Chandra Motors", "Asha Traders"]
    assert dialogs.titles()[-1] == constants.TITLE_PARTIAL_LOAD
    assert dialogs.shown[-1].text == (
        "1 saved recipient(s) are not in the current Excel data and were skipped:\n\n• farida@example.com"
    )


def test_c10_every_address_is_checked_and_no_row_is_dropped(app, office):
    """C10, R4, R15: the table shows 100 rows, but a wrong address in the last of 150 is found, and nobody is lost."""
    clients = [[1000 + row, f"Client {row}", f"client{row}@example.com"] for row in range(150)]
    clients[149][2] = "wrong@example"
    clients[120][2] = None
    app.load_list(office.write_list("many.xlsx", HEADINGS, clients))

    excel, recipients = app.window.tab_excel, app.window.tab_recipients.recipient_list.table
    assert excel.validation_label.text() == "⚠ 1 invalid email(s)"
    assert excel.preview_count_label.text() == "Showing first 100 of 150 rows"
    assert recipients.rowCount() == 150
    assert app.ticked() == app.ticked(on_screen=True) == list(range(150))


@pytest.mark.parametrize("work", ["workbook", "folder", "connection", "test email", "run"])
def test_c11_slow_work_runs_off_the_windows_thread(work, app, office, outlook, dialogs):
    """C11: a worker does it, so the window never stands still; and each email comes through a connection of its own."""
    the_windows = threading.get_ident()
    if work in ("test email", "run"):
        app.ready_to_send()
        assert app.threads("email") == []
    connections_before = len(app.threads("connection"))

    # The boxes are announced before the click: should the work ever be done inside it, they come there already
    if work == "workbook":
        app.browse_list(office.flow_list)
    elif work == "folder":
        app.browse_folder(office.flow_folder)
    elif work == "connection":
        app.connect_outlook()
    elif work == "test email":
        dialogs.answer(constants.TITLE_TEST_SENT, "ok")
        app.click_test_email()
        app.wait_test_email_end(box=None)
    else:
        dialogs.answer(constants.TITLE_COMPLETE, "ok")
        app.click_start()
        app.wait_run_end(box=None)

    if work == "connection":
        # Only the connecting itself: straight after it the window asks Outlook in its own thread (G124)
        assert app.threads("connection") != []
        assert app.threads("connection")[0] != the_windows
        return
    done_in = app.threads("email" if work in ("test email", "run") else work)
    assert len(done_in) == (8 if work == "run" else 1)
    assert the_windows not in done_in
    if work in ("test email", "run"):
        connections = [item.connection for item in outlook.items]
        assert min(connections) > connections_before
        assert len(set(connections)) == len(connections)


@pytest.mark.parametrize("by", ["session", "profile", "profile with OR"])
def test_c12_whole_mapping_comes_back(by, app, office):
    """C12: all six column choices are saved and brought back; none of them is what would have stood there anyway."""
    headings = ["Email", "Client Code", "Main Address", "Copy To", "Records Copy", "PAN", "Period"]
    chosen = {
        "to": "Main Address",
        "cc": "Copy To",
        "bcc": "Records Copy",
        "identifier": "PAN",
        "identifier2": "Period",
        "identifier_logic": "OR" if by == "profile with OR" else "AND",
    }
    another = {
        "to": "Email",
        "cc": "Records Copy",
        "bcc": "Copy To",
        "identifier": "Client Code",
        "identifier2": "PAN",
        "identifier_logic": "AND" if by == "profile with OR" else "OR",
    }
    one_client = ["asha@example.com", 201, "main@example.com", "copy@example.com", "records@example.com", "AB12", 7]
    app.browse_list(office.write_list("seven.xlsx", headings, [one_client]))
    assert app.columns() == constants.USUAL_COLUMNS  # the app's own guess, which a restore begins with
    app.choose_columns(**chosen)
    assert app.columns() == chosen

    if by == "session":
        app.save_session()
        app = app.restart("yes")
    else:
        profile = office.folder / "columns.json"
        app.save_profile(profile)
        app.choose_columns(**another)  # OR or AND stays as it is when a list is loaded, so it must differ here
        assert app.columns() == another
        app.load_profile(profile)

    assert app.columns() == chosen


def test_c13_mapping_change_keeps_hand_picked_ticks(app):
    """C13: another column for the CC does not tick anybody."""
    app.ready_to_send()
    app.tick([0, 2])
    app.choose_columns(cc="Client Name")

    assert app.columns()["cc"] == "Client Name"
    assert app.ticked() == app.ticked(on_screen=True) == [0, 2]


@pytest.mark.parametrize("mode", ["normal", "preview mode ticked"])
def test_c14_test_email_goes_to_the_own_mailbox_only(mode, app, outlook, dialogs):
    """
    C14, R7: the first client's email, with its files, goes to the chosen mailbox alone, without CC and BCC, and leaves
    the email of that client as it was. Preview mode does not hold it back ([Send] 4.9; no rule speaks of it).
    """
    outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send("golden or")
    app.tick([1, 2])
    app.open_send_tab()  # without this the first email would still be that of row 0, who has neither CC nor own BCC
    app.choose_mailbox(SECOND_ADDRESS)
    app.set_preview_mode(mode == "preview mode ticked")
    first = app.emails()[0]
    assert first.row_index == 1
    of_the_client = {
        "to": "; ".join(first.to),
        "cc": "; ".join(first.cc),
        "bcc": "; ".join(first.bcc),
        "subject": first.subject,
        "body_text": plain_text(first.body_html),
        "files": list(first.attachments),
    }
    assert (of_the_client["cc"], of_the_client["bcc"]) == ("accounts@example.com", "records@example.com")
    assert len(of_the_client["files"]) > 1

    def as_handed(item):
        return {field: getattr(item, field) for field in ("to", "cc", "bcc", "subject", "body_text")} | {
            "files": [file["path"] for file in item.attachments]
        }

    app.click_test_email()
    box = app.wait_test_email_end()
    test_subject = f"[TEST] {of_the_client['subject']}"
    [test_email] = outlook.items
    assert dialogs.titles() == [constants.TITLE_SEND_TEST_EMAIL, constants.TITLE_TEST_SENT]
    assert dialogs.shown[0].text == (
        "This will send the FIRST email to yourself:\n\n"
        f"To: {SECOND_ADDRESS}\nSubject: {test_subject}...\n\nContinue?"
    )
    assert box.text == f"Test email sent to {SECOND_ADDRESS}\n\nCheck your inbox!"
    assert as_handed(test_email) == of_the_client | {
        "to": SECOND_ADDRESS,
        "cc": NEVER_ASSIGNED,
        "bcc": NEVER_ASSIGNED,
        "subject": test_subject,
    }
    assert test_email.account == SECOND_ADDRESS
    assert (test_email.send_count, test_email.display_count) == (1, 0)
    assert app.run_record() is None

    app.set_preview_mode(False)
    app.click_start()
    app.wait_run_end()
    assert as_handed(outlook.items[1]) == of_the_client
    assert outlook.sent_to() == [SECOND_ADDRESS, of_the_client["to"], "chandra@example.com; chandra.two@example.com"]
