"""
FILE: tests/test_safety_net_tools.py

PURPOSE: Proves the author's two tools before he uses them: T7, which opens one email in the real Outlook and can send
         none, and the practice window, in which nothing is ever sent (plan of 0.1, 10.11).

CONTAINS:
- what several checks need: a run of --check, the practice window started inside this run, a pretend Outlook for T7
- the checks of Section 10.11, in its order
- checks the plan does not name: for what the two tools promise besides, above all where the author would only see that
  something does not work

DEPENDS ON:
- tests/test_office_pc_smoke.py, tests/manual/ → what is proved here
- tests/conftest.py, tests/support/            → the fixtures, the small copy, the pretend Outlook, the driver
- the app itself                               → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- T7 itself is run by the author alone. Nothing here starts it with its switch on: its steps are taken with the pretend
  Outlook, or T7 is seen being skipped, in a small copy.
- The practice window is built off-screen: as a program of its own, by --check in a small copy, or inside this run,
  where the driver of part B clicks through it. The start files are only read.

CHANGE LOG:
| Date       | Change  | Why                                                      |
|------------|---------|----------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part E: the author's two tools            |
| 28-12-2026 | Changed | What Codex found (step .7): one more check, and two that |
|            |         | see more                                                 |
| 02-01-2027 | Changed | Sub-phase 1.1: the button that loads a made-up campaign; |
|            |         | a Preview run ends in a box of its own                   |
"""

# Group 1: Python standard library
import _winapi
import contextlib
import importlib.util
import json
import os
import re
import sys
import tempfile
import types
from pathlib import Path
from types import SimpleNamespace

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtGui import QColor, QImage
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants, fence
from support.app_harness import AppHarness
from support.dummy_office import DummyOffice
from support.fake_outlook import FakeMailItem, FakeOutlook
from support.fence import at_end_of_test, fingerprint
from support.hold import wait_until
from support.small_copy import SmallCopy

pins_today = pytest.mark.pins_today

MANUAL_FOLDER = fence.PROJECT_FOLDER / "tests" / "manual"
PRACTICE_PROGRAM = "tests/manual/practice_window.py"

ASHA, BHARAT, CHANDRA = "asha@example.com", "bharat@example.com", "chandra@example.com"
OFFICE_ADDRESS = "office@example.com"
ANOTHER_EXIT_CODE = 99  # when the check has to end Qt's own loop, because the practice window does not
EXIT_CODE_OF_THE_LOOP = 7  # what a check gives back in the place of that loop


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
def lines_of(run):
    """What a program has printed, without the empty lines."""
    return [line for line in run.output.splitlines() if line.strip()]


def start_with_check(copy):
    """`practice_window.py --check` in a small copy: the one line of JSON it prints. It leaves nothing in the copy."""
    run = copy.run_program(PRACTICE_PROGRAM, constants.PRACTICE_CHECK)
    assert run.exit_code == constants.EXIT_GREEN, run.output
    [line] = [line for line in lines_of(run) if line.startswith("{")]
    assert run.new_files == []
    return json.loads(line)


def practice_folder():
    """Where the practice window has its folder now: the fence gives each test a temporary folder of its own (F10)."""
    return Path(tempfile.gettempdir()) / constants.PRACTICE_FOLDER_NAME


@pytest.fixture
def tool(monkeypatch):
    """tests/manual/practice_window.py as a module. It lies in no folder that Python looks through."""
    monkeypatch.setattr(sys, "path", list(sys.path))
    spec = importlib.util.spec_from_file_location("practice_window", MANUAL_FOLDER / "practice_window.py")
    module = importlib.util.module_from_spec(spec)
    monkeypatch.setitem(sys.modules, "practice_window", module)
    spec.loader.exec_module(module)
    return module


@pytest.fixture
def start_practice(tool, qapp, dialogs, monkeypatch):
    """
    Starts the practice window inside this run, off-screen, as often as a check asks. Comes back when the window's own
    attempt to connect has ended, with what stands there then, and with a driver for the main window. All of it is put
    away straight after the body of the check.
    """
    from utils import file_utils

    # Whatever happens, the app's own function for saving is back when the patches of this check are undone
    monkeypatch.setattr(file_utils, "write_json_atomic", file_utils.write_json_atomic)

    def start():
        practice = tool.Practice.prepare(qapp)
        at_end_of_test(practice.put_away)
        with monkeypatch.context() as patch:
            patch.setattr("ui.main_window.MainWindow", lambda: practice.window)  # the driver takes the one that stands
            driver = AppHarness.start(practice.office, practice.outlook, dialogs, monkeypatch)
        practice.show()
        wait_until(lambda: practice.window.tab_send._init_worker is not None, "the window to connect by itself")
        driver.wait_connection_end()
        return practice, driver

    return start


def bar_the_way_into_the_loop(tool, patch):
    """When main() must end with an error: should it start all the same, Qt's own loop would never end in a check."""
    def show(_practice):
        raise AssertionError("the practice window has started all the same")

    patch.setattr(tool.Practice, "show", show)


def three_clients_ready(app):
    """Three of the flow clients ticked, with the letter and the notice for everyone; the Send tab in front."""
    app.load_list(app.office.flow_list)
    app.tick([0, 1, 2])
    app.compose(app.office.flow_subject, app.office.flow_body)
    app.set_attachments([app.office.notice_file])
    app.open_send_tab()


def click_client(practice, address):
    """A click on the box before this address, in the list of the clients whose email shall fail."""
    clients = practice.switches.clients
    entries = [clients.item(place) for place in range(clients.count())]
    [entry] = [entry for entry in entries if entry.text().split()[0] == address]
    entry.setCheckState(Qt.Unchecked if entry.checkState() == Qt.Checked else Qt.Checked)


def emails_shown(practice):
    """The lines of the list of what the pretend Outlook has taken or refused, as a person reads them."""
    table = practice.switches.emails
    columns = range(table.columnCount())
    return [[table.item(line, column).text() for column in columns] for line in range(table.rowCount())]


def wait_for_emails(practice, number):
    """Until the list holds so many lines, and none of an email that is still in hand; gives them back."""
    def are_there():
        shown = emails_shown(practice)
        return len(shown) == number and all(line[-1] != "…" for line in shown)

    wait_until(are_there, lambda: f"{number} finished lines in the list; it holds {emails_shown(practice)}")
    return emails_shown(practice)


# =============================================================================
# T7: ONE EMAIL IN THE REAL OUTLOOK
# =============================================================================
def test_t7_is_skipped_and_says_why(tmp_path):
    """P18: without its switch T7 does nothing but say how it is started; it is found by its marker."""
    t7_file = fence.PROJECT_FOLDER / "tests" / constants.T7_FILE_NAME
    copy = SmallCopy.make(tmp_path, {constants.T7_FILE_NAME: t7_file.read_text(encoding="utf-8")})

    run = copy.run("-m", constants.MARKER_OFFICE_PC)

    [outcome] = run.outcomes.values()
    assert outcome.word == "skipped", outcome.message
    assert "T7 opens one email in the real Outlook. Start it with tests\\manual\\Run T7.bat" in outcome.message
    assert lines_of(run)[-1].strip("= ").startswith("1 skipped in ")
    assert run.exit_code == constants.EXIT_GREEN


def pretend_for_t7(gate, only_dispatch=False):
    """A new pretend Outlook with two mailboxes in the gate; when asked for, its first way to connect always fails."""
    outlook = FakeOutlook([constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX])
    if only_dispatch:
        both_ways = outlook.connect

        def connect(how):
            if how == constants.WAY_ENSURE_DISPATCH:
                raise RuntimeError("made-up: what pywin32 has generated is damaged")
            return both_ways(how)

        outlook.connect = connect
    gate.use(outlook)
    return outlook


def begin_a_new_log():
    """From here on the app's log of this check is empty again."""
    import config

    fence.reset_app_logger()
    (config.LOGS_DIR / config.LOG_FILE_NAME).unlink()


@pytest.mark.parametrize("way", ["EnsureDispatch works", "only Dispatch works"])
def test_t7_opens_one_email_and_can_send_none(way, qapp, gate, monkeypatch, capsys):
    """P29: T7's own steps with the pretend Outlook: one email is opened, whole; whatever is asked, none is sent."""
    import test_office_pc_smoke as t7
    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    only_dispatch = way == "only Dispatch works"
    outlook = pretend_for_t7(gate, only_dispatch)
    with monkeypatch.context() as patch:
        t7.open_one_made_up_email(patch)

        printed = capsys.readouterr().out
        mailboxes = [line for line in printed.splitlines() if line.startswith("Mailbox")]
        assert mailboxes == [
            "Mailbox found: office@example.com (Office)", "Mailbox found: second@example.com (Second)"
        ]
        assert outlook.displayed_to() == ["nobody@example.com"]
        [opened] = outlook.items
        assert opened.subject == "TEST - please close without sending"
        assert opened.account == OFFICE_ADDRESS
        picture, file = opened.attachments
        assert f'<img src="cid:{picture["content_id"]}" />' in opened.html_body
        assert "data:image" not in opened.html_body
        square = QImage.fromData(picture["data"])
        assert not square.isNull()
        assert {square.pixelColor(place, place).name() for place in range(square.width())} == {QColor("blue").name()}
        assert (file["name"], file["content_id"], file["refused"]) == ("T7 made-up file.txt", None, False)
        # What the author is to look at, in the letter itself and in the black window
        to_be_said = "office@example.com", "nobody@example.com", "blue square", "T7 made-up file.txt", "not click Send"
        for place in (opened.body_text, printed):
            assert [words for words in to_be_said if words not in place] == []

        another = Email(to=[ASHA], subject="Reminder", body_html="<p>Hello</p>")
        sender = OutlookSender()
        assert sender.initialize() == (True, "")
        assert sender.send_email(another) == (False, "Error: T7 never sends an email, it only opens one")
        assert outlook.sent_to() == []

    # The refusal goes with the patches: the look-alikes are the same for the whole run
    assert sender.send_email(another) == (True, "Email sent successfully")

    for refuse, complaint in (
        (lambda pretend: pretend.refuse_attachment("*.png"), "Could not embed image: "),
        (lambda pretend: pretend.refuse_account(), "Could not set sender account: "),
    ):
        outlook = pretend_for_t7(gate, only_dispatch)
        refuse(outlook)
        begin_a_new_log()  # the refused email above has left an error in it, and T7 would fail for that alone
        with monkeypatch.context() as patch, pytest.raises(AssertionError, match=complaint):
            t7.open_one_made_up_email(patch)
        assert (outlook.displayed_to(), outlook.sent_to()) == (["nobody@example.com"], [])


# =============================================================================
# THE TWO START FILES
# =============================================================================
START_FILES = {
    "Run T7": [
        "setlocal",
        'set "AET_REAL_OUTLOOK_SMOKE=1"',
        'cd /d "%~dp0..\\.."',
        "py -3.14 -B -m pytest tests/test_office_pc_smoke.py -s",
        "pause",
    ],
    "Practice Window": ['start "" /D "%~dp0..\\.." pyw -3.14 -B "%~dp0practice_window.py"'],
}


@pytest.mark.parametrize("name", START_FILES)
def test_start_files_hold_exactly_these_lines(name):
    """10.11: nobody but the author starts them, so they are read, line by line; what they start is proved elsewhere."""
    lines = (MANUAL_FOLDER / f"{name}.bat").read_text(encoding="ascii").splitlines()

    assert lines[0] == "@echo off"
    assert [line for line in lines[1:] if line and not line.startswith("rem ")] == START_FILES[name]

    # The names in them are those the fence and the files bear
    assert START_FILES["Run T7"][1] == f'set "{constants.T7_SWITCH}={constants.T7_SWITCHED_ON}"'
    assert (fence.PROJECT_FOLDER / "tests" / constants.T7_FILE_NAME).exists()
    assert (MANUAL_FOLDER / "practice_window.py").exists()


# =============================================================================
# THE PRACTICE WINDOW: HOW IT STARTS
# =============================================================================
def test_practice_window_starts_fenced(tmp_path):
    """P3: its data, its office and its Outlook are its own; nothing is written beside the code."""
    import config

    copy = SmallCopy.make(tmp_path, {})

    seen = start_with_check(copy)

    place = copy.temp_folder / "Advanced Email Tool practice"
    assert Path(seen["data_folder"]).samefile(place / "data")
    assert set(fingerprint(place / "data")) == {"logs/app.log"}  # no session and no window size
    assert Path(seen["current_folder"]).samefile(place / "office")
    assert (place / "office" / "clients_flow.xlsx").exists()
    assert seen["outlook_is_pretend"] is True
    assert seen["title"] == f"PRACTICE - nothing is sent - Advanced Email Tool v{config.APP_VERSION}"
    assert seen["switches"] == {
        "clients_that_fail": [],
        "save_fails": False,
        "outlook_cannot_be_reached": False,
        "start_afresh": False,
    }
    assert not (copy.folder / constants.SHIPPED_DATA_FOLDER_NAME).exists()


def test_practice_window_refuses_beside_a_data_folder(tmp_path):
    """F1: it says which folder is in the way and which one to use, before anything is built or written."""
    copy = SmallCopy.make(tmp_path, {}, with_data_folder=True)
    data_folder = copy.folder / constants.SHIPPED_DATA_FOLDER_NAME
    before = fingerprint(data_folder)

    run = copy.run_program(PRACTICE_PROGRAM, constants.PRACTICE_CHECK)

    refusal = constants.DATA_FOLDER_REFUSAL.format(folder=data_folder)
    assert str(data_folder) in refusal
    assert constants.SECOND_WORKING_COPY in refusal
    assert lines_of(run) == [refusal]
    assert run.exit_code == constants.EXIT_REFUSED
    assert fingerprint(data_folder) == before
    assert run.new_files == []
    assert list(copy.temp_folder.iterdir()) == []


# The program as a double-click starts it, but with a guard in the place of the person who closes the box
STARTED_WITHOUT_CHECK = '''
import json
import os
import runpy
import sys
from types import SimpleNamespace

sys.path.insert(0, os.path.abspath("tests"))
from PyQt5.QtWidgets import QApplication, QMessageBox

from support.dialog_guard import DialogGuard

guard = DialogGuard()
guard.install(SimpleNamespace(setattr=setattr))
guard.answer("Practice window", "ok")
genuine, there_was_an_application = QMessageBox.critical, []


def critical(*words):
    there_was_an_application.append(QApplication.instance() is not None)
    return genuine(*words)


QMessageBox.critical = critical
sys.argv = ["practice_window.py"]
try:
    runpy.run_path("tests/manual/practice_window.py", run_name="__main__")
finally:
    boxes = [[box.kind, box.title, box.text] for box in guard.shown]
    print(json.dumps({"boxes": boxes, "there was an application": there_was_an_application}))
'''


@pytest.mark.parametrize("why", ["a data folder", "another error"])
def test_practice_window_says_in_a_box_why_it_does_not_start(why, tool, qapp, dialogs, monkeypatch, tmp_path):
    """10.11: no black window is open, so without a box a double-click would simply do nothing."""
    name, error, exit_code = {
        "a data folder": ("refuse_if_real_data_folder_exists", fence.RealDataFolderError("made-up reason"), 4),
        "another error": ("install_outlook_stand_ins", RuntimeError("made-up reason"), 1),
    }[why]

    def fail():
        raise error

    monkeypatch.setattr(fence, name, fail)
    bar_the_way_into_the_loop(tool, monkeypatch)
    dialogs.answer(constants.TITLE_PRACTICE_WINDOW, "ok")

    with monkeypatch.context() as patch:
        for stream in ("stdout", "stderr"):
            patch.setattr(sys, stream, None)  # started by pyw a program has neither: what writes to them by hand fails
        assert tool.main([]) == exit_code

    assert [(box.kind, box.title, box.text) for box in dialogs.shown] == [
        ("critical", "Practice window", "made-up reason")
    ]
    assert not practice_folder().exists()
    if why == "another error":
        return

    copy = SmallCopy.make(tmp_path, {}, with_data_folder=True)
    run = copy.run_program("-c", STARTED_WITHOUT_CHECK)

    refusal = constants.DATA_FOLDER_REFUSAL.format(folder=copy.folder / constants.SHIPPED_DATA_FOLDER_NAME)
    assert json.loads(lines_of(run)[-1]) == {
        "boxes": [["critical", "Practice window", refusal]],
        "there was an application": [True],
    }
    assert run.exit_code == constants.EXIT_REFUSED


def cell_b2(workbook):
    """What stands in B2 of the flow list: the name of its first client."""
    return openpyxl.load_workbook(workbook).active["B2"].value


def test_practice_folder_stays_and_starts_afresh_when_asked(start_practice, monkeypatch, tmp_path):
    """10.11: what a person has changed there stays, what is missing comes back; only the button empties the folder."""
    copy = SmallCopy.make(tmp_path, {})
    not_ours = copy.temp_folder / "not ours.txt"
    not_ours.write_text("not ours")
    monkeypatch.setattr(tempfile, "tempdir", str(copy.temp_folder))
    workbook, notice = (practice_folder() / "office" / name for name in ("clients_flow.xlsx", "Office_Notice.pdf"))

    start_with_check(copy)
    book = openpyxl.load_workbook(workbook)
    book.active["B2"] = "Changed by a person"
    book.save(workbook)
    notice.unlink()
    changed = workbook.read_bytes()

    start_with_check(copy)
    assert workbook.read_bytes() == changed
    assert notice.exists()

    came_from, before = Path.cwd(), fingerprint(practice_folder() / "office")
    practice, _ = start_practice()
    practice.switches.start_afresh.click()
    assert fingerprint(practice_folder() / "office") == before  # the click alone changes nothing
    practice.put_away()
    fence.reset_app_logger()
    os.chdir(came_from)  # Windows lets go neither of an open file nor of a folder in which a program stands

    start_with_check(copy)
    assert cell_b2(workbook) == "Asha Traders"
    assert not_ours.read_text() == "not ours"


# =============================================================================
# THE PRACTICE WINDOW: ITS SWITCHES
# =============================================================================
@pytest.mark.parametrize(
    "switch",
    ["client fails", pytest.param("save fails", marks=pins_today(gap="G71", closes_in="1.3")), "no outlook"],
)
def test_practice_switches_do_what_they_say(switch, start_practice, gate):
    """
    10.11: each switch, on and off again, in the window as a person uses it. (`save fails` pins today's behaviour — G71;
    change only through the Brief: the run goes on to its end although nothing of it is saved.)
    """
    import config

    practice, app = start_practice()
    if switch == "client fails":
        three_clients_ready(app)
        click_client(practice, BHARAT)
        app.click_start()
        app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
        assert "✗ Failed: bharat@example.com - Error: made-up refusal" in app.progress_lines()

        click_client(practice, BHARAT)
        app.set_preview_mode(True)
        app.click_start()
        app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)

        shown = wait_for_emails(practice, 6)
        assert all(re.fullmatch(r"\d\d:\d\d:\d\d", line[0]) for line in shown)
        names = {ASHA: "Asha Traders", BHARAT: "Bharat Steels", CHANDRA: "Chandra Motors"}
        came_of_it = [(ASHA, "sent"), (BHARAT, "refused"), (CHANDRA, "sent")] + [(each, "displayed") for each in names]
        assert [line[1:] for line in shown] == [
            [address, f"GST return for {names[address]}", "Office_Notice.pdf", what] for address, what in came_of_it
        ]
    elif switch == "save fails":
        three_clients_ready(app)
        progress = config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE
        app.click_start()
        app.wait_run_end()
        after_the_first_run = progress.read_bytes()

        practice.switches.save_fails.click()
        app.click_start()
        app.wait_run_end()
        assert progress.read_bytes() == after_the_first_run
        (config.SESSIONS_DIR / config.SESSION_FILE).unlink(missing_ok=True)  # from 1.1 on a Start saves one as well
        app.save_session()
        assert app.session()["excel_file_path"] == practice.office.flow_list.as_posix()

        practice.switches.save_fails.click()
        app.click_start()
        app.wait_run_end()
        assert progress.read_bytes() != after_the_first_run
    else:
        assert app.online_text() == "✓ Online"
        practice.switches.no_outlook.click()

        practice, app = start_practice()
        assert practice.switches.no_outlook.isChecked()
        assert app.online_text() == "⚠ Outlook not available — click Refresh to retry"
        assert not app.buttons()["start"]["enabled"]
        practice.switches.no_outlook.click()
        app.open_send_tab()
        app.refresh_mailboxes()
        assert app.online_text() == "✓ Online"
        assert app.buttons()["start"]["enabled"]

        practice, app = start_practice()
        assert not practice.switches.no_outlook.isChecked()
        assert app.online_text() == "✓ Online"
    assert gate.breaches == []


@pytest.mark.parametrize("when", ["at first", "answered with No", "during a run"])
def test_practice_button_loads_a_made_up_campaign(when, start_practice, dialogs):
    """
    Point 238: one click, the app's own question and box, and no file window; what the line beside the button says is
    then all that is left to do. During a run the click does nothing.
    """
    practice, app = start_practice()
    office, switches = practice.office, practice.switches
    button, line = switches.load_button.geometry(), switches.what_comes_next.geometry()
    assert switches.load_button.text() == "Load a made-up list, letter and files"
    assert switches.what_comes_next.text() == "Then open 6. Send in the big window and click Start Sending."
    assert button.bottom() < switches.clients.geometry().top()
    assert button.right() < line.left()
    assert button.top() <= line.center().y() <= button.bottom()

    if when == "during a run":
        three_clients_ready(app)
        park = app.park_at_pause(1)
        app.click_start()
        park.wait_until_reached()
    else:
        app.open_send_tab()
        dialogs.answer(constants.TITLE_LOAD_PROFILE_QUESTION, "yes" if when == "at first" else "no")
    before, boxes_before = app.set_up(), len(dialogs.shown)
    if when == "at first":
        dialogs.answer(constants.TITLE_PROFILE_LOADED, "ok")

    switches.load_button.click()
    app.wait_for_reads()

    came = [box.title for box in dialogs.shown[boxes_before:]]
    if when != "at first":
        assert came == (["Load Profile?"] if when == "answered with No" else [])
        assert app.set_up() == before
        assert app.window.tab_widget.currentWidget() is app.send_tab
        if when == "during a run":
            park.release()
            app.wait_run_end()
            assert practice.outlook.sent_to() == [ASHA, BHARAT, CHANDRA]
        return

    assert came == ["Load Profile?", "Profile Loaded"]
    assert app.window.tab_widget.currentIndex() == 0
    now = app.set_up()
    assert (now["rows"], now["subject"]) == (office.other_clients, "Audit papers for {Client Name}")
    assert now["everyone"] == [office.other_notice.as_posix()]
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()
    shown = [line[1:] for line in wait_for_emails(practice, 5)]
    its_files = "Audit_Checklist.pdf, 301_Audit.pdf"
    assert shown[0] == ["indus@example.org", "Audit papers for Indus Mills", its_files, "sent"]
    assert {line[-1] for line in shown} == {"sent"}
    app.load_profile(office.other_profile)  # by the app's own menu: there its file window comes as ever


def test_practice_ends_with_its_main_window(tool, qapp, monkeypatch):
    """10.11: the whole program, as a double-click starts it. The small window must not keep it going unseen."""
    from utils import file_utils

    genuine_save = file_utils.write_json_atomic
    monkeypatch.setattr(file_utils, "write_json_atomic", genuine_save)  # whatever happens, it is put back
    for left_shown in qapp.topLevelWidgets():
        left_shown.hide()  # Qt's own loop goes on as long as any window is shown (16.4, limits)
    seen = {}
    look_again, given_up = QTimer(), QTimer()
    given_up.setSingleShot(True)
    given_up.timeout.connect(lambda: qapp.exit(ANOTHER_EXIT_CODE))
    genuine_show = tool.Practice.show

    def show_and_close_it_later(practice):
        genuine_show(practice)
        look_again.timeout.connect(lambda: close_once_connected(practice))
        look_again.start(20)
        given_up.start(1000 * constants.WAIT_SECONDS)  # from here on: on a busy PC the building alone takes seconds

    def close_once_connected(practice):
        tab = practice.window.tab_send
        if tab.online_label.text() != "✓ Online" or tab._init_worker.isRunning():
            return
        look_again.stop()
        seen["shown before"] = practice.window.isVisible(), practice.switches.isVisible()
        practice.window.close()
        seen["shown after"] = practice.window.isVisible(), practice.switches.isVisible()

    monkeypatch.setattr(tool.Practice, "show", show_and_close_it_later)

    exit_code = tool.main([])

    given_up.stop()
    look_again.stop()
    assert seen == {"shown before": (True, True), "shown after": (False, True)}
    assert exit_code == constants.EXIT_GREEN
    assert (practice_folder() / "data" / "sessions" / "current_session.json").exists()
    assert file_utils.write_json_atomic is genuine_save


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME: T7
# Nobody can try T7 on the real Outlook before the author's sitting, so what it meets there is imitated here
# =============================================================================
def test_t7_itself_takes_these_steps_inside_real_outlook(monkeypatch):
    """F13: the check the author runs is nothing but these steps, by the one way to the real Outlook. None connects."""
    import test_office_pc_smoke as t7

    seen = []

    @contextlib.contextmanager
    def the_way():
        seen.append("open")
        yield
        seen.append("closed")

    monkeypatch.setattr(fence, "real_outlook", the_way)
    monkeypatch.setattr(t7, "open_one_made_up_email", lambda patch: seen.append(patch is monkeypatch))

    t7.test_one_made_up_email_opens_in_the_real_outlook(monkeypatch)

    assert seen == ["open", True, "closed"]


class HandedOver:
    """What the real Outlook hands to pywin32 (a PyIDispatch). The app cannot use it; pywin32 makes something of it."""

    def __init__(self, behind):
        self.behind = behind

    def Invoke(self, *arguments):
        """The one call the app makes here itself. pywin32's own code takes any object that has an `_oleobj_`."""
        *numbers, account = arguments
        self.behind._oleobj_.Invoke(*numbers, account._oleobj_.behind)


def client_like_that_of_pywin32(outlook, knows_outlook):
    """
    A module win32com.client that works as that of pywin32 312, with the pretend Outlook behind it. Read in its source
    on 28-12-2026, never loaded: Dispatch by name connects, and every object that comes back from a call goes through
    Dispatch too, looked up in the module at that moment (__init__.py:108, :612); EnsureDispatch calls Dispatch by name,
    and makes a better object of the `_oleobj_` when the first one knows no CLSID (gencache.py:636).
    """
    client = types.ModuleType("win32com.client")
    client.failed = []  # what EnsureDispatch has raised: the app would take its second way without a word

    class Generated:
        CLSID = "{made-up}"

        def __init__(self, oleobj):
            self.__dict__["_oleobj_"] = oleobj

        def __getattr__(self, name):
            return usable(getattr(self._oleobj_.behind, name))

        def __setattr__(self, name, value):
            setattr(self._oleobj_.behind, name, value)

    class LateBound:  # asks Outlook itself for every name, and Outlook ignores capitals
        def __init__(self, oleobj):
            self.__dict__["_oleobj_"] = oleobj

        def _known_as(self, name):
            names = dir(self._oleobj_.behind)
            return next((known for known in names if known.lower() == name.lower()), name)

        def __getattr__(self, name):
            return usable(getattr(self._oleobj_.behind, self._known_as(name)))

        def __setattr__(self, name, value):
            setattr(self._oleobj_.behind, self._known_as(name), value)

    def usable(value):
        if callable(value):
            return lambda *arguments: usable(value(*arguments))
        is_of_outlook = type(value).__module__ == "support.fake_outlook"
        return client.Dispatch(HandedOver(value)) if is_of_outlook else value

    def dispatch(what):
        handed_over = HandedOver(outlook.connect("Dispatch")) if isinstance(what, str) else what
        return (Generated if knows_outlook else LateBound)(handed_over)

    def ensure_dispatch(program):
        try:
            found = client.Dispatch(program)
            better = found if hasattr(found, "CLSID") else Generated(found._oleobj_)
            assert better.CLSID == Generated.CLSID, "taken for a better one, but it is not"
            return better
        except Exception as error:
            client.failed.append(error)
            raise

    client.Dispatch, client.gencache = dispatch, SimpleNamespace(EnsureDispatch=ensure_dispatch)
    return client


@pytest.mark.parametrize("knows_outlook", [True, False], ids=["Outlook is known to it", "Outlook is new to it"])
def test_t7s_guard_bears_the_way_pywin32_works(knows_outlook, qapp, monkeypatch):
    """P29: beside a module that works like the real pywin32 the app connects in its first way, and no email is sent."""
    import test_office_pc_smoke as t7
    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    outlook = FakeOutlook()
    client = client_like_that_of_pywin32(outlook, knows_outlook)
    monkeypatch.setattr(sys.modules["win32com"], "client", client)
    monkeypatch.setitem(sys.modules, "win32com.client", client)

    t7.open_one_made_up_email(monkeypatch)

    assert client.failed == []
    assert outlook.displayed_to() == ["nobody@example.com"]
    assert outlook.items[0].account == OFFICE_ADDRESS
    sender = OutlookSender()
    assert sender.initialize() == (True, "")
    assert sender.send_email(Email(to=[ASHA])) == (False, f"Error: {constants.T7_NEVER_SENDS}")
    application = client.Dispatch("Outlook.Application")
    with pytest.raises(t7.SendRefused):
        application.CreateItem(0).Send()
    if not knows_outlook:
        with pytest.raises(t7.SendRefused):
            application.createitem(0).send()  # there capitals do not matter, so they must not get past T7 either
    assert outlook.sent_to() == []
    # What pywin32 makes of the objects Outlook hands over, it still gets as it has made them
    assert not isinstance(client.Dispatch(HandedOver(None)), t7.WithoutSend)


@pytest.mark.parametrize("why", ["Outlook refuses", "no mailbox"])
def test_t7_says_in_plain_words_why_it_fails(why, qapp, gate, monkeypatch):
    """10.11: the author reads this in the black window; nothing was opened then. Nor can anything be sent before."""
    import test_office_pc_smoke as t7
    from core.outlook_sender import OutlookSender

    outlook = FakeOutlook([] if why == "no mailbox" else None)
    gate.use(outlook)
    connect = OutlookSender.initialize

    def try_to_send_and_connect(sender):
        """When T7 is about to connect, no email that is made by either way to Outlook can be sent any more."""
        client = sys.modules["win32com.client"]
        for way in (client.gencache.EnsureDispatch, client.Dispatch):
            with pytest.raises(t7.SendRefused):
                way(constants.OUTLOOK_PROGRAM).CreateItem(0).Send()
        if why == "Outlook refuses":
            outlook.refuse_connection()
        return connect(sender)

    monkeypatch.setattr(OutlookSender, "initialize", try_to_send_and_connect)
    words = {
        "Outlook refuses": "Outlook could not be reached. .* The app says: .*made-up connection refusal",
        "no mailbox": "Outlook was reached, but no mailbox",
    }

    with pytest.raises(AssertionError, match=words[why]):
        t7.open_one_made_up_email(monkeypatch)

    assert len(outlook.items) == 2  # the two tries; T7 itself has made none
    assert (outlook.sent_to(), outlook.displayed_to()) == ([], [])


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME: THE PRACTICE WINDOW
# =============================================================================
# Two programs that stop where Qt's loop would start, and say what a person would have before him
LOOKS_BEFORE_THE_LOOP = '''
import json
import os
import runpy
import sys
from pathlib import Path

sys.path.insert(0, os.path.abspath("tests"))
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QApplication, QMessageBox

from support import fence

import ui.main_window

program, data_folder, exit_code = sys.argv[1:]
begun, output = [], sys.stdout
ui.main_window.MainWindow.start_background_init = lambda window: begun.append(window.isVisible())


def look():
    application = QApplication.instance()
    windows = [one for one in application.topLevelWidgets() if isinstance(one, ui.main_window.MainWindow)]
    print(json.dumps({
        "windows": [[one.isVisible(), one.width(), one.height(), int(one.windowState())] for one in windows],
        "shown when it begins to connect": begun,
        "style and letters": [application.style().objectName(), application.font().toString()],
        "style sheet": application.styleSheet(),
        "theme ticked": [one.theme_system_action.isChecked() for one in windows],
        "drawn sharply": [
            application.testAttribute(one) for one in (Qt.AA_EnableHighDpiScaling, Qt.AA_UseHighDpiPixmaps)
        ],
    }), file=output)
    return int(exit_code)


QApplication.exec_ = lambda _application: look()
QMessageBox.critical = lambda *words: sys.exit(words[-1])  # nobody is there to close a box
sys.stdout = sys.stderr = None  # as pyw starts a program: what writes to them by hand fails
try:
    if program == "the app":
        fence.apply_practice_fence(Path(data_folder))
        import main

        sys.exit(main.main())
    sys.argv = ["practice_window.py"]
    runpy.run_path("tests/manual/practice_window.py", run_name="__main__")
finally:
    sys.stdout = sys.stderr = output
'''


def test_practice_window_is_started_like_the_app(tmp_path):
    """
    10.11, [Window] 6.6: the tool repeats the steps of main.py. When main.py gets another one, this must show it. Both
    start here without a black window, as by a double-click.
    """
    copy = SmallCopy.make(tmp_path, {})
    seen = {}
    for program in ("the app", "the practice window"):
        words = program, str(tmp_path / "data of the app"), str(EXIT_CODE_OF_THE_LOOP)
        run = copy.run_program("-c", LOOKS_BEFORE_THE_LOOP, *words)
        assert run.exit_code == EXIT_CODE_OF_THE_LOOP, f"the exit code is not that of Qt's loop: {run.output[-300:]}"
        [line] = [line for line in lines_of(run) if line.startswith("{")]
        seen[program] = json.loads(line)

    assert seen["the practice window"] == seen["the app"]
    assert seen["the app"]["windows"][0][0] is True
    assert "QMainWindow" in seen["the app"]["style sheet"]


STARTED_WITH_CHECK = '''
import runpy
import sys

sys.argv = ["practice_window.py", "--check"]
try:
    runpy.run_path("tests/manual/practice_window.py", run_name="__main__")
finally:
    from PyQt5.QtGui import QGuiApplication

    print("drawn by", QGuiApplication.platformName())
'''


def test_practice_window_with_check_draws_off_screen(tmp_path):
    """10.11, as F15: whatever the PC has set, no window opens. (Never `windows` here: a break would open real ones.)"""
    copy = SmallCopy.make(tmp_path, {})

    run = copy.run_program("-c", STARTED_WITH_CHECK, switches={"QT_QPA_PLATFORM": "minimal"})

    assert lines_of(run)[-1] == "drawn by offscreen"
    assert run.exit_code == constants.EXIT_GREEN


def test_practice_window_with_check_prints_any_other_error(tool, qapp, dialogs, monkeypatch, capsys):
    """10.11: with --check nobody is there to click a box away."""
    def fail():
        raise RuntimeError("made-up reason")

    monkeypatch.setattr(fence, "install_outlook_stand_ins", fail)

    assert tool.main([constants.PRACTICE_CHECK]) == constants.EXIT_FAILED

    printed = capsys.readouterr()
    assert printed.out == "made-up reason\n"
    assert "in fail" in printed.err  # where it happened, for whoever repairs it
    tool.say_why_it_does_not_start(MemoryError(), is_check=True)
    assert capsys.readouterr().out == "MemoryError\n"  # one without words of its own must not be told by nothing
    assert dialogs.shown == []


def test_practice_window_tells_the_pretend_outlook_from_the_real_one(tool, monkeypatch):
    """10.11: --check reads it off the loaded module. If it said "pretend" of any, its check could not fail."""
    parts = SimpleNamespace(windowTitle=lambda: "", report=dict)
    practice = tool.Practice(office=None, outlook=None, saves=None, window=parts, switches=parts)
    look_alike, not_loaded = sys.modules["win32com.client"], None
    like_the_real_one = SimpleNamespace(__file__="C:/made-up/site-packages/win32com/client/__init__.py")

    said = []
    for client in (look_alike, like_the_real_one, not_loaded):
        monkeypatch.setitem(sys.modules, "win32com.client", client)
        said.append(practice.report()["outlook_is_pretend"])

    assert said == [True, False, False]


def test_practice_folder_in_use_is_emptied_at_a_later_start(tool, start_practice, dialogs, monkeypatch):
    """10.11: a workbook still open in Excel cannot be deleted: the box says so, and the wish is not forgotten."""
    folder = practice_folder()
    workbook = DummyOffice.build(folder / "office").flow_list
    workbook.write_text("changed by a person")
    (folder / "data").mkdir()
    (folder / "data" / "preferences.json").write_text("{}")
    tool.NextStart(folder).keep(tool.START_AFRESH, True)

    dialogs.answer(constants.TITLE_PRACTICE_WINDOW, "ok")
    with workbook.open(), monkeypatch.context() as patch:  # Windows deletes no file that a program holds open
        bar_the_way_into_the_loop(tool, patch)
        assert tool.main([]) == constants.EXIT_FAILED
    [box] = dialogs.shown
    for words in ("The practice folder could not be emptied: ", "clients_flow.xlsx", "Close its workbooks in Excel"):
        assert words in box.text

    practice, _ = start_practice()
    assert cell_b2(workbook) == "Asha Traders"
    assert not (folder / "data" / "preferences.json").exists()
    assert not practice.switches.start_afresh.isChecked()
    practice.switches.no_outlook.click()  # writes down what is kept: the old wish must not come back with it
    assert not tool.NextStart(folder).is_wished(tool.START_AFRESH)


@pytest.mark.parametrize("which", ["the whole folder", "data", "office"])
def test_practice_folder_that_is_only_a_link_is_left_alone(which, tool, qapp, dialogs, monkeypatch, tmp_path):
    """10.11: behind the link may lie real documents: no start writes among them, and "Start afresh" deletes none."""
    elsewhere = tmp_path / "elsewhere"
    elsewhere.mkdir()
    document = elsewhere / "202_GSTR3B.pdf"
    document.write_text("made up, but it could be a client's")
    link = practice_folder() if which == "the whole folder" else practice_folder() / which
    link.parent.mkdir(exist_ok=True)
    _winapi.CreateJunction(str(elsewhere), str(link))  # Windows' own `mklink` would be another program (F6)
    dialogs.answer(constants.TITLE_PRACTICE_WINDOW, "ok")
    bar_the_way_into_the_loop(tool, monkeypatch)

    assert tool.main([]) == constants.EXIT_FAILED

    assert f"\nThe link: {link}\n" in dialogs.shown[0].text
    with pytest.raises(RuntimeError, match="only a link"):  # and once more just before anything is deleted
        tool.empty(practice_folder(), last=practice_folder() / constants.PRACTICE_KEPT_FILE)
    assert list(elsewhere.rglob("*")) == [document]  # and not even an empty folder more


def test_practice_goes_on_where_it_was_left(start_practice, dialogs):
    """10.11: closed and opened again, it offers the last session, as the real app does: some stories need that."""
    practice, app = start_practice()
    app.load_list(practice.office.flow_list)
    app.tick([0, 2])
    assert app.close_normally()

    dialogs.answer(constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION, "yes")
    practice, app = start_practice()
    app.wait_for_list(practice.office.flow_list)
    assert app.ticked() == [0, 2]


def test_practice_switches_name_every_client_of_the_made_up_office(app, office, tool):
    """10.11: a client's email fails by its whole To line, so each line must be exactly what the app hands over."""
    offered = tool.clients_by_address(office)

    handed_over = set()
    for campaign in ("flow", "other", "golden or"):
        app.ready_to_send(campaign)
        handed_over |= {"; ".join(email.to) for email in app.emails() if email.to}
    assert set(offered) == handed_over
    assert offered[ASHA] == "Asha Traders, Jaya Mills"  # one address, so both fail
    assert list(offered)[:3] == [ASHA, BHARAT, CHANDRA]


def test_practice_list_tells_what_came_of_each_email(start_practice):
    """
    10.11: also of a test email, of one that is still in hand, of one whose file is gone, alone or with another file
    behind it, and of a picture.
    """
    import test_office_pc_smoke as t7
    from core.email_builder import Email

    practice, app = start_practice()
    three_clients_ready(app)
    hold = practice.outlook.hold_send(1)
    app.click_test_email()
    hold.wait_until_reached()
    practice.switches.look()
    test_email = [OFFICE_ADDRESS, "[TEST] GST return for Asha Traders", "Office_Notice.pdf"]
    assert [line[1:] for line in emails_shown(practice)] == [[*test_email, "…"]]
    hold.release()
    app.wait_test_email_end()

    practice.office.notice_file.unlink()
    app.click_start()
    app.wait_run_end(constants.TITLE_SENDING_STOPPED)
    practice.office.notice_file.write_text("made up again")
    sender = practice.window.tab_send.outlook_sender
    letter = Email(to=[ASHA], subject="A picture", embedded_images=[t7.a_blue_square()])
    assert sender.send_email(letter)[0]
    gone, there = "C:/made-up/gone.pdf", str(practice.office.notice_file)
    assert not sender.send_email(Email(to=[ASHA], subject="Two files", attachments=[gone, there]))[0]
    practice.outlook.items.append(FakeMailItem(connection=1, thread_id=1))  # only just begun: nothing was set yet

    practice.switches.look()
    lines = [line[1:] for line in emails_shown(practice)]
    assert lines[0] == [*test_email, "sent"]
    assert [(line[0], line[2], line[3]) for line in lines[1:4]] == [
        (address, "Office_Notice.pdf", "refused") for address in (ASHA, BHARAT, CHANDRA)
    ]
    assert lines[4:] == [
        [ASHA, "A picture", "a picture in the letter", "sent"],
        [ASHA, "Two files", "gone.pdf, Office_Notice.pdf", "refused"],
        ["", "", "", "…"],
    ]


def test_practice_list_never_calls_an_unfinished_line_sent(start_practice):
    """10.11: another thread may finish an email while it is read here; `sent` must not stand there without its file."""
    class FinishedWhileItIsRead(FakeMailItem):
        """Its file is added, and it is sent, in the moment in which somebody looks at its files for the first time."""

        def __getattribute__(self, name):
            value = super().__getattribute__(name)
            if name == "attachments" and not self.send_count:
                self.send_count = 1
                self.attachments = [{"name": "Office_Notice.pdf", "content_id": None}]
            return value

    practice, _ = start_practice()
    practice.outlook.items.append(FinishedWhileItIsRead(connection=1, thread_id=1, to=ASHA, subject="Reminder"))

    practice.switches.look()
    assert [line[1:] for line in emails_shown(practice)] == [[ASHA, "Reminder", "", "…"]]
    practice.switches.look()
    assert [line[1:] for line in emails_shown(practice)] == [[ASHA, "Reminder", "Office_Notice.pdf", "sent"]]


def test_practice_switches_window_keeps_its_small_promises(tool, start_practice):
    """10.11: its folder can be copied; a second click takes "Start afresh" back; nobody can close it by mistake."""
    practice, _ = start_practice()
    switches = practice.switches
    assert switches.windowTitle() == "Practice switches"
    headings = [switches.emails.horizontalHeaderItem(column).text() for column in range(switches.emails.columnCount())]
    assert headings == ["Time", "To", "Subject", "Files", "What came of it"]

    switches.copy_button.click()
    assert Path(QApplication.clipboard().text()) == practice.office.folder

    says_at_first = switches.what_happens_next.text()
    switches.start_afresh.click()
    assert tool.NextStart(practice_folder()).is_wished(tool.START_AFRESH)
    assert switches.what_happens_next.text() != says_at_first
    switches.start_afresh.click()
    assert not tool.NextStart(practice_folder()).is_wished(tool.START_AFRESH)
    assert switches.what_happens_next.text() == says_at_first

    # Everything on at once: each stands for itself, and --check would say so
    click_client(practice, BHARAT)
    for switch in (switches.save_fails, switches.no_outlook, switches.start_afresh):
        switch.click()
    kept = tool.NextStart(practice_folder())
    assert (kept.is_wished(tool.NO_OUTLOOK), kept.is_wished(tool.START_AFRESH)) == (True, True)
    assert switches.report() == {
        "clients_that_fail": [BHARAT],
        "save_fails": True,
        "outlook_cannot_be_reached": True,
        "start_afresh": True,
    }

    # Its switches could not be brought back in the middle of a sitting; it goes with the main window
    assert not switches.windowFlags() & Qt.WindowCloseButtonHint
    assert switches.isVisible()
    practice.put_away()
    assert not switches.isVisible()
    # What is kept for the next start may have been cut off by a power cut: then nothing is wished
    (practice_folder() / constants.PRACTICE_KEPT_FILE).write_text('{"start_afresh": tr')
    assert not tool.NextStart(practice_folder()).is_wished(tool.START_AFRESH)
