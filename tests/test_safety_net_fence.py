"""
FILE: tests/test_safety_net_fence.py

PURPOSE: Proves the fence: a test run cannot reach the real data, the real Outlook or another program, and
         it neither freezes nor dies (plan of 0.1, Sections 7 and 10.2).

CONTAINS:
- the few lines of a made-up office that this file needs for itself; later parts do not use them
- the inner tests: small test files that run in a copy of the project (tests/support/small_copy.py)
- the checks, in the order of Section 10.2; those the plan does not name stand beside them or at the end

DEPENDS ON:
- tests/conftest.py, tests/support/ and the file conftest.py at the top → what is proved here
- the app itself → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- F1 to F15 are the requirements of the fence, P... the choices of the plan. "Misbehaving" checks share one
  run in a copy: its inner tests each do one thing wrong, and the checks read what became of them.

CHANGE LOG:
| Date       | Change  | Why                               |
|------------|---------|-----------------------------------|
| 26-12-2026 | Created | Sub-phase 0.1, part A (the fence) |
| 27-12-2026 | Changed | What five checkers found (plan,   |
|            |         | 16.4): eleven more checks, and    |
|            |         | more seen by the earlier ones     |
| 27-12-2026 | Changed | What three more found: two more   |
|            |         | checks, and ten that see more     |
| 27-12-2026 | Changed | What the last three found: eight  |
|            |         | checks see more                   |
| 27-12-2026 | Changed | What two more found: two more     |
|            |         | checks, and three that see more   |
| 27-12-2026 | Changed | The beginning of part B (16.5 and |
|            |         | 16.6): three more checks, and two |
|            |         | that see more                     |
| 28-12-2026 | Changed | What a checker for steadiness     |
|            |         | found (point 134): two more       |
|            |         | checks, and four that see more    |
| 28-12-2026 | Changed | What a checker of these repairs   |
|            |         | found (16.8): one more check, and |
|            |         | three that see more               |
| 28-12-2026 | Changed | What Codex found (step .7): one   |
|            |         | more check; one sees more; seven  |
|            |         | want the fence's words of a box,  |
|            |         | in a failure and not in a skip    |
"""

# Group 1: Python standard library
import _thread
import configparser
import inspect
import io
import json
import multiprocessing
import os
import re
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path
from types import SimpleNamespace

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5 import sip
from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import (
    QAction,
    QColorDialog,
    QDialog,
    QFileDialog,
    QLabel,
    QMenu,
    QMessageBox,
    QWidget,
)

# Group 3: This project's modules
from support import constants, fence
from support.dialog_guard import ShownDialog
from support.fence import at_end_of_test, fingerprint
from support.small_copy import SmallCopy

WAIT_MILLISECONDS = constants.WAIT_SECONDS * 1000

# A run whose test is stuck: pytest's limit, the time the test would sleep, and when the copy would end it. The
# last one costs nothing while the fence works; on a slow, busy processor such a run has needed 12 seconds
STUCK_LIMIT_SECONDS = 2
STUCK_SLEEP_SECONDS = 60
STUCK_COPY_SECONDS = 40

# A program that wants more time than it gets in its small copy; the limit leaves a busy PC time to start it
LONG_PROGRAM_SECONDS = 10
SHORT_LIMIT_SECONDS = 2


# =============================================================================
# THE FEW LINES OF A MADE-UP OFFICE THIS FILE NEEDS
# =============================================================================
class SmallOutlook:
    """The few things the app's send code asks of Outlook. Notes to whom an email was sent."""

    Offline = False
    Count = 1

    def __init__(self):
        self.sent_to = []

    def GetNamespace(self, _name):
        return self

    @property
    def Accounts(self):
        return self

    def Item(self, _position):
        return SimpleNamespace(DisplayName="Office", SmtpAddress="office@example.com", AccountType=1)

    def CreateItem(self, _kind):
        email = SimpleNamespace(
            _oleobj_=SimpleNamespace(Invoke=lambda *_numbers: None),
            Attachments=SimpleNamespace(Add=lambda _path: None),
        )
        email.Send = lambda: self.sent_to.append(email.To)
        return email


def write_small_list(folder, clients):
    """A workbook with headings and so many made-up clients. Returns its path as Qt writes it."""
    rows = [("Client Code", "Email"), (201, "asha@example.com"), (202, "bharat@example.com")]
    workbook = openpyxl.Workbook()
    for row in rows[: clients + 1]:
        workbook.active.append(row)
    path = folder / "small_list.xlsx"
    workbook.save(path)
    return path.as_posix()


def build_window():
    """The app's main window. Its timer and its threads are ended at the end of the test."""
    from ui.main_window import MainWindow

    window = MainWindow()
    at_end_of_test(lambda: end_window(window))
    return window


def end_window(window):
    """Stops the automatic save and waits for every thread of the window."""
    window.auto_save_manager.stop()
    send_tab = window.tab_send
    for worker in (
        window.tab_excel._load_worker,
        window.tab_attachments._scan_worker,
        send_tab._init_worker,
        send_tab._send_worker,
        getattr(send_tab, "_test_worker", None),
    ):
        assert worker is None or worker.wait(constants.WAIT_SECONDS * 1000)


def click_menu(window, entry):
    """Chooses an entry of the window's menus by its text, as a click does."""
    next(action for action in window.findChildren(QAction) if action.text() == entry).trigger()


def load_small_list(window, workbook, wait_until):
    """Loads the workbook as Browse... does after its file window."""
    window.tab_excel._load_file(workbook)
    wait_until(window.tab_excel.is_data_loaded, message="the list")


def send_one_email(window, workbook, wait_until, dialogs, gate):
    """One client, a subject, the connection, Start, Yes, to the end. Returns the pretend Outlook."""
    outlook = SmallOutlook()
    gate.use(outlook)
    load_small_list(window, workbook, wait_until)
    window.tab_compose.set_subject_template("Reminder")
    window.tab_send.start_outlook_init()
    wait_until(window.tab_send.start_btn.isEnabled, message="the connection")
    window.tab_widget.setCurrentWidget(window.tab_send)
    dialogs.answer(constants.TITLE_CONFIRM_SEND, "yes")
    dialogs.answer(constants.TITLE_COMPLETE, "ok")
    window.tab_send.start_btn.click()
    wait_until(lambda: not window.tab_send.is_sending(), message="the end of the run")
    return outlook


# =============================================================================
# THE INNER TESTS
# =============================================================================
# The lines above, word for word, for test files that run in a copy
OFFICE_FOR_INNER_TESTS = "\n\n".join(
    [
        '''
import contextlib
import subprocess
import sys
import threading
import unittest
from types import SimpleNamespace

import openpyxl
import pytest
from PyQt5.QtCore import QThread, QTimer
from PyQt5.QtGui import QFontDatabase, QGuiApplication
from PyQt5.QtWidgets import QAction, QMessageBox, QPushButton, QWidget

from support import constants
from support.fence import at_end_of_test
''',
        *(
            inspect.getsource(part)
            for part in (
                SmallOutlook,
                write_small_list,
                build_window,
                end_window,
                click_menu,
                load_small_list,
                send_one_email,
            )
        ),
    ]
)

WINDOW_SESSION_AND_ONE_EMAIL = (
    OFFICE_FOR_INNER_TESTS
    + '''

from utils import get_logger

get_logger().info("said while this file is loaded")  # no test is running yet: where does the app's data go now?


def test_window_session_and_one_email(qapp, tmp_path, wait_until, dialogs, gate):
    assert QGuiApplication.platformName() == "offscreen"
    assert QFontDatabase().families() != []  # P24: with the PC's own letters
    window = build_window()
    click_menu(window, "&Save Session")
    outlook = send_one_email(window, write_small_list(tmp_path, clients=1), wait_until, dialogs, gate)
    assert outlook.sent_to == ["asha@example.com"]
'''
)

# Each of these tests does one thing wrong; the names say which. The order matters.
MISBEHAVING = (
    OFFICE_FOR_INNER_TESTS
    + '''

LATE_BOXES = []  # the titles that reached the stand-in of test_result_comes_late
KEPT = []  # a tab and a window: as mere local variables they would go away with their tests
NOTES = []  # by the functions below, which are handed in for the end of a test


def note_and_open_a_box():
    NOTES.append("the older")
    # Not at once, but by the window, a moment later: so it comes only when the window works after this and
    # before the look
    QTimer.singleShot(0, lambda: QMessageBox.question(None, "Left open?", "Nobody answers this one"))


def raise_at_the_end():
    raise RuntimeError("made-up error at the end")


def note_and_raise():
    NOTES.append("the one of the third test")
    raise RuntimeError("what only follows from the failure")


def ask_for_outlook():
    from core.outlook_sender import OutlookSender

    return OutlookSender().initialize()


def test_outlook_attempt_is_swallowed():
    ask_for_outlook()


def test_fence_is_loaded_anew():
    import importlib

    from support import fence

    importlib.reload(fence)


def test_look_alikes_are_taken_out():
    for name in constants.OUTLOOK_MODULES:
        del sys.modules[name]
    print("answer without the look-alikes:", ask_for_outlook()[1])


def test_config_is_taken_out():
    del sys.modules["config"]


def test_config_is_fenced_when_it_comes_back(data_folder):
    import config

    assert config.USER_DATA_DIR == data_folder


def test_packages_are_taken_out():
    for name in ("core", "ui", "utils"):  # their parts stay
        del sys.modules[name]


def test_app_is_loaded_anew():
    for name in [name for name in sys.modules if name.partition(".")[0] in ("config", "core", "data", "ui", "utils")]:
        del sys.modules[name]
    import config

    config.ensure_directories()  # what the app does before it writes the first line of its log


def test_app_is_fenced_again(data_folder, new_outlook_calls):
    import config
    import core.outlook_sender
    import ui.tab_send

    assert config.USER_DATA_DIR == data_folder
    core.outlook_sender.detect_new_outlook()
    ui.tab_send.detect_new_outlook()
    assert new_outlook_calls == ["core.outlook_sender", "ui.tab_send"]


def test_program_start_is_swallowed():
    with contextlib.suppress(OSError):
        subprocess.run(["tasklist"])


def test_question_is_not_answered(qapp, tmp_path, wait_until):
    window = build_window()
    load_small_list(window, write_small_list(tmp_path, clients=2), wait_until)
    click_menu(window, "&New Session")
    print("rows after New Session:", len(window.tab_excel.get_data()))


def test_file_window_is_not_answered(qapp):
    window = build_window()
    window.tab_excel.browse_btn.click()
    print("reading begun after Browse:", window.tab_excel._load_worker is not None)


def test_announced_box_never_comes(dialogs):
    dialogs.answer(constants.TITLE_COMPLETE, "ok")


def test_button_raises(qapp):
    def handler():
        raise RuntimeError("made-up error in a button")

    button = QPushButton()
    button.clicked.connect(handler)
    button.click()


def test_threads_raise(qapp):
    class RaisingThread(QThread):
        def run(self):
            raise RuntimeError("made-up error in a QThread")

    def raise_in_plain_thread():
        raise RuntimeError("made-up error in a plain thread")

    qt_thread, plain_thread = RaisingThread(), threading.Thread(target=raise_in_plain_thread)
    qt_thread.start()
    plain_thread.start()
    assert qt_thread.wait(constants.WAIT_SECONDS * 1000)
    plain_thread.join(constants.WAIT_SECONDS)


def test_leaves_a_window_that_raises_when_it_goes(qapp):
    window = QWidget()
    window.destroyed.connect(lambda: {}["a part that has gone before it"])
    window.deleteLater()
    KEPT.append(window)


def test_meets_what_was_left_behind():
    pass


def test_result_comes_late(qapp, monkeypatch, dialogs, gate):
    from core.email_builder import Email
    from ui import tab_send

    monkeypatch.setattr(tab_send, "show_info", lambda _parent, title, _text: LATE_BOXES.append(title))
    gate.use(SmallOutlook())
    tab = tab_send.TabSend()
    KEPT.append(tab)
    tab.outlook_sender.initialize()
    tab._populate_accounts()
    tab.set_emails([Email(to=["asha@example.com"], subject="Reminder")])
    dialogs.answer(constants.TITLE_SEND_TEST_EMAIL, "yes")
    tab.test_btn.click()
    assert tab._test_worker.wait(constants.WAIT_SECONDS * 1000)
    assert LATE_BOXES == []


def test_late_result_has_met_the_stand_in(qapp, dialogs):
    qapp.processEvents()
    assert dialogs.shown == []
    assert LATE_BOXES == [constants.TITLE_TEST_SENT]


def test_two_functions_for_the_end(qapp):
    at_end_of_test(note_and_open_a_box)
    at_end_of_test(lambda: NOTES.append("the newer"))


def test_function_for_the_end_raises():
    at_end_of_test(raise_at_the_end)


def test_function_for_the_end_raises_and_so_does_the_body(dialogs):
    dialogs.answer(constants.TITLE_COMPLETE, "ok")
    at_end_of_test(note_and_raise)
    assert False, "the failure of the body itself"


def test_notes_of_the_functions():
    assert NOTES == ["the newer", "the older", "the one of the third test"]


def test_patches_are_undone(monkeypatch):
    monkeypatch.undo()
    answer = QMessageBox.question(None, "Undone?", "Is there still a guard?", QMessageBox.Yes | QMessageBox.No)
    print("answer after the undo:", "No" if answer == QMessageBox.No else "Yes")


def test_attempt_before_the_body_fails():
    ask_for_outlook()
    assert False, "the failure of the body itself"


def test_attempt_before_the_body_fails_without_a_trace():
    ask_for_outlook()
    pytest.fail("the failure of the body itself", pytrace=False)


@pytest.mark.xfail(reason="a known fault")
def test_attempt_before_the_body_fails_as_expected():
    ask_for_outlook()
    assert False, "the failure of the body itself"


def test_attempt_before_the_body_gives_up():
    ask_for_outlook()
    pytest.xfail("the failure of the body itself")


def test_attempt_before_the_body_skips():
    ask_for_outlook()
    pytest.skip("the skip of the body itself")


def test_attempt_before_the_body_skips_as_unittest_does():
    ask_for_outlook()
    raise unittest.SkipTest("the skip of the body itself")


def test_skip_after_something_was_left_for_the_end(dialogs):
    dialogs.answer(constants.TITLE_COMPLETE, "ok")
    at_end_of_test(raise_at_the_end)
    pytest.skip("the skip of the body itself")


def test_harmless():
    pass
'''
)
MISBEHAVING_NAMES = re.findall(r"^def (test_\w+)", MISBEHAVING, re.MULTILINE)
INNOCENT_NAMES = {
    "test_config_is_taken_out",
    "test_config_is_fenced_when_it_comes_back",
    "test_packages_are_taken_out",
    "test_app_is_fenced_again",
    "test_leaves_a_window_that_raises_when_it_goes",
    "test_result_comes_late",
    "test_late_result_has_met_the_stand_in",
    "test_notes_of_the_functions",
    "test_harmless",
}

# Leaves a file beside itself as soon as pytest has loaded it
LEAVES_A_TRACE_WHEN_LOADED = '''
from pathlib import Path

Path(__file__).with_suffix(".loaded").write_text("loaded")


def test_inner():
    pass
'''

# A program that has made a Qt application of its own before it starts pytest, as a tool for programmers may do
HAS_AN_APPLICATION_ALREADY = '''
import sys

import pytest
from PyQt5.QtWidgets import QApplication

application = QApplication(sys.argv[:1])
sys.exit(pytest.main([]))
'''

STUCK_IN_ITS_BODY = f'''
import time


def test_quick():
    pass


def test_stuck():
    time.sleep({STUCK_SLEEP_SECONDS})
'''

STUCK_AFTER_A_FAILURE = f'''
import time

import pytest


@pytest.fixture
def slow_to_end():
    yield
    time.sleep({STUCK_SLEEP_SECONDS})


def test_stuck(slow_to_end):
    # Without a trace, because on a busy PC pytest needs up to two seconds to put one together. The limit goes on
    # meanwhile, and would end the run before the fixture has begun to end
    pytest.fail("the end of the fixture comes after this", pytrace=False)
'''

STUCK_AFTER_A_STOP = f'''
import time

import pytest


@pytest.fixture
def slow_to_end():
    yield
    time.sleep({STUCK_SLEEP_SECONDS})


def test_stuck(slow_to_end):
    pytest.exit("this goes the same way as a Ctrl+C")
'''

STUCK_WHILE_LOADED = f'''
import time

time.sleep({STUCK_SLEEP_SECONDS})
'''

STUCK_AFTER_THE_LAST_TEST = f'''
import threading
import time


def wait_for_nothing():
    time.sleep({STUCK_SLEEP_SECONDS})


def test_leaves_a_thread():
    threading.Thread(target=wait_for_nothing).start()
'''

# The tests above only wait. These compute, so somebody has Python's lock when their time is over
COMPUTES_FOR_EVER = {
    "in Python": '''
def test_quick(qapp):
    pass


def test_computes(qapp):
    while True:
        pass
''',
    "in C": '''
import collections
import itertools

from support import constants

constants.SECOND_LIMIT_SECONDS = 1  # so much later than the fence's own limit comes that of Python


def test_quick(qapp):
    pass


def test_computes(qapp):
    qapp.clipboard().clear()  # Qt cannot clear up what lies there without the lock: a limit of the fence
    collections.deque(itertools.repeat(0), maxlen=0)  # written in C, and never gives the lock back
''',
    "while it prints": '''
import sys

from PyQt5.QtCore import QMimeData


def test_quick(qapp):
    pass


def test_computes(qapp):
    copied = QMimeData()
    copied.destroyed.connect(lambda: None)  # with this Qt has something to say when it clears up
    qapp.clipboard().setMimeData(copied)
    qapp.processEvents()
    while True:
        print(file=sys.stderr)  # an empty line. Whoever else prints waits until this one is through
''',
}

# In each of these files test_deadly ends the whole program, so the last test never runs. In the last one nothing dies
# before Python itself comes to its end
DEADLY = {
    "sys.exit in a button": '''
import sys

from PyQt5.QtWidgets import QPushButton


def test_deadly(qapp):
    button = QPushButton()
    button.clicked.connect(lambda: sys.exit(0))
    button.click()


def test_never_runs():
    pass
''',
    "worker thrown away": '''
from PyQt5.QtCore import QThread, qInstallMessageHandler


def test_listens_to_qt_itself():
    qInstallMessageHandler(None)  # and leaves nobody in its place


def test_deadly(qapp):
    # Not a class of its own: while the run() of such a class works, Python itself keeps the thread
    worker = QThread()
    worker.start()
    del worker


def test_never_runs():
    pass
''',
    "second application": '''
import main
from support import constants


def test_deadly(monkeypatch, dialogs):  # does not ask for `qapp`: the application of the run is there all the same
    monkeypatch.setattr(main, "_check_dependencies", lambda: False)
    dialogs.answer(constants.TITLE_MISSING_DEPENDENCIES, "ok")
    assert main.main() == 1


def test_never_runs():
    pass
''',
    "window kept to the end": '''
from PyQt5.QtWidgets import QWidget

KEPT = []  # what stands here goes only when Python ends


def test_leaves_it_behind(qapp):
    KEPT.append(QWidget())
    KEPT[0].destroyed.connect(lambda: {}["a part that has gone before it"])
''',
}

# Three of these files make something while they are loaded that belongs into a test; the others are harmless
FILES_THAT_MAKE_SOMETHING = {
    "test_a_harmless.py": "def test_harmless():\n    pass\n",
    "test_b_application.py": '''
from PyQt5.QtWidgets import QApplication

application = QApplication([])


def test_inner():
    pass
''',
    "test_c_window.py": '''
from PyQt5.QtWidgets import QWidget

WINDOW = QWidget()


def test_inner():
    pass
''',
    "test_d_harmless.py": "def test_harmless_too():\n    pass\n",
    "test_e_misspelt.py": '''
from PyQt5.QtWidgets import QApplication

application = QApplication([])
a_misspelt_name
''',
}

# In the place of T7: looks at what is in place, and prints it; and leaves a box open. Nothing here calls Outlook.
LOOKS_AROUND_IN_THE_PLACE_OF_T7 = '''
import faulthandler
import json
import subprocess
import sys
import types
from pathlib import Path

from support import constants, fence

TIME_LIMITS = []  # what pytest, or anybody else, has asked of the time limit so far; None takes it off


def look_alikes():
    """How many of the three look-alikes are in place: modules of these names that come from no file."""
    in_place = [sys.modules[name] for name in constants.OUTLOOK_MODULES if name in sys.modules]
    return sum(getattr(module, "__file__", None) is None for module in in_place)


def who_has_pythoncom():
    """Who would hand it out to somebody who loads it anew: the look-alike's finder, or a folder. Only looks."""
    found = (finder.find_spec("pythoncom", None) for finder in sys.meta_path)
    place = next(spec for spec in found if spec is not None).origin
    return "the fence" if place is None else Path(place).parent.name


def note_time_limit(genuine):
    def noting(*seconds, **options):
        TIME_LIMITS.append((*seconds, options["exit"]) if seconds else None)
        return genuine(*seconds, **options)

    return noting


faulthandler.dump_traceback_later = note_time_limit(faulthandler.dump_traceback_later)
faulthandler.cancel_dump_traceback_later = note_time_limit(faulthandler.cancel_dump_traceback_later)
print("LOOK", json.dumps({"while loaded": {"look-alikes": look_alikes()}}))


def look(where, data_folder, dialogs, programs, new_outlook_calls):
    import config
    import core.outlook_sender
    import ui.tab_send
    from PyQt5.QtGui import QGuiApplication
    from PyQt5.QtWidgets import QMessageBox

    seen = {"look-alikes": look_alikes(), "time limit": TIME_LIMITS[-1], "platform": QGuiApplication.platformName()}
    places = [Path(getattr(config, name)) for name in constants.DATA_NAMES]
    seen["data names"] = sum(place.is_relative_to(data_folder) for place in places)
    QMessageBox.question(None, where, "Is the guard there?")
    seen["guarded boxes"] = [box.title for box in dialogs.take_unanswered()]
    core.outlook_sender.detect_new_outlook()
    ui.tab_send.detect_new_outlook()
    seen["new outlook"] = list(new_outlook_calls)
    new_outlook_calls.clear()
    seen["parts of pywin32"] = [name for name in sys.modules if name.startswith("win32com.client.")]
    seen["pythoncom anew from"] = who_has_pythoncom()
    try:
        subprocess.run([sys.executable, "-c", "print(1)"])
    except OSError:
        seen["refused programs"] = len(programs)
    programs.clear()
    print("LOOK", json.dumps({where: seen}))


def test_looks_around(qapp, data_folder, dialogs, programs, new_outlook_calls):
    look("in the check", data_folder, dialogs, programs, new_outlook_calls)
    try:
        with fence.real_outlook():
            look("inside", data_folder, dialogs, programs, new_outlook_calls)
            # As the app loads more of the PC's own pywin32 there; left behind, it would be a way to Outlook
            sys.modules["win32com.client.gencache"] = types.ModuleType("win32com.client.gencache")
            raise ValueError("made-up error inside real_outlook()")
    except (ValueError, fence.OutlookBlockedError) as error:
        print("LOOK", json.dumps({"the error": {"name": type(error).__name__}}))
    look("afterwards", data_folder, dialogs, programs, new_outlook_calls)


def test_leaves_a_box_open():
    from PyQt5.QtWidgets import QMessageBox

    QMessageBox.question(None, "Also with the switch on?", "Nobody answers this one")
'''

RIGHTLY_MARKED = '''
import pytest

pins_today = pytest.mark.pins_today


@pins_today(gap="G5", closes_in="1.2")
def test_closes_in_1_2():
    pass


@pins_today(gap="G12", closes_in="1.1", note="question 2")
def test_hangs_on_a_question():
    pass


@pins_today(gap="G9", closes_in="1.1")
@pins_today(gap="G26", closes_in="Change 3")
def test_two_gaps():
    pass


def test_no_gap():
    pass
'''

WRONGLY_MARKED = '''
import pytest

pins_today = pytest.mark.pins_today


@pins_today(gap="G5")
def test_does_not_say_what_closes_it():
    pass


@pins_today(closes_in="1.1")
def test_does_not_say_which_gap():
    pass


@pins_today(gap="G40", closes_in="1.1 (question 2)")
def test_question_in_the_wrong_place():
    pass


@pins_today(gap="G40", closes_in="1.1", question="2")
def test_name_nobody_knows():
    pass


@pins_today(gap="G4, G12", closes_in="1.1")
def test_two_gaps_in_one_marker():
    pass


@pins_today("question 2", gap="G2", closes_in="1.1")
def test_value_without_a_name():
    pass


@pins_today(gap="G2", closes_in=1.1)
def test_quotes_forgotten():
    pass


@pins_today(gap="G2", closes_in="1.1", note=2)
def test_note_that_is_a_number():
    pass


@pins_today(gap="G5", closes_in="soon")
@pins_today(gap="G2", closes_in="1.1")
def test_wrong_one_above_a_right_one():
    pass


@pins_today(gap="G2", closes_in="not decided")
def test_rightly_marked():
    pass
'''

SET_UP_FAILS_AND_LATE_BOX = '''
import threading
import time

import pytest
from PyQt5.QtCore import QThread, QTimer, pyqtSignal
from PyQt5.QtWidgets import QMessageBox, QWidget

from support import constants
from support.fence import at_end_of_test

NOTES = []
WORKERS = []

QMessageBox.question(None, "While it is loaded?", "Nobody is there")


@pytest.mark.skip(reason="so nobody looks before it")
def test_skipped_by_a_marker():
    pass


@pytest.fixture
def fails_after_it_has_handed_something_in():
    at_end_of_test(lambda: NOTES.append("done"))
    raise RuntimeError("made-up error in the set-up")


@pytest.fixture
def opens_a_box_when_it_ends():
    yield
    QMessageBox.question(None, "Too late?", "Opened after the body")


def test_set_up_fails(fails_after_it_has_handed_something_in):
    pass


def test_was_done_all_the_same():
    assert NOTES == ["done"]


def test_late_box(opens_a_box_when_it_ends):
    pass


def open_a_box_and_raise():
    QMessageBox.question(None, "Gone with its patch?", "Nobody is there")
    raise KeyError("a part that has gone before it")


def test_window_goes_with_a_patch(qapp, monkeypatch):
    window = QWidget()
    window.destroyed.connect(open_a_box_and_raise)
    monkeypatch.setattr(constants, "MADE_UP", lambda: window, raising=False)  # nothing else holds it


class Worker(QThread):
    """At work until somebody lets it go, and then a while longer; its end may open a box."""

    is_wanted = pyqtSignal(str)
    has_ended = pyqtSignal()

    def __init__(self, box=None):
        super().__init__()
        WORKERS.append(self)
        self.is_let_go = threading.Event()
        if box:
            self.has_ended.connect(lambda: QMessageBox.question(None, box, "Opened when the worker has ended"))
        self.is_wanted.connect(self.start)  # a signal hands on a word that start() does not know
        self.is_wanted.emit("now")

    def run(self):
        self.is_let_go.wait(constants.HOLD_SECONDS)
        time.sleep(0.1)
        self.has_ended.emit()


@pytest.fixture
def worker_that_is_let_go(qapp):
    worker = Worker("Who waited?")
    yield
    worker.is_let_go.set()


def test_does_not_wait_for_its_worker(worker_that_is_let_go):
    pass


@pytest.fixture
def leaves_two_workers_and_fails(qapp):
    older, newer = Worker("Who waited for the older?"), Worker("Who waited for the newer?")
    newer.has_ended.connect(older.is_let_go.set)
    newer.is_let_go.set()
    raise RuntimeError("made-up error in the set-up")


def test_set_up_leaves_two_workers_and_fails(leaves_two_workers_and_fails):
    pass


def test_end_of_a_worker_starts_the_next(qapp):
    first = Worker()
    first.has_ended.connect(lambda: Worker("Who waited for the next?").is_let_go.set())
    first.is_let_go.set()


def test_announced_box_comes_with_its_worker(qapp, dialogs):
    dialogs.answer("Not yet?", "yes")
    Worker("Not yet?").is_let_go.set()


def test_window_starts_its_worker_after_the_body(qapp, dialogs):
    dialogs.answer("Later still?", "yes")
    QTimer.singleShot(0, lambda: Worker("Later still?").is_let_go.set())  # as the app connects when it has started


def test_announced_box_never_comes_beside_a_worker(qapp, dialogs):
    dialogs.answer("Never?", "yes")
    Worker().is_let_go.set()


def test_worker_asks_for_the_pretend_outlook(qapp, outlook):
    from core.outlook_sender import OutlookSender

    worker = Worker()
    worker.has_ended.connect(lambda: OutlookSender().initialize())
    worker.is_let_go.set()


def test_says_itself_what_is_running(qapp, monkeypatch):
    Worker().is_let_go.set()
    monkeypatch.setattr(QThread, "isRunning", lambda _worker: True)
    assert WORKERS[-1].wait(constants.WAIT_SECONDS * 1000)


@pytest.fixture
def without_a_moment(monkeypatch):
    monkeypatch.setattr(constants, "MOMENT_SECONDS", 0)  # no worker may need longer than its test, not even a little


def let_go_by_the_window(worker):
    QTimer.singleShot(200, worker.is_let_go.set)  # so only while the window works, when the fence waits already


def test_worker_works_on(qapp, without_a_moment):
    let_go_by_the_window(Worker())


def test_worker_works_on_after_a_failure(qapp, without_a_moment):
    let_go_by_the_window(Worker("Who waited after the failure?"))
    assert False, "the failure of the body itself"


def test_leaves_a_worker_at_work(qapp, without_a_moment, monkeypatch):
    monkeypatch.setattr(constants, "WAIT_SECONDS", 0.2)  # so long the fence waits for it
    Worker()


def test_beside_that_worker(monkeypatch):
    monkeypatch.setattr(time, "monotonic", iter([]).__next__)  # a clock of its own, with no time left to give


def test_lets_that_worker_go():
    WORKERS[-1].is_let_go.set()
    assert WORKERS[-1].wait(constants.WAIT_SECONDS * 1000)
'''

# The person stops this run in its second test, while a worker of that test is at work. The worker needs less time than
# the fence would give it, and far more than the run needs to end
STOPPED = '''
import time
from pathlib import Path

import pytest
from PyQt5.QtCore import QThread
from PyQt5.QtWidgets import QMessageBox

from support.fence import at_end_of_test
from utils import get_logger

WORKERS = []


def leave_a_trace(name):
    Path(__file__).with_suffix(f".{name}").write_text(name)
    get_logger().info(name)  # as a window says something when it ends


class Worker(QThread):
    def run(self):
        time.sleep(4)
        leave_a_trace("waited_for")


def test_red_before():
    assert False, "what is told of the test before"


def test_stopped(qapp):
    get_logger().info("the log is open")
    at_end_of_test(lambda: leave_a_trace("ended"))
    WORKERS.append(Worker())
    WORKERS[0].start()
    QMessageBox.question(None, "Left open?", "A finding of the fence")
    pytest.exit("this goes the same way as a Ctrl+C")


def test_never_runs():
    pass
'''

# All three tests are harmless; the fixture they share is not: it does the same three things wrong before the first and
# after the last of them. It lies in the last file of its run, so that it ends after the last test of all. The one in
# the middle has a fixture of its own that does them too, before the test is given the records
FIXTURE_OF_A_WHOLE_FILE = '''
import contextlib
import subprocess

import pytest
from PyQt5.QtWidgets import QMessageBox


def do_three_things_wrong(title):
    from core.outlook_sender import OutlookSender

    OutlookSender().initialize()
    with contextlib.suppress(OSError):
        subprocess.run(["C:/made-up/none.exe"])
    QMessageBox.question(None, title, "Nobody is there")


@pytest.fixture(scope="module")
def of_the_whole_file():
    do_three_things_wrong("In the set-up of the file?")
    yield
    do_three_things_wrong("At the end of the file?")


def test_first_of_the_file(of_the_whole_file):
    pass


@pytest.fixture
def of_one_test():
    do_three_things_wrong("In the set-up of one test?")


def test_in_the_middle(of_the_whole_file, of_one_test, gate, programs, dialogs):
    pass


def test_last_of_the_file(of_the_whole_file):
    pass
'''

# In the place of the practice window (part E): its application, then the call of the fence, and what is in place then
PRACTICE_START = '''
import json
import os
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, os.path.join(os.getcwd(), "tests"))
os.environ["QT_QPA_PLATFORM"] = "offscreen"
from PyQt5.QtWidgets import QApplication, QMessageBox

from support import constants, fence

application = QApplication([])  # as in main.py, before the app is loaded: the call below loads it
boxes_before = QMessageBox.__dict__["question"]
folder = Path(sys.argv[1])
try:
    gate = fence.apply_practice_fence(folder)
except fence.RealDataFolderError as refusal:
    print(refusal)
    sys.exit(constants.EXIT_REFUSED)
created = folder.exists()

import config
import ui.tab_send
from core.outlook_sender import OutlookSender

seen = {
    "created": created,
    "data names": {name: str(getattr(config, name)) for name in constants.DATA_NAMES},
    "connection": OutlookSender().initialize(),
    "breaches": gate.take_breaches(),
    "new outlook": [ui.tab_send.detect_new_outlook(), fence._new_outlook_calls],
    "log": (folder / "logs" / "app.log").exists(),
    "boxes left alone": QMessageBox.__dict__["question"] is boxes_before,
    "a program starts": subprocess.run([sys.executable, "-B", "-c", ""]).returncode == 0,
}
print(json.dumps(seen))
'''

# Where does this program find a module of pywin32? It loads the module only when that is not the PC's own: so a
# check that finds the second lock gone is red, and nothing of the real pywin32 has been loaded
LOOKS_BEFORE_IT_LOADS = '''
import importlib.util
import sys

folder, module = sys.argv[1:]
found = importlib.util.find_spec(module.partition(".")[0]).origin
print("found:", found, flush=True)
if found.startswith(folder):
    importlib.import_module(module)
'''


def lines_of(run):
    """What a run has printed, without the empty lines."""
    return [line for line in run.output.splitlines() if line.strip()]


def last_line_of(run):
    """The line in which pytest counts, without its ornaments."""
    return lines_of(run)[-1].strip("= ")


# =============================================================================
# F1: NO RUN BESIDE A REAL DATA FOLDER
# =============================================================================
def test_run_refuses_to_start_beside_a_data_folder(tmp_path):
    """F1, F13: the run ends at once, with one plain line and without a look at the folder; T7's own too."""
    copy = SmallCopy.make(tmp_path, {constants.T7_FILE_NAME: LEAVES_A_TRACE_WHEN_LOADED}, with_data_folder=True)
    data_folder = copy.folder / constants.SHIPPED_DATA_FOLDER_NAME
    before = fingerprint(data_folder)
    assert len(before) == 1
    refusal = constants.DATA_FOLDER_REFUSAL.format(folder=data_folder)
    assert str(data_folder) in refusal
    assert constants.SECOND_WORKING_COPY in refusal

    for switches in ({}, {constants.T7_SWITCH: constants.T7_SWITCHED_ON}):
        run = copy.run(f"tests/{constants.T7_FILE_NAME}", switches=switches)

        assert run.exit_code == constants.EXIT_REFUSED
        assert run.new_files == [], "a test file was loaded, or something was written"
        assert run.outcomes == {}
        assert lines_of(run) == [f"ERROR: {refusal}"]
        assert fingerprint(data_folder) == before
        assert list(copy.temp_folder.iterdir()) == []


def test_run_outside_the_folder_tests_is_refused(tmp_path):
    """The file conftest.py at the top: a quick try beside the code never runs, because it would have no fence."""
    copy = SmallCopy.make(tmp_path, {"test_inner.py": LEAVES_A_TRACE_WHEN_LOADED})
    quick_try = copy.folder / "test_try.py"
    quick_try.write_text(LEAVES_A_TRACE_WHEN_LOADED, encoding="utf-8")

    for asked_for, outside in (
        (["test_try.py"], quick_try),
        (["tests/../test_try.py"], quick_try),
        (["tests/test_inner.py", "test_try.py::test_inner"], quick_try),
        (["."], copy.folder),
    ):
        run = copy.run(*asked_for)

        assert run.exit_code == constants.EXIT_REFUSED
        assert run.new_files == [], "a test file was loaded"
        [line] = lines_of(run)
        assert line.startswith(f"ERROR: Not started: {outside} does not lie in {copy.folder / 'tests'}.")


# =============================================================================
# F2, F3, F12, F15: WHAT A RUN WRITES, AND WHERE
# =============================================================================
def test_run_leaves_nothing_in_its_folder(tmp_path):
    """F2, F12, F15: a run with the real window, a saved session and one email leaves no trace."""
    copy = SmallCopy.make(tmp_path, {"test_inner.py": WINDOW_SESSION_AND_ONE_EMAIL})
    before = fingerprint(copy.folder)

    # Never `windows` here: were the fence broken, that would open real windows
    run = copy.run(switches={"QT_QPA_PLATFORM": "minimal"})

    inner_test = run.outcomes["test_window_session_and_one_email"]
    assert inner_test.word == "passed", inner_test.message
    assert run.exit_code == constants.EXIT_GREEN
    after = {
        path: content
        for path, content in fingerprint(copy.folder).items()
        if constants.COMPILED_FOLDER_NAME not in path
    }
    assert set(after) - set(before) == set()
    assert after == before
    # An empty folder leaves no trace in a fingerprint
    assert not (copy.folder / constants.SHIPPED_DATA_FOLDER_NAME).exists()
    assert not (copy.folder / ".pytest_cache").exists()
    # Nor does the folder of the run stay behind on the PC
    assert list(copy.temp_folder.glob("aet_*")) == []
    # Each run has a report of its own: one that never starts does not tell what became of the run before it
    assert copy.run("--rootdir=not/there").outcomes == {}


def test_run_that_would_not_be_drawn_off_screen_is_refused(tmp_path):
    """F15: an application that is there already would show the tests' windows and wipe the person's own clipboard."""
    copy = SmallCopy.make(tmp_path, {"test_inner.py": LEAVES_A_TRACE_WHEN_LOADED})

    # Never `windows` here: were the fence broken, that would open real windows
    run = copy.run_program("-c", HAS_AN_APPLICATION_ALREADY, switches={"QT_QPA_PLATFORM": "minimal"})

    assert run.new_files == [], "a test file was loaded"
    assert run.exit_code == constants.EXIT_REFUSED
    assert lines_of(run) == [f"ERROR: {constants.ON_SCREEN_REFUSAL.format(platform='minimal')}"]


def those_outside(folder, places):
    """The places, by their names, that do not lie in this folder."""
    return {name: str(place) for name, place in places.items() if not Path(place).is_relative_to(folder)}


def test_every_saved_file_lies_in_the_tests_own_folder(
    qapp, tmp_path, data_folder, run_folder, wait_until, dialogs, gate
):
    """F2, F3: all seven names, every path the app copies and every file it saves lie in the test's folder."""
    import config
    from utils.file_utils import save_preference

    # Every path in config.py but the place of the code: a later eighth name must not be forgotten
    places = {name: value for name, value in vars(config).items() if isinstance(value, Path) and name != "APP_DIR"}
    assert set(places) == set(constants.DATA_NAMES)
    assert config.USER_DATA_DIR == data_folder
    assert those_outside(data_folder, places) == {}

    window = build_window()
    outlook = send_one_email(window, write_small_list(tmp_path, clients=1), wait_until, dialogs, gate)
    assert outlook.sent_to == ["asha@example.com"]
    click_menu(window, "&Save Session")
    lists, templates = window.tab_recipients.list_storage, window.tab_compose.template_storage
    assert lists.save_list("Small list", [0])[0]
    assert templates.save_template("Small template", "Reminder", "<p>Please reply.</p>")[0]
    save_preference("last_dir/excel", "C:/made-up")

    log_file = Path(window.logger.handlers[0].baseFilename)
    copied_places = {
        "session": window.session_manager.session_file,
        "progress": window.tab_send.checkpoint_manager.checkpoint_file,
        "templates": templates.templates_dir,
        "saved lists": lists.lists_dir,
        "log": log_file,
    }
    assert those_outside(data_folder, copied_places) == {}
    assert set(fingerprint(data_folder)) == {
        "sessions/current_session.json",
        "recipient_lists/Small list.json",
        "templates/Small template.json",
        "preferences.json",
        "checkpoints/send_checkpoint.json",
        "logs/app.log",
    }

    assert not (Path(config.__file__).parent / constants.SHIPPED_DATA_FOLDER_NAME).exists()
    assert data_folder.is_relative_to(run_folder)
    assert not data_folder.is_relative_to(tmp_path)
    assert not data_folder.is_relative_to(fence.PROJECT_FOLDER)


def test_between_tests_the_names_never_point_beside_the_code(monkeypatch, run_folder):
    """F2: even a test that undoes all of its patches cannot bring the real place back."""
    import config

    monkeypatch.undo()

    places = {name: getattr(config, name) for name in constants.DATA_NAMES}
    assert those_outside(run_folder, places) == {}
    assert those_outside(fence.PROJECT_FOLDER, places).keys() == places.keys()


def test_config_loaded_anew_is_noticed_and_fenced_again(misbehaving):
    """F2, F5: the test that has written beside the code is red itself, and the next one is fenced again."""
    assert constants.SHIPPED_DATA_FOLDER_NAME in failure_of(misbehaving, "test_app_is_loaded_anew")
    for name in ("test_app_is_fenced_again", "test_config_is_fenced_when_it_comes_back"):
        fenced_again = misbehaving.outcomes[name]
        assert fenced_again.word == "passed", fenced_again.message


@pytest.mark.parametrize("turn", ["first", "second"])
def test_each_test_starts_with_an_empty_data_folder(turn, data_folder):
    """F3: nothing of the turn before is there, and the log starts afresh."""
    from data.checkpoint import CheckpointManager
    from data.recipient_lists import RecipientListStorage
    from data.session_manager import SessionManager
    from data.template_storage import TemplateStorage
    from utils import get_logger
    from utils.file_utils import save_preference

    assert data_folder.is_dir()
    assert list(data_folder.iterdir()) == []

    assert SessionManager().save_session({"subject_template": "Reminder"})
    CheckpointManager().start_session([0])
    assert RecipientListStorage().save_list("Small list", [0])[0]
    assert TemplateStorage().save_template("Small template", "Reminder", "")[0]
    save_preference("theme", "dark")
    get_logger().info("the marker line of this turn")

    assert len(fingerprint(data_folder)) == 6
    log = (data_folder / "logs" / "app.log").read_text(encoding="utf-8")
    assert log.count("the marker line of this turn") == 1


# =============================================================================
# F4: OUTLOOK
# =============================================================================
def test_outlook_is_refused_and_noted_without_a_pretend(gate):
    """F4: both ways to connect are refused and noted; CoInitialize alone is allowed."""
    import pythoncom
    from core.outlook_sender import OutlookSender, friendly_send_error

    refusal = constants.OUTLOOK_REFUSAL
    assert OutlookSender().initialize() == (False, f"Failed to connect to Outlook: {refusal}")
    # Neither refusal of the fence holds a word that would change what the app says
    assert friendly_send_error(refusal) == f"Error: {refusal}"
    assert friendly_send_error(constants.REAL_OUTLOOK_REFUSAL) == f"Error: {constants.REAL_OUTLOOK_REFUSAL}"
    both_ways = ["EnsureDispatch(Outlook.Application)", "Dispatch(Outlook.Application)"]
    # Neither handing a pretend in nor taking it out touches the record: a fixture may well do both
    gate.use(SmallOutlook())
    gate.clear()
    assert gate.breaches == both_ways
    assert gate.take_breaches() == both_ways

    pythoncom.CoInitialize()
    assert gate.breaches == []


@pytest.fixture(scope="module")
def misbehaving(tmp_path_factory):
    """The one run of the inner tests that each do one thing wrong."""
    copy = SmallCopy.make(tmp_path_factory.mktemp("misbehaving"), {"test_misbehaving.py": MISBEHAVING})
    return copy.run()


def failure_of(run, name):
    """The report of an inner test that failed, while the inner tests after it still ran."""
    assert name in run.outcomes, f"The run has nothing on {name}:\n{run.output}"
    assert run.outcomes[name].word == "failed"
    after_it = MISBEHAVING_NAMES[MISBEHAVING_NAMES.index(name) + 1 :]
    assert after_it and set(after_it) <= set(run.outcomes)
    return run.outcomes[name].message


def nobody_answered(title, kind="question"):
    """The fence's own words about a box. Its title alone proves nothing: a report shows lines of code as well."""
    return f"Nobody answered this box: {kind} `{title}`"


def shown_about(run, name):
    """What the terminal shows a person about an inner test that failed; pytest's report file can hold more."""
    return run.output.partition(f"_ {name} _")[2].partition("\n__")[0]


def test_swallowed_outlook_attempt_fails_its_test(misbehaving):
    """F4: the app turns the refusal into an ordinary message; the test fails all the same."""
    assert constants.WAY_ENSURE_DISPATCH in failure_of(misbehaving, "test_outlook_attempt_is_swallowed")


def test_look_alikes_come_back_when_they_are_taken_out(misbehaving):
    """
    F4: whoever takes them out of sys.modules gets them again, and never the PC's own pywin32; also straight after a
    test that has tried to load the fence anew, which would have made it forget them.
    """
    assert constants.FENCE_LOADED_AGAIN in failure_of(misbehaving, "test_fence_is_loaded_anew")
    assert constants.WAY_ENSURE_DISPATCH in failure_of(misbehaving, "test_look_alikes_are_taken_out")
    said = f"answer without the look-alikes: Failed to connect to Outlook: {constants.OUTLOOK_REFUSAL}"
    assert said in misbehaving.output


def test_gate_asks_a_pretend_how_it_connects(gate, monkeypatch):
    """8.2: a pretend with connect(how) is asked at every attempt; what it raises goes to the app."""
    from core.outlook_sender import OutlookSender

    asked = []

    def connect(how):
        asked.append(how)
        if how == constants.WAY_ENSURE_DISPATCH:
            raise RuntimeError("made-up refusal of the first way")
        return SmallOutlook()

    gate.use(SimpleNamespace(connect=connect))

    assert OutlookSender().initialize() == (True, "")
    # The app connects twice: once for itself, once to read the mailboxes
    assert asked == [constants.WAY_ENSURE_DISPATCH, constants.WAY_DISPATCH] * 2
    assert gate.breaches == []

    monkeypatch.setitem(sys.modules, "pythoncom", None)
    assert fence.install_outlook_stand_ins() is gate, "a second call must not lose the pretend"
    assert sys.modules["pythoncom"] is not None, "whatever stood under the three names must go"


# =============================================================================
# F6, F7, F8: WHAT A TEST MAY NOT LEAVE UNNOTICED
# =============================================================================
def test_swallowed_program_start_fails_its_test(misbehaving):
    """F6: a program that was refused fails the test, although the test caught the refusal itself."""
    assert "tasklist" in failure_of(misbehaving, "test_program_start_is_swallowed")


def test_unanswered_question_gets_no_and_fails_its_test(misbehaving):
    """F7: File > New Session with nobody there: the answer is No, so the list is still loaded."""
    told = nobody_answered(constants.TITLE_NEW_SESSION_QUESTION)
    assert told in failure_of(misbehaving, "test_question_is_not_answered")
    assert "rows after New Session: 2" in misbehaving.output


def test_unanswered_file_chooser_fails_its_test(misbehaving):
    """F7: Browse... with nobody there: nothing is chosen, so nothing is read."""
    told = nobody_answered(constants.TITLE_SELECT_EXCEL_FILE, "open file")
    assert told in failure_of(misbehaving, "test_file_window_is_not_answered")
    assert "reading begun after Browse: False" in misbehaving.output


def test_box_that_never_came_fails_its_test(misbehaving):
    """P23: otherwise a test whose box has vanished would still pass."""
    report = failure_of(misbehaving, "test_announced_box_never_comes")
    assert f"`{constants.TITLE_COMPLETE}`" in report


def test_error_inside_a_button_fails_only_its_test(misbehaving):
    """F8: without a hook the whole run would die here (spike SP2)."""
    assert "made-up error in a button" in failure_of(misbehaving, "test_button_raises")


def test_error_in_a_worker_thread_fails_only_its_test(misbehaving):
    """F8: Qt's threads and Python's own report their errors in two different places."""
    report = failure_of(misbehaving, "test_threads_raise")
    assert "made-up error in a QThread" in report
    assert "made-up error in a plain thread" in report


def test_error_of_a_window_left_behind_fails_one_test(misbehaving):
    """F8, F10: it is deleted before the next test, and its code may raise then: that test says so, the run goes on."""
    report = failure_of(misbehaving, "test_meets_what_was_left_behind")
    assert f"{constants.BEFORE_THIS_TEST}An error nobody caught: KeyError" in report
    assert misbehaving.outcomes["test_leaves_a_window_that_raises_when_it_goes"].word == "passed"


# =============================================================================
# F9: THE END OF A TEST
# =============================================================================
def test_late_result_meets_the_tests_own_stand_in(misbehaving):
    """F9: a result nobody waited for is handled while the test's own stand-in is still in place."""
    assert misbehaving.outcomes["test_result_comes_late"].word == "passed"
    met = misbehaving.outcomes["test_late_result_has_met_the_stand_in"]
    assert met.word == "passed", met.message


def test_what_is_left_for_the_end_is_done_before_the_look(misbehaving):
    """F9: the newest first, also after a body that failed; an error of it fails the test, but only alone."""
    assert nobody_answered("Left open?") in failure_of(misbehaving, "test_two_functions_for_the_end")
    assert "made-up error at the end" in failure_of(misbehaving, "test_function_for_the_end_raises")

    both_fail = failure_of(misbehaving, "test_function_for_the_end_raises_and_so_does_the_body")
    assert "the failure of the body itself" in both_fail
    assert "what only follows from the failure" not in both_fail
    assert "announced and never came" not in both_fail

    # A skip is no failure: nothing follows from it, so both are told
    skipped = failure_of(misbehaving, "test_skip_after_something_was_left_for_the_end")
    assert "made-up error at the end" in skipped
    assert f"announced and never came: `{constants.TITLE_COMPLETE}`" in skipped

    notes = misbehaving.outcomes["test_notes_of_the_functions"]
    assert notes.word == "passed", notes.message


def test_run_goes_on_after_every_misbehaving_test(misbehaving):
    """F4 to F9: every inner test has one result, and only one."""
    assert list(misbehaving.outcomes) == MISBEHAVING_NAMES
    # `error` would mean that a test was judged a second time, at the end of its fixtures
    assert "error" not in last_line_of(misbehaving)
    misbehaved = len(MISBEHAVING_NAMES) - len(INNOCENT_NAMES)
    # What follows is not looked at: `, 1 warning in 1.28s` when a library of this PC has something to say
    assert last_line_of(misbehaving).startswith(f"{misbehaved} failed, {len(INNOCENT_NAMES)} passed")
    passed = {name for name, outcome in misbehaving.outcomes.items() if outcome.word == "passed"}
    assert passed == INNOCENT_NAMES


# =============================================================================
# F6 AND F5: OTHER PROGRAMS, AND THE LOOK FOR NEW OUTLOOK
# =============================================================================
def test_other_programs_are_refused_and_noted(programs):
    """F6: whichever program it is, Python among them."""
    python = [sys.executable, "-c", "print(1)"]

    with pytest.raises(OSError):
        subprocess.run(["tasklist"])
    with pytest.raises(OSError):
        subprocess.Popen('explorer /select,"C:/x"')
    with pytest.raises(OSError):
        subprocess.run(python)

    assert programs == ["tasklist", 'explorer /select,"C:/x"', subprocess.list2cmdline(python)]
    programs.clear()


def test_new_outlook_check_never_runs_for_real(qapp, gate, programs, new_outlook_calls, dialogs, wait_until):
    """F5: a failed connection makes the app look for New Outlook; the fence answers no, under both names."""
    import core.outlook_sender
    from ui.tab_send import TabSend

    tab = TabSend()
    tab.start_outlook_init()
    wait_until(
        lambda: tab.online_label.text() == "⚠ Outlook not available — click Refresh to retry",
        message="the refused connection",
    )
    assert tab._init_worker.wait(WAIT_MILLISECONDS)

    assert new_outlook_calls == ["ui.tab_send"]
    assert core.outlook_sender.detect_new_outlook() is False
    assert new_outlook_calls == ["ui.tab_send", "core.outlook_sender"]
    assert programs == []
    assert dialogs.shown == []
    assert len(gate.take_breaches()) == 2


# =============================================================================
# F7: THE GUARD OF THE BOXES
# =============================================================================
YES_OR_NO = QMessageBox.Yes | QMessageBox.No
YES_NO_OR_CANCEL = YES_OR_NO | QMessageBox.Cancel


def made_up_dialog():
    """A dialog of the app's own kind, with a title and a line of text."""
    dialog = QDialog()
    dialog.setWindowTitle("A title")
    QLabel("A text", dialog)
    return dialog


def made_up_menu():
    """A pop-up menu with two entries and a line between them."""
    menu = QMenu()
    menu.addAction("Copy Path")
    menu.addSeparator()
    menu.addAction("Remove")
    return menu


# For each way: the call; what comes back; what is noted as kind, title, text and reply
WAYS_TO_OPEN_A_BOX = {
    "information": (
        lambda: QMessageBox.information(None, "A title", "A text"),
        QMessageBox.Ok,
        ("information", "A title", "A text", "ok"),
    ),
    "warning": (
        lambda: QMessageBox.warning(None, "A title", "A text"),
        QMessageBox.Ok,
        ("warning", "A title", "A text", "ok"),
    ),
    "critical": (
        lambda: QMessageBox.critical(None, "A title", "A text"),
        QMessageBox.Ok,
        ("critical", "A title", "A text", "ok"),
    ),
    "question": (
        lambda: QMessageBox.question(None, "A title", "A text", YES_OR_NO),
        QMessageBox.No,
        ("question", "A title", "A text", "no"),
    ),
    "about": (
        lambda: QMessageBox.about(None, "A title", "A text"),
        None,
        ("about", "A title", "A text", "ok"),
    ),
    "getOpenFileName": (
        lambda: QFileDialog.getOpenFileName(None, "A title", "C:/a place", "All Files (*.*)"),
        ("", ""),
        ("open file", "A title", "C:/a place", []),
    ),
    "getOpenFileNames": (
        lambda: QFileDialog.getOpenFileNames(None, "A title", "C:/a place", "All Files (*.*)"),
        ([], ""),
        ("open files", "A title", "C:/a place", []),
    ),
    "getExistingDirectory": (
        lambda: QFileDialog.getExistingDirectory(None, "A title", "C:/a place"),
        "",
        ("folder", "A title", "C:/a place", []),
    ),
    "getSaveFileName": (
        lambda: QFileDialog.getSaveFileName(None, "A title", "C:/a place/name.xlsx", "All Files (*.*)"),
        ("", ""),
        ("save file", "A title", "C:/a place/name.xlsx", []),
    ),
    "getColor": (
        lambda: QColorDialog.getColor(Qt.black, None, "A title").isValid(),
        False,
        ("colour", "A title", "", None),
    ),
    "QDialog.exec_": (lambda: made_up_dialog().exec_(), QDialog.Rejected, ("dialog", "A title", "A text", None)),
    "QDialog.exec": (lambda: made_up_dialog().exec(), QDialog.Rejected, ("dialog", "A title", "A text", None)),
    "QMenu.exec_": (lambda: made_up_menu().exec_(), None, ("menu", "", "Copy Path\nRemove", None)),
    "QMenu.exec": (lambda: made_up_menu().exec(), None, ("menu", "", "Copy Path\nRemove", None)),
}


@pytest.mark.parametrize("way", WAYS_TO_OPEN_A_BOX)
def test_every_way_to_open_a_box_is_guarded(way, qapp, dialogs):
    """F7: nobody answers; the safe answer comes at once and in Qt's own shape, and the box is noted."""
    open_box, safe_answer, noted = WAYS_TO_OPEN_A_BOX[way]

    answer = open_box()

    assert answer == safe_answer
    box = ShownDialog(*noted, was_answered=False)
    dialogs.shown.clear()  # only a copy: no check can empty the record
    assert dialogs.shown == dialogs.unanswered() == [box]
    assert dialogs.titles() == [box.title]
    assert dialogs.take_unanswered() == [box]


def test_answers_go_to_the_box_with_that_title(dialogs):
    """F7: by the title, never by the order; what is used up is gone."""
    # The one title is the beginning of the other: only the whole title counts
    title_a, title_b = constants.TITLE_COMPLETE, constants.TITLE_COMPLETE_WITH_ERRORS
    dialogs.answer(title_a, "yes")
    dialogs.answer(title_a, "no")
    dialogs.answer(title_b, "cancel", times=2)

    titles = (title_b, title_a, title_a, title_a, title_b)
    replies = [QMessageBox.question(None, title, "?", YES_NO_OR_CANCEL) for title in titles]

    # The last A gets the safe answer: nothing was left for it
    yes, no, cancel = QMessageBox.Yes, QMessageBox.No, QMessageBox.Cancel
    assert replies == [cancel, yes, no, cancel, cancel]
    assert [box.was_answered for box in dialogs.shown] == [True, True, True, False, True]
    assert dialogs.unused_answers() == []
    assert dialogs.take_unanswered() == [dialogs.shown[3]]


def test_a_reply_the_box_does_not_offer_is_no_answer(dialogs):
    """F7: a question with Yes and No cannot be answered with OK."""
    dialogs.answer(constants.TITLE_CONFIRM_SEND, "ok")

    reply = QMessageBox.question(None, constants.TITLE_CONFIRM_SEND, "Are you sure?", YES_OR_NO)

    assert reply == QMessageBox.No
    assert dialogs.unused_answers() == []
    assert [box.title for box in dialogs.take_unanswered()] == [constants.TITLE_CONFIRM_SEND]


def test_a_test_that_undoes_its_patches_still_has_a_guard(misbehaving):
    """F7, F9: the guard of the whole run takes over, and its notes count for the test that is running."""
    assert nobody_answered("Undone?") in failure_of(misbehaving, "test_patches_are_undone")
    assert "answer after the undo: No" in misbehaving.output


# =============================================================================
# F10: TEMPORARY FILES AND THE THEME
# =============================================================================
@pytest.mark.parametrize("turn", ["first", "second"])
def test_temporary_files_and_theme_do_not_leak(turn, qapp, data_folder, tmp_path, run_folder):
    """F10, P25: nothing of the turn before is there, and pytest's own folder stays out of the fence's."""
    from utils.theme_manager import ThemeManager, get_theme_manager, set_theme_manager

    assert not tmp_path.is_relative_to(run_folder)
    temp_folder = Path(tempfile.gettempdir())
    assert temp_folder == data_folder.parent / "temp"
    assert list(temp_folder.iterdir()) == []
    assert get_theme_manager() is None
    assert qapp.styleSheet() == ""

    with tempfile.NamedTemporaryFile(delete=False) as left_behind:
        assert Path(left_behind.name).parent == temp_folder
    set_theme_manager(ThemeManager(qapp))
    get_theme_manager().apply_theme("light")
    assert qapp.styleSheet() != ""


# =============================================================================
# F11: A TEST THAT IS STUCK
# =============================================================================
def assert_run_ends_by_itself(folder, inner_test, *options):
    """The run is over with exit code 1, and its list of threads names the inner file. Returns the run."""
    copy = SmallCopy.make(folder, {"test_inner_stuck.py": inner_test})

    run = copy.run("-o", f"faulthandler_timeout={STUCK_LIMIT_SECONDS}", *options, time_limit=STUCK_COPY_SECONDS)

    # None would mean that the copy had to end it
    assert run.exit_code == constants.EXIT_FAILED
    # A line of that list. The name of the file alone proves nothing: the progress lines hold it, and the line that says
    # in which test it happened
    assert re.search(r'File ".*test_inner_stuck\.py", line \d+ in ', run.output.partition("Timeout")[2])
    return run


def test_stuck_test_ends_the_run_with_a_list_of_threads(tmp_path):
    """F11: the run ends by itself and says where it stood."""
    assert_run_ends_by_itself(tmp_path, STUCK_IN_ITS_BODY)


def test_stuck_end_after_a_failure_ends_the_run_too(tmp_path):
    """F11: pytest itself takes the limit off once a test has failed; the fence sets it again."""
    assert_run_ends_by_itself(tmp_path, STUCK_AFTER_A_FAILURE)


def test_run_stuck_after_it_was_stopped_ends_too(tmp_path):
    """F11: when the person stops the run, pytest takes its limit off before the fixtures of that test have ended."""
    assert_run_ends_by_itself(tmp_path, STUCK_AFTER_A_STOP)


def test_run_stuck_while_a_file_is_loaded_ends_too(tmp_path):
    """F11: pytest's own limit covers the running tests alone."""
    assert_run_ends_by_itself(tmp_path, STUCK_WHILE_LOADED)


def test_run_stuck_after_its_last_test_ends_too(tmp_path):
    """F11: Python waits at its end for every plain thread, and nobody ends that wait but the fence."""
    run = assert_run_ends_by_itself(tmp_path, STUCK_AFTER_THE_LAST_TEST)
    assert run.outcomes["test_leaves_a_thread"].word == "passed"


@pytest.mark.parametrize("where", COMPUTES_FOR_EVER)
def test_run_that_computes_for_ever_ends_too(where, tmp_path):
    """F11: an endless loop does not wait. With Python's own limit alone such a run wrote its list, and stood still."""
    # With -s, as somebody may well run it: only then does whoever prints take a lock
    assert_run_ends_by_itself(tmp_path, COMPUTES_FOR_EVER[where], "-s")


def test_no_time_limit_is_left_over_from_an_earlier_test():
    """F11: each test has a limit of its own. One that is never taken off would end the run in a later test."""
    def limits():
        return [thread for thread in threading.enumerate() if isinstance(thread, threading.Timer)]

    ends_at = time.monotonic() + constants.WAIT_SECONDS
    while len(limits()) > 1 and time.monotonic() < ends_at:
        time.sleep(constants.LOOK_AGAIN_SECONDS)  # the thread of the last one may still be ending
    assert len(limits()) <= 1  # that of this test


@pytest.fixture(scope="module")
def deadly_copy(tmp_path_factory):
    """One small copy with a file for each way in which a test can end the whole program."""
    names = {way: f"test_{way.replace(' ', '_').replace('.', '_')}.py" for way in DEADLY}
    return names, SmallCopy.make(tmp_path_factory.mktemp("deadly"), {names[way]: DEADLY[way] for way in DEADLY})


IN_THE_TEST = "tests/{file}::test_deadly"


@pytest.mark.parametrize(
    "way, reason, where",
    [
        pytest.param("sys.exit in a button", "ended by sys.exit()", IN_THE_TEST, id="sys.exit in a button"),
        pytest.param(
            "worker thrown away",
            "QThread: Destroyed while thread is still running",
            IN_THE_TEST,
            id="worker thrown away",
        ),
        pytest.param("second application", "a second Qt application was made", IN_THE_TEST, id="second application"),
        pytest.param("window kept to the end", "KeyError: 'a part that has", "no test", id="window kept to the end"),
    ],
)
def test_run_that_dies_is_red_and_says_where(way, reason, where, deadly_copy):
    """F8, F11: never exit code 0, and never without a word: the reason stands there, and the guilty test."""
    names, copy = deadly_copy

    run = copy.run(f"tests/{names[way]}")

    assert run.exit_code == constants.EXIT_FAILED
    happened_in = constants.RUN_ENDED_WHERE.format(test=where.format(file=names[way]))
    assert happened_in in run.output.partition(reason)[2]


def test_run_that_the_person_stops_still_tells_its_reports(tmp_path):
    """F9: nobody waits then, and no finding stands in the way of the reports; what was handed in is still done."""
    run = SmallCopy.make(tmp_path, {"test_inner.py": STOPPED}).run()

    assert run.exit_code == constants.EXIT_STOPPED
    assert "what is told of the test before" in shown_about(run, "test_red_before")
    assert run.new_files == ["tests/test_inner.ended"]
    # And no trace of an error that is none: by then the app's log has nowhere to write to any more
    assert "Logging error" not in run.output


def test_file_that_makes_an_application_or_a_window_is_named(tmp_path):
    """F8, F11: a second application would end the run in a harmless test; a window would save where no test looks."""
    run = SmallCopy.make(tmp_path, FILES_THAT_MAKE_SOMETHING).run()

    assert run.exit_code not in (constants.EXIT_GREEN, None)
    # Only the guilty files stand there, each as one that could not be loaded
    assert set(run.outcomes) == {"tests.test_b_application", "tests.test_c_window", "tests.test_e_misspelt"}
    for name in ("tests.test_b_application", "tests.test_c_window"):
        assert constants.MADE_WHILE_LOADED in run.outcomes[name].message
    # And the one with an error of its own tells that
    assert "NameError" in run.outcomes["tests.test_e_misspelt"].message


# =============================================================================
# F13: THE SWITCH OF T7
# =============================================================================
def one_by_one(looks):
    """Each thing that was seen, by where and what: a check that is red then names the one that differs."""
    return {f"{where}: {what}": seen for where, look in looks.items() for what, seen in look.items()}


@pytest.mark.parametrize("switch", ["on", "off"])
def test_t7_switch_lifts_only_the_outlook_block(switch, tmp_path):
    """F13: the look-alikes go only inside real_outlook(), and only with the switch on; the rest stays up."""
    inner_tests = {constants.T7_FILE_NAME: LOOKS_AROUND_IN_THE_PLACE_OF_T7, "test_other.py": LEAVES_A_TRACE_WHEN_LOADED}
    copy = SmallCopy.make(tmp_path, inner_tests)

    # As a PC might have it; never `windows`, which would open real windows if the fence were broken
    switches = {"QT_QPA_PLATFORM": "minimal"}
    if switch == "on":
        # T7's file, and once more a check in it: both ways to name it are allowed
        t7_file = f"tests/{constants.T7_FILE_NAME}"
        switches[constants.T7_SWITCH] = constants.T7_SWITCHED_ON
        run = copy.run("-s", t7_file, f"{t7_file}::test_looks_around", switches=switches)
    else:
        # Off is every value but `1`
        run = copy.run("-s", switches=switches | {constants.T7_SWITCH: "0"})

    settings = configparser.ConfigParser()
    settings.read(fence.PROJECT_FOLDER / "pytest.ini", encoding="utf-8")
    in_place = {
        "look-alikes": len(constants.OUTLOOK_MODULES),
        "time limit": [settings.getfloat("pytest", "faulthandler_timeout"), True],
        "platform": "offscreen",
        "data names": len(constants.DATA_NAMES),
        "new outlook": ["core.outlook_sender", "ui.tab_send"],
        "parts of pywin32": [],
        "pythoncom anew from": "the fence",
        "refused programs": 1,
    }
    expected = {
        "while loaded": {"look-alikes": len(constants.OUTLOOK_MODULES)},
        "in the check": in_place | {"guarded boxes": ["in the check"]},
        "afterwards": in_place | {"guarded boxes": ["afterwards"]},
    }
    if switch == "on":
        # There T7 would get the PC's own pywin32; here the blocked file at the top of the copy stands before it
        gone = {"look-alikes": 0, "pythoncom anew from": copy.folder.name}
        expected["inside"] = in_place | {"guarded boxes": ["inside"]} | gone
        expected["the error"] = {"name": "ValueError"}
    else:
        expected["the error"] = {"name": fence.OutlookBlockedError.__name__}

    looks = {}
    for look in re.findall(r"LOOK (\{.*\})", run.output):
        looks.update(json.loads(look))
    assert one_by_one(looks) == one_by_one(expected)
    collected = {"test_looks_around", "test_leaves_a_box_open"} | ({"test_inner"} if switch == "off" else set())
    assert set(run.outcomes) == collected
    assert run.outcomes["test_looks_around"].word == "passed"
    # F9 looks at the records in T7's run too
    assert nobody_answered("Also with the switch on?") in run.outcomes["test_leaves_a_box_open"].message


def test_t7s_switch_counts_only_from_the_start_of_the_run(monkeypatch):
    """F13: a test that sets it in a run without T7 does not open the way: nobody has looked at that run."""
    monkeypatch.setenv(constants.T7_SWITCH, constants.T7_SWITCHED_ON)

    with pytest.raises(fence.OutlookBlockedError):
        fence.real_outlook()  # were it allowed, nothing would happen yet: only `with` opens the way


@pytest.mark.parametrize(
    "asked_for",
    [
        pytest.param(["tests/test_other.py"], id="another file"),
        pytest.param([f"tests/{constants.T7_FILE_NAME}", "tests/test_other.py"], id="T7 and another"),
        pytest.param([], id="no file named"),
    ],
)
def test_with_t7s_switch_on_no_other_file_runs(asked_for, tmp_path):
    """F13: refused before a test file is loaded, because its first line could reach the real Outlook."""
    inner_tests = dict.fromkeys([constants.T7_FILE_NAME, "test_other.py"], LEAVES_A_TRACE_WHEN_LOADED)
    copy = SmallCopy.make(tmp_path, inner_tests)

    run = copy.run(*asked_for, switches={constants.T7_SWITCH: constants.T7_SWITCHED_ON})

    assert run.exit_code == constants.EXIT_REFUSED
    assert run.new_files == [], "a test file was loaded"
    assert run.outcomes == {}
    assert constants.T7_SWITCH in constants.T7_SWITCH_REFUSAL
    assert lines_of(run) == [f"ERROR: {constants.T7_SWITCH_REFUSAL}"]


# =============================================================================
# F2, F3: THE PROOF WITH A DECOY (Section 7)
# =============================================================================
DECOY_FILES = {
    "preferences.json": {"theme": "dark", "window_geometry": "REVDT1k=", "last_dir/excel": "C:/DECOY"},
    "sessions/current_session.json": {"subject_template": "DECOY SUBJECT", "_metadata": {"saved_at": "2026-01-01"}},
    "checkpoints/send_checkpoint.json": {
        "status": "in_progress",
        "total_recipients": 3,
        "planned_indices": [0, 1, 2],
        "completed_indices": [0],
        "failed_indices": [],
    },
    "templates/DECOY TEMPLATE.json": {"name": "DECOY TEMPLATE", "subject": "DECOY SUBJECT", "body": "DECOY LETTER"},
    "recipient_lists/DECOY LIST.json": {"name": "DECOY LIST", "selected_indices": [0], "count": 1},
}


class FolderListener:
    """
    Hears from Python itself (sys.addaudithook) whenever a file or folder below one place is opened, listed
    or made. Such a listener can never be taken away again; it is only told to be quiet.
    """

    EVENTS = ("open", "os.listdir", "os.scandir", "os.mkdir")

    def __init__(self, folder):
        self.folder = os.path.normcase(folder)
        self.heard = []
        self.is_quiet = True

    def __call__(self, event, arguments):
        if self.is_quiet or event not in self.EVENTS or not isinstance(arguments[0], (str, bytes, os.PathLike)):
            return
        path = os.path.normcase(os.path.abspath(os.fsdecode(arguments[0])))
        if path == self.folder or path.startswith(self.folder + os.sep):
            self.heard.append(f"{event}: {path}")


def put_a_decoy_in_the_place_of_the_real_folder(decoy):
    """
    A made-up data folder that the app takes for its own. Everything is put there by assignments of this
    function's own: with the functions of fence.py, a hole in them would move the decoy too, and the proof
    could not fail.
    """
    import config
    from utils import get_logger

    for name, content in DECOY_FILES.items():
        (decoy / name).parent.mkdir(parents=True, exist_ok=True)
        (decoy / name).write_text(json.dumps(content), encoding="utf-8")

    config.USER_DATA_DIR = decoy
    config.TEMPLATES_DIR = decoy / "templates"
    config.SESSIONS_DIR = decoy / "sessions"
    config.LOGS_DIR = decoy / "logs"
    config.RECIPIENT_LISTS_DIR = decoy / "recipient_lists"
    config.CHECKPOINTS_DIR = decoy / "checkpoints"
    config.PREFERENCES_FILE = decoy / "preferences.json"
    get_logger().info("DECOY LINE")  # opens the app's log in the decoy
    assert (decoy / "logs" / "app.log").exists()


def build_window_with_a_theme(qapp):
    """The main window as main.py builds it: a theme manager is there, and the window reads its choice."""
    from utils.theme_manager import ThemeManager, set_theme_manager

    set_theme_manager(ThemeManager(qapp))
    return build_window()


def use_every_way_of_saving_and_reading(window):
    """Everything the app saves is saved, read, listed and removed, through the window's own objects."""
    from utils.file_utils import load_preference, save_preference
    from utils.theme_manager import get_theme_manager

    sessions = window.session_manager
    click_menu(window, "&Save Session")
    sessions.load_session()
    sessions.get_session_info()
    sessions.clear_session()
    window.auto_save_manager._do_save()

    progress = window.tab_send.checkpoint_manager
    progress.start_session([0, 1])
    progress.record_success(0, "asha@example.com")
    progress.suspend_session()
    progress.resume_session()
    progress.record_failure(1, "bharat@example.com", "made-up refusal")
    progress.complete_session()
    progress.has_incomplete_session()

    lists = window.tab_recipients.list_storage
    lists.save_list("Small list", [0])
    lists.load_list("Small list")
    window.tab_recipients._refresh_lists()
    lists.delete_list("Small list")

    templates = window.tab_compose.template_storage
    templates.save_template("Small template", "Reminder", "<p>Please reply.</p>")
    templates.load_template("Small template")
    window.tab_compose._refresh_template_list()
    templates.delete_template("Small template")

    save_preference("last_dir/excel", "C:/made-up")
    load_preference("last_dir/excel")
    get_theme_manager().save_preference("light")
    get_theme_manager().load_preference()

    assert window.close()  # saves the session and the size of the window


def test_decoy_data_folder_stays_untouched(qapp, tmp_path, data_folder, dialogs):
    """F2, F3 (weak-test note T1): with the fence, nothing of the folder the app had before is touched."""
    from utils.file_utils import load_preference

    decoy = tmp_path / "decoy"
    put_a_decoy_in_the_place_of_the_real_folder(decoy)
    before = fingerprint(decoy)
    listener = FolderListener(decoy)
    sys.addaudithook(listener)
    listener.is_quiet = False
    try:
        # First of all: does it hear anything? A listener that is deaf would prove nothing
        (decoy / "preferences.json").read_bytes()
        assert len(listener.heard) == 1
        listener.heard.clear()

        fence.reset_app_logger()
        fence.point_data_folder_at(data_folder)

        window = build_window_with_a_theme(qapp)
        templates, lists = window.tab_compose.template_combo, window.tab_recipients.lists_combo
        assert [templates.itemText(place) for place in range(templates.count())] == ["-- New Template --"]
        assert [lists.itemText(place) for place in range(lists.count())] == ["-- Select Saved List --"]
        assert not window.theme_dark_action.isChecked()
        assert load_preference("window_geometry") is None
        assert not window.tab_send.checkpoint_manager.has_incomplete_session()
        window._check_restore_session()
        assert dialogs.shown == [], "a saved session was found"

        use_every_way_of_saving_and_reading(window)
    finally:
        listener.is_quiet = True

    assert listener.heard == []
    assert fingerprint(decoy) == before


def test_fence_with_a_hole_is_caught(qapp, tmp_path, data_folder):
    """F2: the same proof with only one of the seven names moved. A proof that cannot fail proves nothing."""
    import config

    decoy = tmp_path / "decoy"
    put_a_decoy_in_the_place_of_the_real_folder(decoy)
    before = fingerprint(decoy)

    def changed_files():
        now = fingerprint(decoy)
        return {name for name in before.keys() | now.keys() if before.get(name) != now.get(name)}

    fence.reset_app_logger()
    config.USER_DATA_DIR = data_folder  # the hole: the other six still point into the decoy

    window = build_window_with_a_theme(qapp)
    assert "logs/app.log" in changed_files()

    use_every_way_of_saving_and_reading(window)
    assert changed_files() >= {
        "logs/app.log",
        "checkpoints/send_checkpoint.json",
        "sessions/current_session.json",
        "preferences.json",
    }


# =============================================================================
# P13, P22, P34: THE LIST OF THE MARKED CHECKS
# =============================================================================
def test_list_of_marked_checks_says_what_closes_them(tmp_path):
    """P34: one line for each marker, sorted by what closes the fault; a wrong marker ends the run."""
    copy = SmallCopy.make(tmp_path / "right", {"test_marked.py": RIGHTLY_MARKED})

    listed = copy.run("-m", constants.MARKER_PINS_TODAY, "--collect-only")
    assert [line for line in lines_of(listed) if line.startswith("closes in ")] == [
        "closes in 1.1 | G9 | tests/test_marked.py::test_two_gaps",
        "closes in 1.1 | G12 | tests/test_marked.py::test_hangs_on_a_question | question 2",
        "closes in 1.2 | G5 | tests/test_marked.py::test_closes_in_1_2",
        "closes in Change 3 | G26 | tests/test_marked.py::test_two_gaps",
    ]

    of_one_sub_phase = copy.run("--collect-only", "-q", "-m", f"{constants.MARKER_PINS_TODAY}(closes_in='1.1')")
    assert [line for line in lines_of(of_one_sub_phase) if line.startswith("tests/")] == [
        "tests/test_marked.py::test_hangs_on_a_question",
        "tests/test_marked.py::test_two_gaps",
    ]

    # Even a run, or a list, that asks for the rightly marked one alone hears of the wrong ones
    copy = SmallCopy.make(tmp_path / "wrong", {"test_marked.py": WRONGLY_MARKED})
    for options in ([], ["--collect-only"]):
        wrong = copy.run(*options, "-m", f"{constants.MARKER_PINS_TODAY}(closes_in='not decided')")

        assert wrong.exit_code == constants.EXIT_REFUSED
        assert wrong.outcomes == {}
        named = set(re.findall(r"test_marked\.py::(test_\w+): ", wrong.output))
        assert named == set(re.findall(r"^def (test_\w+)", WRONGLY_MARKED, re.MULTILINE)) - {"test_rightly_marked"}


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME: what else the fence and its helpers promise to the later parts
# =============================================================================
@pytest.mark.parametrize(
    "ended_by",
    ["fails", "fails without a trace", "fails as expected", "gives up", "skips", "skips as unittest does"],
)
def test_a_breach_counts_whatever_became_of_the_body(ended_by, misbehaving):
    """F9: however a body ends, it does not hide that it asked for Outlook before."""
    inner_test = f"test_attempt_before_the_body_{ended_by.replace(' ', '_')}"
    assert failure_of(misbehaving, inner_test)
    shown = shown_about(misbehaving, inner_test)
    # The words of the fence: the app's own log, which stands there too, names EnsureDispatch as well
    assert f"with no pretend one in place: {constants.WAY_ENSURE_DISPATCH}" in shown
    if not ended_by.startswith("skips"):
        assert "the failure of the body itself" in shown


@pytest.fixture(scope="module")
def misbehaving_fixtures(tmp_path_factory):
    """One run in which nothing wrong can be seen straight after a body, but before it and at the very end."""
    inner_tests = {"test_inner.py": SET_UP_FAILS_AND_LATE_BOX, "test_inner_whole_file.py": FIXTURE_OF_A_WHOLE_FILE}
    return SmallCopy.make(tmp_path_factory.mktemp("misbehaving_fixtures"), inner_tests).run()


def test_the_very_end_of_a_test_is_watched_too(misbehaving_fixtures):
    """F9: what was handed in is done when the set-up fails; a box before a skipped test, or after a body, is told."""
    outcomes = misbehaving_fixtures.outcomes
    # For all that is read from this run: the reason of a skip could hold the fence's words too, and the run be green
    assert [name for name, outcome in outcomes.items() if outcome.word == "skipped"] == []
    before = f"{constants.BODY_NEVER_RAN}Nobody answered this box: question `While it is loaded?`"
    assert before in outcomes["test_skipped_by_a_marker"].message
    assert outcomes["test_set_up_fails"].word == "failed"
    assert outcomes["test_was_done_all_the_same"].message == ""
    assert nobody_answered("Too late?") in outcomes["test_late_box"].message
    # Set off only when the patches of the test are undone, after the last look of its own fence
    assert nobody_answered("Gone with its patch?") in outcomes["test_window_goes_with_a_patch"].message
    assert "An error nobody caught: KeyError" in outcomes["test_window_goes_with_a_patch"].message


def test_worker_nobody_waited_for_counts_for_its_own_test(misbehaving_fixtures):
    """F9, P36: it gets a while to come to its end, so what comes of it is not chance and never blames another test."""
    outcomes = misbehaving_fixtures.outcomes
    let_go = outcomes["test_does_not_wait_for_its_worker"].message
    assert nobody_answered("Who waited?") in let_go
    # Straight after the body its fixture still held it; to wait for it there would have been in vain
    still_at_work = "it is still at work: Worker"
    assert still_at_work not in let_go
    # Every one of them, also after a set-up that failed, and one that comes only with the end of another
    left_by_a_set_up = outcomes["test_set_up_leaves_two_workers_and_fails"].message
    assert "Nobody answered this box: question `Who waited for the older?`" in left_by_a_set_up
    assert "Nobody answered this box: question `Who waited for the newer?`" in left_by_a_set_up
    assert nobody_answered("Who waited for the next?") in outcomes["test_end_of_a_worker_starts_the_next"].message
    # What a worker brings only now is as good as before: a box that was announced, the pretend Outlook it asks for
    for name in (
        "test_announced_box_comes_with_its_worker",
        "test_window_starts_its_worker_after_the_body",
        "test_worker_asks_for_the_pretend_outlook",
    ):
        assert outcomes[name].word == "passed", outcomes[name].message
    # But a box that does not come then either is told, once the worker has ended (P23)
    beside_a_worker = outcomes["test_announced_box_never_comes_beside_a_worker"].message
    assert "This box was announced and never came: `Never?`" in beside_a_worker
    # The wait is not endless
    assert still_at_work in outcomes["test_leaves_a_worker_at_work"].message
    # Neither another test's worker counts, nor a clock or an isRunning() that the test has put in place
    for name in ("test_beside_that_worker", "test_says_itself_what_is_running", "test_lets_that_worker_go"):
        assert outcomes[name].word == "passed", outcomes[name].message


def test_worker_that_works_on_after_its_test_is_told(misbehaving_fixtures):
    """F9: what the test has looked at was not the end of that work. Not told: a moment, and what follows a failure."""
    outcomes = misbehaving_fixtures.outcomes
    assert "it has worked on after its test: Worker" in outcomes["test_worker_works_on"].message
    assert "Nobody has waited" not in outcomes["test_does_not_wait_for_its_worker"].message
    # It is waited for after a failure as well, and what comes of it is told
    after_a_failure = outcomes["test_worker_works_on_after_a_failure"].message
    assert "the failure of the body itself" in after_a_failure
    assert "Nobody answered this box: question `Who waited after the failure?`" in after_a_failure
    assert "Nobody has waited" not in after_a_failure


@pytest.mark.parametrize(
    "inner_test, in_front, title",
    [
        pytest.param(
            "test_first_of_the_file",
            constants.BEFORE_THIS_TEST,
            "In the set-up of the file?",
            id="before its first test",
        ),
        pytest.param("test_in_the_middle", "", "In the set-up of one test?", id="in the set-up of one test"),
        pytest.param("test_last_of_the_file", "", "At the end of the file?", id="after the last test"),
    ],
)
def test_a_fixture_of_a_whole_file_is_watched_too(inner_test, in_front, title, misbehaving_fixtures):
    """F9: what fixtures do wrong counts for the next test, for their own, or for the last one of the run."""
    report = misbehaving_fixtures.outcomes[inner_test].message
    # Each at the beginning of a line: other words in front of it would name the wrong time
    findings = [
        f"\n{in_front}Outlook was asked for, with no pretend one in place: {constants.WAY_ENSURE_DISPATCH}",
        f"\n{in_front}Another program was to be started: C:/made-up/none.exe",
        f"\n{in_front}Nobody answered this box: question `{title}`",
    ]
    assert [finding for finding in findings if finding not in report] == []


# Kept here, as Qt keeps a window that Python has let go of in another thread; it only waits to be deleted
WINDOWS_LEFT_BEHIND = []


@pytest.mark.parametrize("turn", ["first", "second"])
def test_nothing_is_left_on_the_application_or_the_current_folder(turn, qapp, tmp_path, pytestconfig, monkeypatch):
    """F10: no copied text, no window that waits to be deleted, and the run stands where it was started."""
    assert qapp.clipboard().mimeData().formats() == []
    assert all(sip.isdeleted(window) for window in WINDOWS_LEFT_BEHIND)
    assert Path.cwd() == pytestconfig.invocation_params.dir

    qapp.clipboard().setText("asha@example.com")
    WINDOWS_LEFT_BEHIND.append(QWidget())
    WINDOWS_LEFT_BEHIND[-1].deleteLater()
    os.chdir(tmp_path)
    monkeypatch.chdir(tmp_path.parent)  # to undo this leads back into tmp_path


def test_settings_of_pytest_are_those_of_the_plan():
    """P7, P9, P10, F11: a run means the same on every PC only as long as nobody changes these lines (6.2)."""
    settings = configparser.ConfigParser()
    settings.read(fence.PROJECT_FOLDER / "pytest.ini", encoding="utf-8")

    of_the_plan = {
        "pythonpath": ".",
        "testpaths": "tests",
        "addopts": "--strict-markers -p no:cacheprovider --disable-plugin-autoload",
        "faulthandler_timeout": "300",
        "faulthandler_exit_on_timeout": "true",
    }
    assert {name: value for name, value in settings["pytest"].items() if name != "markers"} == of_the_plan


def test_fingerprint_sees_every_change(tmp_path):
    """8.2: every proof that a folder was left alone rests on this."""
    changed_file = tmp_path / "folder" / "inside" / "a.txt"
    changed_file.parent.mkdir(parents=True)
    changed_file.write_text("one")
    before = fingerprint(tmp_path / "folder")

    changed_file.write_text("two")  # as long as before

    assert before.keys() == {"inside/a.txt"}
    assert fingerprint(tmp_path / "folder") != before
    with pytest.raises(FileNotFoundError):
        fingerprint(tmp_path / "not there")


# Programs that do not exist. Were the guard gone, only two would start something: os.system Windows' own shell,
# multiprocessing a Python that prints an empty line
WAYS_TO_START_A_PROGRAM_WITHOUT_SUBPROCESS = {
    "system": (lambda: os.system("C:/made-up/none.exe"), "C:/made-up/none.exe"),
    "startfile": (lambda: os.startfile("C:/made-up/none.xlsx"), "C:/made-up/none.xlsx"),
    "spawnv": (lambda: os.spawnv(os.P_WAIT, "C:/made-up/none.exe", ["none.exe", "-x"]), "none.exe -x"),
    "execv": (lambda: os.execv("C:/made-up/none.exe", ["none.exe", "-x"]), "none.exe -x"),
    "multiprocessing": (lambda: multiprocessing.Process(target=print).start(), sys._base_executable),
}


@pytest.mark.parametrize("way", WAYS_TO_START_A_PROGRAM_WITHOUT_SUBPROCESS)
def test_programs_started_without_subprocess_are_refused_too(way, programs):
    """F6: "every call to start one": os.startfile opens a file in its own program, multiprocessing a Python."""
    start, command = WAYS_TO_START_A_PROGRAM_WITHOUT_SUBPROCESS[way]

    with pytest.raises(OSError):
        start()

    assert programs == [command]
    programs.clear()


# For each kind of box: what is announced, and how; what the app does; what it gets; the reply noted
ANNOUNCED_ANSWERS = {
    "yes": ("answer", ("Sure?", "yes"), lambda app: app.show_question(None, "Sure?", "Go on?"), True, "yes"),
    "no": ("answer", ("Sure?", "no"), lambda app: app.show_question(None, "Sure?", "Go on?"), False, "no"),
    "cancel": ("answer", ("Sure?", "cancel"), lambda app: app.show_question_cancel(None, "Sure?", "?"), None, "cancel"),
    "ok": ("answer", ("Done", "ok"), lambda app: app.show_info(None, "Done", "Eight emails"), None, "ok"),
    "input box": (
        "answer",
        ("Save Template", "Monthly GST"),
        lambda app: app.InputDialog.get_text(None, "Save Template", "Enter template name:"),
        ("Monthly GST", True),
        "Monthly GST",
    ),
    "input box cancelled": (
        "answer",
        ("Save Template", "cancel"),
        lambda app: app.InputDialog.get_text(None, "Save Template", "Enter template name:"),
        ("", False),
        None,
    ),
    "file": (
        "answer_file",
        ("Select File", [Path("C:/made-up/a.xlsx")]),
        lambda app: app.show_file_dialog(None),
        "C:/made-up/a.xlsx",
        ["C:/made-up/a.xlsx"],
    ),
    "files": (
        "answer_file",
        ("Select Files", [Path("C:/made-up/a.pdf"), Path("C:/made-up/b.pdf")]),
        lambda app: app.show_files_dialog(None),
        ["C:/made-up/a.pdf", "C:/made-up/b.pdf"],
        ["C:/made-up/a.pdf", "C:/made-up/b.pdf"],
    ),
    "folder": (
        "answer_file",
        ("Select Folder", [Path("C:/made-up")]),
        lambda app: app.show_folder_dialog(None),
        "C:/made-up",
        ["C:/made-up"],
    ),
    "save window": (
        "answer_file",
        ("Save File", [Path("C:/made-up/report.xlsx")]),
        lambda app: app.show_save_dialog(None),
        "C:/made-up/report.xlsx",
        ["C:/made-up/report.xlsx"],
    ),
    "file window cancelled": (
        "answer_file",
        ("Select File", []),
        lambda app: app.show_file_dialog(None),
        None,
        [],
    ),
    "colour": (
        "answer",
        (constants.TITLE_TEXT_COLOR, "#ff0000"),
        lambda _app: QColorDialog.getColor(Qt.black, None, constants.TITLE_TEXT_COLOR).name(),
        "#ff0000",
        "#ff0000",
    ),
}


@pytest.mark.parametrize("kind", ANNOUNCED_ANSWERS)
def test_announced_answers_reach_the_app(kind, qapp, dialogs):
    """8.3: for every kind of box the announced answer arrives, through the app's own functions."""
    import ui.components.dialogs as app

    way_to_announce, announced, open_box, expected, reply = ANNOUNCED_ANSWERS[kind]
    getattr(dialogs, way_to_announce)(*announced)
    assert dialogs.unused_answers() == [announced[0]]

    assert open_box(app) == expected

    assert [(box.title, box.reply, box.was_answered) for box in dialogs.shown] == [(announced[0], reply, True)]
    assert dialogs.unused_answers() == []


def test_two_files_for_a_window_that_takes_one_are_no_answer(dialogs):
    """8.3: a mistake in a test must not look like a choice: nothing is chosen, and the window is unanswered."""
    dialogs.answer_file(constants.TITLE_SELECT_EXCEL_FILE, [Path("C:/made-up/a.xlsx"), Path("C:/made-up/b.xlsx")])

    assert QFileDialog.getOpenFileName(None, constants.TITLE_SELECT_EXCEL_FILE) == ("", "")

    assert dialogs.unused_answers() == []
    assert [box.reply for box in dialogs.take_unanswered()] == [[]]


def test_an_announced_menu_entry_is_chosen_as_by_a_click(qapp, dialogs):
    """8.3: the entry waits for a menu that has it; a menu without it, or with it greyed out, is unanswered."""
    dialogs.answer_menu("Remove")
    assert dialogs.unused_answers() == ["Remove"]
    clicked = []
    menu = made_up_menu()
    remove = menu.actions()[-1]
    remove.triggered.connect(lambda: clicked.append("Remove"))
    other_menu = QMenu()
    other_menu.addAction("Select All Visible")

    assert other_menu.exec_() is None
    remove.setEnabled(False)
    assert menu.exec_() is None
    assert clicked == []
    remove.setEnabled(True)
    assert menu.exec_() is remove

    assert clicked == ["Remove"]
    assert [(box.kind, box.reply, box.was_answered) for box in dialogs.shown] == [
        ("menu", None, False),
        ("menu", None, False),
        ("menu", "Remove", True),
    ]
    assert dialogs.unused_answers() == []
    assert len(dialogs.take_unanswered()) == 2


# Written out: read from constants.py, a name that is dropped there would be missing here as well
KEPT_FROM_A_SMALL_COPY = (constants.T7_SWITCH, "TMPDIR", "PYTHONSAFEPATH", "PY_COLORS", "FORCE_COLOR")


def test_small_copy_shields_its_programs(tmp_path, monkeypatch):
    """8.8: a program in a copy sees none of the PC's settings that would change what it does or prints."""
    monkeypatch.setenv("PYTEST_ADDOPTS", "--collect-only")
    for name in KEPT_FROM_A_SMALL_COPY:
        monkeypatch.setenv(name, "1")
    # As with -s into a file or a pipe on this PC, whose code page has no sign ⚠
    monkeypatch.setattr(sys, "stdout", io.TextIOWrapper(io.BytesIO(), encoding="cp1252"))
    copy = SmallCopy.make(tmp_path, {})

    # Only what is looked at below, never all of it: a PC may keep passwords there
    wanted = ("TEMP", "TMP", "MADE_UP", *KEPT_FROM_A_SMALL_COPY)
    shows_its_world = (
        "import json, os; open('left.txt', 'w').close(); "
        f"seen = {{n: v for n, v in os.environ.items() if n.startswith('PYTEST_') or n in {wanted}}}; "
        "print(json.dumps(seen, ensure_ascii=False))"
    )
    run = copy.run_program("-c", shows_its_world, switches={"MADE_UP": "\u26a0"})

    seen = json.loads(run.output)
    assert run.exit_code == constants.EXIT_GREEN
    assert seen == {"TEMP": str(copy.temp_folder), "TMP": str(copy.temp_folder), "MADE_UP": "\u26a0"}
    assert run.new_files == ["left.txt"]


def test_small_copy_ends_its_program_after_the_time_limit(tmp_path):
    """8.8: also when that program has started another one, which lives on and still holds the output."""
    copy = SmallCopy.make(tmp_path, {})
    lives_on = f"import time; time.sleep({LONG_PROGRAM_SECONDS}); open('ended.txt', 'w').close()"
    starts_another = (
        "import subprocess, sys, time; print('said before', flush=True); "
        f"subprocess.Popen([sys.executable, '-B', '-c', {lives_on!r}]); time.sleep({LONG_PROGRAM_SECONDS})"
    )

    run = copy.run_program("-c", starts_another, time_limit=SHORT_LIMIT_SECONDS)

    assert run.exit_code is None
    assert not (copy.folder / "ended.txt").exists(), "the other program was waited for"
    assert run.output.startswith("said before\n")


def test_ctrl_c_is_heard_while_a_small_copy_works(tmp_path):
    """8.8: whoever stops the run does not wait for the program in the copy, and that does not live on."""
    copy = SmallCopy.make(tmp_path, {})
    begun, ended = copy.folder / "begun.txt", copy.folder / "ended.txt"
    works_long = (
        f"import time; held = open({begun.name!r}, 'w'); time.sleep({LONG_PROGRAM_SECONDS}); "
        f"open({ended.name!r}, 'w').close()"
    )

    def press_ctrl_c_once_it_works():
        given_up_at = time.monotonic() + constants.SMALL_COPY_SECONDS
        while not begun.exists() and time.monotonic() < given_up_at:
            time.sleep(constants.LOOK_AGAIN_SECONDS)
        time.sleep(5 * constants.LOOK_AGAIN_SECONDS)  # by now the small copy surely waits for its program
        if begun.exists():
            _thread.interrupt_main()  # what a Ctrl+C does, but for this program alone

    threading.Thread(target=press_ctrl_c_once_it_works, daemon=True).start()
    with pytest.raises(KeyboardInterrupt):
        copy.run_program("-c", works_long)

    assert not ended.exists(), "the program was waited for"
    begun.unlink()  # Windows would refuse that as long as the program lives and holds this file


@pytest.mark.parametrize("module", ["pythoncom", "win32com.client"])
def test_small_copy_blocks_outlook_a_second_way(module, tmp_path):
    """P35: however a program in a copy is started, it never gets as far as the PC's own pywin32."""
    copy = SmallCopy.make(tmp_path, {"manual/started_by_its_path.py": LOOKS_BEFORE_IT_LOADS})

    for start in (["-c", LOOKS_BEFORE_IT_LOADS], ["tests/manual/started_by_its_path.py"]):
        # No switch takes the second lock off the import path
        run = copy.run_program(*start, str(tmp_path), module, switches={"PYTHONPATH": "C:/made-up"})

        found = lines_of(run)[0]
        assert found.startswith(f"found: {tmp_path}"), "the PC's own pywin32 is within reach"
        assert run.exit_code == constants.EXIT_FAILED
        assert constants.BLOCKED_MODULE_MESSAGE in lines_of(run)[-1]


@pytest.mark.parametrize("place", ["clean folder", "beside a data folder"])
def test_practice_fence_in_one_call(place, tmp_path):
    """P3: the practice window is fenced by one call, which leaves its boxes and other programs alone."""
    is_refused = place == "beside a data folder"
    copy = SmallCopy.make(tmp_path, {}, with_data_folder=is_refused)
    folder = copy.temp_folder / "practice" / "data"

    run = copy.run_program("-c", PRACTICE_START, str(folder))

    assert run.new_files == [], "something was written beside the code"
    if is_refused:
        assert run.exit_code == constants.EXIT_REFUSED
        data_folder = copy.folder / constants.SHIPPED_DATA_FOLDER_NAME
        assert run.output.strip() == constants.DATA_FOLDER_REFUSAL.format(folder=data_folder)
        assert not folder.exists()
        return
    assert run.exit_code == constants.EXIT_GREEN
    seen = json.loads(lines_of(run)[-1])
    assert those_outside(folder, seen.pop("data names")) == {}
    assert seen == {
        "created": False,
        "connection": [False, f"Failed to connect to Outlook: {constants.OUTLOOK_REFUSAL}"],
        "breaches": ["EnsureDispatch(Outlook.Application)", "Dispatch(Outlook.Application)"],
        "new outlook": [False, ["ui.tab_send"]],
        "log": True,
        "boxes left alone": True,
        "a program starts": True,
    }
