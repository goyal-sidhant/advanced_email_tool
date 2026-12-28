"""
FILE: tests/conftest.py

PURPOSE: Puts the fence around every test run, and gives the tests their shared fixtures.
         pytest reads this file before any test file.

CONTAINS:
- code that runs when this file is loaded — the fence for the whole run (F2, F4 to F7, F15), the notes about worker
  threads (F9), and the one Qt application that all tests share
- hooks of pytest:
    pytest_configure                  — F1, F13 and F15: runs that are refused; F11: the time limit holds while
                                        the test files are loaded
    pytest_keyboard_interrupt         — F9: the person has stopped the run, so nobody waits any more
    pytest_unconfigure                — F11: the time limit holds after the last test too
    pytest_exception_interact         — F11: ... and after a failure
    pytest_make_collect_report        — no test file makes a Qt application or a window while it is loaded
    pytest_collection_modifyitems     — P34: a wrong marker ends the run; no test may expect to fail
    pytest_report_collectionfinish    — P34: the list of the marked checks
    pytest_runtest_call               — F9: the fixed order at the end of a test
    pytest_runtest_teardown           — F9: the last look, when the fixtures of a whole file have ended
- fixtures:
    qapp, wait_until                  — the shared Qt application; waiting for something
    fence_of_this_test                — the fence of each test, without being asked for (F3, F5, F7 to F10)
    run_folder, data_folder           — the folder of the whole run; the test's own data folder
    dialogs                           — the guard that answers the boxes of this test
    gate, programs, new_outlook_calls — what the fence has noted about Outlook and other programs
    outlook, office, app              — the pretend Outlook, the made-up office, the driver of the window

DEPENDS ON:
- tests/support/fence.py         → every part of the fence
- tests/support/dialog_guard.py  → DialogGuard
- tests/support/fake_outlook.py, dummy_office.py, app_harness.py → what the last three fixtures hand out
- tests/support/hold.py          → the holds that nobody has released in time (F9)
- tests/support/constants.py     → T7's file, the marker names, the words of its reports

USED BY:
- pytest, for every test under tests/

CHANGE LOG:
| Date       | Change                                       | Why                                     |
|------------|----------------------------------------------|-----------------------------------------|
| 26-12-2026 | The fence added; `qapp` and `wait_until`     | Sub-phase 0.1, part A: a run created a  |
|            | stay as they were                            | data folder beside the code, wrote into |
|            |                                              | the office's log and read its lists     |
| 27-12-2026 | Nothing hides a finding any more; a run that | What five checkers found (plan of 0.1,  |
|            | dies or stands still says so and is red      | 16.4)                                   |
| 27-12-2026 | What earlier tests have left is cleared away | What three checkers of the repaired     |
|            | while the fence listens; F5 and the listener | fence found (16.4, points 46 to 59)     |
|            | to Qt's words outlast every test             |                                         |
| 27-12-2026 | pytest.xfail() makes a test red; what a test | What three checkers of the finished     |
|            | has patched is undone before the fence puts  | fence found (16.4, points 62 to 73)     |
|            | its own things back; the Qt application      |                                         |
|            | comes before the app                         |                                         |
| 27-12-2026 | What a worker does that a test has left at   | What two checkers of the last repairs   |
|            | work counts for that test; a test file that  | found (16.4, points 74 to 84)           |
|            | makes an application or a window is named;   |                                         |
|            | Qt is heard until PyQt has cleared up        |                                         |
| 27-12-2026 | A worker that works on after its test is     | Sub-phase 0.1, part B, its beginning:   |
|            | told; a box that comes with its end is no    | the last small points (16.6, points 85  |
|            | chance; a run that is stopped keeps its      | to 95)                                  |
|            | reports; a box at the undoing is told        |                                         |
| 27-12-2026 | The fixtures `outlook`, `office` and `app`;  | Part B: the later checks drive the real |
|            | a hold that ran out fails its test           | window with a pretend Outlook           |
| 28-12-2026 | The time limit ends a run that computes for  | What a checker for steadiness found     |
|            | ever too, not only one that waits            | (point 134): it stood still for good    |
| 28-12-2026 | A stopped run has a time limit too, and ends | What a checker of the last repairs      |
|            | with pytest's own line; an announced box may | found (16.8, points 103, 106 and 107)   |
|            | come with a worker the window starts late    |                                         |
| 28-12-2026 | A run in a program that has a Qt application | What Codex found (step .7): its windows |
|            | of its own, not off-screen, is refused       | and its clipboard would be the PC's own |
"""

# Group 1: Python standard library
import atexit
import contextlib
import ctypes
import faulthandler
import logging
import os
import re
import shutil
import sys
import tempfile
import threading
import unittest
from collections.abc import Iterator
from dataclasses import dataclass
from faulthandler import cancel_dump_traceback_later, dump_traceback_later  # Python's own ones: see end_run_later()
from pathlib import Path
from time import sleep  # the genuine one: a test may put a pause of its own in place
from typing import Any, NoReturn

# Make the app importable from the tests directory
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

# F15: render Qt widgets off-screen, whatever the PC itself has set, so that a run never opens a window.
# P24: with the PC's own letters; without them Qt warns on every run and draws no letters at all.
os.environ["QT_QPA_PLATFORM"] = "offscreen"
os.environ.setdefault("QT_QPA_FONTDIR", os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts"))

# openpyxl loads numpy where it is installed, and numpy reserves memory for each processor of the PC: 702 MB
# in every program of a run on a PC with 22 of them, 27 MB with this line (measured on 26-12-2026). Too many
# runs at once have used up a PC's memory that way. No test computes with numpy.
os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")

# What is registered first is done last. Registered here, before PyQt is loaded, this comes after PyQt's own clean-up,
# which throws the application away with all that hangs on it: somebody must still hear what goes wrong there, or a
# green run ends without a word (tried). Then nobody may listen: Python takes itself apart. Without PyQt5 the name is
# not there: an error of this line then stood behind the one that says what is missing (tried)
atexit.register(lambda: "qInstallMessageHandler" in globals() and qInstallMessageHandler(None))

# Group 2: Third-party libraries
import pytest
from PyQt5 import sip
from PyQt5.QtCore import QThread, QtFatalMsg, qInstallMessageHandler
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants, fence
from support.app_harness import AppHarness
from support.dialog_guard import DialogGuard
from support.dummy_office import DummyOffice
from support.fake_outlook import FakeOutlook
from support.hold import take_holds_that_ran_out

# =============================================================================
# THE FENCE FOR THE WHOLE RUN. Set by plain assignment while this file is loaded: before any object of the
# app can be built, and out of reach of a test that undoes its patches.
# =============================================================================
RUN_FOLDER = Path(tempfile.mkdtemp(prefix="aet_test_run_")).resolve()
BETWEEN_TESTS = RUN_FOLDER / "between_tests"  # where the app's data would go while no test is running


class PlainAssignment:
    """Offers setattr() like the monkeypatch of a test, but nothing is ever put back."""

    @staticmethod
    def setattr(target: Any, name: str, value: Any) -> None:
        """WHAT: Sets an attribute for good. CALLED BY: DialogGuard.install(). RETURNS: Nothing."""
        setattr(target, name, value)


@dataclass
class RunState:
    """What the fence must know about the run in the moments in which pytest itself does not speak."""

    is_going: bool = False  # from pytest_configure() to pytest_unconfigure()
    is_stopped: bool = False  # by a Ctrl+C or pytest.exit(): only what has begun still comes to its end
    error_output: int = -1  # a copy of the error output, out of reach of pytest's own catching
    time_limit: threading.Timer | None = None  # ends the run when its time is over (F11)
    config: Any = None  # that of pytest: it holds the time limit, and not every hook is given it


RUN = RunState()


def _at_the_end_of_the_program() -> None:
    """
    WHAT:
        Closes the app's log and removes the folder of the run. When the program ends although the run is
        still going, the run is red.

    WHY ADDED:
        sys.exit() in the code of a button or of a worker ends Python at once: no summary, and none of the
        tests that follow. From a button the exit code was even 0 (tried): whoever reads only that saw a
        green run.

    CALLED BY:
        → Python itself (atexit), so that it is done after a refused run too

    CALLS:
        → tests/support/fence.py → reset_app_logger()
        → self → end_this_run()

    RETURNS:
        None
    """
    fence.reset_app_logger()
    shutil.rmtree(RUN_FOLDER, ignore_errors=True)
    if RUN.is_going:
        end_this_run(constants.RUN_ENDED_BY_SYS_EXIT)


atexit.register(_at_the_end_of_the_program)

fence.point_data_folder_at(BETWEEN_TESTS)  # F2
GATE = fence.install_outlook_stand_ins()  # F4
PROGRAMS = fence.install_program_guard()  # F6
WORKERS = fence.note_every_worker()  # F9: the worker threads of Qt that were started since the test began
IS_RUNNING = QThread.isRunning  # the genuine one: a test may put one of its own in its place
RUN_GUARD = DialogGuard()  # F7: answers the boxes of a test that has undone its patches
RUN_GUARD.install(PlainAssignment())
# The one Qt application of the run, made before the app is loaded, as main.py does: what a module of the app makes
# at its top may need one. Without it Qt ended every run right here, and nobody said a word (tried)
SHARED_APPLICATION = QApplication.instance() or QApplication([])
KEPT_APPLICATIONS: list[QApplication] = []  # those that test files have made all the same, while they were loaded
# F5 comes last, because it loads the app itself: a module of the app that keeps one of Qt's functions for boxes
# while it is loaded must keep the guard's
NEW_OUTLOOK_CALLS = fence.install_detect_new_outlook_stand_in()


# =============================================================================
# RUNS THAT ARE REFUSED, STAND STILL OR DIE
# =============================================================================
def pytest_configure(config: pytest.Config) -> None:
    """
    WHAT:
        Ends the run before a test file is loaded when it stands beside a real data folder (F1), when T7's switch
        is on and the command line asks for anything but T7 (F13), or when pytest was started by a program with a
        Qt application of its own that is not drawn off-screen (F15). Then sets the time limit for the loading of
        the test files (F11) and listens to what Qt says.

    WHY ADDED:
        Raised here, a refusal is one plain line and exit code 4; raised while this file is being loaded,
        it would be a long error report (tried). The limit of pytest itself covers the running tests alone:
        a file whose first lines wait would stand still for ever (tried). pytest sets that limit by two names of
        Python's module faulthandler: from here on the fence's own functions stand there.

    CALLED BY:
        → pytest, once, after the command line has been read

    CALLS:
        → tests/support/fence.py → refuse_if_real_data_folder_exists()
        → self → _asks_for_t7_alone(), set_time_limit()

    RETURNS:
        None. Raises pytest.UsageError for a refused run.
    """
    try:
        fence.refuse_if_real_data_folder_exists()
    except fence.RealDataFolderError as refusal:
        raise pytest.UsageError(str(refusal)) from None

    if fence.T7_IS_SWITCHED_ON and not _asks_for_t7_alone(config):
        raise pytest.UsageError(constants.T7_SWITCH_REFUSAL)
    if QApplication.platformName() != os.environ["QT_QPA_PLATFORM"]:
        raise pytest.UsageError(constants.ON_SCREEN_REFUSAL.format(platform=QApplication.platformName()))

    RUN.error_output = os.dup(sys.__stderr__.fileno())
    RUN.config = config
    RUN.is_going = True
    faulthandler.dump_traceback_later, faulthandler.cancel_dump_traceback_later = end_run_later, take_time_limit_off
    set_time_limit(config)
    qInstallMessageHandler(pass_on_what_qt_says)


def pytest_keyboard_interrupt() -> None:
    """
    WHAT:
        Notes that the person has stopped the run by a Ctrl+C, or a test by pytest.exit(). Sets the time limit once
        more, and lets Python's log be silent when it has nowhere to write to.

    WHY ADDED:
        The fixtures of the interrupted test end only when pytest is about to print its reports. The fence waited
        there for a worker, and its finding took the reports of all red tests before it away (tried).

    CALLED BY:
        → pytest, before these fixtures end

    CALLS:
        → self → set_time_limit()

    EDGE CASES HANDLED:
        - A test file could not be loaded → pytest calls this as well. No test has run then, so nothing hangs on it
        - pytest has taken its limit off when it left the interrupted test → one of its fixtures whose end stands
          still would hold the run for ever (tried)
        - pytest has closed the output that the app's log writes to → a window that ends only now, as every one of the
          driver's does, brought 56 lines of Python's complaints behind pytest's last line (tried)

    RETURNS:
        None
    """
    RUN.is_stopped = True
    logging.raiseExceptions = False
    if RUN.is_going:
        set_time_limit(RUN.config)


def pytest_unconfigure(config: pytest.Config) -> None:
    """
    WHAT:
        The run is over. Sets the time limit once more, for the end of the program.

    WHY ADDED:
        Python waits at its end for every plain thread. With one that waited for something that never came,
        the run said `1 passed` and then stood still for ever (tried).

    CALLED BY:
        → pytest, when everything is done, also after a refused run

    CALLS:
        → self → set_time_limit()

    RETURNS:
        None
    """
    if RUN.is_going:
        RUN.is_going = False
        set_time_limit(config)


def _asks_for_t7_alone(config: pytest.Config) -> bool:
    """
    WHAT: Whether the command line names T7's file, or a check in it, and nothing else.
    CALLED BY: pytest_configure()
    EDGE CASES HANDLED: no file named → pytest fills in the folder tests, which is not T7's file
    RETURNS: True only for T7 alone.
    """
    t7_file = Path(__file__).resolve().with_name(constants.T7_FILE_NAME)
    started_in = config.invocation_params.dir
    asked_for = [(started_in / argument.split("::")[0]).resolve() for argument in config.args]
    return bool(asked_for) and all(path == t7_file for path in asked_for)


def pytest_exception_interact(node: Any) -> None:
    """
    WHAT:
        Sets the time limit of pytest.ini again when something has just failed (F11).

    WHY ADDED:
        pytest takes the limit off at a test's first failure, for people who then look at it in a
        debugger. An end of a fixture that is stuck after that would hang for ever (tried).

    CALLED BY:
        → pytest, when a test file could not be loaded, or when the set-up, the body or the end of a test
          has failed

    CALLS:
        → self → set_time_limit()

    EDGE CASES HANDLED:
        - The end of the test → pytest itself takes this limit off, like its own

    RETURNS:
        None
    """
    set_time_limit(node.config)


def set_time_limit(config: pytest.Config) -> None:
    """
    WHAT:
        From now on the program has the time of pytest.ini; then it ends with a list of what every thread was
        doing. An earlier limit is replaced.

    WHY ADDED:
        pytest sets its own limit for each test, and nothing sets one for what lies between and around them.

    CALLED BY:
        → self → pytest_configure(), pytest_exception_interact(), pytest_keyboard_interrupt(), pytest_unconfigure()

    EDGE CASES HANDLED:
        - The person has switched pytest's own limit off (-p no:faulthandler) → there is none here either:
          pytest does not even know the two settings then, and asking for them ended every run (tried)

    PARAMETERS:
        config (pytest.Config): holds the two settings of pytest.ini.

    RETURNS:
        None
    """
    if not config.pluginmanager.hasplugin("faulthandler"):
        return
    seconds = float(config.getini("faulthandler_timeout") or 0)
    if seconds > 0:
        faulthandler.dump_traceback_later(
            seconds, exit=config.getini("faulthandler_exit_on_timeout"), file=RUN.error_output
        )


def end_run_later(seconds: float, repeat: bool = False, file: Any = sys.stderr, exit: bool = False) -> None:
    """
    WHAT:
        Stands in the place of faulthandler.dump_traceback_later, by which pytest and set_time_limit() set the time
        limit (F11): when the time is over, a thread of Python's own ends the run, through end_this_run().

    WHY ADDED:
        Python's own limit is kept by a thread that does not have Python's lock. It ended the program, and with it the
        thread that was computing and had the lock; then Qt cleared up, needed the lock for that, and waited for ever.
        So a run with an endless loop in a test, in the app or in a worker wrote its list of threads and stood still for
        good (tried; a run that only waited did end).

    CALLED BY:
        → pytest, before each test; self → set_time_limit()

    CALLS:
        → faulthandler → its own function of this name
        → self → take_time_limit_off(); end_this_run(), from the thread, when the time is over

    EDGE CASES HANDLED:
        - The lock cannot be had: a function written in C never gives it back, such as a regular expression that
          computes for ever, or Python is taking itself apart already → Python's own limit still comes, a little later.
          It writes the list, and ends the program if Qt can clear up
        - Only the list is wanted (exit=False) → Python's own limit alone, at its time
        - The program comes to its end before → it does not wait for the thread (daemon)

    ASSUMPTIONS:
        - pytest looks both functions up in the module faulthandler at every test (so does pytest 9.1.1). Should a later
          version keep them from its start, the check of a run that computes for ever turns red.

    PARAMETERS:
        They bear the names of Python's own function, because pytest calls it by them.

    RETURNS:
        None
    """
    take_time_limit_off()
    if not exit:
        dump_traceback_later(seconds, repeat=repeat, file=file)
        return
    dump_traceback_later(seconds + constants.SECOND_LIMIT_SECONDS, file=file, exit=True)
    reason = constants.RUN_ENDED_BY_THE_TIME_LIMIT.format(seconds=seconds)
    RUN.time_limit = threading.Timer(seconds, end_this_run, [reason])
    RUN.time_limit.daemon = True
    RUN.time_limit.start()


def take_time_limit_off() -> None:
    """
    WHAT: Stands in the place of faulthandler.cancel_dump_traceback_later: nothing ends the run any more.
    CALLED BY: pytest, after each test and when one has just failed; end_run_later(), for the limit before
    RETURNS: Nothing.
    """
    cancel_dump_traceback_later()
    if RUN.time_limit is not None:
        RUN.time_limit.cancel()
        RUN.time_limit = None


def pass_on_what_qt_says(kind: int, _context: Any, message: str) -> None:
    """
    WHAT:
        Prints what Qt has to say, as Qt itself would. When Qt is about to end the program, the run ends here
        instead, with Qt's reason.

    WHY ADDED:
        Qt ends the program at once when a worker thread is thrown away while it runs, or when an error in a
        button's code meets no hook (F8 holds one only during a test). pytest had caught Qt's reason, so the
        run died without a word (tried).

    CALLED BY:
        → Qt, from pytest_configure() to the end of the program: a bare worker thread that a red test has kept in
          hand goes only when pytest clears up, and a window kept in a list only when PyQt does. A test may put its
          own listener there, or none: at its end fence_of_this_test() puts back what was there before

    CALLS:
        → self → end_this_run()

    PARAMETERS:
        kind (int): how grave it is; QtFatalMsg is the end of the program.
        message (str): Qt's own words.

    RETURNS:
        None
    """
    if kind == QtFatalMsg:
        end_this_run(constants.RUN_ENDED_BY_QT.format(message=message))
    print(message, file=sys.stderr)


def end_this_run(reason: str) -> NoReturn:
    """
    WHAT:
        Ends the program at once, with exit code 1. Before that it writes why, in which test, and what every
        thread was doing.

    WHY ADDED:
        For the moments after which pytest does not get to speak any more: without it such a run said
        nothing, named the wrong test, or looked green.

    CALLED BY:
        → self → _at_the_end_of_the_program(), pass_on_what_qt_says(), end_of_test(); the thread of end_run_later()

    EDGE CASES HANDLED:
        - Qt would clear up when the program ends, and may call code of ours for that, such as the listener to its
          words → nobody gets to do anything any more: that code could wait for a thread that is gone already (tried:
          with a test that printed for ever the run stood still)
        - pytest catches what is printed, and would never show it → written to the copy of the error output
        - What pytest itself has printed last still waits when the output goes into a file or a pipe → written out
          first. Otherwise the reports of all red tests were lost (tried)
        - The folder of the run stays behind, as after the time limit (F11), unless Python itself is at its
          end. It holds made-up data only

    PARAMETERS:
        reason (str): one line for the reader.

    RETURNS:
        NoReturn: it does not come back.
    """
    with contextlib.suppress(Exception):  # whatever comes of this, the reason must be told
        sys.__stdout__.flush()
    where = constants.RUN_ENDED_WHERE.format(test=os.environ.get("PYTEST_CURRENT_TEST", "no test"))
    os.write(RUN.error_output, f"\n{reason}\n{where}\n".encode("utf-8", "backslashreplace"))
    faulthandler.dump_traceback(file=RUN.error_output)
    # Not os._exit(), after which Qt still clears up. The -1 stands for this program itself
    ctypes.windll.kernel32.TerminateProcess(ctypes.c_void_p(-1), constants.EXIT_FAILED)


@pytest.hookimpl(wrapper=True)
def pytest_make_collect_report(collector: pytest.Collector) -> Iterator[None]:
    """
    WHAT:
        A test file that makes a Qt application or a window while it is loaded counts as a file that cannot be
        loaded: pytest names it, and runs no test.

    WHY ADDED:
        The application of the run is there already. A second one was noticed only at the end of the first test, and
        that harmless one was named, the guilty file nowhere. A window saves into the folder that lies between the
        tests, and a check of what it has saved was green for nothing (both tried).

    CALLED BY:
        → pytest, around the loading of the folder tests, of each test file and of each class in one

    EDGE CASES HANDLED:
        - The file asks QApplication.instance() first, as most do → it finds the application of the run
        - The file cannot be loaded for another reason as well → that one is told. pytest lets such a file go, and
          the application with it: that took the program down before anything was told (tried) → it is kept. The
          program may then still die at its very end, when everything has been said
        - Several files do it → each is named, and none for what an earlier one has made
        - Not covered: the conftest.py of a subfolder does it → pytest loads that one without asking this hook. The
          run then ends in its first, harmless test, and nobody hears of a window (tried). tests has no such file

    RETURNS:
        Iterator[None]: one turn, for the loading.
    """
    application, windows_before = QApplication.instance(), len(QApplication.topLevelWidgets())
    report = yield
    has_made_one = QApplication.instance() is not application
    if has_made_one:
        KEPT_APPLICATIONS.append(QApplication.instance())
    if (has_made_one or len(QApplication.topLevelWidgets()) > windows_before) and not report.failed:
        report.outcome, report.longrepr = "failed", constants.MADE_WHILE_LOADED
    return report


# =============================================================================
# THE MARKED CHECKS (P13, P22, P34)
# =============================================================================
@pytest.hookimpl(tryfirst=True)
def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    """
    WHAT:
        From here on no test may expect to fail, neither by the marker xfail nor by calling pytest.xfail(). And the
        run ends when a marker pins_today does not say which gap it writes down and what closes it.

    WHY ADDED:
        A test that expects to fail would take a finding of the fence for its expected failure, and nobody would
        hear of it; a known fault is written down by a green check with the marker pins_today (P13). The work
        lists of the later repairs are read from these markers. One that lacks a name, or says it in other words,
        would be missing from them without anybody noticing.

    CALLED BY:
        → pytest, once all tests have been found, and first of all: before -m takes any of them away

    CALLS:
        → self → _faults_of_a_pin()

    EDGE CASES HANDLED:
        - A test marked xfail → judged like any other
        - A test that calls pytest.xfail() → ends there and is red. Told so in pytest_configure() already, pytest
          puts a function in its place that does nothing: the test went on, and passed (tried)
        - The run was started in a folder above the project → pytest finds this file only while it looks for
          tests, and a hook for the start of the run would never be called (tried); this one always is

    RETURNS:
        None. Raises pytest.UsageError that names every wrong marker with its check.
    """
    config.option.runxfail = True
    faults = [
        f"{item.nodeid}: {fault}"
        for item in items
        for marker in item.iter_markers(constants.MARKER_PINS_TODAY)
        for fault in _faults_of_a_pin(marker)
    ]
    if faults:
        raise pytest.UsageError("\n".join([f"Wrong {constants.MARKER_PINS_TODAY} markers:", *faults]))


def _faults_of_a_pin(marker: pytest.Mark) -> list[str]:
    """
    WHAT:
        What is wrong with one pins_today marker.

    WHY ADDED:
        Every fault of every marker is told at once, so that nobody has to start the run again for each.

    CALLED BY:
        → self → pytest_collection_modifyitems(), pytest_report_collectionfinish()

    EDGE CASES HANDLED:
        - `gap` or `closes_in` is missing; `closes_in` says anything but what P22 allows; a name nobody knows;
          a value without a name; more than one gap in one marker
        - A number in the place of a text, such as closes_in=1.1 with its quotes forgotten → the list of all
          markers would show it, and the work list of 1.1 would leave it out without a word (tried)

    PARAMETERS:
        marker (pytest.Mark): the marker, with the names and values it was given.

    RETURNS:
        list[str]: one text for each fault; nothing for a right marker.
    """
    given = marker.kwargs
    faults = [f"has no name `{name}`" for name in constants.PIN_NAMES[:2] if name not in given]
    faults += [f"has a name nobody knows, `{name}`" for name in given if name not in constants.PIN_NAMES]
    faults += [
        f"{name}={value!r} is no text: put it in quotes" for name, value in given.items() if not isinstance(value, str)
    ]
    if marker.args:
        faults.append(f"holds {marker.args} without a name")
    if "gap" in given and not re.fullmatch(constants.PIN_GAP_PATTERN, str(given["gap"])):
        faults.append(f"gap={given['gap']!r} is not one gap such as 'G2'")
    if "closes_in" in given and not re.fullmatch(constants.PIN_CLOSES_IN_PATTERN, str(given["closes_in"])):
        faults.append(
            f"closes_in={given['closes_in']!r} is no sub-phase such as '1.1', no 'Change 7' and none of "
            "'decided', 'not decided', 'accepted'; a question goes into `note`"
        )
    return faults


def pytest_report_collectionfinish(config: pytest.Config, items: list[pytest.Item]) -> list[str]:
    """
    WHAT:
        With --collect-only: one line for each pins_today marker, sorted by what closes the fault.

    WHY ADDED:
        pytest's own list shows neither the gap nor what closes it.

    CALLED BY:
        → pytest, after all tests have been found and chosen

    CALLS:
        → self → _faults_of_a_pin(), _numbers_as_numbers()

    EDGE CASES HANDLED:
        - G10 comes after G9, and Change 10 after Change 9: numbers are sorted as numbers
        - pytest_collection_modifyitems() has refused the run for a wrong marker → pytest asks for this list all
          the same. A wrong marker is left out here; looked up without its `gap`, it ended the run with an internal
          error in the place of the refusal (tried)

    RETURNS:
        list[str]: `closes in 1.1 | G2 | <check>`, with ` | <note>` behind it where there is one.
    """
    if not config.option.collectonly:
        return []
    rows = []
    for item in items:
        for marker in item.iter_markers(constants.MARKER_PINS_TODAY):
            if _faults_of_a_pin(marker):
                continue
            names = marker.kwargs
            note = [names["note"]] if names.get("note") else []
            rows.append([f"closes in {names['closes_in']}", names["gap"], item.nodeid, *note])
    rows.sort(key=lambda row: [_numbers_as_numbers(text) for text in row])
    return [" | ".join(row) for row in rows]


def _numbers_as_numbers(text: str) -> list[str | int]:
    """
    WHAT: Splits a text into words and numbers, for sorting.
    CALLED BY: pytest_report_collectionfinish()
    RETURNS: By turns a text and a number, so that two such lists can always be compared.
    """
    return [int(part) if part.isdecimal() else part for part in re.split(r"(\d+)", text)]


# =============================================================================
# THE FENCE OF EACH TEST
# =============================================================================
@dataclass
class OwnFence:
    """What the fence keeps for the test that is running."""

    data_folder: Path
    dialogs: DialogGuard
    noted_before: list[str]  # what was found before this test began
    errors: list[str]  # filled by fence.uncaught_errors_noted()
    is_judged: bool = False  # whether the records have been looked at after the body
    has_failed: bool = False  # whether its body, or the set-up before it, has failed


@pytest.fixture(autouse=True)
def fence_of_this_test(
    monkeypatch: pytest.MonkeyPatch, tmp_path_factory: pytest.TempPathFactory
) -> Iterator[OwnFence]:
    """
    WHAT:
        Gives every test a folder of its own with an empty data folder and an empty folder for temporary
        files, a log that starts afresh, a Qt application as if nobody had used it, empty records and a guard
        for its boxes (F3, F5, F7, F8, F10). Afterwards it waits a while for workers that the test has left at
        work, looks at the records once more, goes back to the folder in which the run stands and to the
        listener that heard Qt before, and removes the test's own.

    WHY ADDED:
        One data folder for a whole run would make the tests depend on their order, and running them
        without the fence would touch the office's data.

    CALLED BY:
        → pytest, for every test, before its other fixtures

    CALLS:
        → tests/support/fence.py, tests/support/dialog_guard.py
        → self → what_was_noted(), what_nobody_caught(), end_of_test(), in_one_text()

    EDGE CASES HANDLED:
        - It asks for monkeypatch itself, so the test's stand-ins are still in place while it ends
        - pytest undoes what a test has patched only after this fixture has ended. The current folder, Python's
          error hooks or its temporary folder then went back to what stood there during the test, for the rest of
          the run; and with `config` patched away the fence could not put the names back (both tried) → it is
          undone here, before these are put back
        - A window goes with the patch that held it → what its code does then is still heard and told: the
          listener to Qt's words is back before the undoing, and the records are looked at after it
        - A test has loaded `config` anew by a patch, and something of it lives on → the names of that module are
          moved as well, before the undoing takes it out of reach. It would save beside the code (tried)
        - pytest must have chosen its own temporary folder before Python's is moved (P25); otherwise every
          tmp_path would lie in the folder of the first test
        - The set-up of another fixture failed, so the body never ran → what was handed in is done here
        - The person has stopped the run → what was handed in is done, but nobody waits, and nothing is told of
          this test: a failure here took the reports of all red tests away (tried). Nobody counts such a run as green:
          one of its last two lines says that it was stopped, even where pytest.exit() was given the exit code 0
        - Something was noted before this test began (in a fixture of a whole file, while a test file was
          loaded, or by a thread that has outlived its test) → it is not wiped but counts for this test,
          with words that say so: otherwise nobody would hear of it
        - What earlier tests have left on the Qt application is cleared away first of all, and that can still
          run code of their windows → an error there ended the whole run (tried); so the hooks of F8 are held
          before, and what it sets off counts as noted before this test began
        - An earlier test has loaded the app anew → F5's stand-ins are put on the modules it has left
        - The test has moved the current folder, perhaps into its own → Windows would not remove that one,
          and every later test would stand there
        - The test has put its own listener in the place of the one for Qt's words, or none → a run that dies
          later would say nothing (tried). It is put back here, not before the next test: a listener that a
          fixture of a whole file has put there would hear nothing any more (tried)

    RETURNS:
        Iterator[OwnFence]: the fence of this test.
    """
    tmp_path_factory.getbasetemp()  # P25
    own_folder = Path(tempfile.mkdtemp(prefix="test_", dir=RUN_FOLDER))
    data_folder, temp_folder = own_folder / "data", own_folder / "temp"
    data_folder.mkdir()
    temp_folder.mkdir()
    current_folder = os.getcwd()
    listener_to_qt = qInstallMessageHandler(None)  # there is no other way to ask who listens
    qInstallMessageHandler(listener_to_qt)

    with fence.uncaught_errors_noted() as errors:
        # First of all: what is cleared away here may still run code of an earlier test's window
        fence.reset_application()
        noted_before = what_was_noted(RUN_GUARD) + what_nobody_caught(errors)

        fence.reset_app_logger()
        fence.point_data_folder_at(data_folder)
        fence.install_detect_new_outlook_stand_in()
        pythons_own_temp_folder = tempfile.tempdir
        tempfile.tempdir = str(temp_folder)

        GATE.clear()
        NEW_OUTLOOK_CALLS.clear()
        WORKERS.clear()
        guard = DialogGuard()
        guard.install(monkeypatch)

        own_fence = OwnFence(data_folder, guard, noted_before, errors)
        try:
            yield own_fence
            findings = end_of_test(own_fence, has_failed=not own_fence.is_judged, is_over=not RUN.is_stopped)
        finally:
            GATE.clear()
            qInstallMessageHandler(listener_to_qt)
            with contextlib.suppress(Exception):  # the test may have patched `config` away: once more below
                fence.point_data_folder_at(BETWEEN_TESTS)
            with contextlib.suppress(Exception):  # an error of it comes again when pytest undoes it, and is told
                monkeypatch.undo()
            os.chdir(current_folder)
            tempfile.tempdir = pythons_own_temp_folder
            fence.reset_app_logger()
            fence.point_data_folder_at(BETWEEN_TESTS)
            shutil.rmtree(own_folder, ignore_errors=True)
    findings = "\n".join(filter(None, [findings, in_one_text(what_was_noted(guard) + what_nobody_caught(errors))]))
    if findings and not RUN.is_stopped:
        pytest.fail(findings, pytrace=False)


@pytest.hookimpl(wrapper=True, trylast=True)
def pytest_runtest_call(item: pytest.Item) -> Iterator[None]:
    """
    WHAT:
        Straight after the body of a test: does what was handed in, lets the window handle what is still
        waiting, and looks at the records of the fence (F9).

    WHY ADDED:
        Here pytest takes a finding for the test's own failure. At the end of a fixture it would count the
        test twice, as passed and as an error (tried).

    CALLED BY:
        → pytest, around the body of every test; as the innermost wrapper (trylast), so that what is
          printed here still belongs to the output of the test

    CALLS:
        → self → end_of_test()

    EDGE CASES HANDLED:
        - The body has failed → its own failure stays, with the findings behind it. Announced boxes that
          never came, and an error of what was handed in, only follow from it: they are left out
        - The body has failed by pytest.fail() → pytest shows no note behind a failure without a trace, so
          the findings go into its own message
        - The body has skipped itself, by pytest's way or by that of unittest → every finding turns the skip
          into a failure. Not covered: a skip in a class of unittest, however it is made; this suite has no
          such class
        - The person stops the run → at once; what was handed in is then done by fence_of_this_test(). Only a
          Ctrl+C that comes while the window's own code runs is noted there like any other error (F8): the
          test is red, and the person presses once more

    RETURNS:
        Iterator[None]: one turn, for the body.
    """
    own_fence = getattr(item, "funcargs", {}).get("fence_of_this_test")
    if own_fence is None:
        return (yield)
    try:
        result = yield
    except (KeyboardInterrupt, pytest.exit.Exception):
        raise
    except BaseException as failure:
        has_skipped = isinstance(failure, (pytest.skip.Exception, unittest.SkipTest))
        findings = end_of_test(own_fence, has_failed=not has_skipped)
        if findings and has_skipped:
            pytest.fail(findings, pytrace=False)
        if findings and isinstance(failure, pytest.fail.Exception):
            failure.msg = f"{failure.msg}\n{findings}"
        elif findings:
            failure.add_note(findings)
        raise
    findings = end_of_test(own_fence, has_failed=False)
    if findings:
        pytest.fail(findings, pytrace=False)
    return result


@pytest.hookimpl(wrapper=True)
def pytest_runtest_teardown(item: pytest.Item) -> Iterator[None]:
    """
    WHAT:
        Looks at the records once more when every fixture that ends with this test has ended, those of a
        whole file or of the whole run among them (F9).

    WHY ADDED:
        Such a fixture ends after fence_of_this_test(). What it does then would count for the next test,
        and after the last test of a run for nobody.

    CALLED BY:
        → pytest, around the end of every test

    CALLS:
        → self → what_was_noted(), in_one_text()

    EDGE CASES HANDLED:
        - The body of the test never ran, and nobody has looked before it (a marker has skipped it, or a fixture of
          the whole file has failed) → what is found here came before it, or from such a fixture at its end. The
          words in front say only what is sure: it was not this test
        - The end of a fixture has failed → its error stands alone here, and what was noted counts for the
          next test; nothing is lost, and the run is red anyway. Not so when a fixture skips at its end, after
          the last test of the run: then nobody hears of it

    RETURNS:
        Iterator[None]: one turn, for the end of the fixtures.
    """
    result = yield
    noted = what_was_noted(RUN_GUARD)
    if "fence_of_this_test" not in getattr(item, "funcargs", {}):
        noted = [constants.BODY_NEVER_RAN + finding for finding in noted]
    findings = in_one_text(noted)
    if findings:
        pytest.fail(findings, pytrace=False)
    return result


def end_of_test(own_fence: OwnFence, has_failed: bool, is_over: bool = False) -> str:
    """
    WHAT:
        The fixed order at the end of a test (F9): what was handed in is done, workers that are still at work are
        waited for (at the very end alone), the window handles what is still waiting, and the records are looked at
        and emptied.

    WHY ADDED:
        Any other order leaves it to chance what the fence sees: a late box would meet no stand-in, and a
        run that is still going could open one after the look.

    CALLED BY:
        → self → pytest_runtest_call(), and once more fence_of_this_test()

    CALLS:
        → tests/support/fence.py → do_what_was_handed_in()
        → self → workers_at_work(), workers_left_at_work(), let_the_window_work(), what_was_noted(),
          what_nobody_caught(), last_line(), in_one_text(), end_this_run()

    EDGE CASES HANDLED:
        - A test that has undone its patches → its boxes went to the guard of the whole run, whose notes
          count for it
        - A call of detect_new_outlook() is noted only; it never fails a test (F5)
        - A worker is still at work straight after the body → a box that was announced may come with its end. It is
          judged at the very end alone: before, chance decided whether the test was red (tried). The window may start
          the worker only when it works here, as it does with the connection after a start: that counts as well
        - A worker needs more than a moment longer than its test → told, also when nothing comes of it: what the
          test has looked at was not the end of that work. After a failure it only follows from that: left out
        - The test has made a second Qt application, as main.main() does → the run ends here and names it. Qt
          would crash in the next test, and the list of threads would name that one (tried)

    ASSUMPTIONS:
        - A worker whose work is done comes to its end within the looks of MOMENT_SECONDS, also on a busy PC: no right
          test has needed more (tried on one processor, beside three programs that compute).

    PARAMETERS:
        own_fence (OwnFence): the fence of the test.
        has_failed (bool): whether the test has failed already, or its body never ran.
        is_over (bool): whether its own fixtures have ended too. Only then are its workers waited for: straight
            after the body one may still stand where a fixture holds it, and lets it go at its end. False as well
            when the person has stopped the run.

    RETURNS:
        str: everything the fence has found, or "" when there is nothing.
    """
    failed_ends = fence.do_what_was_handed_in()
    late = workers_left_at_work(constants.MOMENT_SECONDS) if is_over else []
    still_at_work = workers_left_at_work(constants.WAIT_SECONDS) if late else []
    known = dict(WORKERS)
    # Asked before the window works: what a worker has said that has ended by now is handled there
    may_come_yet = not is_over and not has_failed and workers_at_work() != []
    let_the_window_work()
    own_fence.is_judged = True
    own_fence.has_failed |= has_failed
    # The window has started one only now. Whether it still works would be chance: nobody has heard of its end yet
    may_come_yet |= not is_over and not has_failed and dict(WORKERS) != known

    findings = [constants.BEFORE_THIS_TEST + finding for finding in own_fence.noted_before]
    own_fence.noted_before.clear()
    findings += what_was_noted(own_fence.dialogs, RUN_GUARD)
    findings += what_nobody_caught(own_fence.errors)
    findings += [f"Nobody has waited for this worker thread, and it is still at work: {name}" for name in still_at_work]
    if late and not still_at_work and not own_fence.has_failed:
        findings += [
            f"Nobody has waited for this worker thread, and it has worked on after its test: {name}" for name in late
        ]
    unused_answers = [] if may_come_yet else own_fence.dialogs.take_unused_answers()
    if not has_failed:
        findings += [f"This box was announced and never came: `{title}`" for title in unused_answers]
        findings += [f"At the end of the test failed: {last_line(report)}\n{report}" for report in failed_ends]

    report = in_one_text(findings)
    if QApplication.instance() is not SHARED_APPLICATION:
        end_this_run(f"{constants.RUN_ENDED_BY_A_SECOND_APPLICATION}\n{report}")
    return report


def workers_at_work() -> list[str]:
    """
    WHAT: The kind of each worker thread that this test has started and that is at work now, such as SendWorker.
    CALLED BY: end_of_test(), workers_left_at_work()
    RETURNS: Mostly nothing.
    """
    workers = [worker for worker in (reference() for reference in list(WORKERS.values())) if worker is not None]
    return [type(own).__name__ for own in workers if not sip.isdeleted(own) and IS_RUNNING(own)]


def workers_left_at_work(seconds: float) -> list[str]:
    """
    WHAT:
        Gives the worker threads that this test has left at work so many seconds to come to their end, and lets the
        window work meanwhile. Names those that have not.

    WHY ADDED:
        Of a run that nobody waited for, chance decided what became of it: its test was red, or green, or a
        harmless test behind it was red (tried). Now it still meets the stand-ins of its own test, and what comes
        of it counts for that one (plan of 0.1, P36).

    CALLED BY:
        → self → end_of_test(), when the test's own fixtures have ended: for a moment, and when one needs more
          for longer

    CALLS:
        → self → let_the_window_work(), workers_at_work()

    EDGE CASES HANDLED:
        - The window answers the end of one worker by starting the next → that one is waited for as well. The first
          may end just between the window's work and the look: so nobody at work must be seen several times in a row.
          With one look 8 of 48 chains of twelve quick workers were let go in their middle, with two 1 of 96
        - The PC stands still for a while → the looks are counted, not the time: however long it lasts, it is one
        - A worker that an earlier test, or a fixture of a whole file, has started → not looked at
        - A plain Python thread → not looked at: the app has none
        - The test has put a clock, a pause or an isRunning() of its own in place → none of them is used here. With a
          clock that gave two times and no more, a harmless test was red at its end (tried)

    PARAMETERS:
        seconds (float): how long, one look for every LOOK_AGAIN_SECONDS.

    RETURNS:
        list[str]: the kind of each, such as SendWorker; mostly nothing.
    """
    looks_left, looks_in_vain = seconds / constants.LOOK_AGAIN_SECONDS, 0
    while True:
        let_the_window_work()
        at_work = workers_at_work()
        looks_in_vain = 0 if at_work else looks_in_vain + 1
        if looks_in_vain == constants.LOOKS_IN_VAIN or (at_work and looks_left <= 0):
            return at_work
        if at_work:
            looks_left -= 1
            sleep(constants.LOOK_AGAIN_SECONDS)


def what_was_noted(*guards: DialogGuard) -> list[str]:
    """
    WHAT:
        Every attempt to reach Outlook, every refused program, every box nobody answered and every hold nobody
        released in time since the last look, and the app's own data folder when it has appeared since then. Empties
        these records.

    WHY ADDED:
        They are looked at in more than one place, and emptied here alone: so nothing that was noted can
        get lost between two tests.

    CALLED BY:
        → self → fence_of_this_test() before the test and once its patches are undone, end_of_test(),
          pytest_runtest_teardown()

    CALLS:
        → tests/support/fence.py → data_folder_has_appeared()
        → tests/support/hold.py → take_holds_that_ran_out()

    PARAMETERS:
        guards (DialogGuard): the guards whose boxes are looked at.

    RETURNS:
        list[str]: one text for each finding.
    """
    findings = [f"Outlook was asked for, with no pretend one in place: {breach}" for breach in GATE.take_breaches()]
    findings += [f"Another program was to be started: {command}" for command in PROGRAMS]
    PROGRAMS.clear()
    unanswered = [box for guard in guards for box in guard.take_unanswered()]
    findings += [f"Nobody answered this box: {box.kind} `{box.title}` {box.text!r}" for box in unanswered]
    findings += [constants.HOLD_RAN_OUT.format(hold=hold) for hold in take_holds_that_ran_out()]
    return findings + fence.data_folder_has_appeared()


def what_nobody_caught(errors: list[str]) -> list[str]:
    """
    WHAT: The errors that have met the hooks of F8 since the last look. Empties the list.
    CALLED BY: fence_of_this_test(), for what the leftovers of earlier tests, or the undoing of this one's patches,
               have set off; end_of_test()
    RETURNS: One text for each error; its first line names it.
    """
    findings = [f"An error nobody caught: {last_line(report)}\n{report}" for report in errors]
    errors.clear()
    return findings


def in_one_text(findings: list[str]) -> str:
    """
    WHAT: The findings as the report of a failed test, with a last line that says who has found them.
    CALLED BY: end_of_test(), fence_of_this_test(), pytest_runtest_teardown()
    RETURNS: The text; "" when there is nothing.
    """
    return "\n".join([*findings, "(found by the fence, tests/conftest.py)"]) if findings else ""


def last_line(report: str) -> str:
    """
    WHAT: The line of an error report that names the error.
    CALLED BY: end_of_test(), what_nobody_caught(): so the first line of a finding, which pytest repeats in its
               summary, says it
    RETURNS: Such as "RuntimeError: made-up error".
    """
    return report.strip().rpartition("\n")[2]


def let_the_window_work() -> None:
    """
    WHAT: Lets the window handle what is still waiting, such as the late result of a worker thread.
    CALLED BY: end_of_test(), workers_left_at_work()
    RETURNS: Nothing; without a Qt application there is nothing to do.
    """
    application = QApplication.instance()
    if application is not None:
        for _ in range(constants.SETTLE_ROUNDS):
            application.processEvents()


# =============================================================================
# FIXTURES
# =============================================================================
@pytest.fixture(scope="session")
def qapp():
    """Single QApplication shared by all widget tests."""
    from PyQt5.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    yield app


@pytest.fixture
def wait_until(qapp):
    """Spin the event loop until a condition holds (or fail the test)."""
    import time

    def _wait(condition, timeout_ms=5000, message="condition"):
        deadline = time.time() + timeout_ms / 1000
        while time.time() < deadline:
            qapp.processEvents()
            if condition():
                return True
            time.sleep(0.01)
        pytest.fail(f"Timed out waiting for: {message}")

    return _wait


@pytest.fixture(scope="session")
def run_folder() -> Path:
    """The temporary folder of the whole run; every test's own folder lies in it."""
    return RUN_FOLDER


@pytest.fixture
def data_folder(fence_of_this_test: OwnFence) -> Path:
    """This test's own data folder. It exists and is empty when the test starts."""
    return fence_of_this_test.data_folder


@pytest.fixture
def dialogs(fence_of_this_test: OwnFence) -> DialogGuard:
    """The guard that answers the boxes of this test."""
    return fence_of_this_test.dialogs


@pytest.fixture
def gate(fence_of_this_test: OwnFence) -> fence.OutlookGate:
    """The gate to Outlook; no pretend one is in it at first. gate.use(pretend) lets the app find that one."""
    return GATE


@pytest.fixture
def programs(fence_of_this_test: OwnFence) -> list[str]:
    """The programs that were refused since this test began; those its own fixtures asked for stand there too."""
    return PROGRAMS


@pytest.fixture
def new_outlook_calls(fence_of_this_test: OwnFence) -> list[str]:
    """The calls of detect_new_outlook() since this test began, each as the module that asked."""
    return NEW_OUTLOOK_CALLS


@pytest.fixture
def outlook(gate: fence.OutlookGate) -> Iterator[FakeOutlook]:
    """
    A new pretend Outlook, already in the gate, with the one mailbox office@example.com. At the end its holds are let
    go. It does not take itself out of the gate: the fence does that, once it has waited for the workers of the test.
    """
    pretend = FakeOutlook()
    gate.use(pretend)
    yield pretend
    pretend.release_holds(drop=True)


@pytest.fixture
def office(tmp_path: Path) -> DummyOffice:
    """A new made-up office in the folder `office` of this test's tmp_path."""
    return DummyOffice.build(tmp_path / "office")


@pytest.fixture
def app(
    office: DummyOffice, outlook: FakeOutlook, dialogs: DialogGuard, monkeypatch: pytest.MonkeyPatch
) -> AppHarness:
    """
    The driver of a new, empty window: no list, no letter, no files, Outlook not connected. It is finished straight
    after the body of the test (F9), so nothing is to be done here.
    """
    return AppHarness.start(office, outlook, dialogs, monkeypatch)
