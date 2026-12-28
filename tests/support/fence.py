"""
FILE: tests/support/fence.py

PURPOSE: Keeps a test run, and the practice window, away from the real data, the real Outlook and
         every other program.

CONTAINS:
- refuse_if_real_data_folder_exists()       — F1: no run beside a real data folder
- point_data_folder_at()                    — F2: moves the app's seven data names
- reset_app_logger()                        — closes the app's log, so that the next line opens a new one
- install_outlook_stand_ins()               — F4: look-alikes in the place of pywin32
- LookAlikeFinder                           — F4: hands them out again to whoever loads pywin32 anew
- OutlookGate                               — which pretend Outlook they hand out; notes every breach
- OutlookBlockedError, RealDataFolderError  — what the refusals raise
- real_outlook()                            — F13: the way to the real Outlook, for T7 alone
- install_detect_new_outlook_stand_in()     — F5: the app never looks for New Outlook for real
- install_program_guard()                   — F6: no test starts another program
- at_end_of_test()                          — F9: what is still to be done after the body of a test
- fingerprint()                             — what a folder holds, to compare before and after
- apply_practice_fence()                    — F1, F2, F4, F5 and the log in one call, for the practice
                                              window; F6 and F7 are left out on purpose
For tests/conftest.py alone (these names are not locked):
- T7_IS_SWITCHED_ON                         — F13: whether this run was started with T7's switch
- data_folder_has_appeared()                — F2: somebody has got past the data fence
- do_what_was_handed_in()                   — F9: does it, the newest first
- uncaught_errors_noted()                   — F8: notes the errors that nobody caught
- note_every_worker()                       — F9: which worker threads of Qt have been started
- reset_application()                       — F10: nothing of the test before is left on the Qt application
For tests/support/small_copy.py alone (not locked):
- PROJECT_FOLDER                            — where the project lies that is copied
- small_copy_starts_a_program()             — F6: the one exception

DEPENDS ON:
- config.py, utils/logger.py, utils/theme_manager.py, core/outlook_sender.py, ui/tab_send.py → the
  names of the app that are moved or replaced
- tests/support/constants.py → the names, the texts of the refusals, T7's switch

USED BY:
- tests/conftest.py → puts the fence around every test run
- tests/support/small_copy.py → the only one that may start a program
- tests/test_safety_net_fence.py → proves it
- tests/manual/practice_window.py (part E) → apply_practice_fence()

CHANGE LOG:
| Date       | Change  | Why                                                      |
|------------|---------|----------------------------------------------------------|
| 26-12-2026 | Created | Sub-phase 0.1, part A: running the tests today writes    |
|            |         | into the office's log and could reach the real Outlook   |
| 27-12-2026 | Changed | What five checkers found (plan, 16.4): the ways past the |
|            |         | look-alikes, the moved names and T7's switch are closed  |
| 27-12-2026 | Changed | What three more found (points 51 and 56): the names also |
|            |         | hold for a `config` that was only taken out              |
| 27-12-2026 | Changed | What the last three found (points 65 and 71): a package  |
|            |         | of the app that a test has taken out makes no later      |
|            |         | test red                                                 |
| 27-12-2026 | Changed | What two more found (points 74, 77 and 83): the workers  |
|            |         | are noted; two descriptions                              |
| 27-12-2026 | Changed | Only a description, that of the noted workers (point 90) |
| 28-12-2026 | Changed | A worker thread that has not called CoInitialize() gets  |
|            |         | no Outlook, as from the real one (16.8, point 111)       |
| 28-12-2026 | Changed | What Codex found (step .7): it is never loaded a second  |
|            |         | time in a run                                            |
"""

# Group 1: Python standard library
import contextlib
import hashlib
import importlib.machinery
import logging
import os
import subprocess
import sys
import threading
import traceback
import types
import weakref
from collections.abc import Callable, Iterator
from pathlib import Path
from typing import Any, ContextManager

# Group 3: This project's modules
import config
from support import constants

# After importlib.reload() the finder of the look-alikes knew none of them any more, refused programs were noted where
# nobody looks, and a test could switch T7 on (tried). Refused here, before anything is reset, all of it stands on
if "_look_alikes" in globals():
    raise ImportError(constants.FENCE_LOADED_AGAIN)

PROJECT_FOLDER = Path(__file__).resolve().parents[2]

# `config` is a name that other software uses too. With another module of that name, the fence would move
# seven names nobody reads and leave the app's own where they are.
if Path(config.__file__).resolve().parent != PROJECT_FOLDER:
    raise ImportError(f"The module `config` comes from {config.__file__}, not from {PROJECT_FOLDER}")

# Where the app would keep its data if nobody moved it. Kept before anything is moved (F1).
_data_folder_as_shipped = Path(config.USER_DATA_DIR)

# T7's switch as it stood when this run was started: a test that sets it meanwhile opens nothing (F13).
T7_IS_SWITCHED_ON = os.environ.get(constants.T7_SWITCH) == constants.T7_SWITCHED_ON


# =============================================================================
# F1 AND F2: THE DATA FOLDER
# =============================================================================
class RealDataFolderError(Exception):
    """The app's own data folder lies beside the code; its text is meant for the reader (F1)."""


def refuse_if_real_data_folder_exists() -> None:
    """
    WHAT:
        Raises RealDataFolderError when the data folder that config.py names exists.

    WHY ADDED:
        The project folder inside OneDrive holds the office's real data. The rest of the fence would keep
        a run away from it, but nobody should have to rely on that (plan of 0.1, P4).

    CALLED BY:
        → tests/conftest.py → pytest_configure(), which passes the text on and ends the run
        → self → apply_practice_fence()

    EDGE CASES HANDLED:
        - The seven names have been moved already → the folder looked for is the one config.py named
          when this module was loaded
        - The folder is a link that leads nowhere → counts as there

    ASSUMPTIONS:
        - This module is loaded before anybody moves config.USER_DATA_DIR.

    RETURNS:
        None
    """
    if os.path.lexists(_data_folder_as_shipped):
        raise RealDataFolderError(constants.DATA_FOLDER_REFUSAL.format(folder=_data_folder_as_shipped))


def point_data_folder_at(folder: Path) -> None:
    """
    WHAT:
        Lets all seven data names of config.py point into this folder. Creates nothing.

    WHY ADDED:
        config.py works each of the seven out once, when it is loaded; moving USER_DATA_DIR alone moves
        nothing else, and the log, the lists and the templates would stay beside the code.

    CALLED BY:
        → tests/conftest.py → when it is loaded, and before and after every test
        → self → apply_practice_fence()

    EDGE CASES HANDLED:
        - An object of the app that exists already keeps the place it copied when it was built; so the
          names are moved before any app object can be built
        - A test has loaded config.py anew, or has only taken it out of sys.modules → the names of the module
          that everybody gets from now on are moved as well. The app would read those for the rest of the run

    ASSUMPTIONS:
        - Set by plain assignment on purpose: undoing the patches of a test can never bring an earlier
          place back (F2).

    PARAMETERS:
        folder (Path): the data folder itself.

    RETURNS:
        None
    """
    folder = Path(folder)
    for module in (config, importlib.import_module("config")):
        module.USER_DATA_DIR = folder
        module.TEMPLATES_DIR = folder / constants.DATA_NAMES["TEMPLATES_DIR"]
        module.SESSIONS_DIR = folder / constants.DATA_NAMES["SESSIONS_DIR"]
        module.LOGS_DIR = folder / constants.DATA_NAMES["LOGS_DIR"]
        module.RECIPIENT_LISTS_DIR = folder / constants.DATA_NAMES["RECIPIENT_LISTS_DIR"]
        module.CHECKPOINTS_DIR = folder / constants.DATA_NAMES["CHECKPOINTS_DIR"]
        module.PREFERENCES_FILE = folder / constants.DATA_NAMES["PREFERENCES_FILE"]


_has_reported_the_data_folder = False


def data_folder_has_appeared() -> list[str]:
    """
    WHAT:
        Says, once in a run, that the data folder config.py names is there. No run starts beside one (F1), so
        something has got past the data fence since then.

    WHY ADDED:
        Loading config.py anew brings its seven names back. What the test saved after that lay beside the
        code, the run stayed green, and only the next run was refused (tried).

    CALLED BY:
        → tests/conftest.py → at each look at the records, so that the test that did it is named

    EDGE CASES HANDLED:
        - The folder stays where it is, because the fence deletes no data folder → it is reported once, not
          by every test that follows

    RETURNS:
        list[str]: one text, or nothing.
    """
    global _has_reported_the_data_folder
    if _has_reported_the_data_folder or not os.path.lexists(_data_folder_as_shipped):
        return []
    _has_reported_the_data_folder = True
    return [constants.DATA_FOLDER_HAS_APPEARED.format(folder=_data_folder_as_shipped)]


def reset_app_logger() -> None:
    """
    WHAT:
        Takes the handlers off the app's logger, closes them, and clears the copy the app keeps, so that
        the next line of the log opens a new file where config.LOGS_DIR points then.

    WHY ADDED:
        The app opens its log once in the life of the program and never lets it go: without this, every
        test would go on writing into the log of the first one.

    CALLED BY:
        → tests/conftest.py → before and after every test, and when the run ends
        → self → apply_practice_fence()

    CALLS:
        → utils/logger.py → its kept copy `_logger`

    EDGE CASES HANDLED:
        - Clearing the kept copy alone would leave the old file in use: utils/logger.py:46 gives the
          logger back as it is when it still has handlers. So the handlers go first
        - Windows does not delete a folder while a file in it is open → each handler is closed
        - A test has taken the package `utils` out of sys.modules → as in install_detect_new_outlook_stand_in()

    RETURNS:
        None
    """
    app_logger = logging.getLogger(constants.APP_LOGGER_NAME)
    for handler in list(app_logger.handlers):
        app_logger.removeHandler(handler)
        handler.close()
    importlib.import_module("utils.logger")._logger = None


# =============================================================================
# F4 AND F13: OUTLOOK
# =============================================================================
class OutlookBlockedError(Exception):
    """A refusal to reach Outlook. A plain Exception, so the app's own `except Exception` catches it."""


_com = threading.local()  # `is_initialised` is True in a thread that has called pythoncom.CoInitialize()


def _initialise_com() -> None:
    """
    WHAT: Stands in the place of pythoncom.CoInitialize(), and notes that the running thread has called it.
    CALLED BY: the app, in every thread in which it is about to ask for Outlook
    RETURNS: Nothing, as the real one.
    """
    _com.is_initialised = True


class OutlookGate:
    """
    Decides what the app gets when it asks for Outlook: the pretend one of the test, or a refusal.

    The app turns a refusal into an ordinary failed email and goes on. So a refusal alone proves nothing:
    every attempt is noted as well, and a noted attempt fails the test afterwards (F4, F9).
    """

    def __init__(self) -> None:
        """WHAT: A gate with no pretend Outlook behind it. CALLED BY: install_outlook_stand_ins()."""
        self._pretend: Any = None
        self._breaches: list[str] = []

    def use(self, pretend: Any) -> None:
        """
        WHAT:
            From now on the app gets this pretend Outlook.

        WHY ADDED:
            The app's own send code runs unchanged; only what it finds behind pywin32 is not the real one.

        CALLED BY:
            → the tests, and from part B on the fixture `outlook` and the practice window

        EDGE CASES HANDLED:
            - A pretend with a method connect(how) → it is called at every attempt to connect, with the
              word EnsureDispatch or Dispatch; what it gives back goes to the app, and so does an error
              it raises
            - A pretend without that method → is handed out itself

        PARAMETERS:
            pretend (Any): the pretend Outlook.

        RETURNS:
            None
        """
        self._pretend = pretend

    def clear(self) -> None:
        """WHAT: No pretend Outlook any more. CALLED BY: tests/conftest.py. RETURNS: Nothing."""
        self._pretend = None

    @property
    def breaches(self) -> list[str]:
        """WHAT: Every attempt to reach Outlook with no pretend in place, in order. RETURNS: A copy."""
        return list(self._breaches)

    def take_breaches(self) -> list[str]:
        """
        WHAT: The same, and empties the record.
        CALLED BY: tests/conftest.py at the end of a test; a check that causes a breach on purpose.
        RETURNS: The attempts, each as `EnsureDispatch(Outlook.Application)`.
        """
        taken, self._breaches = self._breaches, []
        return taken

    def _connect(self, how: str, program: str) -> Any:
        """
        WHAT:
            One attempt to connect: hands out the pretend Outlook, or notes the attempt and refuses.

        WHY ADDED:
            Both ways of the app to connect meet here.

        CALLED BY:
            → the look-alikes of _build_look_alikes()

        EDGE CASES HANDLED:
            - Another program than Outlook is asked for → refused and noted, whatever pretend is in place
            - A worker thread asks that has not called CoInitialize() → refused, as by the real Outlook, whatever
              pretend is in place. The app has had that fault: every email of its run failed. With a pretend that did
              not mind, every check stayed green (tried)

        ASSUMPTIONS:
            - ASSUMPTION(28-12-2026): the window's own thread may ask without that call, because Qt initialises it on
              the real screen. Known of Qt, not tried: nobody asks the real Outlook here.

        PARAMETERS:
            how (str): EnsureDispatch or Dispatch.
            program (str): the name of the program the app asks for.

        RETURNS:
            Any: what the app takes for Outlook. Raises OutlookBlockedError when there is none.
        """
        if self._pretend is None or program != constants.OUTLOOK_PROGRAM:
            self._breaches.append(f"{how}({program})")
            raise OutlookBlockedError(constants.OUTLOOK_REFUSAL)
        is_the_windows_own_thread = threading.get_ident() == threading.main_thread().ident
        if not is_the_windows_own_thread and not getattr(_com, "is_initialised", False):
            raise OutlookBlockedError(constants.COM_NOT_INITIALISED)
        connect = getattr(self._pretend, "connect", None)
        return connect(how) if callable(connect) else self._pretend


_gate: OutlookGate | None = None
_look_alikes: dict[str, types.ModuleType] = {}


def _build_look_alikes(gate: OutlookGate) -> dict[str, types.ModuleType]:
    """
    WHAT:
        Three harmless modules that offer what the app asks pywin32 for, and nothing else.

    WHY ADDED:
        The app loads pywin32 only inside functions, so modules that stand under these names beforehand
        are taken by all of its code, and no line of the app has to be replaced (plan of 0.1, P5).

    CALLED BY:
        → self → install_outlook_stand_ins()

    EDGE CASES HANDLED:
        - CoInitialize() is allowed, and only noted: the app calls it even when it reaches nothing else. The gate asks
          whether a worker thread has called it before it hands out a pretend Outlook
        - `import win32com.client` hands the caller the module win32com, which must therefore carry
          `client` itself; otherwise the app would report an ordinary failed connection
        - Anything else inside pythoncom and win32com is simply not there: the app gets an error, and reaches
          nothing. The other modules of pywin32 (win32api, pywintypes) are the PC's own: see the assumptions of
          install_program_guard()

    PARAMETERS:
        gate (OutlookGate): where every attempt to connect goes.

    RETURNS:
        dict[str, ModuleType]: the modules by their names.
    """
    pythoncom = types.ModuleType("pythoncom", "Look-alike of tests/support/fence.py")
    pythoncom.CoInitialize = _initialise_com

    client = types.ModuleType("win32com.client", "Look-alike of tests/support/fence.py")
    client.gencache = types.SimpleNamespace(
        EnsureDispatch=lambda program, *_rest, **_options: gate._connect(constants.WAY_ENSURE_DISPATCH, program)
    )
    client.Dispatch = lambda program, *_rest, **_options: gate._connect(constants.WAY_DISPATCH, program)

    win32com = types.ModuleType("win32com", "Look-alike of tests/support/fence.py")
    win32com.__path__ = []  # makes it a package, one that holds nothing on the disk
    win32com.client = client
    return dict(zip(constants.OUTLOOK_MODULES, (pythoncom, win32com, client)))


class LookAlikeFinder:
    """
    Stands first among the places where Python looks for a module that is not loaded yet (sys.meta_path), and
    hands out the look-alikes under their three names.

    As long as they stand in sys.modules, Python never asks it. A test that takes them out, to load the app
    afresh or to see it without pywin32, would otherwise let Python find the PC's own pywin32 on the disk:
    nothing was noted, and the test passed (tried).
    """

    @staticmethod
    def find_spec(name: str, _path: Any = None, _target: Any = None) -> importlib.machinery.ModuleSpec | None:
        """WHAT: Says that it has this module. CALLED BY: Python's import. RETURNS: None for all other names."""
        return importlib.machinery.ModuleSpec(name, LookAlikeFinder) if name in _look_alikes else None

    @staticmethod
    def create_module(spec: importlib.machinery.ModuleSpec) -> types.ModuleType:
        """WHAT: Hands out the look-alike itself, never a second one. CALLED BY: Python's import."""
        return _look_alikes[spec.name]

    @staticmethod
    def exec_module(_module: types.ModuleType) -> None:
        """WHAT: Nothing: a look-alike is complete as it is. CALLED BY: Python's import."""


def install_outlook_stand_ins() -> OutlookGate:
    """
    WHAT:
        Puts the look-alikes in the place of pywin32, for the rest of the run.

    WHY ADDED:
        On the development PC the real Outlook is one missed patch away: with it, a check could send
        made-up emails from a real mailbox.

    CALLED BY:
        → tests/conftest.py → when it is loaded, before any code of the app
        → self → apply_practice_fence()

    EDGE CASES HANDLED:
        - Called twice → the same gate, so nothing a test has put into it is lost
        - A test takes the look-alikes out of sys.modules → whoever loads pywin32 then gets them again

    RETURNS:
        OutlookGate: the gate behind the look-alikes.
    """
    global _gate
    if _gate is None:
        _gate = OutlookGate()
        _look_alikes.update(_build_look_alikes(_gate))
        sys.meta_path.insert(0, LookAlikeFinder)
    sys.modules.update(_look_alikes)
    return _gate


def real_outlook() -> ContextManager[None]:
    """
    WHAT:
        For T7 alone: inside `with real_outlook():` the look-alikes are gone, so that the app loads the
        PC's own pywin32; afterwards they are back.

    WHY ADDED:
        T7 must reach the real Outlook, while the rest of the fence stays up (F13).

    CALLED BY:
        → tests/test_office_pc_smoke.py (part E)

    EDGE CASES HANDLED:
        - T7's switch is off → OutlookBlockedError, before anything is taken away
        - A test sets the switch itself, in a run that was started without it → refused as well: nobody has
          looked then whether that run holds T7 alone
        - T7 fails inside → the look-alikes come back all the same

    RETURNS:
        ContextManager[None]: to be used with `with`.
    """
    if not T7_IS_SWITCHED_ON:
        raise OutlookBlockedError(constants.REAL_OUTLOOK_REFUSAL)
    return _look_alikes_out_of_the_way()


@contextlib.contextmanager
def _look_alikes_out_of_the_way() -> Iterator[None]:
    """
    WHAT:
        Takes the look-alikes away, those in sys.modules and the finder that hands them out again, and puts
        both back at the end.

    WHY ADDED:
        real_outlook() must refuse at the call itself, not only when the `with` begins; so the work stands in
        a function of its own.

    CALLED BY:
        → self → real_outlook()

    EDGE CASES HANDLED:
        - Parts of the real pywin32 that were loaded meanwhile (win32com.client.gencache and others) → they go
          too: left behind, they would still be a way to the real Outlook
        - T7 fails inside → everything is put back all the same

    RETURNS:
        Iterator[None]: one turn, for what stands inside the `with`.
    """
    sys.meta_path.remove(LookAlikeFinder)
    for name in constants.OUTLOOK_MODULES:
        sys.modules.pop(name, None)
    try:
        yield
    finally:
        packages = {name.partition(".")[0] for name in constants.OUTLOOK_MODULES}
        for name in [name for name in sys.modules if name.partition(".")[0] in packages]:
            del sys.modules[name]
        sys.meta_path.insert(0, LookAlikeFinder)
        sys.modules.update(_look_alikes)


# =============================================================================
# F5: THE LOOK FOR NEW OUTLOOK
# =============================================================================
_new_outlook_calls: list[str] = []


def install_detect_new_outlook_stand_in() -> list[str]:
    """
    WHAT:
        Puts a function that always answers "no" in the place of detect_new_outlook(). A call is noted and
        never fails a test.

    WHY ADDED:
        The app's own function starts the program `tasklist` and reads the Windows registry as soon as a
        connection has failed, so what a check sees would depend on the PC it runs on.

    CALLED BY:
        → tests/conftest.py → when it is loaded, and before every test
        → self → apply_practice_fence()

    CALLS:
        → core/outlook_sender.py and ui/tab_send.py → their name detect_new_outlook

    EDGE CASES HANDLED:
        - The function goes by two names, because ui/tab_send.py imports it by name: each one gets a
          stand-in that notes under which name it was asked
        - A test has loaded the app anew → the stand-ins stood on the modules of before, and the app's own
          function ran in the next, harmless test (tried); so they are put in place before every test
        - A test has taken a package out of sys.modules, but not its parts → each part is asked for by its whole
          name. The package that Python loads anew does not know a part that was loaded before, and as
          `core.outlook_sender` it was not found: every later test ended in an error (tried). That holds for the
          fence alone: a later test that says `core.outlook_sender` itself, or patches by that name, is still red.
          So a test takes such a package out by monkeypatch.delitem(), and pytest puts it back
        - Called twice → the same list

    RETURNS:
        list[str]: the calls, each as the module that asked (core.outlook_sender or ui.tab_send).
    """

    def answer_no_for(module_name: str) -> Callable[[], bool]:
        """WHAT: One stand-in, for one of the two names. RETURNS: The function."""

        def answer_no() -> bool:
            """WHAT: Notes the call and says that this PC has no New Outlook. RETURNS: False."""
            _new_outlook_calls.append(module_name)
            return False

        return answer_no

    for module_name in ("core.outlook_sender", "ui.tab_send"):
        importlib.import_module(module_name).detect_new_outlook = answer_no_for(module_name)
    return _new_outlook_calls


# =============================================================================
# F6: OTHER PROGRAMS
# =============================================================================
_refused_programs: list[str] = []
_program_guard_stands = False
_small_copy = threading.local()  # `is_starting` is True in the thread in which SmallCopy starts a program


def _refuse_programs(event: str, details: tuple[Any, ...]) -> None:
    """
    WHAT:
        Python calls this before every step of a kind it reports (its "audit events"). When the step would
        start a program, the command is noted as one text and refused with an OSError.

    WHY ADDED:
        It lies beneath every way Python has to start a program. A stand-in in the place of
        subprocess.Popen does not: multiprocessing went past it, a Python without any fence ran, and its
        test passed (tried).

    CALLED BY:
        → Python itself, from install_program_guard() on

    EDGE CASES HANDLED:
        - SmallCopy starts a program, in this same thread → let through
        - A command given as a list → noted as subprocess.list2cmdline writes it
        - Python names no program → refused and noted all the same

    PARAMETERS:
        event (str): what Python is about to do, such as subprocess.Popen.
        details (tuple): what it reports with it; constants.py says where the command stands.

    RETURNS:
        None. Raises OSError when a program would be started: the app then sees what it sees when Windows
        itself cannot start one.
    """
    place_of_command = constants.EVENTS_THAT_START_A_PROGRAM.get(event)
    if place_of_command is None or getattr(_small_copy, "is_starting", False):
        return
    command = details[place_of_command] or "a program without a name"
    text = os.fsdecode(command) if isinstance(command, (str, bytes, os.PathLike)) else subprocess.list2cmdline(command)
    _refused_programs.append(text)
    raise OSError(constants.PROGRAM_REFUSAL.format(command=text))


def install_program_guard() -> list[str]:
    """
    WHAT:
        From now on every call to start another program is noted and refused with an OSError.

    WHY ADDED:
        A program started by a test has no fence of its own: `main.py`, started as a program, would use
        the data folder beside the code and the real Outlook. The app starts `tasklist` and `explorer`
        today; a later version may open a file or a folder by os.startfile.

    CALLED BY:
        → tests/conftest.py → when it is loaded

    CALLS:
        → self → _refuse_programs(), handed to Python itself

    EDGE CASES HANDLED:
        - Called twice → the same list, and still one guard
        - A test undoes its patches, or loads the module subprocess anew → the guard stands: Python has no
          way to take it away again

    ASSUMPTIONS:
        - Neither pytest nor the app's packages start a program during a run (plan of 0.1, F6).
        - Nobody starts one by Qt's QProcess, which Python does not see, or by a call into Windows itself
          through ctypes or pywin32's win32api. The app uses none of them (looked through on 27-12-2026).

    RETURNS:
        list[str]: the refused commands, each as one text. A check that has a program refused on purpose
        empties it.
    """
    global _program_guard_stands
    if not _program_guard_stands:
        sys.addaudithook(_refuse_programs)
        _program_guard_stands = True
    return _refused_programs


@contextlib.contextmanager
def small_copy_starts_a_program() -> Iterator[None]:
    """
    WHAT: Inside `with small_copy_starts_a_program():` this thread may start a program.
    WHY ADDED: The one exception of F6. What SmallCopy starts runs in a copy with a fence of its own.
    CALLED BY: tests/support/small_copy.py → SmallCopy._start(), and nobody else
    RETURNS: Nothing; to be used with `with`.
    """
    _small_copy.is_starting = True
    try:
        yield
    finally:
        _small_copy.is_starting = False


# =============================================================================
# F9: WHAT IS STILL TO BE DONE AT THE END OF A TEST
# =============================================================================
_handed_in: list[Callable[[], None]] = []


def at_end_of_test(action: Callable[[], None]) -> None:
    """
    WHAT:
        Hands in something to be done straight after the body of the test that is running, before the
        fence looks at its records; also when the body has failed.

    WHY ADDED:
        A fixture's own end comes after pytest has judged the body. A window or a worker thread must be
        finished before that, or it is chance what the fence sees (plan of 0.1, F9 and P36).

    CALLED BY:
        → any test or helper that starts something; from part B on AppHarness.start

    EDGE CASES HANDLED:
        - Several are handed in → done one after the other, the newest first
        - An action raises → the test fails, and the others are done all the same
        - After the test nothing is left: no action ever reaches the next one

    PARAMETERS:
        action (Callable[[], None]): what is to be done.

    RETURNS:
        None
    """
    _handed_in.append(action)


def do_what_was_handed_in() -> list[str]:
    """
    WHAT:
        Does everything handed in with at_end_of_test(), the newest first, and forgets it.

    WHY ADDED:
        The one place where the ends of a test are done, so that no error of one stops the others.

    CALLED BY:
        → tests/conftest.py → after the body of every test, and once more at the very end

    EDGE CASES HANDLED:
        - An action hands in another one → that one is done next
        - pytest.fail() inside an action is no ordinary Exception → caught like any other error
        - The person stops the run (Ctrl+C) → goes through at once

    RETURNS:
        list[str]: for every action that failed, Python's own report of the error.
    """
    failures = []
    while _handed_in:
        action = _handed_in.pop()
        try:
            action()
        except (KeyboardInterrupt, SystemExit):
            raise
        except BaseException:
            failures.append(traceback.format_exc())
    return failures


def note_every_worker() -> dict[int, weakref.ref]:
    """
    WHAT:
        From now on every worker thread of Qt is noted when somebody asks for its method start().

    WHY ADDED:
        At the end of a test somebody must know which workers it has left at work. Qt has no list of them, and one
        that has only just been started runs no code yet by which it could be found (tried).

    CALLED BY:
        → tests/conftest.py → when it is loaded

    EDGE CASES HANDLED:
        - start() is joined to a signal, which hands it a word of its own → whoever asks gets Qt's own method, so it
          does what it does in the app. With a function of Python in its place the worker never began (tried)
        - Somebody lets go of a worker that has not begun its work yet → the note does not keep it alive: Qt ends
          the program then, as it would end the app. Once its work has begun, Python itself keeps it (both tried)
        - A test undoes its patches → the noting goes on: it is a plain assignment

    ASSUMPTIONS:
        - A worker is started by its own start(), as everywhere in the app. Not noted: `QThread.start(worker)`, also
          when a test calls it in a function of its own that counts the starts; and a worker that was joined to a
          signal in one test and is started by that signal in a later one.

    RETURNS:
        dict[int, weakref.ref]: one weak reference for each, in order; tests/conftest.py empties it before each test.
    """
    from PyQt5.QtCore import QThread

    workers: dict[int, weakref.ref] = {}
    getattr(QThread, "start")  # PyQt fills a class in only when something of it is asked for
    qts_own = vars(QThread)["start"]

    class NotedStart:
        """Stands in the place of QThread.start."""

        def __get__(self, worker: QThread | None, kind: type | None = None) -> Any:
            """WHAT: Notes the worker, and hands out Qt's own method. CALLED BY: Python. RETURNS: That method."""
            if worker is not None:
                workers[id(worker)] = weakref.ref(worker)  # each once, however often somebody asks
            return qts_own.__get__(worker, kind)

    QThread.start = NotedStart()
    return workers


# =============================================================================
# F8: ERRORS THAT NOBODY CAUGHT
# =============================================================================
@contextlib.contextmanager
def uncaught_errors_noted() -> Iterator[list[str]]:
    """
    WHAT:
        Holds Python's two hooks for uncaught errors and notes what arrives there.

    WHY ADDED:
        An error raised inside a button's code never reaches the test that clicked it: PyQt hands it to
        sys.excepthook, and ends the whole program when nobody has put a hook there (spike SP2).

    CALLED BY:
        → tests/conftest.py → around every test, from the clearing away of what earlier tests have left

    EDGE CASES HANDLED:
        - An error in the run() of a QThread arrives at sys.excepthook, one in a plain Python thread at
          threading.excepthook → both are held
        - Only the text is kept: with the error itself, a whole window could stay alive
        - SystemExit in a plain thread is the thread's own way to end → not an error, as in Python

    RETURNS:
        Iterator[list[str]]: the list that fills up, one report for each error.
    """
    noted: list[str] = []

    def note(error_type: type[BaseException], error: BaseException | None, trace: types.TracebackType | None) -> None:
        """WHAT: Keeps Python's own report of the error. CALLED BY: sys.excepthook. RETURNS: Nothing."""
        noted.append("".join(traceback.format_exception(error_type, error, trace)))

    def note_from_thread(arguments: threading.ExceptHookArgs) -> None:
        """WHAT: The same for a plain Python thread. CALLED BY: threading.excepthook. RETURNS: Nothing."""
        if not issubclass(arguments.exc_type, SystemExit):
            note(arguments.exc_type, arguments.exc_value, arguments.exc_traceback)

    earlier_hooks = sys.excepthook, threading.excepthook
    sys.excepthook, threading.excepthook = note, note_from_thread
    try:
        yield noted
    finally:
        sys.excepthook, threading.excepthook = earlier_hooks


# =============================================================================
# F10: THE QT APPLICATION, WHICH ALL TESTS SHARE
# =============================================================================
def reset_application() -> None:
    """
    WHAT:
        Takes off the shared Qt application what the tests before have left there: windows that only wait to
        be deleted, the theme manager and its style sheet, and what was copied to the clipboard.

    WHY ADDED:
        All of it outlives the test that made it and would change what the next one sees.

    CALLED BY:
        → tests/conftest.py → before every test, while uncaught_errors_noted() holds Python's hooks: a window
          that is deleted here, or listens to the clipboard, may still run its own code

    CALLS:
        → utils/theme_manager.py → its kept manager `_theme_manager`

    EDGE CASES HANDLED:
        - Python's own clean-up happens to run in a worker thread and finds a window of an earlier test there
          → PyQt only marks it for deletion, and processEvents() never carries that out (tried). Hundreds of
          such windows made one style sheet take half a minute
        - Off-screen the clipboard is one inside this program: the person's own is not touched
        - A test has taken the package `utils` out of sys.modules → as in install_detect_new_outlook_stand_in()

    RETURNS:
        None; without a Qt application there is only the theme manager to let go of.
    """
    from PyQt5.QtCore import QCoreApplication, QEvent, QMimeData
    from PyQt5.QtWidgets import QApplication

    importlib.import_module("utils.theme_manager")._theme_manager = None
    application = QApplication.instance()
    if application is None:
        return
    QCoreApplication.sendPostedEvents(None, QEvent.DeferredDelete)
    application.clipboard().setMimeData(QMimeData())
    if application.styleSheet():
        application.setStyleSheet("")


# =============================================================================
# FOR THE PROOFS, AND FOR THE PRACTICE WINDOW
# =============================================================================
def fingerprint(folder: Path) -> dict[str, tuple[int, str]]:
    """
    WHAT:
        Size and SHA-256 of every file in a folder and its subfolders.

    WHY ADDED:
        Two fingerprints that are equal prove that no file was added, removed or changed by one byte.

    CALLED BY:
        → tests/test_safety_net_fence.py; from part C on the check of contract C2

    EDGE CASES HANDLED:
        - The folder is not there → FileNotFoundError. An empty answer would equal any other empty answer,
          and the proof could not fail
        - An empty folder leaves no trace in the answer: where a folder must not appear, the check looks
          for it by name

    PARAMETERS:
        folder (Path): the folder.

    RETURNS:
        dict[str, tuple[int, str]]: by the path of each file inside the folder, written with "/".
    """
    folder = Path(folder)
    if not folder.is_dir():
        raise FileNotFoundError(f"No such folder: {folder}")
    contents = {path: path.read_bytes() for path in sorted(folder.rglob("*")) if path.is_file()}
    return {
        path.relative_to(folder).as_posix(): (len(content), hashlib.sha256(content).hexdigest())
        for path, content in contents.items()
    }


def apply_practice_fence(folder: Path) -> OutlookGate:
    """
    WHAT:
        What the practice window calls once it has its Qt application: refuses to start beside a real data
        folder, then moves the data names, the log, Outlook and the look for New Outlook. Creates nothing.

    WHY ADDED:
        The practice window runs outside pytest, so tests/conftest.py does not protect it (P3).

    CALLED BY:
        → tests/manual/practice_window.py (part E)

    CALLS:
        → self → refuse_if_real_data_folder_exists(), point_data_folder_at(), reset_app_logger(),
          install_outlook_stand_ins(), install_detect_new_outlook_stand_in()

    EDGE CASES HANDLED:
        - The refusal comes before anything is touched

    ASSUMPTIONS:
        - The guards for other programs and for boxes are left out on purpose: a person sits before that
          window, and its boxes, file windows and Explorer are the real ones (plan of 0.1, 10.11).
        - The practice window has made its Qt application before, as main.py does: this call loads the app, and
          what a module of the app makes at its top may need one. Only a program that then calls main.main() makes
          none: main.main() makes its own, and with two of them the program mostly dies at its end (tried).

    PARAMETERS:
        folder (Path): the data folder of the practice window.

    RETURNS:
        OutlookGate: the gate, for the window's own pretend Outlook.
    """
    refuse_if_real_data_folder_exists()
    point_data_folder_at(folder)
    reset_app_logger()
    gate = install_outlook_stand_ins()
    install_detect_new_outlook_stand_in()
    return gate
