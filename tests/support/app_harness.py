"""
FILE: tests/support/app_harness.py

PURPOSE: Drives the real main window of the app in the place of a person, and reads what a person would see.

CONTAINS:
- AppHarness          — the driver of one window, in this order: starting and getting ready; the Send tab; the other
                        tabs and the menu; what stands in the window; ends and stories
- ProgressSaveSwitch  — makes the saves of the progress file fail, and no other; also for the practice window
- _StandIns           — the driver's own stand-ins at four places of the app, one set for all windows of a test, and
                        those that keep the workers of a window that has ended away from the saved files
- _Run                — what the driver keeps about one run
What sub-phase 1.1 has brought stands below under a heading of its own.

DEPENDS ON:
- the app itself, loaded only when a window is built → ui/main_window.py, core/, utils/file_utils.py, config.py
- tests/support/hold.py          → Hold, and every wait
- tests/support/fake_outlook.py  → the pretend Outlook, the letter as plain text
- tests/support/dummy_office.py  → the made-up campaigns of ready_to_send()
- tests/support/dialog_guard.py  → the boxes; the driver announces those that its own names bring
- tests/support/fence.py         → the gate to Outlook, the end of a test (F9)
- tests/support/constants.py     → titles, captions, time limits

USED BY:
- tests/conftest.py → the fixture `app`
- the tests; tests/manual/practice_window.py (part E) → ProgressSaveSwitch alone

HOW IT WORKS:
- It uses the window's own methods and widgets, and clicks real buttons. A name that announces a box says so here;
  the test does not announce that one a second time. Every other box is announced by the test, before the step that
  brings it.
- Every path goes to the app with "/", as Qt hands it over. The files the app itself finds in a client folder come
  back with "\\".
- Every wait lets the window work and ends after 5 seconds with a message that says what was waited for. Of readings
  that start each other each one gets these 5 seconds; after ten in a row the driver gives up.
- A mistake of a test (a button nobody could click, a heading that is not offered) is an AssertionError at once. The
  driver does only what a person could do at that moment: a box, a tab, a menu or a table that is hidden or greyed out
  counts too. So a check notices what the app holds back, and files are chosen before their switch is taken off.
- A restart gives back a new driver: write `app = app.restart("yes")`. The old one can still be read, which says nothing
  about the new window; a click, or any other step in it, is an AssertionError. To do something while the app is closed,
  close it by close_normally(); then restart() only starts it again.
- The end of a test is done by the driver itself: finish().

WHAT A CHECK HAS TO KNOW:
- The window is not shown before a restart: isVisible() is always False. Ask isHidden(), or buttons().
- A hold is asked for before the click that brings the worker there. Then come wait_until_reached(), what is to be
  looked at or done meanwhile, release(), and at once the wait for the end: wait_run_end() announces the box itself, so
  it comes straight after the click or the release() that lets the run end.
- Where the box may come inside the click already (contract C11), the test announces it before the click and says
  wait_run_end(box=None).
- Mailboxes are set (outlook.accounts) before the window connects; refusals, ticks and another letter after
  ready_to_send(), and then open_send_tab() again, for emails() holds what was put together there. From 1.1 on a click
  on a send button puts the emails together once more: a check of that does not open the tab again.
- Holds, refusals, items and threads belong to the test, not to one window: they go on over a restart.
- Of two runs that go at the same time, in two windows or in one, one stands parked while the end of the other is waited
  for. The driver knows the box at the end by its title alone, and takes the first `Complete` that comes for its own,
  whichever run it belongs to. Where neither may be parked, the test announces both boxes before the clicks, waits for
  each run by wait_run_end(box=None, worker=...) and then looks at both boxes. Such runs save one and the same progress
  file, and a save may fail for that.
- A check that wants to see a wait in vain shortens constants.WAIT_SECONDS, by its monkeypatch. The end of its window
  keeps its own 5 seconds.
- A stand-in of the test's own at one of the driver's four places (see _StandIns) is put in place after the fixture
  `app`, by the same monkeypatch, and calls what it finds there. A check of those four themselves works without `app`:
  then the app's own functions are in place, and a pause between two emails really lasts.
- set_up(), ticked(), columns(), emails() and session() tell what the app holds; whether the screen shows it is another
  question. What a person sees is read by ticked(on_screen=True), preview(), buttons(), the texts and the lines.

SINCE SUB-PHASE 1.1 (its plan, Section 10.1). What is new, and how a check uses it:
- RESUME AND RETRY ASK. click_resume() and click_retry() announce `Confirm Resume` and `Confirm Retry`, in Preview mode
  too, with Yes unless the check says "no". answer=None where the click ends in another box, which the check announces:
  `Resume Failed`, `Nothing to Retry`, `Please Wait`, `No emails ...`. `Not Started` comes only after the Yes.
- FAILED CLIENTS ARE LEFT, AND ANOTHER LIST IS OPENED. load_list(), browse_list(), refresh_list(), apply_start(),
  choose_sheet() and ready_to_send() have a parameter `answer` for the question `Failed Emails Left`; left out, that
  question must not come. new_session() and load_profile() need nothing new: their own question only has a longer text.
  load_list() now really drops the file on the tab; with wait=False it is the dropped file and nothing else.
- SOMETHING HAPPENS WHILE A BOX STANDS OPEN. dialogs.answer(title, "yes", meanwhile=do_this). A box that a name of the
  driver would announce is then announced by the check, and that name is told so: click_start(answer=None),
  wait_run_end(box=None). In do_this the driver can be used as anywhere else, wait_run_end() included.
- CLOSING DURING A RUN. After a Yes the window stays until the run has ended, and closes by itself. close_normally() and
  restart() see to all of it: they let go whoever of this window stands at a hold, and wait. When it is the last email
  that is in hand, the box of the run's end comes first, and the check announces it. To look at closing itself:
      dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
      assert not app.window.close()          # it stays, and nobody is let go
      ...                                    # look at the window, then hold.release()
      assert app.wait_until_closed() == []   # nobody of it was at work any more in the moment in which it closed
      app = app.restart("yes")               # it is closed already: this only starts the app again
  app.hold_after_result("run").release_soon() before the click on Start: otherwise the thread of the run may have ended
  by luck, and a wait for it that the app has forgotten is not seen. has_closed says whether a close was accepted.
  close_wait_runs and fire_close_wait() are the clock of 30 seconds.
  After the second Yes the app calls the window's `_end_program()`, which here only says ended_at_once: the window is
  dead from then on, as after kill_and_restart(), and that is also the way to go on.
- A THREAD THAT HAS TOLD ITS RESULT STILL RUNS FOR A MOMENT. hold_after_result("run"), and so for "test email",
  "connection", "workbook" and "folder", makes that moment last. The app has to wait for such a thread, as soon as it
  takes the result in or only in the next step (the plan leaves it open); meanwhile its window stands still, and the
  check with it. So the check says app.hold_after_result("folder").release_soon() at once: then the thread goes by
  itself, a moment after it has got there. Straight after the next step it looks whether the old worker still runs: one
  that the app throws away too early ends the program in the office, but not here, where the driver keeps them all. The
  other way round, a thread that has ended while the window has not heard of it yet: worker.wait(5000), Qt's own wait.
- OUTLOOK HAS ANSWERED, AND THE APP IS STILL NOTING IT DOWN. hold_next_save(), asked for in the middle of a run.
- A CLIENT FOLDER THAT IS HALF READ COUNTS FOR NOTHING. So how far a held reading has got is not seen in the emails but
  read from files_taken_in().
- buttons() also names `refresh`, the one beside "Send from". The standard starts of a stopped run and of one with
  failures wait for the boxes of Preview mode when that is ticked.

WHAT THE DRIVER TAKES FOR GRANTED OF THE APP:
- The question and the start of a run come before the click is over, with no timer and no worker in between; and every
  pause the app asks for by _interruptible_sleep lies between two emails. A moment before a second try of a save (1.3)
  is waited in another way, or park_at_pause() and pauses() count it.
- The workers keep the names of version 1.8.0, as classes (constants.WORKERS_OF_THE_APP) and as attributes of their tab
  (_send_worker, _test_worker, _init_worker, _load_worker, _scan_worker), and tell their result as the last thing in
  run(). The Send tab keeps its emails in _emails, and Compose its short clock in _change_timer.
- The 30 seconds of closing are kept by one QTimer of config.CLOSE_WAIT_SECONDS that the window holds, as its child or
  as an attribute; and the sudden end goes through the window's own method `_end_program()`.

FOR LATER VERSIONS OF THE APP (tried with rough ones: plan of 0.1, 16.8):
- 1.2: run_record() and ProgressSaveSwitch alone know in which file a run is saved, and click_start() must learn the
  question about an unfinished run. The new module says `from utils import file_utils` at its top and saves by
  file_utils.write_json_atomic(...): imported by its own name, that function would be out of the switch's reach. If a
  closed record is removed, run_record() gives the last content that went through the switch, and finds the rows by the
  emails of the runs (run.worker.emails): nothing lies on the disk then, and the screen may hold another list.
- A new kind of worker is cut off with its window like the others, if the window or one of its tabs holds it as an
  attribute (_note_workers). wait_for_reads() knows the two readings of today, and no other.

CHANGE LOG:
| Date       | Change  | Why                                                                        |
|------------|---------|----------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B: checks of the real window, whatever the PC's speed  |
| 28-12-2026 | Changed | What a checker for steadiness found (points 135, 137, 138, 140, 142): an   |
|            |         | old window does nothing any more, no wait is without an end, and every     |
|            |         | worker ends with its window                                                |
| 28-12-2026 | Changed | What three checkers found (plan of 0.1, 16.8): it does only what a person  |
|            |         | could do, tells of every work nobody waited for, and keeps a dead window   |
|            |         | from the saved files in whatever way it saves                              |
| 02-01-2027 | Changed | Sub-phase 1.1, Section 10.1 of its plan: the new questions are answered, a |
|            |         | window may close by itself later, and a thread can be held behind its      |
|            |         | result, so that the driver hides no wait the app has forgotten             |
"""

# Group 1: Python standard library
import contextlib
import importlib
import json
import os
import re
import threading
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

# Group 2: Third-party libraries
from PyQt5.QtCore import QCoreApplication, QEvent, QMimeData, QObject, QPointF, Qt, QThread, QTimer, QUrl
from PyQt5.QtGui import QCloseEvent, QDragEnterEvent, QDropEvent
from PyQt5.QtWidgets import (
    QAbstractButton,
    QAction,
    QApplication,
    QComboBox,
    QGroupBox,
    QLabel,
    QLineEdit,
    QListWidget,
    QSpinBox,
    QTextEdit,
    QWidget,
)

# Group 3: This project's modules
from support import constants, fence
from support.dialog_guard import DialogGuard, ShownDialog
from support.dummy_office import DummyOffice, whole_mapping
from support.fake_outlook import FakeOutlook, plain_text
from support.hold import Hold, let_the_window_work, wait_until


# =============================================================================
# THE SWITCH FOR SAVES THAT FAIL
# =============================================================================
class ProgressSaveSwitch:
    """
    While it is on, every save of the progress file fails as Windows itself lets one fail, and nothing is written.
    Every other save goes through. The app's own code around the save runs as always. For the driver it also knows at
    which hold the next save of that file waits (AppHarness.hold_next_save).
    """

    def __init__(self, genuine: Callable[..., None], is_turned_away: Callable[[], bool]) -> None:
        """WHAT: A switch that is off. CALLED BY: install(). PARAMETERS: genuine: the app's own function."""
        self._genuine = genuine
        self._is_turned_away = is_turned_away
        self._is_on = False
        self._times: int | None = None
        self.holds: list[Hold] = []  # those nobody has come to yet, each for one save of the progress file
        self._stand_in = self._write_json_atomic  # one object, so that put_back() knows its own

    @classmethod
    def install(
        cls, put: Callable[..., None] = setattr, is_turned_away: Callable[[], bool] = lambda: False
    ) -> "ProgressSaveSwitch":
        """
        WHAT:
            Puts one function in the place of utils.file_utils.write_json_atomic, by which the app saves the progress,
            the session, the saved lists and the preferences.

        WHY ADDED:
            G71: today a save that fails is only written into the log.

        CALLED BY:
            → self → _StandIns, with the setattr of the test's monkeypatch
            → tests/manual/practice_window.py (part E), with nothing: there put_back() ends it

        EDGE CASES HANDLED:
            - Each part of the app looks the function up when it saves → the switch also holds for objects that were
              built before it

        PARAMETERS:
            put (Callable): put(module, name, function).
            is_turned_away (Callable[[], bool]): for the driver: whether the thread that saves belongs to a window that
                has ended. Such a save is passed over without a word.

        RETURNS:
            ProgressSaveSwitch: off.
        """
        from utils import file_utils

        switch = cls(file_utils.write_json_atomic, is_turned_away)
        put(file_utils, "write_json_atomic", switch._stand_in)
        return switch

    def turn(self, on: bool, times: int | None = None) -> None:
        """
        WHAT: Switches it on or off, for every window alike.
        CALLED BY: AppHarness.fail_progress_saves(), the practice window
        PARAMETERS: times (int | None): how many saves of the progress file fail, then it is off by itself; None: all.
        RETURNS: Nothing.
        """
        self._times = times
        self._is_on = on

    @property
    def fails(self) -> bool:
        """WHAT: Whether the next save of the progress file will fail. CALLED BY: the tests, the practice window."""
        return self._is_on and self._times != 0

    def put_back(self) -> None:
        """WHAT: The app's own function is back in its place. Twice does no harm. CALLED BY: the practice window."""
        from utils import file_utils

        if file_utils.write_json_atomic is self._stand_in:
            file_utils.write_json_atomic = self._genuine

    def _write_json_atomic(self, path: Any, data: Any, **json_options: Any) -> None:
        """
        WHAT:
            Stands in the place of the app's own function of this name.

        CALLED BY:
            → the app, at every save but those of a template, a profile and the theme

        EDGE CASES HANDLED:
            - The switch is on, but it is another file → the app's own function
            - A save of a window that has ended, also while it stood at a hold → not made (AppHarness.kill_and_restart)

        RETURNS:
            None. Raises PermissionError for the progress file while the switch is on; not even a `.tmp` is left.
        """
        import config

        is_progress = Path(path).name == config.CHECKPOINT_FILE
        if is_progress and self.holds and not self._is_turned_away():
            self.holds.pop(0).stop_here()
        if self._is_turned_away():
            return
        if self.fails and is_progress:
            if self._times is not None:
                self._times -= 1
            raise PermissionError(constants.REFUSED_SAVE)
        self._genuine(path, data, **json_options)


# =============================================================================
# THE DRIVER'S OWN STAND-INS
# =============================================================================
@dataclass(eq=False)
class _Run:
    """One run of a window: its worker, the length of every pause it has asked for, and the pauses it is held at."""

    worker: QThread
    parks: dict[int, Hold]
    pauses: list[int] = field(default_factory=list)
    was_waited_for: bool = False  # to its end, by the test: from then on the app may not say that it goes


class _StandIns:
    """
    The four places of the app at which the driver stands, one set for all windows of a test: the pause between two
    emails, the save of the progress file, the reading of a workbook and the reading of a client folder. And beneath the
    saves, for a window that has ended alone, Python's own ways to replace, rename and remove a file. Since 1.1 also the
    window's own way to end the program at once; and the end of a worker, but only where a test asks for it.
    """

    in_place: "_StandIns | None" = None  # those of the test that is running

    def __init__(self, monkeypatch: Any) -> None:
        """
        WHAT:
            Puts the stand-ins in place, by the test's own monkeypatch.

        WHY ADDED:
            Undone with the test's own patches, in the reverse order: put back in another way, one of them stayed in
            place, and tests that have nothing to do with the driver were red later (tried).

        CALLED BY:
            → self → of_this_test()

        CALLS:
            → core/outlook_sender.py, core/excel_handler.py, core/attachment_matcher.py, utils/file_utils.py

        EDGE CASES HANDLED:
            - The pause is a static method: a plain function would get the sender as its first word, and the run would
              end in `Send Error` after its first email ([19], M2)

        PARAMETERS:
            monkeypatch (Any): that of the test.
        """
        from core import attachment_matcher
        from core.excel_handler import ExcelHandler
        from core.outlook_sender import OutlookSender

        self.monkeypatch = monkeypatch
        self.drivers: list[AppHarness] = []
        self.holds: list[Hold] = []  # every hold of the driver, used or not
        self.next_loads: list[Hold] = []
        self.next_scans: list[tuple[int, Hold]] = []
        self.after_results: dict[str, list[Hold]] = {}  # those nobody has come to yet, by the kind of worker
        self.files_taken_in: list[str] = []  # by the newest reading of a client folder
        self.workbook_threads: list[int] = []
        self.folder_threads: list[int] = []
        self.cut_off: list[QThread] = []  # the workers of windows that have ended

        monkeypatch.setattr(OutlookSender, "_interruptible_sleep", staticmethod(self._pause))
        self.saves = ProgressSaveSwitch.install(monkeypatch.setattr, is_turned_away=self.is_asked_by_a_dead_worker)
        for name in ("load_file", "load_file_with_offset"):
            monkeypatch.setattr(ExcelHandler, name, self._that_can_wait(getattr(ExcelHandler, name)))
        scan = self._scan_that_can_wait(attachment_matcher.scan_directory)
        monkeypatch.setattr(attachment_matcher, "scan_directory", scan)
        remove = os.remove
        for name in ("replace", "rename", "remove", "unlink"):
            monkeypatch.setattr(os, name, self._kept_from_the_dead(getattr(os, name), remove))

    @classmethod
    def of_this_test(cls, monkeypatch: Any) -> "_StandIns":
        """
        WHAT: The stand-ins of the test that is running; puts them in place for its first window.
        WHY ADDED: A second window, or one after a restart, shares the holds and the switch with the first.
        CALLED BY: AppHarness.start()
        RETURNS: One set for each monkeypatch, so one for each test.
        """
        if cls.in_place is None or cls.in_place.monkeypatch is not monkeypatch:
            cls.in_place = cls(monkeypatch)
        return cls.in_place

    def new_hold(self, name: str) -> Hold:
        """WHAT: One more hold of the driver. CALLED BY: AppHarness. RETURNS: Hold."""
        hold = Hold(name)
        self.holds.append(hold)
        return hold

    def hold_after_result(self, work: str) -> Hold:
        """
        WHAT:
            One more hold behind the result of this kind of worker. When it is the first, run() of that kind gets its
            stand-in.

        CALLED BY:
            → AppHarness.hold_after_result()

        EDGE CASES HANDLED:
            - Nobody asks for it → the workers stay the app's own. So when a later version gives one another name, only
              the checks that hold this kind hear of it

        RETURNS:
            Hold
        """
        hold = self.new_hold(f"hold_after_result({work})")
        if work not in self.after_results:
            module, name = constants.WORKERS_OF_THE_APP[work]
            kind, waiting = getattr(importlib.import_module(module), name), []
            self.after_results[work] = waiting
            self.monkeypatch.setattr(kind, "run", self._run_that_can_wait(kind.run, waiting))
        self.after_results[work].append(hold)
        return hold

    def all_holds(self) -> list[Hold]:
        """WHAT: Every hold of this test, those of the pretend Outlook too. CALLED BY: self, AppHarness."""
        outlooks = {id(driver.outlook): driver.outlook for driver in self.drivers}
        return self.holds + [hold for outlook in outlooks.values() for hold in outlook.holds()]

    def where_it_stands(self, worker: QThread) -> Hold | None:
        """WHAT: The hold at which this worker stands now, if any. CALLED BY: AppHarness. RETURNS: Hold or None."""
        return next((hold for hold in self.all_holds() if hold.is_holding(worker)), None)

    def is_asked_by_a_dead_worker(self) -> bool:
        """WHAT: Whether the running thread is a worker of a window that has ended. CALLED BY: the stand-ins."""
        asking = QThread.currentThread()
        return any(worker is asking for worker in self.cut_off)

    def may_be_held(self, worker: QThread, holds: Iterable[Hold]) -> bool:
        """
        WHAT: Whether this worker stands at a hold, or one of these is still set and nobody has come to it yet.
        WHY ADDED: Such a worker gets no further, so nothing of its end is left to chance.
        CALLED BY: AppHarness._nobody_waited_for()
        PARAMETERS: holds (Iterable[Hold]): those to which work of its kind can come.
        RETURNS: True or False.
        """
        return self.where_it_stands(worker) is not None or any(hold.is_set and not hold.reached for hold in holds)

    # -------------------------------------------------------------------------
    # The stand-ins
    # -------------------------------------------------------------------------
    def _pause(self, seconds: int, cancel_check: Any = None) -> None:
        """
        WHAT:
            In the place of OutlookSender._interruptible_sleep: notes how long the pause was to be, and waits only
            where a test has asked for it.

        WHY ADDED:
            The delay cannot go below one second, so eight emails would take seven (plan of 0.1, P8).

        CALLED BY:
            → the app, in the worker thread, after every email but the last

        EDGE CASES HANDLED:
            - The sender is used without a window, by a check of its own → nothing is noted
            - Two runs go at the same time → each is known by its worker; a hold stops only the run it was set for

        RETURNS:
            None. The app looks at Cancel after it, as after its own pause.
        """
        if self.is_asked_by_a_dead_worker():
            return
        asking = QThread.currentThread()
        run = next(filter(None, (driver._run_of(asking) for driver in list(self.drivers))), None)
        if run is None:
            return
        run.pauses.append(seconds)
        hold = run.parks.pop(len(run.pauses), None)
        if hold is not None:
            hold.stop_here()

    def _that_can_wait(self, genuine: Callable[..., tuple[bool, str]]) -> Callable[..., tuple[bool, str]]:
        """
        WHAT:
            Makes the stand-in for one of the two ways in which the app reads a workbook.

        CALLED BY:
            → self → __init__()

        EDGE CASES HANDLED:
            - A hold is set → the reading waits before anything of it is done; the app's own reader is not emptied yet
            - Its window ends meanwhile → it is not read any more

        RETURNS:
            Callable: with the words of the app's own function.
        """

        def load(reader: Any, *arguments: Any, **named: Any) -> tuple[bool, str]:
            """WHAT: One reading of a workbook. CALLED BY: the app, in a worker thread. RETURNS: The app's answer."""
            if self.is_asked_by_a_dead_worker():
                return False, constants.CUT_OFF
            self.workbook_threads.append(threading.get_ident())
            if self.next_loads:
                self.next_loads.pop(0).stop_here()
                if self.is_asked_by_a_dead_worker():
                    return False, constants.CUT_OFF
            return genuine(reader, *arguments, **named)

        return load

    def _scan_that_can_wait(self, genuine: Callable[..., Iterator[tuple]]) -> Callable[..., Iterator[tuple]]:
        """
        WHAT:
            Makes the stand-in for the reading of a client folder, which hands out one file after the other.

        CALLED BY:
            → self → __init__()

        EDGE CASES HANDLED:
            - A hold is set → the files come in the order of their names, capitals ignored: Windows promises no order,
              and the app sorts nothing. So "the first three files" are the same everywhere. Without a hold the files
              come as Windows lists them
            - The folder has fewer files than the hold wants → it waits at the end
            - Its window ends meanwhile → no more files come

        RETURNS:
            Callable: with the words of the app's own function.
        """

        def scan(*arguments: Any, **named: Any) -> Iterator[tuple]:
            """WHAT: One reading of a folder. CALLED BY: the app, in a worker thread. RETURNS: Path, name and size."""
            if self.is_asked_by_a_dead_worker():
                return
            self.folder_threads.append(threading.get_ident())
            taken_in: list[str] = []
            self.files_taken_in = taken_in
            files: Iterable[tuple] = genuine(*arguments, **named)
            after_files, hold = self.next_scans.pop(0) if self.next_scans else (0, None)
            if hold is not None:
                files = sorted(files, key=lambda file: (file[1].lower(), file[0].lower()))
                after_files = min(after_files, len(files))
            for file in files:
                if hold is not None and len(taken_in) == after_files:
                    hold.stop_here()
                if self.is_asked_by_a_dead_worker():
                    return
                yield file
                taken_in.append(file[1])  # only now, when the app asks for the next one
            if hold is not None and len(taken_in) == after_files:
                hold.stop_here()

        return scan

    def _run_that_can_wait(self, genuine: Callable[[QThread], None], waiting: list[Hold]) -> Callable[[QThread], None]:
        """
        WHAT:
            Makes the stand-in for run() of one kind of worker: when everything in it is done, and its result told, the
            thread can still be held before it ends.

        WHY ADDED:
            That a result has been told is no proof that the thread has ended (plan of 1.1, P61). In the app the moment
            between the two is so short that chance alone would show whether somebody takes notice of it.

        CALLED BY:
            → self → hold_after_result()

        EDGE CASES HANDLED:
            - Asked for twice → the two next workers of this kind wait, each at its own hold
            - Its window has ended meanwhile → not held

        ASSUMPTIONS:
            - A worker tells its result as the last thing in its run(), as all five do in version 1.8.0.

        RETURNS:
            Callable: to be put on the class, for it gets the worker.
        """

        def run(worker: QThread) -> None:
            """WHAT: One worker's whole work. CALLED BY: Qt, in the worker thread. RETURNS: Nothing."""
            genuine(worker)
            if waiting and not self.is_asked_by_a_dead_worker():
                waiting.pop(0).stop_here()

        return run

    def _kept_from_the_dead(self, genuine: Callable[..., None], remove: Callable[..., None]) -> Callable[..., None]:
        """
        WHAT:
            Makes the stand-in for one of Python's functions that replace, rename or remove a file: it passes over what
            a worker of a window that has ended asks for in the data folder.

        WHY ADDED:
            ProgressSaveSwitch knows such a save by the name of the app's own function. A version that imports it by its
            name, or removes a record that is done, gets past that: its dead run went on writing, and a check saw nobody
            get an email twice although the real app sends it (tried).

        CALLED BY:
            → self → __init__()

        EDGE CASES HANDLED:
            - Anybody else asks, or for a file outside the data folder → Python's own function
            - A new file (`.tmp`) was to take the place of a saved one → the new one goes. Every other file stays where
              it is, also one that was only to be put aside under another name (tried)
            - Not covered: a version that writes straight into a saved file, which C8 forbids, or copies one

        PARAMETERS:
            genuine (Callable): Python's own function.
            remove (Callable): Python's own os.remove.

        RETURNS:
            Callable: with the words of Python's own.
        """

        def act(path: Any, *target: Any, **named: Any) -> None:
            """WHAT: One such step. CALLED BY: anybody, the app among them. RETURNS: Nothing."""
            import config

            if not (self.is_asked_by_a_dead_worker() and Path(path).is_relative_to(config.USER_DATA_DIR)):
                return genuine(path, *target, **named)
            if target and str(path).endswith(".tmp"):
                remove(path)

        return act

    def end_program(self, window: QWidget) -> None:
        """
        WHAT:
            In the place of the window's own `_end_program()`, by which version 1.9.0 ends the program at once when
            Outlook hangs: notes it, and from this moment on nothing this window has set going reaches anything.

        WHY ADDED:
            The program that would end here is the run of the tests itself, in its middle and without a word.

        CALLED BY:
            → the app, when `Sending in Progress` is answered with Yes the second time (plan of 1.1, 8.8)

        EDGE CASES HANDLED:
            - An email is in hand → as when the app dies: Outlook has it already, and it goes on as asked

        ASSUMPTIONS:
            - It is the last thing the app does there: unlike the real one, this comes back.

        RETURNS:
            None
        """
        for driver in self.drivers:
            if driver.window is window:
                driver.ended_at_once = True
                driver._cut_off()

    # -------------------------------------------------------------------------
    # The end of a test
    # -------------------------------------------------------------------------
    def end(self) -> None:
        """
        WHAT:
            Finishes every window of this test, the newest first (plan of 0.1, 8.6, "The end of a test").

        WHY ADDED:
            The order matters. A run that is let go first can reach its end before it is cancelled, and its box would
            then fail the test: on a busy PC ten times out of ten (tried).

        CALLED BY:
            → AppHarness.finish()

        EDGE CASES HANDLED:
            - Something still goes that stands at no hold and comes to none → nobody has waited for it: that fails the
              test, once everything here is done
            - A worker comes to its hold only now → nobody stops it there any more
            - Done a second time → nothing is left to do
            - The test starts one more window after this → it gets stand-ins of its own

        RETURNS:
            None. Raises AssertionError with everything that was found.
        """
        __tracebackhide__ = True
        newest_first = list(reversed(self.drivers))
        found = [what for driver in newest_first for what in driver._nobody_waited_for()]

        for driver in newest_first:
            driver._cut_off()
        for hold in self.holds:
            hold.release()
        for driver in newest_first:
            driver.outlook.release_holds(drop=True)
        for driver in newest_first:
            found += driver._wait_for_its_threads()
        for driver in newest_first:
            driver.window.hide()

        self.saves.turn(False)
        if _StandIns.in_place is self:
            _StandIns.in_place = None  # so that no window outlives its test in here
        if found:
            raise AssertionError("\n".join(found))


# =============================================================================
# SMALL HELPERS
# =============================================================================
def _for_the_app(path: Path | str) -> str:
    """WHAT: A path with "/", as Qt hands it to the app. CALLED BY: AppHarness. RETURNS: The text."""
    return Path(path).as_posix()


def _is_same_place(one: Path | str | None, other: Path | str | None) -> bool:
    """WHAT: Whether two paths name the same file, however they are written. RETURNS: False when one is missing."""
    return bool(one and other) and os.path.normcase(os.path.abspath(one)) == os.path.normcase(os.path.abspath(other))


def _without_clock(entry: str) -> list[str]:
    """
    WHAT: One entry of the progress list, without the time in front.
    CALLED BY: AppHarness.progress_lines(), progress_history()
    RETURNS: Its lines: an error text can have several.
    """
    return re.sub(r"^\[\d\d:\d\d:\d\d\] ", "", entry, flags=re.MULTILINE).splitlines()


def _read_json(path: Path) -> dict[str, Any] | None:
    """
    WHAT: What one of the app's saved files holds.
    CALLED BY: AppHarness.checkpoint(), session()
    EDGE CASES HANDLED: a file that cannot be read → AssertionError with what stands in it: None would look like no file
    RETURNS: Its content; None when there is no such file.
    """
    if not path.exists():
        return None
    text = path.read_text(encoding="utf-8")
    try:
        return json.loads(text)
    except ValueError as error:
        raise AssertionError(f"{path.name} cannot be read ({error}): {text[:200]!r}") from None


def _texts_a_person_sees(part: QWidget) -> list[str]:
    """
    WHAT:
        Every text that stands on one tab, as a person can read it.

    WHY ADDED:
        To prove that something is shown nowhere (G4: Preview shows neither CC nor BCC), all of the tab must be read.

    CALLED BY:
        → AppHarness.preview()

    EDGE CASES HANDLED:
        - A part is hidden → left out; asked of the tab, because the window itself may not be shown
        - A label holds signs such as <b> → without them
        - A box of choices → only what it shows now, not the whole list behind it

    RETURNS:
        list[str]: without empty ones.
    """
    texts = []
    for widget in (part, *part.findChildren(QWidget)):
        if not widget.isVisibleTo(part):
            continue
        if isinstance(widget, QLabel):
            texts.append(plain_text(widget.text()) if Qt.mightBeRichText(widget.text()) else widget.text())
        elif isinstance(widget, (QAbstractButton, QSpinBox)):
            texts.append(widget.text())
        elif isinstance(widget, QLineEdit):
            texts.append(widget.text() or widget.placeholderText())
        elif isinstance(widget, QComboBox):
            texts.append(widget.currentText())
        elif isinstance(widget, QGroupBox):
            texts.append(widget.title())
        elif isinstance(widget, QTextEdit):  # the letter in Preview is one too
            texts.append(widget.toPlainText())
        elif isinstance(widget, QListWidget):
            texts += [widget.item(line).text() for line in range(widget.count())]
    return [text for text in texts if text]


# =============================================================================
# THE DRIVER
# =============================================================================
class AppHarness:
    """
    The driver of one window.

    window         the real MainWindow
    send_tab       its Send tab
    outlook        the pretend Outlook behind it
    dialogs        the guard that answers its boxes
    office         the made-up office
    ended_at_once  whether the app has ended the program at once, because Outlook hung while it was being closed
    """

    # -------------------------------------------------------------------------
    # Starting, and getting ready
    # -------------------------------------------------------------------------
    def __init__(
        self, office: DummyOffice, outlook: FakeOutlook, dialogs: DialogGuard, monkeypatch: Any, stand_ins: _StandIns
    ) -> None:
        """WHAT: Builds the window. CALLED BY: start(), and nobody else: it puts everything else in place first."""
        from ui.main_window import MainWindow

        self.office = office
        self.outlook = outlook
        self.dialogs = dialogs
        self.window = MainWindow()
        self.send_tab = self.window.tab_send

        self._monkeypatch = monkeypatch
        self._stand_ins = stand_ins
        self._lock = threading.RLock()  # a run may be noted by the window's thread and by its own worker
        self._workers: list[QThread] = []  # every worker of this window: one thrown away while it runs ends the program
        tabs = self.window.tab_widget
        self._parts = [self.window, *(tabs.widget(place) for place in range(tabs.count()))]  # where the app keeps them
        self._runs: list[_Run] = []
        self._parks_of_the_next_run: dict[int, Hold] = {}
        self._history: list[str] = []
        self._has_ended = False
        self._was_started_again = False
        self.ended_at_once = False
        self._at_work_at_the_close: list[str] | None = None  # None until a close of this window is accepted
        self._watch_its_end()

        # Told just before a run gets a worker of its own: the one of the run before must be kept until then
        self.send_tab.send_started.connect(lambda: self._note_workers())
        self.send_tab.progress_log.log_added.connect(lambda entry: self._history.append(entry))

    @classmethod
    def start(
        cls, office: DummyOffice, outlook: FakeOutlook, dialogs: DialogGuard, monkeypatch: Any, show: bool = False
    ) -> "AppHarness":
        """
        WHAT:
            Builds the window in the fenced data folder, with the pretend Outlook in the gate: not connected, and
            without the restore question, as MainWindow() alone does.

        CALLED BY:
            → tests/conftest.py → the fixture `app`; a test that needs a second window beside it
            → self → restart(), kill_and_restart()

        CALLS:
            → tests/support/fence.py → install_outlook_stand_ins(), at_end_of_test()
            → self → _StandIns.of_this_test()

        EDGE CASES HANDLED:
            - A second window in the same test → it shares the data folder, the stand-ins and their holds with the first
            - The test never finishes it → done all the same, straight after its body (F9)

        PARAMETERS:
            office, outlook, dialogs, monkeypatch: the fixtures of the same names.
            show (bool): whether the window is shown; what a check reads does not depend on it.

        RETURNS:
            AppHarness
        """
        fence.install_outlook_stand_ins().use(outlook)
        stand_ins = _StandIns.of_this_test(monkeypatch)
        driver = cls(office, outlook, dialogs, monkeypatch, stand_ins)
        stand_ins.drivers.append(driver)
        fence.at_end_of_test(driver.finish)
        if show:
            driver.window.show()
        return driver

    def _watch_its_end(self) -> None:
        """
        WHAT:
            Notes the moment in which a close of this window is accepted, whoever has asked for it, and who of its
            workers is still at work then. And stands in the place of its `_end_program()`.

        WHY ADDED:
            From 1.1 on a window that is closed during a run closes by itself later. That it is hidden proves nothing:
            before a restart it is hidden all the time. And once the driver has let everybody go and waited for them,
            nobody can see any more that the app itself has not.

        CALLED BY:
            → self → __init__()

        EDGE CASES HANDLED:
            - A test has put its own closeEvent on the class → that one is asked
            - The window has no `_end_program()`, as in version 1.8.0 → it gets one that nobody calls
            - It is closed twice → the first time counts

        RETURNS:
            None
        """
        window, kind = self.window, type(self.window)

        def close_event(event: QCloseEvent) -> None:
            """WHAT: The window's own closeEvent(), and then a look at its answer. CALLED BY: Qt. RETURNS: Nothing."""
            kind.closeEvent(window, event)
            if event.isAccepted() and not self.has_closed:
                self._note_workers()
                self._at_work_at_the_close = [type(worker).__name__ for worker in self._workers if worker.isRunning()]

        window.closeEvent = close_event
        ends = self._stand_ins.end_program
        self._monkeypatch.setattr(kind, "_end_program", lambda ending: ends(ending), raising=False)

    def load_list(
        self,
        workbook: Path,
        mapping: dict[str, str | None] | None = None,
        wait: bool = True,
        answer: str | None = None,
    ) -> None:
        """
        WHAT:
            Drops the workbook on the Excel tab, as from Explorer; waits for it; then sets the column choices, and looks
            that the boxes show them. With wait=False it is the dropped file and nothing else.

        CALLED BY:
            → the tests; self → ready_to_send()

        EDGE CASES HANDLED:
            - Clients of the last run are left whose email failed → the app asks first, from 1.1 on: `answer`. After a
              No the list does not arrive: such a check says wait=False
            - Another load is going → the app drops this one without a word (G66)
            - The list does not arrive (a file that cannot be loaded, a hold, another load) → AssertionError. A check of
              that uses browse_list(), or wait=False
            - The window holds this very workbook already → it must have been read anew all the same: the old path alone
              proves nothing (tried)
            - A heading that differs from another only in capitals → the app takes the first of the two, and this says
              so. choose_columns() picks the exact one

        PARAMETERS:
            workbook (Path): the list.
            mapping (dict | None): only what differs from To = Email, Identifier 1 = Client Code, nothing else, OR,
                under the app's keys to, cc, bcc, identifier, identifier2 and identifier_logic.
            wait (bool): False only asks for the load, and leaves the columns to the app's guess.
            answer (str | None): to `Failed Emails Left`, "yes" or "no"; None: that question must not come.

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        wanted = whole_mapping(mapping)
        tab = self.window.tab_excel
        if not tab.isEnabled():
            raise AssertionError("Nobody could load a list now: the Excel tab is greyed out")
        earlier = tab._load_worker
        self._answer_who_is_left(answer)
        self._drop_on_the_excel_tab(workbook)
        self._after_a_request(wait)
        if not wait:
            return
        has_ended = tab._load_worker is not earlier and not tab._load_worker.isRunning()
        # The app's reader names a file only when it has read it well; the window names the last good one
        read, held = tab.excel_handler.file_path, tab.get_file_path()
        if not (has_ended and _is_same_place(read, workbook) and _is_same_place(held, workbook)):
            raise AssertionError(f"{Path(workbook).name} was not loaded; the window holds {held}, as before")
        tab.set_column_mapping(wanted)
        if self.columns() != wanted:
            raise AssertionError(f"The column boxes show {self.columns()} in the place of {wanted}")

    def _drop_on_the_excel_tab(self, workbook: Path) -> None:
        """
        WHAT:
            Drops this file on the Excel tab. Qt first asks the tab whether it takes the file, as on the real screen.

        WHY ADDED:
            In sub-phase 0.1 load_list() called the function behind the drop. From 1.1 on the app first looks at a
            dropped file: whether a run is going, and whether failed clients would be left behind.

        CALLED BY:
            → self → load_list()

        RETURNS:
            None. Raises AssertionError when the tab takes no such file now.
        """
        __tracebackhide__ = True
        tab, files = self.window.tab_excel, QMimeData()  # kept in hand here: neither event owns the files
        files.setUrls([QUrl.fromLocalFile(str(workbook))])
        place = tab.rect().center()
        question = QDragEnterEvent(place, Qt.CopyAction, files, Qt.LeftButton, Qt.NoModifier)
        QApplication.sendEvent(tab, question)
        if not question.isAccepted():
            raise AssertionError(f"Nobody could drop {Path(workbook).name} now: the Excel tab does not take it")
        QApplication.sendEvent(tab, QDropEvent(QPointF(place), Qt.CopyAction, files, Qt.LeftButton, Qt.NoModifier))

    def _answer_who_is_left(self, answer: str | None) -> None:
        """
        WHAT: Announces the answer to `Failed Emails Left`, message 14 of the plan of 1.1, when one is given.
        CALLED BY: every step that can open another list, straight before it does
        RETURNS: Nothing.
        """
        if answer is not None:
            self.dialogs.answer(constants.TITLE_FAILED_EMAILS_LEFT, answer)

    def compose(
        self, subject: str | None = None, body_html: str | None = None, universal_bcc: str | None = None
    ) -> None:
        """
        WHAT:
            Sets the parts of the letter that are given, the Universal BCC first, and leaves the others alone. Then the
            window takes the letter over, as it does a moment after the last key.

        CALLED BY:
            → the tests; self → ready_to_send()

        EDGE CASES HANDLED:
            - Only the Universal BCC is given → it is typed into its box, and nothing takes it over (G4)
            - Nobody could type into that box now → AssertionError
            - The window waits 0.3 seconds after the last key → its own timer fires now, by its own signal

        PARAMETERS:
            subject, body_html, universal_bcc (str | None): None leaves that part as it is; "" empties it.

        RETURNS:
            None. Raises AssertionError when the window has not taken the letter over.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        tab, builder = self.window.tab_compose, self.window.email_builder
        if universal_bcc is not None:
            self._look(tab, tab.universal_bcc_input, "Universal BCC")
            tab.set_universal_bcc(universal_bcc)
        if subject is not None:
            self._look(tab, tab.subject_input, "Subject Line")
            tab.set_subject_template(subject)
        if body_html is not None:
            self._look(tab, tab.body_editor.editor, "Email Body")
            tab.set_body_template(body_html)
        if subject is None and body_html is None:
            return
        if tab._change_timer.isActive():
            tab._change_timer.stop()
            tab._change_timer.timeout.emit()
        taken_over = builder.subject_template, builder.body_template, builder.universal_bcc
        in_the_boxes = tab.get_subject_template(), tab.get_body_template(), tab.get_universal_bcc()
        if taken_over[:2] != in_the_boxes[:2] or (universal_bcc is not None and taken_over != in_the_boxes):
            raise AssertionError(f"The window has not taken the letter over: {taken_over}, but typed is {in_the_boxes}")

    def set_attachments(
        self,
        everyone: Iterable[Path] = (),
        client_folder: Path | None = None,
        recursive: bool = False,
        wait: bool = True,
    ) -> None:
        """
        WHAT:
            The files for everyone become exactly these; and, when one is given, the client folder is set and read.

        CALLED BY:
            → the tests; self → ready_to_send()

        EDGE CASES HANDLED:
            - The files for everyone are these already, or there are none and none are wanted → nothing is touched: the
              app would send a signal that no click sends
            - The client folder is left out → it stays as it is, and `recursive` means nothing
            - Another folder is being read → the app drops this reading without a word (G63)
            - The switch of these files is off, or the app holds them back → AssertionError, because Add Files… or
              Browse… is greyed out. So they are chosen before their switch is taken off

        PARAMETERS:
            everyone (Iterable[Path]): in their order.
            client_folder (Path | None): it must exist. A check of a folder that does not uses browse_folder().
            recursive (bool): the tick "Include subfolders".
            wait (bool): False does not wait for the reading.

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        tab = self.window.tab_attachments
        wanted = [_for_the_app(path) for path in everyone]
        if tab.get_static_attachments() != wanted:
            self._look(tab, tab.static_file_list.add_btn, "Add Files...")
            tab.set_static_attachments(wanted)
        if client_folder is not None:
            self._look(tab, tab.browse_btn, "Browse... on the Attachments tab")
            if not tab.set_folder(_for_the_app(client_folder), recursive):
                raise AssertionError(f"The app has not taken this client folder: {client_folder}")
        self._after_a_request(wait)

    def tick(self, rows: Iterable[int]) -> None:
        """
        WHAT:
            Afterwards exactly these rows are ticked. Clicks the boxes of the table on the Recipients tab, and only
            those that have to change.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - A search hides a row that has to change, or there is no such row → AssertionError
            - The table, or a box in it, is greyed out → AssertionError: Qt would tick it all the same
            - A line of the table shows another client than the one its box stands for → AssertionError

        PARAMETERS:
            rows (Iterable[int]): counted from 0, as the app counts; [] is nobody.

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        wanted = set(rows)
        tab = self.window.tab_recipients
        self._look(tab, tab.recipient_list.table, "a box in the Recipients table")
        boxes = self._tick_boxes()
        for row in sorted(wanted ^ set(self.ticked())):
            if row not in boxes:
                raise AssertionError(f"Nobody can click the box of row {row}: it is not in the Recipients table now")
            if not (boxes[row].flags() & Qt.ItemIsUserCheckable and boxes[row].flags() & Qt.ItemIsEnabled):
                raise AssertionError(f"Nobody can click the box of row {row}: it is greyed out")
            boxes[row].setCheckState(Qt.Checked if row in wanted else Qt.Unchecked)
        if self.ticked() != sorted(wanted):
            raise AssertionError(f"Ticked are now {self.ticked()} in the place of {sorted(wanted)}")

    def tick_all(self) -> None:
        """
        WHAT: A click on Select All below the table of the Recipients tab.
        CALLED BY: the tests; self → ready_to_send()
        EDGE CASES HANDLED: a search hides rows → only those it shows are ticked, and this says so (AssertionError)
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        self._look(self.window.tab_recipients, self.window.tab_recipients.select_all_btn, "Select All")
        self.window.tab_recipients.select_all_btn.click()
        everybody = list(range(len(self.window.tab_excel.get_data())))
        if self.ticked() != everybody:
            raise AssertionError(f"Ticked are only {self.ticked()} of {len(everybody)} rows: does a search hide some?")

    def ticked(self, on_screen: bool = False) -> list[int]:
        """
        WHAT:
            The rows the app holds as ticked: those the emails are made for.

        CALLED BY:
            → the tests; self → tick(), tick_all(), set_up()

        EDGE CASES HANDLED:
            - A search hides a ticked row → it is in the answer, for it gets its email (G166)
            - The app holds a tick for a row that is not in the list any more → it is in the answer too (G82)

        PARAMETERS:
            on_screen (bool): True gives the rows whose box a person sees ticked now.

        RETURNS:
            list[int]: sorted.
        """
        if on_screen:
            return sorted(row for row, box in self._tick_boxes().items() if box.checkState() == Qt.Checked)
        return self.window.tab_recipients.get_selected_indices()

    def _tick_boxes(self) -> dict[int, Any]:
        """
        WHAT: The boxes that stand in the table of the Recipients tab, by the row of their client.
        WHY ADDED: That number lies behind the box, where nobody sees it. So what stands beside the box is compared with
                   that client: a table that still showed the list before was ticked all the same (tried).
        CALLED BY: tick(), ticked()
        RETURNS: One box for each line. Raises AssertionError when a line shows another client than its box stands for.
        """
        __tracebackhide__ = True
        table, clients = self.window.tab_recipients.recipient_list.table, self.window.tab_excel.get_data()
        columns, boxes = range(1, table.columnCount()), {}
        for line in range(table.rowCount()):
            box = table.item(line, 0)
            row = box.data(Qt.UserRole)
            shown = {table.horizontalHeaderItem(column).text(): table.item(line, column).text() for column in columns}
            client = clients[row] if row < len(clients) else {}
            if shown != {heading: str(client.get(heading, "")) for heading in shown}:
                raise AssertionError(f"Line {line + 1} of the Recipients table shows {shown}, but ticks {client}")
            boxes[row] = box
        return boxes

    def open_send_tab(self) -> None:
        """
        WHAT: Goes to the Send tab, which makes it put its emails together.
        CALLED BY: the tests; self → ready_to_send()
        EDGE CASES HANDLED: it is in front already → left and opened again: a tab that stays in front does nothing. It
                    is greyed out → AssertionError: Qt would open it all the same
        RETURNS: Nothing; the emails are there at once.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        self._look_at_the_tab(self.send_tab, "Send")
        tabs = self.window.tab_widget
        if tabs.currentWidget() is self.send_tab:
            tabs.setCurrentWidget(self.window.tab_recipients)
        tabs.setCurrentWidget(self.send_tab)

    def connect_outlook(self, succeeds: bool = True) -> None:
        """
        WHAT:
            Connects to Outlook as the app does when it starts, by the Send tab's own start_outlook_init(). Waits until
            the attempt and its thread have ended, or until it stands at a hold.

        CALLED BY:
            → the tests; self → ready_to_send()

        EDGE CASES HANDLED:
            - It is connected already, or an attempt is still going → the app does nothing new; this waits all the same

        PARAMETERS:
            succeeds (bool): whether Start Sending must be switched on afterwards, whichever tab is in front. False for
                an attempt that is refused or held.

        RETURNS:
            None. Raises AssertionError when Start Sending stands otherwise.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        self.send_tab.start_outlook_init()
        self._wait_for_the_connection()
        if self.send_tab.start_btn.isEnabled() is not succeeds:
            is_on = "greyed out" if succeeds else "switched on"
            raise AssertionError(f"After the attempt to connect Start Sending is {is_on}: `{self.online_text()}`")

    def wait_connection_end(self) -> None:
        """
        WHAT: Waits until the attempt to connect has ended, well or badly, its thread included: for after a release().
        CALLED BY: the tests
        RETURNS: Nothing; the window has taken the answer in.
        """
        __tracebackhide__ = True
        worker = self.send_tab._init_worker
        if worker is None:
            raise AssertionError("This window has not tried to connect yet, so there is no end to wait for")
        wait_until(lambda: not worker.isRunning(), lambda: self._what_still_goes("the attempt to connect", worker))
        let_the_window_work()

    def _wait_for_the_connection(self) -> None:
        """WHAT: The same, but also content when it stands at a hold. CALLED BY: connect_outlook(), a restart."""
        __tracebackhide__ = True
        self._wait_for_a_worker(self.send_tab._init_worker, "the attempt to connect")

    def refresh_mailboxes(self) -> None:
        """
        WHAT:
            A click on the Refresh beside "Send from". When that starts a new attempt to connect, waits until it has
            ended, its thread included, or until it stands at a hold.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - The window is connected → it asks for the mailboxes at once, in its own thread, also during a run
            - It does not look at Start Sending: the check does

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._look(self.send_tab, self.send_tab.refresh_accounts_btn, "Refresh beside Send from")
        self.send_tab.refresh_accounts_btn.click()
        self._note_workers()
        self._wait_for_the_connection()

    def choose_mailbox(self, address: str) -> None:
        """
        WHAT: Picks this mailbox in "Send from".
        CALLED BY: the tests
        EDGE CASES HANDLED: it is not offered (added to the pretend Outlook only after the connection), or its entry
                    names another one → AssertionError
        RETURNS: Nothing. The app takes it over at the next click on Start, Resume, Retry or the test email.
        """
        __tracebackhide__ = True
        box = self.send_tab.account_combo
        self._look(self.send_tab, box, "Send from")
        place = box.findData(address)
        if place < 0:
            offered = [box.itemText(line) for line in range(box.count())]
            raise AssertionError(f"The mailbox {address} is not offered in `Send from`, only {offered}")
        if address not in box.itemText(place):
            raise AssertionError(f"The entry of `Send from` that stands for {address} reads `{box.itemText(place)}`")
        self._choose(box, place)

    def ready_to_send(self, which: str = "flow", answer: str | None = None) -> "AppHarness":
        """
        WHAT:
            Office ready, for one campaign of the made-up office: its list and columns, letter, files, everyone ticked,
            Outlook connected, the emails put together and the Send tab in front.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - The window is connected already → left so
            - It held another campaign before → nothing of that stays: the Universal BCC is emptied where a campaign has
              none, both switches for files are on. Preview mode, the delay and the chosen mailbox are left alone
            - "golden and" → the Universal BCC is typed after the letter has been taken over, so it does not count (G4)

        PARAMETERS:
            which (str): "flow", "other", "golden or" or "golden and" (plan of 0.1, 9.1 to 9.3).
            answer (str | None): "yes" when failed clients are left and the app asks about them, as in load_list().

        RETURNS:
            AppHarness: itself, so that a check can write `app.ready_to_send().click_start()`.
        """
        __tracebackhide__ = True
        office = self.office
        bcc_before, bcc_after, recursive = "", None, False
        if which == "flow":
            workbook, mapping, letter = office.flow_list, {}, (office.flow_subject, office.flow_body)
            files = office.notice_file, office.flow_folder
        elif which == "other":
            workbook, mapping, letter = office.other_list, {}, (office.other_subject, office.other_body)
            files = office.other_notice, office.other_folder
        elif which in ("golden or", "golden and"):
            workbook, mapping = office.golden_list, {"cc": "CC", "bcc": "BCC"}
            letter = office.golden_subject, office.golden_body
            files = office.golden_notice, office.golden_folder
            if which == "golden or":
                bcc_before = office.golden_bcc
            else:
                mapping |= {"identifier2": "Return Type", "identifier_logic": "AND"}
                bcc_after, recursive = office.golden_bcc, True
        else:
            raise AssertionError(f"The made-up office has no campaign `{which}`")

        self.load_list(workbook, mapping, answer=answer)
        self.compose(*letter, universal_bcc=bcc_before)
        if bcc_after is not None:
            self.compose(universal_bcc=bcc_after)
        self.switch_files(everyone=True, client_files=True)
        self.set_attachments([files[0]], files[1], recursive)
        if not self.send_tab.outlook_sender.is_initialized():
            self.connect_outlook()
        self.tick_all()
        self.open_send_tab()
        return self

    # -------------------------------------------------------------------------
    # The Send tab: clicks
    # -------------------------------------------------------------------------
    def click_start(self, answer: str | None = "yes") -> None:
        """
        WHAT:
            A click on Start Sending, with the answer to its question: Confirm Send, or Confirm Display while Preview
            mode is ticked.

        CALLED BY:
            → the tests; self → the three standard starts

        PARAMETERS:
            answer (str | None): "yes" or "no"; None when no question is expected (nobody is ticked, or something is
                still being read), or when the check has announced it itself.

        RETURNS:
            None, straight after the click: the run has begun in its own thread.
        """
        __tracebackhide__ = True
        question = self._by_mode(constants.TITLE_CONFIRM_SEND, constants.TITLE_CONFIRM_DISPLAY)
        self._click_on_the_send_tab(self.send_tab.start_btn, "Start Sending", question, answer)

    def click_resume(self, answer: str | None = "yes") -> None:
        """
        WHAT: A click on Resume Previous, with the answer to its question `Confirm Resume`, in Preview mode as well.
        CALLED BY: the tests; every check clicks it through here
        PARAMETERS: answer (str | None): "yes" or "no"; None when no question comes, because the click ends in another
                    box that the check announces, such as `Resume Failed` or `Please Wait`.
        RETURNS: Nothing, straight after the click.
        """
        __tracebackhide__ = True
        self._click_on_the_send_tab(self.send_tab.resume_btn, "Resume Previous", constants.TITLE_CONFIRM_RESUME, answer)

    def click_retry(self, answer: str | None = "yes") -> None:
        """
        WHAT: A click on Retry N Failed, with the answer to its question `Confirm Retry`, in Preview mode as well.
        CALLED BY: the tests; as click_resume()
        PARAMETERS: answer (str | None): as in click_resume(); None also where the click ends in `Nothing to Retry`.
        RETURNS: Nothing, straight after the click.
        """
        __tracebackhide__ = True
        self._click_on_the_send_tab(self.send_tab.retry_btn, "Retry Failed", constants.TITLE_CONFIRM_RETRY, answer)

    def click_cancel(self) -> None:
        """
        WHAT: A click on Cancel. It reaches only the newest run of the window (G43).
        CALLED BY: the tests; self → run_cancelled_after()
        RETURNS: Nothing, straight after the click: the run looks at it before its next email.
        """
        __tracebackhide__ = True
        self._click_on_the_send_tab(self.send_tab.cancel_btn, "Cancel")

    def click_test_email(self, answer: str | None = "yes") -> None:
        """
        WHAT: A click on Send Test Email First, with the answer to its question.
        CALLED BY: the tests
        PARAMETERS: answer (str | None): "yes" or "no"; None when no question is expected (nobody ticked, no mailbox).
        RETURNS: Nothing, straight after the click.
        """
        __tracebackhide__ = True
        self._click_on_the_send_tab(
            self.send_tab.test_btn, "Send Test Email First", constants.TITLE_SEND_TEST_EMAIL, answer
        )

    def set_preview_mode(self, on: bool) -> None:
        """
        WHAT: The tick box "Preview mode"; clicked only when it stands otherwise.
        CALLED BY: the tests
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self._look(self.send_tab, self.send_tab.preview_check, "Preview mode")
        if self.send_tab.preview_check.isChecked() is not on:
            self.send_tab.preview_check.click()

    def _by_mode(self, of_a_real_run: str, in_preview_mode: str) -> str:
        """WHAT: Which of two titles the app uses, by the tick "Preview mode" as it stands. CALLED BY: self."""
        return in_preview_mode if self.send_tab.preview_check.isChecked() else of_a_real_run

    def _click_on_the_send_tab(
        self, button: QAbstractButton, name: str, question: str = "", answer: str | None = None
    ) -> None:
        """
        WHAT:
            One real click, after a look whether a person could make it now.

        WHY ADDED:
            Qt also lets a hidden button be clicked, and a click on a greyed-out one does nothing: a check would be
            green for the wrong reason ([19], traps).

        CALLED BY:
            → self → click_start(), click_resume(), click_retry(), click_cancel(), click_test_email()

        CALLS:
            → self → _look(), _note_workers()

        EDGE CASES HANDLED:
            - Nobody could click it → AssertionError before anything is announced, so no answer is left over

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._look(self.send_tab, button, name)
        if answer is not None:
            self.dialogs.answer(question, answer)
        button.click()
        self._note_workers()

    def _look(self, tab: QWidget, control: QWidget, name: str) -> None:
        """
        WHAT:
            Raises when a person could not use this button or box now, and says why.

        CALLED BY:
            → self → before every click

        CALLS:
            → self → _fail_if_it_has_ended()

        EDGE CASES HANDLED:
            - Hidden, it or the part it stands in; asked of its tab, because the window itself may not be shown
            - On the Send tab, another tab is in front. The buttons of the other tabs are clicked wherever the person
              is: going to one of the first four tabs changes only the line at the bottom (tried)
            - Greyed out, it or the part it stands in, or the whole tab
            - A box for a text that takes none now, such as the letter while its code is shown

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        why = ""
        if not control.isVisibleTo(tab):
            why = "it is not shown"
        elif tab is self.send_tab and self.window.tab_widget.currentWidget() is not tab:
            why = "another tab is in front"
        elif not control.isEnabled():
            why = "it is greyed out"
        elif isinstance(control, (QLineEdit, QTextEdit)) and control.isReadOnly():
            why = "it takes no text"
        if why:
            raise AssertionError(f"Nobody could click `{name}` now: {why}")

    def _fail_if_it_has_ended(self) -> None:
        """
        WHAT:
            Raises when this window has been closed, has died, or was finished with its test: nobody can do anything in
            it any more.

        WHY ADDED:
            An old window still holds its list, its letter, its files and its ticks. A test that had forgotten the
            `app = ` in front of app.restart("yes") went on in there without a word, and was green beside an app that
            restores nothing (tried).

        CALLED BY:
            → self → _look(), so before every click; and first of all in each step that does something without a click

        EDGE CASES HANDLED:
            - The old window is only read (set_up(), ticked(), run_record() ...) → allowed: a check may compare the two
            - A check has closed the window itself, by window.close() → that is not the end for the driver: it goes on

        RETURNS:
            None
        """
        __tracebackhide__ = True
        if self._has_ended:
            raise AssertionError(
                "The window of this driver has ended, so nobody can do anything in it. A restart gives back a new "
                "driver: write `app = app.restart(...)`"
            )

    def _look_at_the_tab(self, tab: QWidget, name: str) -> None:
        """
        WHAT: Raises when a person could not go to this tab now.
        WHY ADDED: Qt opens a tab that is greyed out or hidden all the same (tried).
        CALLED BY: open_send_tab(), preview()
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tabs = self.window.tab_widget
        place = tabs.indexOf(tab)
        if not (tabs.isEnabled() and tabs.isTabEnabled(place) and tabs.isTabVisible(place)):
            raise AssertionError(f"Nobody could go to the {name} tab now: it is greyed out or not shown")

    @staticmethod
    def _choose(box: QComboBox, place: int) -> None:
        """
        WHAT: Chooses an entry of a drop-down box as a person does: Qt tells the change, and then who made it.
        WHY ADDED: setCurrentIndex() tells the change alone. A version that listens to the person's own choice, to tell
                   it from one the app makes itself (Change 8), would hear nothing.
        EDGE CASES HANDLED: the app puts the box back at once, as the Worksheet box after a No (1.1) → Qt then names the
                   entry that stands there again, and not the one that was chosen (tried with a key)
        CALLED BY: _pick(), choose_mailbox(), preview()
        RETURNS: Nothing.
        """
        box.setCurrentIndex(place)
        box.activated.emit(box.currentIndex())
        box.textActivated.emit(box.currentText())

    # -------------------------------------------------------------------------
    # The Send tab: runs
    # -------------------------------------------------------------------------
    def park_at_pause(self, k: int, next_run: bool = False) -> Hold:
        """
        WHAT:
            The run stops in the pause after its k-th email, sent or failed. After the last email there is no pause.

        WHY ADDED:
            So something can be done, or looked at, in the middle of a run: k emails have gone and are recorded, and
            nothing is in hand.

        CALLED BY:
            → the tests; self → run_cancelled_after()

        EDGE CASES HANDLED:
            - A run of this window is going → that one is meant, the newest if there are two
            - None is going, or next_run → the next run this window launches. Say it before the click: nobody waits in a
              pause, so afterwards it comes too late
            - The run has that pause behind it, or stands in it → AssertionError at once
            - Asked for several pauses of one run → each waits once, so a later run goes through
            - The run of another window → goes through

        PARAMETERS:
            k (int): counted from the launch of that run; 1 is the pause after its first email.
            next_run (bool): True while another run of this window still goes.

        RETURNS:
            Hold
        """
        __tracebackhide__ = True
        self._note_workers()
        with self._lock:
            going = next((run for run in reversed(self._runs) if run.worker.isRunning()), None)
            if going is None or next_run:
                parks = self._parks_of_the_next_run
            elif k > len(going.pauses):
                parks = going.parks
            else:
                raise AssertionError(f"The run has pause {k} behind it already: it is at its pause {len(going.pauses)}")
            if k not in parks:
                parks[k] = self._stand_ins.new_hold(f"park_at_pause({k})")
            return parks[k]

    def pauses(self, worker: QThread | None = None) -> list[int]:
        """
        WHAT: The length in seconds of every pause a run has asked for so far, in order. Nobody waits for them.
        CALLED BY: the tests
        PARAMETERS: worker (QThread | None): one kept from `.worker`; None is the newest run.
        RETURNS: A new list; seven entries for a whole run of eight emails.
        """
        __tracebackhide__ = True
        return list(self._the_run(worker).pauses)

    @property
    def worker(self) -> QThread | None:
        """
        WHAT: The worker of the newest run of this window; None before the first.
        CALLED BY: the tests: one that starts a second run keeps the first worker from here, for wait_run_end().
        """
        self._note_workers()
        return self._runs[-1].worker if self._runs else None

    def _note_workers(self) -> None:
        """
        WHAT:
            Keeps every worker this window has started so far, and notes a run that has begun.

        WHY ADDED:
            The app keeps only the newest worker of each kind. One that is thrown away while it runs ends the whole
            program (G43 starts a second run beside the first).

        CALLED BY:
            → self → after every click, before every look at the runs; the window's signal send_started
            → self → _run_of(), in the worker's own thread, for a run the test has launched by itself

        EDGE CASES HANDLED:
            - A later version has one more worker → known as well, whatever its name is in the window or in a tab. With
              the five names of version 1.8.0 alone it outlived its window, and saved into the files of the next one
              (tried). Not known: one that is kept in a list, or by an object that is neither the window nor a tab

        RETURNS:
            None
        """
        with self._lock:
            newest_run = self.send_tab._send_worker
            held = [value for part in self._parts for value in list(vars(part).values())]
            for worker in (newest_run, *held):
                if isinstance(worker, QThread) and not any(kept is worker for kept in self._workers):
                    self._workers.append(worker)
            if newest_run is not None and not any(run.worker is newest_run for run in self._runs):
                self._runs.append(_Run(newest_run, self._parks_of_the_next_run))
                self._parks_of_the_next_run = {}

    def _run_of(self, worker: QThread) -> _Run | None:
        """WHAT: The run of this worker, if it is one of this window. CALLED BY: _StandIns._pause(), self."""
        if self.send_tab._send_worker is worker:
            self._note_workers()
        return next((run for run in list(self._runs) if run.worker is worker), None)

    def _the_run(self, worker: QThread | None) -> _Run:
        """WHAT: The run that is meant: the newest, or that of the worker given. RETURNS: It; raises without one."""
        __tracebackhide__ = True
        self._note_workers()
        run = self._run_of(worker) if worker is not None else next(reversed(self._runs), None)
        if run is None:
            raise AssertionError("No run was started in this window")
        return run

    def wait_run_end(
        self, box: str | None = constants.TITLE_COMPLETE, worker: QThread | None = None
    ) -> ShownDialog | None:
        """
        WHAT:
            Waits until a run has ended, its thread has ended, and the window has handled the end.

        CALLED BY:
            → the tests, straight after the click or the release() that lets the run end

        EDGE CASES HANDLED:
            - Two runs of one window → each is waited for by its own thread: `is_sending()` is switched off for both by
              the end of the first ([19], M4)
            - The work was done inside the click → there is no thread to wait for, and nothing hangs
            - Another box comes in the place of the one named, or none → AssertionError that names both
            - Two runs go at the same time, and neither is parked → it may be the box of the other one: see the head of
              this file

        PARAMETERS:
            box (str | None): the title of the box that must come at the end; it is announced here. After a Preview run
                it is constants.TITLE_COMPLETE_IN_PREVIEW_MODE, which today is the same. None announces and expects
                nothing: after a Cancel no box comes, and some checks announce theirs before the click.
            worker (QThread | None): one kept from `.worker`; None is the newest run.

        RETURNS:
            ShownDialog | None: that box.
        """
        __tracebackhide__ = True
        return self._wait_for_the_end_of(self._the_run(worker).worker, "the run", box)

    def wait_test_email_end(self, box: str | None = constants.TITLE_TEST_SENT) -> ShownDialog | None:
        """
        WHAT: The same for the test email: until its thread has ended, the window has handled the end and the button can
              be clicked again.
        CALLED BY: the tests
        RETURNS: The box named, as wait_run_end().
        """
        __tracebackhide__ = True
        worker = getattr(self.send_tab, "_test_worker", None)
        if worker is None:
            raise AssertionError("No test email was sent from this window, so there is no end to wait for")
        shown = self._wait_for_the_end_of(worker, "the test email", box)
        if not self.send_tab.test_btn.isEnabled():
            raise AssertionError("The test email has ended, but its button stays greyed out")
        return shown

    def _wait_for_the_end_of(self, worker: QThread, what: str, box: str | None) -> ShownDialog | None:
        """
        WHAT: Announces the box, waits for the thread, lets the window handle the end, and looks for the box.
        CALLED BY: wait_run_end(), wait_test_email_end()
        ASSUMPTIONS: asked with isRunning(), never with isFinished(): that one stays False for work done in the click.
        RETURNS: The box, or None.
        """
        __tracebackhide__ = True
        already = len(self.dialogs.shown)
        if box is not None:
            self.dialogs.answer(box, "ok")
        wait_until(lambda: not worker.isRunning(), lambda: self._what_still_goes(f"the end of {what}", worker))
        let_the_window_work()
        for run in self._runs:
            run.was_waited_for |= run.worker is worker
        return self._box_since(already, box, f"at the end of {what}") if box is not None else None

    def _box_since(self, already: int, box: str, when: str) -> ShownDialog:
        """
        WHAT: The box of this title among those shown since the wait began.
        CALLED BY: _wait_for_the_end_of(), validate_emails(), match_report()
        PARAMETERS: already (int): how many boxes had come before; when (str): for the failure, such as "at the end of
                    the run".
        EDGE CASES HANDLED: it had come before, because the test let the window work first → the failure says so
        RETURNS: It. Raises AssertionError with what came instead.
        """
        __tracebackhide__ = True
        shown = self.dialogs.shown
        found = next((one for one in shown[already:] if one.title == box), None)
        if found is not None:
            return found
        instead = " and ".join(f"`{one.title}` ({one.text})" for one in shown[already:]) or "no box at all"
        if any(one.title == box and not one.was_answered for one in shown[:already]):
            instead += ". It had come already, before anybody waited for it: wait straight after the click or release()"
        raise AssertionError(f"`{box}` should have come {when}; what came was {instead}")

    def _wait_for_a_worker(self, worker: QThread | None, what: str) -> None:
        """WHAT: Until it has ended or stands at a hold; then the window handles what is queued. RETURNS: Nothing."""
        __tracebackhide__ = True
        if worker is not None:
            wait_until(
                lambda: not worker.isRunning() or self._stand_ins.where_it_stands(worker) is not None,
                lambda: self._what_still_goes(what, worker),
            )
        let_the_window_work()

    def _what_still_goes(self, what: str, worker: QThread) -> str:
        """WHAT: For a wait that was in vain: what was waited for, and at which hold it stands. RETURNS: The words."""
        hold = self._stand_ins.where_it_stands(worker)
        return what if hold is None else f"{what}, which stands at {hold.name}"

    # -------------------------------------------------------------------------
    # The Send tab: what stands there, and what is saved
    # -------------------------------------------------------------------------
    def run_record(self) -> dict[str, Any] | None:
        """
        WHAT:
            What the app has saved about the newest run, read from the disk.

        WHY ADDED:
            The one place that knows how a run is saved. From 1.2 on it stands in another file: then this method
            changes, and not the checks (plan of 0.1, P30).

        CALLED BY:
            → the tests

        CALLS:
            → self → checkpoint()

        RETURNS:
            dict | None: `open` (True exactly when the saved status is in_progress; a run can be open with nobody left
            to send to), `planned`, `sent` and `failed` (sorted row numbers), `account` (the mailbox noted for it, ""
            for none). None only when there is no saved file.
        """
        __tracebackhide__ = True
        saved = self.checkpoint()
        if saved is None:
            return None
        return {
            "open": saved["status"] == "in_progress",
            "planned": sorted(saved["planned_indices"]),
            "sent": sorted(saved["completed_indices"]),
            "failed": sorted(saved["failed_indices"]),
            "account": saved["sending_account"],
        }

    def checkpoint(self) -> dict[str, Any] | None:
        """
        WHAT:
            The saved progress file, key by key, as it lies on the disk.

        CALLED BY:
            → the tests: only those about the file itself; all others read run_record()
            → self → run_record()

        EDGE CASES HANDLED:
            - A run of any window of this test goes, and stands at no hold → AssertionError: to read the file while it
              is being written can make a save fail ([19], traps)
            - Windows itself has refused a save (rare: [Check], Section 8) → printed, so that a check that is red for
              that says so. Those a test has asked for with fail_progress_saves() are not
            - The file cannot be read → AssertionError

        RETURNS:
            dict | None: None when there is no file.
        """
        __tracebackhide__ = True
        import config

        for driver in self._stand_ins.drivers:
            driver._fail_if_a_run_is_going()
        for line in self.app_log():
            if constants.LOG_OF_A_FAILED_SAVE in line and not line.endswith(constants.REFUSED_SAVE):
                # A path can hold signs that not every command window can show: they must not turn a check red
                seen_everywhere = line.encode("ascii", "backslashreplace").decode()
                print(f"Windows has refused a save of the progress file: {seen_everywhere}")
        return _read_json(config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE)

    def _fail_if_a_run_is_going(self) -> None:
        """
        WHAT: Raises when a run of this window goes on writing. A thread that is only ending gets its moment first.
        CALLED BY: checkpoint(), for every window of the test
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self._note_workers()
        for run in self._runs:
            if not self.send_tab.is_sending():
                self._wait_for_a_worker(run.worker, "the end of a run whose progress file is to be read")
            if run.worker.isRunning() and self._stand_ins.where_it_stands(run.worker) is None:
                raise AssertionError(
                    "A run is going and stands at no hold: the progress file cannot be read while it is written. Wait "
                    "for the end of the run, or hold it"
                )

    def session(self) -> dict[str, Any] | None:
        """WHAT: The saved session file as it lies on the disk. CALLED BY: the tests. RETURNS: None without one."""
        import config

        return _read_json(config.SESSIONS_DIR / config.SESSION_FILE)

    def emails(self) -> list[Any]:
        """WHAT: The emails the Send tab holds now: the app's own objects. CALLED BY: the tests. RETURNS: A new list."""
        return list(self.send_tab._emails)

    def file_names(self, row: int) -> list[str]:
        """
        WHAT: The names of the files in the email the Send tab holds for this row, in the email's order.
        CALLED BY: the tests
        PARAMETERS: row (int): the row in the list, not the place among the emails: both differ when not all are ticked.
        RETURNS: Without folders; a name that stands there twice is there twice. Raises when that row has no email.
        """
        __tracebackhide__ = True
        return [os.path.basename(path) for path in self._email_of(row).attachments]

    def _email_of(self, row: int) -> Any:
        """WHAT: The email for this row. CALLED BY: file_names(), _refuse_rows(). RETURNS: It; raises without one."""
        __tracebackhide__ = True
        found = next((email for email in self.send_tab._emails if email.row_index == row), None)
        if found is None:
            rows = [email.row_index for email in self.send_tab._emails]
            raise AssertionError(f"The Send tab holds no email for row {row}, only for {rows}")
        return found

    def status_text(self) -> str:
        """WHAT: The status line of the Send tab, such as `Ready: 8 emails to send`. CALLED BY: the tests."""
        return self.send_tab.status_label.text()

    def online_text(self) -> str:
        """WHAT: The line that says whether Outlook is connected, such as `✓ Online`. CALLED BY: the tests."""
        return self.send_tab.online_label.text()

    def before_sending(self) -> list[str]:
        """
        WHAT: The three lines of the Pre-Send Summary: recipients, with attachments, without attachments.
        CALLED BY: the tests
        RETURNS: Such as ["Recipients: 8", "With attachments: 8", "✓ All have attachments"]. The red line below them is
                 send_tab.warning_label, in send_tab.warning_frame.
        """
        tab = self.send_tab
        return [tab.summary_recipients.text(), tab.summary_attachments.text(), tab.summary_no_attachments.text()]

    def progress_lines(self) -> list[str]:
        """WHAT: The lines of the progress list, without the clock in front. CALLED BY: the tests. RETURNS: A list."""
        return _without_clock(self.send_tab.progress_log.get_log_text())

    def progress_history(self) -> list[str]:
        """
        WHAT: Every line ever written there since this window was built, also those the app has wiped since.
        CALLED BY: the tests (G116: the lines of Resume and Retry are wiped at once)
        RETURNS: In the form of progress_lines().
        """
        return [line for entry in self._history for line in _without_clock(entry)]

    def progress_summary(self) -> str:
        """WHAT: The small text of the progress list's own line, such as `Done: 8/8`. CALLED BY: the tests."""
        return self.send_tab.progress_log.summary_label.text()

    def buttons(self) -> dict[str, dict[str, Any]]:
        """
        WHAT:
            The buttons and boxes of the Send tab as they stand now ([Send], Section 3).

        CALLED BY:
            → the tests

        RETURNS:
            dict: `start`, `cancel`, `resume`, `retry`, `test`, `refresh` (beside "Send from"), and for the boxes
            `mailbox`, `delay`, `preview`. Each holds `shown`, `enabled` and `text`: the caption; for `mailbox` what is
            chosen ("" while there is none), for `delay` such as `1 seconds`, for `preview` `ticked` or `unticked`.
            Whether the tab is in front does not matter here.
        """
        tab = self.send_tab
        texts = {
            "start": (tab.start_btn, tab.start_btn.text()),
            "cancel": (tab.cancel_btn, tab.cancel_btn.text()),
            "resume": (tab.resume_btn, tab.resume_btn.text()),
            "retry": (tab.retry_btn, tab.retry_btn.text()),
            "test": (tab.test_btn, tab.test_btn.text()),
            "refresh": (tab.refresh_accounts_btn, tab.refresh_accounts_btn.text()),
            "mailbox": (tab.account_combo, tab.account_combo.currentText()),
            "delay": (tab.interval_spin, tab.interval_spin.text()),
            "preview": (tab.preview_check, "ticked" if tab.preview_check.isChecked() else "unticked"),
        }
        return {
            name: {"shown": control.isVisibleTo(tab), "enabled": control.isEnabled(), "text": text}
            for name, (control, text) in texts.items()
        }

    def app_log(self) -> list[str]:
        """
        WHAT: The lines of the app's log of this test, as they stand in the file.
        CALLED BY: the tests; self → checkpoint()
        RETURNS: Each with time, name and level in front (`… - ERROR - `), so compare the end of a line; an error with a
                 trace has several lines. A restart goes on in the same log.
        """
        import config

        file = config.LOGS_DIR / config.LOG_FILE_NAME
        return file.read_text(encoding="utf-8").splitlines() if file.exists() else []

    # -------------------------------------------------------------------------
    # The other tabs and the menu. Each waits for the readings (see wait_for_reads)
    # -------------------------------------------------------------------------
    def wait_for_reads(self) -> None:
        """
        WHAT:
            Waits until this window reads no workbook and no client folder any more, the threads have ended and the
            window has taken the results in. A reading that stands at a hold is waited for only until it has got there.

        WHY ADDED:
            To wait for the rows alone is not enough: while the first thread is still ending, the app drops the next
            request without a word (tried).

        CALLED BY:
            → the tests, after a release(); self → every step that can start a reading

        EDGE CASES HANDLED:
            - The end of one reading starts another → looked at once more, and that one is waited for too: without the
              second look a check went on while it had only just begun (tried)
            - The end of each one starts the next, without an end → given up after ten in a row. Before, the test stood
              still here until the time limit ended the whole run (tried)

        RETURNS:
            None. Raises AssertionError when a reading does not end in time, or when they come to no end.
        """
        __tracebackhide__ = True
        for _ in range(constants.READINGS_IN_A_ROW):
            readings = self.window.tab_excel._load_worker, self.window.tab_attachments._scan_worker
            for worker, what in zip(readings, ("the reading of a workbook", "the reading of a client folder")):
                self._wait_for_a_worker(worker, what)
            self._note_workers()
            now = self.window.tab_excel._load_worker, self.window.tab_attachments._scan_worker
            if all(before is after for before, after in zip(readings, now)):
                return
        times = constants.READINGS_IN_A_ROW
        raise AssertionError(f"The readings come to no end: {times} times in a row the end of one has started the next")

    def _after_a_request(self, wait: bool) -> None:
        """WHAT: Keeps a new worker, and waits for the readings unless wait is False. CALLED BY: self, after a click."""
        __tracebackhide__ = True
        self._note_workers()
        if wait:
            self.wait_for_reads()

    def wait_for_list(self, workbook: Path) -> None:
        """
        WHAT: Waits until this list stands in the window, whatever the client folder is doing.
        CALLED BY: the tests, while the reading of a folder stands at a hold
        RETURNS: Nothing; its reading has ended, and its columns and ticks are in place.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel

        def stands_there() -> bool:
            """WHAT: Whether it is the window's list, and nothing is being read any more. RETURNS: True or False."""
            is_reading = tab._load_worker is not None and tab._load_worker.isRunning()
            return not is_reading and _is_same_place(tab.get_file_path(), workbook)

        wait_until(stands_there, lambda: f"{Path(workbook).name}; the window holds {tab.get_file_path()}")
        let_the_window_work()

    def browse_list(self, workbook: Path, wait: bool = True, answer: str | None = None) -> None:
        """
        WHAT: The click on Browse… on the Excel tab, with its file window answered.
        CALLED BY: the tests
        EDGE CASES HANDLED: the file cannot be loaded → the test announces the box `Error Loading File` before
        PARAMETERS: answer (str | None): to `Failed Emails Left`, "yes" or "no", when failed clients are left; None:
                    that question must not come.
        RETURNS: Nothing. The columns are the app's own guess; everyone is ticked.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel
        self._look(tab, tab.browse_btn, "Browse... on the Excel tab")
        self.dialogs.answer_file(constants.TITLE_SELECT_EXCEL_FILE, [workbook])
        self._answer_who_is_left(answer)
        tab.browse_btn.click()
        self._after_a_request(wait)

    def browse_folder(self, folder: Path, wait: bool = True) -> None:
        """
        WHAT: The click on Browse… on the Attachments tab, with its folder window answered.
        CALLED BY: the tests
        EDGE CASES HANDLED: the folder cannot be opened → the test announces the box `Error` before
        RETURNS: Nothing. "Include subfolders" stays as it is ticked.
        """
        __tracebackhide__ = True
        tab = self.window.tab_attachments
        self._look(tab, tab.browse_btn, "Browse... on the Attachments tab")
        self.dialogs.answer_file(constants.TITLE_SELECT_ATTACHMENTS_FOLDER, [folder])
        tab.browse_btn.click()
        self._after_a_request(wait)

    def refresh_list(self, wait: bool = True, answer: str | None = None) -> None:
        """
        WHAT: A click on Refresh on the Excel tab.
        CALLED BY: the tests
        PARAMETERS: answer (str | None): as in browse_list(). A Refresh that reads the same place again asks nothing;
                    one that reads another place does (plan of 1.1, P50).
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel
        self._look(tab, tab.reload_btn, "Refresh on the Excel tab")
        self._answer_who_is_left(answer)
        tab.reload_btn.click()
        self._after_a_request(wait)

    def apply_start(self, row: int, column: int = 1, wait: bool = True, answer: str | None = None) -> None:
        """
        WHAT: Types into "Data starts at" and clicks Apply.
        CALLED BY: the tests
        PARAMETERS: row, column (int): of the headings, counted from 1; Apply always reads with both boxes.
                    answer (str | None): as in browse_list(), when this is another place than the one on the screen.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel
        for box, name in ((tab.start_row_spin, "Data starts at, Row"), (tab.start_col_spin, "Data starts at, Column")):
            self._look(tab, box, name)
        tab.start_row_spin.setValue(row)
        tab.start_col_spin.setValue(column)
        typed = tab.start_row_spin.value(), tab.start_col_spin.value()
        if typed != (row, column):
            raise AssertionError(f"The boxes take only {typed} in the place of {(row, column)}")
        self._look(tab, tab.apply_offset_btn, "Apply")
        self._answer_who_is_left(answer)
        tab.apply_offset_btn.click()
        self._after_a_request(wait)

    def choose_sheet(self, name: str, wait: bool = True, answer: str | None = None) -> None:
        """
        WHAT: Picks this sheet in the Worksheet box.
        CALLED BY: the tests
        EDGE CASES HANDLED: it is not offered, or is the one already shown → AssertionError: to choose it again does
              nothing in the app
        PARAMETERS: answer (str | None): as in browse_list(). After a No the box names the sheet on the screen again.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel
        if tab.sheet_combo.currentText() == name:
            raise AssertionError(f"The Worksheet box shows `{name}` already: to choose it again does nothing")
        self._answer_who_is_left(answer)
        self._pick(tab, tab.sheet_combo, "Worksheet", name)
        self._after_a_request(wait)

    def choose_columns(self, **choices: str | None) -> None:
        """
        WHAT:
            Picks headings in the column boxes themselves, as a person does; OR and AND by their buttons.

        CALLED BY:
            → the tests in which the app's own guess, or the capitals of a heading, matter

        EDGE CASES HANDLED:
            - A heading is not offered, or not with these capitals → AssertionError
            - A heading stands there twice (G26) → the first one is picked

        PARAMETERS:
            choices (str | None): by the keys of load_list(), such as identifier2="Return Type". None is `-- None --`,
                which the box of To does not offer.

        RETURNS:
            None
        """
        __tracebackhide__ = True
        whole_mapping(choices)  # says so when the app has no such key
        tab = self.window.tab_excel
        boxes = {
            "to": (tab.to_combo, "To Email"),
            "cc": (tab.cc_combo, "CC"),
            "bcc": (tab.bcc_combo, "BCC"),
            "identifier": (tab.identifier_combo, "Identifier 1"),
            "identifier2": (tab.identifier2_combo, "Identifier 2"),
        }
        for key, choice in choices.items():
            if key in boxes:
                self._pick(tab, *boxes[key], constants.NO_COLUMN if choice is None else choice)
            else:
                button = {"OR": tab.logic_or_radio, "AND": tab.logic_and_radio}[choice]
                self._look(tab, button, button.text())
                button.click()
        self._after_a_request(wait=True)

    def _pick(self, tab: QWidget, box: QComboBox, name: str, entry: str) -> None:
        """WHAT: Chooses an entry of a drop-down box by its exact text. CALLED BY: self. RETURNS: Nothing."""
        __tracebackhide__ = True
        self._look(tab, box, name)
        offered = [box.itemText(place) for place in range(box.count())]
        if entry not in offered:
            raise AssertionError(f"`{entry}` is not offered in the box {name}, only {offered}")
        self._choose(box, offered.index(entry))

    def columns(self) -> dict[str, str | None]:
        """
        WHAT: The six column choices as they stand now.
        CALLED BY: the tests; self → load_list(), set_up()
        RETURNS: By the app's keys; None for `-- None --`, and for every box while there is no list.
        """
        return self.window.tab_excel.get_column_mapping()

    def validate_emails(self, box: str) -> ShownDialog:
        """
        WHAT: A click on Validate Emails.
        CALLED BY: the tests
        PARAMETERS: box (str): the title of the box that must come; it is announced here.
        RETURNS: That box.
        """
        __tracebackhide__ = True
        tab = self.window.tab_excel
        self._look(tab, tab.validate_btn, "Validate Emails")
        already = len(self.dialogs.shown)
        self.dialogs.answer(box, "ok")
        tab.validate_btn.click()
        return self._box_since(already, box, "after Validate Emails")

    def rescan(self, wait: bool = True) -> None:
        """WHAT: A click on Rescan on the Attachments tab. CALLED BY: the tests. RETURNS: Nothing."""
        __tracebackhide__ = True
        tab = self.window.tab_attachments
        self._look(tab, tab.scan_btn, "Rescan")
        tab.scan_btn.click()
        self._after_a_request(wait)

    def switch_files(self, everyone: bool = True, client_files: bool = True) -> None:
        """
        WHAT: The two tick boxes at the top of the Attachments tab; clicked only where they stand otherwise.
        CALLED BY: the tests; self → ready_to_send()
        PARAMETERS: everyone (bool): the files for everyone go along; client_files (bool): each client's own do.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_attachments
        for box, on in ((tab.enable_static_check, everyone), (tab.enable_dynamic_check, client_files)):
            self._look(tab, box, box.text())
            if box.isChecked() is not on:
                box.click()
        self._after_a_request(wait=True)

    def test_matching(self, text: str) -> tuple[str, list[str]]:
        """
        WHAT: Types a text into Test Matching and clicks Test.
        CALLED BY: the tests
        RETURNS: The title of the list as a person reads it, and its lines, such as "201_GSTR3B.pdf  (52 B)".
        """
        __tracebackhide__ = True
        tab = self.window.tab_attachments
        self._look(tab, tab.test_input, "Test Matching")
        tab.test_input.setText(text)
        self._look(tab, tab.test_btn, "Test")
        tab.test_btn.click()
        self._after_a_request(wait=True)
        shown = tab.matched_files_list
        lines = [shown.list_widget.item(line).text() for line in range(shown.list_widget.count())]
        return re.sub("</?b>", "", shown.title_label.text()), lines

    def match_report(self, path: Path, box: str = constants.TITLE_REPORT_GENERATED) -> ShownDialog:
        """
        WHAT: A click on Generate Report, saved under this path.
        CALLED BY: the tests
        PARAMETERS: box (str): the title of the box at the end; it is announced here, and so is the file window. For a
                    file that cannot be written `Report Not Saved`.
        RETURNS: That box.
        """
        __tracebackhide__ = True
        tab = self.window.tab_attachments
        self._look(tab, tab.report_btn, "Generate Report")
        already = len(self.dialogs.shown)
        self.dialogs.answer_file(constants.TITLE_SAVE_MATCH_REPORT, [path])
        self.dialogs.answer(box, "ok")
        tab.report_btn.click()
        self._after_a_request(wait=True)
        return self._box_since(already, box, "after Generate Report")

    def save_ticked_as(self, name: str) -> None:
        """
        WHAT: Save Selection… on the Recipients tab, with this name typed into its box.
        CALLED BY: the tests
        EDGE CASES HANDLED: a list of this name exists → the test announces `Overwrite?` before
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_recipients
        self._look(tab, tab.save_list_btn, "Save Selection...")
        self.dialogs.answer(constants.TITLE_SAVE_RECIPIENT_LIST, name)
        tab.save_list_btn.click()
        self._after_a_request(wait=True)

    def load_saved_list(self, name: str) -> None:
        """
        WHAT: Chooses this list in the Saved Lists box and clicks Load.
        CALLED BY: the tests
        EDGE CASES HANDLED: a client of the list is not there any more → the test announces `Partial Load` before
        PARAMETERS: name (str): without the number the box shows behind it.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        tab = self.window.tab_recipients
        offered = [tab.lists_combo.itemText(place) for place in range(tab.lists_combo.count())]
        entry = next((entry for entry in offered if entry.rpartition(" (")[0] == name), name)
        self._pick(tab, tab.lists_combo, "Saved Lists", entry)
        self._look(tab, tab.load_list_btn, "Load on the Recipients tab")
        tab.load_list_btn.click()
        self._after_a_request(wait=True)

    def preview(self, row: int) -> dict[str, Any]:
        """
        WHAT:
            Opens the Preview tab afresh, chooses the client of this row and reads what the tab shows.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - Preview is in front already → left and opened again, so that it shows the letter and the files of now. It
              does not put the emails of the Send tab together
            - The client is not ticked → Preview does not offer it: AssertionError
            - The entry that stands for this row names another client → AssertionError. Not looked at while "Display as"
              is "Custom...", which may leave the address out
            - The tab is greyed out → AssertionError: Qt would open it all the same

        PARAMETERS:
            row (int): the row in the list.

        RETURNS:
            dict: `to`, `subject`, `body_text`, `files` (the lines of the list, each with its sign and its size) and
            `every_text` (a list: every text a person can see on the tab, hidden parts left out).
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        tab, tabs = self.window.tab_preview, self.window.tab_widget
        self._look_at_the_tab(tab, "Preview")
        if tabs.currentWidget() is tab:
            tabs.setCurrentWidget(self.window.tab_recipients)
        tabs.setCurrentWidget(tab)
        self._after_a_request(wait=True)
        place = tab.recipient_combo.findData(row)
        if place < 0:
            raise AssertionError(f"Preview does not offer the client of row {row}; ticked are {self.ticked()}")
        address = str(self.window.tab_excel.get_data()[row].get(self.columns()["to"], ""))
        if address not in tab.recipient_combo.itemText(place) and tab.format_combo.currentData() != "custom":
            shown = tab.recipient_combo.itemText(place)
            raise AssertionError(f"The entry of Preview that stands for row {row} ({address}) reads `{shown}`")
        self._look(tab, tab.recipient_combo, "the client in Preview")
        self._choose(tab.recipient_combo, place)
        return {
            "to": tab.to_display.text(),
            "subject": tab.subject_display.text(),
            "body_text": tab.body_browser.toPlainText(),
            "files": [tab.attachment_list.item(line).text() for line in range(tab.attachment_list.count())],
            "every_text": _texts_a_person_sees(tab),
        }

    def new_session(self, answer: str = "yes") -> None:
        """
        WHAT: File › New Session, with the answer to its question `New Session?`.
        CALLED BY: the tests
        EDGE CASES HANDLED: failed clients are left → the same question, with a longer text from 1.1 on. During a run
                    `Sending in Progress` comes in its place, from 1.1 on: the test announces that box, and chooses the
                    entry by choose_in_menu(constants.MENU_NEW_SESSION)
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self.dialogs.answer(constants.TITLE_NEW_SESSION_QUESTION, answer)
        self.choose_in_menu(constants.MENU_NEW_SESSION)

    def save_session(self) -> None:
        """WHAT: File › Save Session. CALLED BY: the tests. RETURNS: Nothing; it opens no box when it works."""
        __tracebackhide__ = True
        self.choose_in_menu(constants.MENU_SAVE_SESSION)

    def load_profile(self, path: Path, answer: str | None = "yes", wait: bool = True) -> None:
        """
        WHAT:
            Profile › Load Profile…, with this file chosen in its window.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - The app reads the workbook and the folder at the same time, and which ends first decides today whether the
              clients get their own files (G50) → with wait the driver holds the workbook back until the folder has been
              read. The checks of that fault use wait=False and holds of their own
            - The profile names no workbook, or one that is gone → nothing is held back
            - The file is no profile → answer=None: neither question nor success is announced; the test announces what
              comes instead, as for every other box
            - Failed clients are left → the same question with a longer text, as in new_session()
            - A run is going → from 1.1 on `Sending in Progress` comes before any file window: as in new_session()

        PARAMETERS:
            path (Path): the file.
            answer (str | None): to `Load Profile?`; for "yes" `Profile Loaded` is announced as well.
            wait (bool): False does not wait at all.

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self.dialogs.answer_file(constants.TITLE_LOAD_PROFILE, [path])
        if answer is not None:
            self.dialogs.answer(constants.TITLE_LOAD_PROFILE_QUESTION, answer)
        if answer == "yes":
            self.dialogs.answer(constants.TITLE_PROFILE_LOADED, "ok")

        held_back = None
        if wait and not self._stand_ins.next_loads:
            held_back = self._stand_ins.new_hold("load_profile(), which holds the workbook back for the folder")
            self._stand_ins.next_loads.append(held_back)
        self.choose_in_menu(constants.MENU_LOAD_PROFILE, wait=False)
        if held_back is not None:
            self._wait_for_a_worker(self.window.tab_attachments._scan_worker, "the reading of the profile's folder")
            with contextlib.suppress(ValueError):  # nobody has come to it yet: then it must hold no later reading
                self._stand_ins.next_loads.remove(held_back)
            held_back.release()
        self._after_a_request(wait)

    def save_profile(self, path: Path, box: str = constants.TITLE_PROFILE_SAVED) -> None:
        """
        WHAT: Profile › Save Profile…, saved under this path.
        CALLED BY: the tests
        PARAMETERS: path (Path): the app adds `.json` when it is missing; box (str): the box at the end, announced here:
                    `Save Error` for a file that cannot be written.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self.dialogs.answer_file(constants.TITLE_SAVE_PROFILE, [path])
        self.dialogs.answer(box, "ok")
        self.choose_in_menu(constants.MENU_SAVE_PROFILE)

    def choose_in_menu(self, entry: str, wait: bool = True) -> None:
        """
        WHAT:
            Chooses an entry of the window's menus, as a click does. An entry that stands in no menu, or in one that is
            hidden or greyed out, is not there.

        WHY ADDED:
            The entries have no names. The names above announce the boxes of an entry that works; a check in which other
            boxes come announces all of them itself and chooses the entry here (not locked).

        CALLED BY:
            → self → new_session(), save_session(), load_profile(), save_profile(); the tests

        PARAMETERS:
            entry (str): the end of its text, without the sign & and without the picture in front; those the tests need
                stand in constants.py as MENU_….

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        entries = {action: action.text().replace("&", "") for action in self._entries_of_the_menus()}
        matching = [action for action, text in entries.items() if text.endswith(entry)]
        if len(matching) != 1:
            raise AssertionError(f"Not exactly one entry of the menus ends in `{entry}`: {list(entries.values())}")
        if not (matching[0].isEnabled() and matching[0].isVisible()):
            raise AssertionError(f"Nobody could choose `{entry}` now")
        matching[0].trigger()
        self._after_a_request(wait)

    def _entries_of_the_menus(self) -> list[QAction]:
        """
        WHAT: Every entry a person can get to from the bar at the top of the window, those of submenus too.
        WHY ADDED: Asked for all its entries, the window also names one that was made and never put into a menu: nobody
                   could find it, and the checks were green (tried).
        CALLED BY: choose_in_menu()
        RETURNS: In no order that matters; a line between two entries is none.
        """
        entries, menus = [], [self.window.menuBar()]
        while menus:
            for action in menus.pop().actions():
                if action.menu() is None:
                    entries += [] if action.isSeparator() else [action]
                elif action.isEnabled() and action.isVisible():
                    menus.append(action.menu())
        return entries

    def fire_auto_save(self) -> None:
        """
        WHAT: The window's own three-minute timer fires now, by its own signal.
        WHY ADDED: Called by its name, the function behind it would run even if the timer were joined to nothing.
        CALLED BY: the tests
        EDGE CASES HANDLED: the timer stands still, as after a close → AssertionError: it would not fire
        RETURNS: Nothing. During a run the app saves nothing (R39).
        """
        __tracebackhide__ = True
        timer = self.window.auto_save_manager._timer
        if timer is None or not timer.isActive():
            raise AssertionError("The timer of the automatic save stands still")
        timer.timeout.emit()

    def hold_next_load(self) -> Hold:
        """
        WHAT: The next reading of a workbook waits before anything of it is read, whichever way it is asked for.
        CALLED BY: the tests
        EDGE CASES HANDLED: asked for twice → the two next readings wait, each at its own hold. Several windows → the
              next reading of any of them
        RETURNS: Hold
        """
        hold = self._stand_ins.new_hold("hold_next_load()")
        self._stand_ins.next_loads.append(hold)
        return hold

    def hold_next_save(self) -> Hold:
        """
        WHAT: The next save of the progress file waits before anything of it is written: Outlook has answered, and the
              app is still noting that down. Every other save goes through.
        CALLED BY: the tests, in the middle of a run
        EDGE CASES HANDLED: asked for before the click on Start → the first save of the run comes here in the window's
              own thread, which nobody can hold; wait_until_reached() says so. Asked for twice → the two next saves wait
        RETURNS: Hold
        """
        hold = self._stand_ins.new_hold("hold_next_save()")
        self._stand_ins.saves.holds.append(hold)
        return hold

    def hold_after_result(self, work: str) -> Hold:
        """
        WHAT:
            The next worker of this kind is held when it has told its result, and before its thread ends.

        WHY ADDED:
            From 1.1 on the app must wait for such a thread before another one takes its place, or the window goes (plan
            of 1.1, P61). Usually it ends a moment later by itself, so a wait that the app has forgotten shows nowhere.

        CALLED BY:
            → the tests, before the worker tells its result

        EDGE CASES HANDLED:
            - The app waits for this thread, when it takes the result in or in the next step → its window stands still,
              and so does the test, which cannot release() it then. So say release_soon() straight away
            - The box that comes with the result is announced by the test, or by wait_run_end(). That one waits for the
              thread as well, so release_soon() comes before it
            - Asked for twice → the two next workers of this kind are held, each at its own

        PARAMETERS:
            work (str): "run", "test email", "connection", "workbook" or "folder".

        RETURNS:
            Hold
        """
        __tracebackhide__ = True
        if work not in constants.WORKERS_OF_THE_APP:
            raise AssertionError(f"`{work}` is none of {sorted(constants.WORKERS_OF_THE_APP)}")
        return self._stand_ins.hold_after_result(work)

    def hold_next_scan(self, after_files: int = 0) -> Hold:
        """
        WHAT:
            The next reading of a client folder waits when so many files have been taken in; at the end, if the folder
            has fewer.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - It has begun by then. In version 1.8.0 the app has emptied its old list of files and its old answers; from
              1.1 on nothing of a reading counts before it has ended. files_taken_in() says how far it has got
            - Which files are the first ones → this one reading hands them out by their names, capitals ignored

        PARAMETERS:
            after_files (int): 0 is before the first.

        RETURNS:
            Hold
        """
        name = f"hold_next_scan(after_files={after_files})" if after_files else "hold_next_scan()"
        hold = self._stand_ins.new_hold(name)
        self._stand_ins.next_scans.append((after_files, hold))
        return hold

    def files_taken_in(self) -> list[str]:
        """
        WHAT: The names of the files that the newest reading of a client folder has taken in so far, in its order.
        WHY ADDED: From 1.1 on its files count only when it has ended, so nothing in the window says where it stands.
        CALLED BY: the tests
        RETURNS: A new list, without folders; also after the reading has ended. Empty before the first one.
        """
        return list(self._stand_ins.files_taken_in)

    # -------------------------------------------------------------------------
    # What stands in the window
    # -------------------------------------------------------------------------
    def bottom_line(self) -> str:
        """
        WHAT: The line at the bottom of the window as it stands now.
        CALLED BY: the tests
        RETURNS: The text; "" when the app has let it vanish, which most do after 4 seconds.
        """
        return self.window.status_bar.currentMessage()

    def set_up(self) -> dict[str, Any]:
        """
        WHAT:
            Everything a person has set up, read from the window itself: to compare before and after.

        CALLED BY:
            → the tests

        RETURNS:
            dict: `workbook` (its path as the window holds it; None without a list), `rows` (as get_data() gives them,
            but copies: a client the app changes in its place must not change in an answer given before),
            `columns` (as .columns()), `subject`, `body_text` (the letter, by plain_text()), `universal_bcc` (the text
            in its box), `everyone` (a list of paths), `client_folder` (the text in the Folder box), `subfolders` (the
            tick), `everyone_on` and `client_files_on` (the two switches), `ticked` (sorted row numbers).
        """
        excel, letter, files = self.window.tab_excel, self.window.tab_compose, self.window.tab_attachments
        return {
            "workbook": excel.get_file_path(),
            "rows": [dict(client) for client in excel.get_data()],
            "columns": self.columns(),
            "subject": letter.get_subject_template(),
            "body_text": plain_text(letter.get_body_template()),
            "universal_bcc": letter.universal_bcc_input.text(),
            "everyone": files.get_static_attachments(),
            "client_folder": files.folder_input.text(),
            "subfolders": files.is_recursive(),
            "everyone_on": files.is_static_enabled(),
            "client_files_on": files.is_dynamic_enabled(),
            "ticked": self.ticked(),
        }

    def threads(self, work: str) -> list[int]:
        """
        WHAT:
            In which thread a kind of work was done, in order, one entry for each time (C11).

        CALLED BY:
            → the tests. First look that there are as many entries as expected: an empty list proves nothing

        PARAMETERS:
            work (str): "workbook" or "folder": the reading. "connection": the attempt to connect. "email":
                CreateItem(0), by which the app creates an email in Outlook; not the putting together of its text and
                files, which the window does in its own thread.

        RETURNS:
            list[int]: as threading.get_ident() names them; those of all windows of the test.
        """
        __tracebackhide__ = True
        done_in = {
            "workbook": self._stand_ins.workbook_threads,
            "folder": self._stand_ins.folder_threads,
            "connection": self.outlook.connection_threads,
            "email": [item.thread_id for item in self.outlook.items],
        }
        if work not in done_in:
            raise AssertionError(f"`{work}` is none of {sorted(done_in)}")
        return list(done_in[work])

    # -------------------------------------------------------------------------
    # Ends and stories
    # -------------------------------------------------------------------------
    @property
    def has_closed(self) -> bool:
        """
        WHAT: Whether a close of this window was accepted, whether the test or the app itself has asked for it.
        WHY ADDED: That it is hidden says nothing: before a restart the window of a test is hidden all the time.
        CALLED BY: the tests; self
        """
        return self._at_work_at_the_close is not None

    def close_normally(self, answer: str = "yes") -> bool:
        """
        WHAT:
            Closes the window as its X does. When it has closed, the program is over: its timers are stopped, a run or a
            reading that still goes is cut off, and every thread is waited for.

        CALLED BY:
            → the tests; self → restart()

        CALLS:
            → self → _end()

        EDGE CASES HANDLED:
            - A run is going → its question `Sending in Progress` is announced with this answer. Whether one goes, the
              driver knows from its worker, not from the app: one that has lost sight of its run, and does not ask,
              fails the test, and so does one that still asks when the test has waited for the end of every run (tried)
            - After a Yes the window stays open, from 1.1 on: the app first finishes the email in hand, and then it
              closes by itself → this lets go whoever of this window stands at a hold, as an Outlook that answers would,
              and waits until the window has closed. Version 1.8.0 closes at once: nobody is let go before he is cut off
            - It is the last email of the run that is in hand → the box of its end comes first; the test announces it
            - Nobody has waited for the end of the run → its thread may have ended a moment ago, and the window has not
              heard of it: then the app still asks, and is answered
            - Of two runs at the same time the first has ended → the app asks nothing (G43), and this fails the test. A
              check of that calls window.close()
            - An email is in hand, and the app does not wait for it (1.8.0) → Outlook has it already: it goes on as
              asked, once; the saved files do not know it
            - It has ended before → AssertionError: closed a second time, it would save its old state once more. The
              test has closed it by window.close() → for the same reason it is not closed again, only brought to its end
            - A check of what closing itself does to a run (G10, C30) → calls window.close(), which lets nobody go,
              looks, and then says wait_until_closed()

        PARAMETERS:
            answer (str): "yes" or "no".

        RETURNS:
            bool: False when the window has stayed open. Raises AssertionError when it does not close after a Yes.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        self._note_workers()
        is_going = any(run.worker.isRunning() for run in self._runs)
        will_ask = is_going or (self.send_tab.is_sending() and not all(run.was_waited_for for run in self._runs))
        if not self.has_closed:
            if will_ask:
                self.dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, answer)
            if not self.window.close() and not (will_ask and answer == "yes"):
                return False
            wait_until(self._has_closed_while_everybody_goes_on, self._what_keeps_it_open)
        self._end()
        return True

    def wait_until_closed(self) -> list[str]:
        """
        WHAT:
            Waits until this window has closed by itself, and lets nobody go before that. Then the program is over, as
            after close_normally().

        WHY ADDED:
            From 1.1 on a window that is closed during a run closes when that run has ended. Whether the app has waited
            for the thread of the run as well can only be seen in the moment of the close: after it the driver lets go
            and waits for everybody itself, and would hide a wait that the app has forgotten (plan of 1.1, P61).

        CALLED BY:
            → the tests, after a window.close() of their own and the release() that lets the run go on

        CALLS:
            → self → _end()

        EDGE CASES HANDLED:
            - It has closed already, inside window.close() → at once
            - It does not close → AssertionError after 5 seconds, which says who is still at work, and at which hold

        RETURNS:
            list[str]: who of this window was still at work when it closed, by the names of the app's classes. From 1.1
            on the thread of a run, "SendWorker", must not be among them. To be sure that a forgotten wait is seen, hold
            that thread: hold_after_result("run").release_soon().
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        wait_until(lambda: self.has_closed, self._what_keeps_it_open)
        self._end()
        return list(self._at_work_at_the_close)

    def _has_closed_while_everybody_goes_on(self) -> bool:
        """WHAT: Whether it has closed; until then lets go whoever of it is held. CALLED BY: close_normally()."""
        if not self.has_closed:
            self._let_go_whoever_is_held()
        return self.has_closed

    def _what_keeps_it_open(self) -> str:
        """WHAT: For a wait that was in vain: what was waited for, and who is still at work. RETURNS: The words."""
        running = [worker for worker in self._workers if worker.isRunning()]
        who = "; ".join(self._what_still_goes(type(worker).__name__, worker) for worker in running)
        return f"the window to close by itself; still at work: {who or 'nobody'}"

    @property
    def close_wait_runs(self) -> bool:
        """
        WHAT: Whether the clock runs that gives closing its 30 seconds, until the app asks once more (message 13).
        CALLED BY: the tests: from 1.1 on it runs after the Yes, and stands still as soon as the run has ended
        RETURNS: False as well for a version that has no such clock.
        """
        return self._close_wait() is not None

    def fire_close_wait(self) -> None:
        """
        WHAT: The 30 seconds are over now: the window's own clock of closing fires, by its own signal.
        WHY ADDED: No check waits for 30 seconds; and called by its name, the function behind the clock would run even
                   if the clock were joined to nothing.
        CALLED BY: the tests, which announce the box that comes, or see that none does
        EDGE CASES HANDLED: the clock stands still → AssertionError: it would not fire
        ASSUMPTIONS: it is one QTimer of config.CLOSE_WAIT_SECONDS, held by the window, as its child or its attribute.
        RETURNS: Nothing.
        """
        __tracebackhide__ = True
        self._fail_if_it_has_ended()
        timer = self._close_wait()
        if timer is None:
            raise AssertionError("The window does not wait for the email in hand: no clock of closing runs")
        if timer.isSingleShot():
            timer.stop()  # as Qt does before it tells
        timer.timeout.emit()

    def _close_wait(self) -> QTimer | None:
        """WHAT: The clock of closing, if it runs; otherwise None. CALLED BY: close_wait_runs, fire_close_wait()."""
        import config

        milliseconds = 1000 * getattr(config, "CLOSE_WAIT_SECONDS", 0)  # version 1.8.0 has no such number
        running = (timer for timer in self._timers() if timer.isActive() and timer.interval() == milliseconds)
        return next(running, None) if milliseconds else None

    def _timers(self) -> list[QTimer]:
        """WHAT: Every timer that hangs on this window, or that it or one of its tabs holds. CALLED BY: self."""
        held = [value for part in self._parts for value in list(vars(part).values()) if isinstance(value, QTimer)]
        return [*self.window.findChildren(QTimer), *held]

    def restart(self, restore: str | None) -> "AppHarness":
        """
        WHAT:
            Closes the window normally and starts the app again on the same data folder, as main.py does: the window is
            shown, then it connects to Outlook and looks for a saved session.

        CALLED BY:
            → the tests: `app = app.restart("yes")`

        CALLS:
            → self → close_normally(), _start_again()

        EDGE CASES HANDLED:
            - The restore question comes after every normal close, even of an untouched app (G115)
            - A run is going → closed with Yes, as in close_normally(): from 1.1 on the email in hand is finished and
              noted first, whichever hold it stands at
            - The test has closed the window before, to do something while the app is closed → it is only started again.
              Closed a second time, it would save its session over what the test has done
            - A hold of the pretend Outlook, or of the next reading, that nobody has come to yet → stays in force for
              the new window. A park does not: it belongs to a run of the window it was asked of

        PARAMETERS:
            restore (str | None): "yes" or "no" announces the answer to `Restore Previous Session?`; None: it must not
                come. Every other box of a restore is announced by the test before.

        RETURNS:
            AppHarness: the driver of the new window, once the question is answered, every reading has ended (or stands
            at a hold), the saved choices are applied, and the attempt to connect has ended (or stands at a hold).
        """
        __tracebackhide__ = True
        if not self._has_ended and not self.close_normally():
            raise AssertionError("The window has stayed open, so nothing can start again")
        return self._start_again(restore)

    def kill_and_restart(self, restore: str | None) -> "AppHarness":
        """
        WHAT:
            The app "dies": no close and no question. Then it starts again, as in restart().

        CALLED BY:
            → the tests

        CALLS:
            → self → _end(), _start_again()

        EDGE CASES HANDLED:
            - From this moment the old window's threads write and show nothing any more; the saved files stay byte for
              byte as they were, the log aside
            - An email is in hand → Outlook has it already: it goes on as asked, and nothing after it is handed over
            - The app has ended the program at once (ended_at_once) → the same has happened then already; it only starts
              again

        PARAMETERS:
            restore (str | None): as in restart().

        RETURNS:
            AppHarness: the driver of the new window.
        """
        __tracebackhide__ = True
        self._end()
        self.window.hide()
        return self._start_again(restore)

    def _start_again(self, restore: str | None) -> "AppHarness":
        """
        WHAT:
            A new window on the same data folder, started as main.py starts it, with the restore question answered.

        CALLED BY:
            → self → restart(), kill_and_restart()

        EDGE CASES HANDLED:
            - The question should come and does not, or comes and should not → AssertionError here, not only at the end
            - main.py's start sets two things off "in a moment" → a third one, set off behind them, says when both ran
            - This driver has started the app again already → AssertionError: the test has forgotten the `app = `

        RETURNS:
            AppHarness
        """
        __tracebackhide__ = True
        if self._was_started_again:
            self._fail_if_it_has_ended()
        self._was_started_again = True
        question = constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION
        already = len(self.dialogs.shown)
        if restore is not None:
            self.dialogs.answer(question, restore)
        again = AppHarness.start(self.office, self.outlook, self.dialogs, self._monkeypatch, show=True)
        again.window.start_background_init()
        both_are_done: list[bool] = []
        QTimer.singleShot(0, lambda: both_are_done.append(True))
        wait_until(lambda: bool(both_are_done), "the start of the new window")

        has_come = question in [shown.title for shown in self.dialogs.shown[already:]]
        should_come = restore is not None
        if has_come != should_come:
            raise AssertionError(f"The question `{question}` has {'come' if has_come else 'not come'}")
        again._note_workers()
        again.wait_for_reads()
        again._wait_for_the_connection()
        return again

    def run_cancelled_after(self, k: int = 2) -> None:
        """
        WHAT:
            S-CANCEL2: Start, Yes, and Cancel in the pause after the k-th email, with the emails the Send tab holds now.

        CALLED BY:
            → the tests

        CALLS:
            → self → park_at_pause(), click_start(), click_cancel(), wait_run_end()

        EDGE CASES HANDLED:
            - It loads nothing, ticks nobody, chooses no mailbox and leaves Preview mode as it is
            - Clients that are refused count among the k
            - There are no more than k emails → the run has no such pause: AssertionError

        RETURNS:
            None: the run has ended without a box, and the window has handled its end.
        """
        __tracebackhide__ = True
        park = self.park_at_pause(k, next_run=True)
        self.click_start()
        park.wait_until_reached()
        self.click_cancel()
        park.release()
        self.wait_run_end(box=None)

    def run_stopped_by_three_failures(self, rows: Iterable[int] = (2, 3, 4)) -> None:
        """
        WHAT: S-STOP3: these three clients are refused, one after the other; Start, Yes; the app stops by itself.
        CALLED BY: the tests
        PARAMETERS: rows (Iterable[int]): rows of the list. They stay refused until outlook.accept_everything().
        RETURNS: Nothing; the box `Sending Stopped` has come, in Preview mode `Preview Stopped`, and is announced here.
        """
        __tracebackhide__ = True
        self._refuse_rows(rows)
        self.click_start()
        self.wait_run_end(self._by_mode(constants.TITLE_SENDING_STOPPED, constants.TITLE_PREVIEW_STOPPED))

    def run_with_failures(self, rows: Iterable[int] = (1, 4)) -> None:
        """
        WHAT: S-ERRORS2: these clients are refused; Start, Yes; the run reaches its end.
        CALLED BY: the tests
        PARAMETERS: rows (Iterable[int]): as in run_stopped_by_three_failures(), but never three in a row.
        RETURNS: Nothing; the box `Complete with Errors` has come, in Preview mode `Preview Finished with Errors`, and
                 is announced here.
        """
        __tracebackhide__ = True
        self._refuse_rows(rows)
        self.click_start()
        its_end = self._by_mode(constants.TITLE_COMPLETE_WITH_ERRORS, constants.TITLE_PREVIEW_FINISHED_WITH_ERRORS)
        self.wait_run_end(its_end)

    def _refuse_rows(self, rows: Iterable[int]) -> None:
        """WHAT: Outlook refuses the emails the Send tab holds for these rows. CALLED BY: the two starts above."""
        __tracebackhide__ = True
        for row in rows:
            self.outlook.refuse("; ".join(self._email_of(row).to))

    def fail_progress_saves(self, on: bool, times: int | None = None) -> None:
        """
        WHAT: The saves of the progress file fail while this is on, for every window of the test; all others work.
        CALLED BY: the tests (G71)
        PARAMETERS: times (int | None): only so many fail; 1 is the next one, which is the one the click on Start makes.
        RETURNS: Nothing.
        """
        self._stand_ins.saves.turn(on, times)

    def finish(self) -> None:
        """
        WHAT:
            The end of the test: ends every window of this test, the newest first, in silence.

        WHY ADDED:
            Nothing a window still does may open a box, hand over an email or reach the next test.

        CALLED BY:
            → tests/support/fence.py, straight after the body of the test (F9): no test has to call it, but may

        CALLS:
            → self → _StandIns.end()

        EDGE CASES HANDLED:
            - An email in hand → dropped: it counts neither as sent nor as shown
            - A run, a test email, a reading or an attempt to connect still goes, stands at no hold and comes to none →
              AssertionError when everything is done: nobody has waited for its end, so what comes of it is chance
            - Called twice, or by the driver of an earlier window → nothing is left to do

        RETURNS:
            None
        """
        __tracebackhide__ = True
        self._stand_ins.end()

    # -------------------------------------------------------------------------
    # How a window ends
    # -------------------------------------------------------------------------
    def _end(self) -> None:
        """
        WHAT: Ends this one window: cuts its workers off, lets go those that are held, and waits for all of them.
        CALLED BY: close_normally(), kill_and_restart()
        EDGE CASES HANDLED: holds of other windows, and holds nobody has come to yet → not touched
        RETURNS: Nothing. Raises AssertionError when a thread does not end.
        """
        __tracebackhide__ = True
        self._cut_off()
        still_at_work = self._wait_for_its_threads()
        if still_at_work:
            raise AssertionError("\n".join(still_at_work))

    def _cut_off(self) -> None:
        """
        WHAT:
            From now on nothing this window has set going reaches it, its saved files or Outlook any more, but for an
            email that is in hand.

        CALLED BY:
            → self → _end(); _StandIns.end(), for every window before anybody is let go; _StandIns.end_program()

        EDGE CASES HANDLED:
            - A worker has told the window something that is still queued → thrown away: Qt hands it over even to
              somebody who has been taken off the list since (tried)
            - Done already → nothing

        RETURNS:
            None
        """
        if self._has_ended:
            return
        self._note_workers()
        self._has_ended = True

        self.window.auto_save_manager.stop()
        for timer in self._timers():
            timer.stop()
        for run in self._runs:
            run.worker.cancel()
        self._stand_ins.cut_off.extend(self._workers)
        self.outlook.cut_off(self._workers)
        for worker in self._workers:
            worker.blockSignals(True)
            with contextlib.suppress(TypeError):  # so PyQt says that nobody was listening
                worker.disconnect()
        for listener in (self.window, *self.window.findChildren(QObject)):
            QCoreApplication.removePostedEvents(listener, QEvent.MetaCall)

    def _wait_for_its_threads(self) -> list[str]:
        """
        WHAT: Waits until every thread of this window has ended; whoever stands at a hold, or comes to one, is let go.
        CALLED BY: _end(), _StandIns.end()
        EDGE CASES HANDLED: the test has shortened WAIT_SECONDS → that does not count here (constants.py)
        RETURNS: What is still at work after 5 seconds, in words; mostly nothing.
        """

        def have_ended() -> bool:
            """WHAT: Lets go whoever stands at a hold, then looks. RETURNS: Whether all threads have ended."""
            self._let_go_whoever_is_held()
            return not any(worker.isRunning() for worker in self._workers)

        try:
            wait_until(have_ended, "the threads of a window that has ended", constants.WINDOW_ENDS_SECONDS)
        except AssertionError as in_vain:
            names = [type(worker).__name__ for worker in self._workers if worker.isRunning()]
            return [f"{in_vain}: {', '.join(names)}"]
        return []

    def _let_go_whoever_is_held(self) -> None:
        """WHAT: Releases every hold at which a worker of this window stands now, and no other. CALLED BY: self."""
        for worker in list(self._workers):
            hold = self._stand_ins.where_it_stands(worker)
            if hold is not None:
                hold.release()

    def _nobody_waited_for(self) -> list[str]:
        """
        WHAT:
            What this window still does, or whose end it has not handled yet: runs, test emails, readings, and the
            attempt to connect.

        WHY ADDED:
            What the test has looked at was not the end of that work, and it may be green for nothing. The fence cannot
            say so here as it does for a test without the driver (plan of 0.1, P44): finish() ends every worker before.

        CALLED BY:
            → self → _StandIns.end()

        EDGE CASES HANDLED:
            - It stands at a hold, or a hold is set to which it may still come → not told: it gets no further. A hold
              for another kind of work, or a park of an earlier window, excuses nobody (tried)
            - Its thread has ended, but the window has not worked since → told as well. That is read off the window: the
              boxes and buttons it holds back meanwhile. While a run goes they say nothing, because from 1.1 on it may
              hold them back too
            - The app says that it is sending, but the test has waited for the end of every run → told in other words:
              that is no mistake of the test
            - The window has been closed or has died → nothing is told: its workers were cut off and waited for

        RETURNS:
            list[str]: one text for each; mostly nothing.
        """
        if self._has_ended:
            return []
        self._note_workers()
        send, excel, files = self.send_tab, self.window.tab_excel, self.window.tab_attachments
        stand_ins, of_outlook = self._stand_ins, self.outlook.holds()
        next_scans = [hold for _, hold in stand_ins.next_scans]

        def behind(work: str) -> list[Hold]:
            """WHAT: The holds behind the result of this kind of worker. RETURNS: Mostly none."""
            return stand_ins.after_results.get(work, [])

        going = [run for run in self._runs if run.worker.isRunning()]
        of_every_run = [*of_outlook, *stand_ins.saves.holds, *behind("run")]
        found = [
            constants.NOBODY_WAITED.format(what="a run", name="wait_run_end()")
            for run in going
            if not stand_ins.may_be_held(run.worker, [*run.parks.values(), *of_every_run])
        ]
        if self.send_tab.is_sending() and not going:
            is_known_to_be_over = all(run.was_waited_for for run in self._runs)
            nobody_waited = constants.NOBODY_WAITED.format(what="a run", name="wait_run_end()")
            found.append(constants.SENDS_FOR_NOTHING if is_known_to_be_over else nobody_waited)

        # What else there is: its worker, what the window shows until it has handled the end, the holds it may come to
        others = (
            ("a test email", "wait_test_email_end()", getattr(send, "_test_worker", None),
             not send.test_btn.isEnabledTo(send), [*of_outlook, *behind("test email")]),
            ("an attempt to connect", "wait_connection_end()", send._init_worker,
             self.online_text() == constants.ONLINE_LINE_WHILE_CONNECTING, [*of_outlook, *behind("connection")]),
            ("the reading of a workbook", "wait_for_reads()", excel._load_worker,
             not excel.browse_btn.isEnabledTo(excel), [*stand_ins.next_loads, *behind("workbook")]),
            ("the reading of a client folder", "wait_for_reads()", files._scan_worker,
             not files.progress_bar.isHidden(), [*next_scans, *behind("folder")]),
        )
        for what, name, worker, shows_it, holds in others:
            if worker is None:
                continue
            is_at_work = worker.isRunning()
            is_not_handled = not is_at_work and shows_it and not going and not send.is_sending()
            if is_not_handled or (is_at_work and not stand_ins.may_be_held(worker, holds)):
                found.append(constants.NOBODY_WAITED.format(what=what, name=name))
        return found
