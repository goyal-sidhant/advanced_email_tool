"""
FILE: tests/support/hold.py

PURPOSE: One point at which a worker thread of the app waits until the test lets it go on; and the waiting of the
         test itself, during which the window goes on working.

CONTAINS:
- Hold                       — the point: stop_here(), reached, wait_until_reached(), release(), release_soon()
- wait_until()               — the test waits for something while the window works
- let_the_window_work()      — the window handles what is still queued, such as the late result of a worker
For tests/conftest.py alone (not locked):
- take_holds_that_ran_out()  — F9: the holds that nobody has released in time

DEPENDS ON:
- tests/support/constants.py → the time limits
- PyQt5.QtCore, PyQt5.QtWidgets → which worker stands at a hold; the window's queue

USED BY:
- tests/support/fake_outlook.py → an email, or an attempt to connect, that waits
- tests/support/app_harness.py  → a pause between two emails, or a reading, that waits; every wait of the driver
- tests/conftest.py             → a hold that ran out fails its test (F9)

HOW A TEST USES IT:
- It never makes a Hold itself. It asks for one: outlook.hold_send(3), app.park_at_pause(2), app.hold_next_scan().
- Then in this order: the click that starts the worker, hold.wait_until_reached(), what is to be looked at or done
  meanwhile, hold.release(), and a wait for the end: a worker that is let go needs a moment.
- From version 1.9.0 on the app itself waits for a worker that has told its result, and its window stands still
  meanwhile. The test stands still with it and could not say release(): it says hold.release_soon() before.
- Only the fixture `outlook` and the driver let holds go when a test ends. A test that makes a pretend Outlook of its
  own, and uses it without the driver, calls its release_holds(drop=True) itself: otherwise a worker left at such a hold
  waits out its 30 seconds, and the harmless test that is running then is red (tried).

CHANGE LOG:
| Date       | Change  | Why                                                                       |
|------------|---------|---------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B: what happens during a run must not depend on speed |
| 28-12-2026 | Changed | A wait can have a time of its own (point 138)                             |
| 28-12-2026 | Changed | Only descriptions (plan of 0.1, 16.8, points 109 and 110)                 |
| 02-01-2027 | Changed | Sub-phase 1.1: release_soon(), for a window that stands still while it    |
|            |         | waits for the worker that is held here                                    |
"""

# Group 1: Python standard library
import threading
from collections.abc import Callable
from time import monotonic, sleep  # the genuine ones: a test may put a clock or a pause of its own in place

# Group 2: Third-party libraries
from PyQt5.QtCore import QThread
from PyQt5.QtWidgets import QApplication

# Group 3: This project's modules
from support import constants

_ran_out: list[str] = []  # the names of the holds nobody has released in time; emptied by a look of the fence alone


def take_holds_that_ran_out() -> list[str]:
    """
    WHAT: The holds that have waited out their time since the last look, by their names. Forgets them.
    WHY ADDED: The worker has gone on by itself, so what the test saw after that was chance: the test must fail.
    CALLED BY: tests/conftest.py → what_was_noted(), at each of the fence's five looks (F9)
    RETURNS: Such as ["hold_send(2)"]; mostly nothing.
    """
    taken = list(_ran_out)
    _ran_out.clear()
    return taken


def let_the_window_work() -> None:
    """
    WHAT: Lets the window handle what is still queued. One round is enough for a result that is already there; the
          others are for what the handling of it sets off.
    CALLED BY: wait_until(), Hold.wait_until_reached(), tests/support/app_harness.py; a test may do it too
    RETURNS: Nothing; without a Qt application there is nothing to do.
    """
    application = QApplication.instance()
    if application is not None:
        for _ in range(constants.SETTLE_ROUNDS):
            application.processEvents()


def wait_until(condition: Callable[[], bool], what: str | Callable[[], str], seconds: float | None = None) -> None:
    """
    WHAT:
        Waits until the condition holds, and lets the window work meanwhile. Fails after 5 seconds.

    WHY ADDED:
        The result of a worker reaches the window only while the window works. A plain wait for the thread would
        never see it, and tests/conftest.py, which has such a helper too, cannot be loaded from here.

    CALLED BY:
        → Hold.wait_until_reached()
        → tests/support/app_harness.py → every wait of the driver

    CALLS:
        → self → let_the_window_work()

    EDGE CASES HANDLED:
        - The condition holds at once → nothing is handled any more: whoever needs that lets the window work himself
        - The test has replaced time.sleep or the clock → the genuine ones are used here
        - The test has shortened constants.WAIT_SECONDS, to see a wait in vain → that counts, but not for a wait with a
          time of its own

    PARAMETERS:
        condition (Callable[[], bool]): what is waited for; asked again and again.
        what (str | Callable[[], str]): the same in words, for the failure; a function is asked only then.
        seconds (float | None): how long; None is constants.WAIT_SECONDS, as it stands at that moment.

    RETURNS:
        None. Raises AssertionError when the time is over.
    """
    __tracebackhide__ = True
    seconds = constants.WAIT_SECONDS if seconds is None else seconds
    ends_at = monotonic() + seconds
    while not condition():
        if monotonic() > ends_at:
            words = what() if callable(what) else what
            raise AssertionError(f"Waited {seconds:g} seconds in vain for {words}")
        let_the_window_work()
        sleep(constants.DRIVER_LOOK_AGAIN_SECONDS)


class Hold:
    """
    One point at which a worker thread waits until the test lets it go on.

    It stops the first worker that comes; once released, it stops nobody any more.
    """

    def __init__(self, name: str) -> None:
        """
        WHAT: A hold that nobody has come to yet.
        CALLED BY: tests/support/fake_outlook.py, tests/support/app_harness.py
        PARAMETERS: name (str): how the test asked for it, such as "hold_send(2)"; it stands in every failure.
        """
        self.name = name
        self._has_been_reached = threading.Event()
        self._is_released = threading.Event()
        self._was_reached_by_the_window = False
        self._worker: QThread | None = None

    def stop_here(self) -> None:
        """
        WHAT:
            Called in the worker thread: notes that it got here, then waits until release().

        WHY ADDED:
            So a test can look at, or do, something at an exact moment of a run, however fast or slow the PC is.

        CALLED BY:
            → tests/support/fake_outlook.py → in Send(), Display() and at an attempt to connect
            → tests/support/app_harness.py → in the pause between two emails and in a reading

        EDGE CASES HANDLED:
            - Nobody releases it → after 30 seconds it goes on by itself, as after release(); the hold is noted, and
              the fence fails the test that is running then (F9)
            - It is reached in the window's own thread, because the work is done inside the click → it does not
              wait: the test itself would stand still. wait_until_reached() then fails and says so
            - It was released before anybody got here → it stops nobody

        ASSUMPTIONS:
            - The window's own thread is the main thread of the program, as in every test and in the practice window.

        RETURNS:
            None
        """
        if threading.get_ident() == threading.main_thread().ident:
            self._was_reached_by_the_window = True
            self._has_been_reached.set()
            return
        self._worker = QThread.currentThread()
        self._has_been_reached.set()
        if not self._is_released.wait(constants.HOLD_SECONDS):  # read at every stop, so that a check can shorten it
            _ran_out.append(self.name)
            self._is_released.set()

    @property
    def reached(self) -> bool:
        """WHAT: Whether somebody has come here. CALLED BY: the tests, the driver. RETURNS: True from then on."""
        return self._has_been_reached.is_set()

    @property
    def is_set(self) -> bool:
        """
        WHAT: Whether it still stops, or would stop, somebody: False once it is released or its time is over.
        CALLED BY: tests/support/fake_outlook.py, tests/support/app_harness.py (not locked)
        """
        return not self._is_released.is_set()

    def is_holding(self, worker: QThread) -> bool:
        """
        WHAT: Whether this worker stands here at this moment.
        WHY ADDED: The driver waits for a worker only until it has got to its hold; and when a window is closed, only
                   the workers of that window are let go.
        CALLED BY: tests/support/fake_outlook.py, tests/support/app_harness.py (not locked)
        RETURNS: True only between stop_here() and release().
        """
        return self._worker is worker and self.reached and self.is_set

    def wait_until_reached(self) -> None:
        """
        WHAT:
            Called by the test: waits until a worker stands here, then lets the window handle what is still queued.

        WHY ADDED:
            A worker tells the window about an email before it goes on to the pause. Without the last step the line of
            that email could still be missing on the screen, or come after the line of a Cancel ([19], M1).

        CALLED BY:
            → the tests, tests/support/app_harness.py

        CALLS:
            → self → wait_until(), let_the_window_work()

        RETURNS:
            None. Raises AssertionError after 5 seconds, or when it was reached in the window's own thread.
        """
        __tracebackhide__ = True
        wait_until(lambda: self.reached, f"a worker to come to {self.name}")
        if self._was_reached_by_the_window:
            raise AssertionError(
                f"{self.name} was reached in the window's own thread: the work was done inside the click, not by a "
                "worker, so nobody can be held there"
            )
        let_the_window_work()

    def release(self) -> None:
        """
        WHAT: The worker goes on with what it was about to do. Twice does no harm.
        CALLED BY: the tests; the driver, and the pretend Outlook, for the workers of a window that ends
        RETURNS: Nothing, and at once: whoever needs the worker's next step waits for it.
        """
        self._is_released.set()

    def release_soon(self) -> None:
        """
        WHAT:
            The worker is let go by itself, a moment after it has got here, also while the window stands still.

        WHY ADDED:
            From 1.1 on the app waits for the thread of a worker that has told its result, without a limit, before
            another one takes its place or the window goes (plan of 1.1, P61). It does so in the window's own thread,
            where the test runs as well: nobody is left there who could say release().

        CALLED BY:
            → the tests, before the step in which the app has to wait. Mostly with AppHarness.hold_after_result()

        EDGE CASES HANDLED:
            - The worker stands here already → the moment begins now
            - It comes only later, or never → the moment begins when it comes; a release() before ends the matter
            - The app does not wait for it → it still stands here for a moment: what a check looks at then, such as the
              thread of a run beside a window that has closed, shows it

        RETURNS:
            None, and at once.
        """

        def let_go() -> None:
            """WHAT: Waits for the worker and then for the moment. CALLED BY: a thread of its own. RETURNS: Nothing."""
            while self.is_set and not self._has_been_reached.wait(constants.LOOK_AGAIN_SECONDS):
                pass
            sleep(constants.RELEASED_SOON_SECONDS)
            self.release()

        threading.Thread(target=let_go, daemon=True).start()
