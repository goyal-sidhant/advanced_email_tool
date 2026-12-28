"""
FILE: tests/support/fake_outlook.py

PURPOSE: A pretend Outlook. The app's own send code runs through it unchanged; it writes down every email it is
         handed, and refuses or holds what a test tells it to.

CONTAINS:
- FakeOutlook     — the pretend Outlook as a test sees it: its mailboxes, what it was handed, refusals and holds
- FakeMailItem    — what is written down about one email
- NEVER_ASSIGNED  — stands in a field of an email that the app never set; compare it with `is`
- plain_text()    — a letter as a reader sees it (plan of 0.1, P12)
- _Application and the classes behind it — what the app gets in its hand; a test never needs them

DEPENDS ON:
- tests/support/hold.py       → Hold
- tests/support/constants.py  → the calls it accepts, the words of its refusals
- PyQt5.QtGui, PyQt5.QtCore   → the text of a letter; which worker is asking

USED BY:
- tests/conftest.py             → the fixture `outlook`
- tests/support/app_harness.py  → the letter as plain text, the holds of a window that ends
- the tests; tests/manual/practice_window.py (part E)

HOW IT GETS TO THE APP:
- tests/support/fence.py puts look-alikes in the place of pywin32; they ask the gate, and the gate calls connect()
  here at every attempt (OutlookGate.use). The app connects afresh for every email.

HOW STRICT IT IS (plan of 0.1, P33):
- It accepts only the calls the app makes today, and what a connection hands out works only in the thread that
  connected, as with the real Outlook. Anything else raises. A version that needs another call adds it here.
- An email that has been sent is gone: whatever is asked of it after that raises, as with the real Outlook. A worker
  thread that has not called CoInitialize() does not get as far as here (tests/support/fence.py, OutlookGate).
- No refusal of its own holds a word by which the app chooses another message (core/outlook_sender.py:27-36 and
  :135-138). A test that is about those words hands them over itself: refuse(to, "operation aborted").

CHANGE LOG:
| Date       | Change  | Why                                                                             |
|------------|---------|---------------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B: who got which email, with which files, from which mailbox |
| 28-12-2026 | Changed | An email that has been sent takes no more changes (plan of 0.1, 16.8, point 119) |
| 28-12-2026 | Changed | A file counts as refused when it is, not while it is being read (point 184)      |
"""

# Group 1: Python standard library
import os
import re
import threading
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any

# Group 2: Third-party libraries
from PyQt5.QtCore import QThread
from PyQt5.QtGui import QTextDocument

# Group 3: This project's modules
from support import constants
from support.hold import Hold


# =============================================================================
# WHAT IS WRITTEN DOWN
# =============================================================================
class _NeverAssigned:
    """The kind of NEVER_ASSIGNED; there is only that one."""

    def __repr__(self) -> str:
        """WHAT: What a failed check shows. RETURNS: NEVER_ASSIGNED."""
        return "NEVER_ASSIGNED"


NEVER_ASSIGNED = _NeverAssigned()  # the app leaves CC and BCC alone when it has none: that is not an empty text


class MadeUpRefusal(Exception):
    """A refusal that a test has asked for, or that of a file that is not there. Its text is what the app gets."""


class WrongOutlookCall(Exception):
    """A call the app does not make today, one from another thread than the one that connected, or one after Send()."""


def plain_text(html: str) -> str:
    """
    WHAT:
        A letter as a reader sees it: the text alone, without any code.

    WHY ADDED:
        The window makes a whole page of Qt's out of every letter; its exact code hangs on letters and versions. The
        app's own converter puts a line of style in front of the text (plan of 0.1, P12).

    CALLED BY:
        → self → FakeMailItem.body_text
        → tests/support/app_harness.py → set_up(); every check that compares a saved letter

    ASSUMPTIONS:
        - There is a Qt application, and the caller is the window's own thread, as in every test.

    PARAMETERS:
        html (str): the letter, as the app hands it over or saves it.

    RETURNS:
        str: its lines, joined by line breaks.
    """
    document = QTextDocument()
    document.setHtml(html)
    return document.toPlainText()


@dataclass(eq=False)
class FakeMailItem:
    """
    What is written down about one email the app has created.

    connection     the attempt to connect it came through, counted from 1 as in FakeOutlook.connection_threads
    thread_id      threading.get_ident() of the thread that created it
    to, cc, bcc    exactly the text the app has set, or NEVER_ASSIGNED
    subject, html_body   the same
    attachments    one dictionary for each file, in order: `path` as the app passed it, `name`, `refused`; and for a
                   picture of the letter `content_id` and `data` (its bytes), otherwise None
    account        the address of the mailbox it is sent from; None when the app never set one, or was refused
    send_count, display_count   how often it was really sent, or shown; a refused, a dropped or a still held one
                   counts in neither
    handed_at      when the last of these worked; None before
    events         one word for each step, in order: account, to, cc, bcc, subject, html_body, file, content_id, send,
                   display. Behind a refused step stands ` refused`, as in `file refused`; behind an email that was in
                   hand when its test ended, ` dropped`
    """

    connection: int
    thread_id: int
    to: Any = NEVER_ASSIGNED
    cc: Any = NEVER_ASSIGNED
    bcc: Any = NEVER_ASSIGNED
    subject: Any = NEVER_ASSIGNED
    html_body: Any = NEVER_ASSIGNED
    attachments: list[dict[str, Any]] = field(default_factory=list)
    account: str | None = None
    send_count: int = 0
    display_count: int = 0
    handed_at: datetime | None = None
    events: list[str] = field(default_factory=list)

    @property
    def body_text(self) -> Any:
        """
        WHAT: The letter as a reader sees it. Worked out only when it is asked for, never in the worker's thread.
        CALLED BY: the tests
        RETURNS: The text; NEVER_ASSIGNED when the app never set a letter.
        """
        return self.html_body if self.html_body is NEVER_ASSIGNED else plain_text(self.html_body)


# =============================================================================
# THE PRETEND OUTLOOK AS A TEST SEES IT
# =============================================================================
class FakeOutlook:
    """Takes the place of Outlook: writes down what it is handed, and refuses or holds what a test tells it to."""

    def __init__(self, accounts: list[tuple[str, str]] | None = None, offline: bool = False) -> None:
        """
        WHAT:
            A pretend Outlook that takes everything.

        CALLED BY:
            → tests/conftest.py → the fixture `outlook`; the tests; the practice window (part E)

        EDGE CASES HANDLED:
            - The list handed in is copied, so that a test can go on using its own

        PARAMETERS:
            accounts (list | None): its mailboxes in Outlook's order, each a pair of name and address; left out:
                ("Office", "office@example.com") alone. An empty list is a pretend Outlook without any.
            offline (bool): whether it says that it works offline.

        Both may be changed later (`outlook.accounts = [...]`, `outlook.offline = True`). The app reads the mailboxes
        when it connects and at a Refresh, and takes the chosen one by its place in the list at every email (G104).
        """
        self.accounts = list(accounts if accounts is not None else [constants.OFFICE_MAILBOX])
        self.offline = offline
        self.items: list[FakeMailItem] = []  # one for each email the app created, in order
        self.connection_threads: list[int] = []  # the thread of every attempt to connect, in order (C11)

        self._lock = threading.Lock()  # two runs of two windows may count at the same time
        self._refusals: dict[str, _Refusal] = {}
        self._refused_files: list[str] = []
        self._connection_refusal: str | None = None
        self._account_refusal: str | None = None

        self._hand_overs = 0  # how many Send() and Display() have come so far, the refused ones too
        self._holds: list[Hold] = []  # every hold a test has asked for
        self._send_holds: dict[int, Hold] = {}  # by the number of the hand-over that waits there
        self._connection_holds: list[Hold] = []  # each for one attempt to connect
        self._dropping: list[Hold] = []  # released by the end of a test: an email in hand there is dropped
        self._cut_off: list[QThread] = []  # the workers of windows that have ended

    # -------------------------------------------------------------------------
    # What a test reads
    # -------------------------------------------------------------------------
    def sent_to(self) -> list[str]:
        """
        WHAT: The To line of every email, once for each time it was really sent, in the order of their creation.
        CALLED BY: the tests
        RETURNS: A new list; an email that was refused, dropped, only shown or is still held is not in it.
        """
        return [item.to for item in self.items for _ in range(item.send_count)]

    def displayed_to(self) -> list[str]:
        """WHAT: The same for emails that were only shown (Preview mode). CALLED BY: the tests. RETURNS: A new list."""
        return [item.to for item in self.items for _ in range(item.display_count)]

    def send_count(self, to: str) -> int:
        """
        WHAT: How many times the email with exactly this To line was sent.
        CALLED BY: the tests
        RETURNS: Two clients who share one address are counted together.
        """
        return self.sent_to().count(to)

    # -------------------------------------------------------------------------
    # What a test has refused
    # -------------------------------------------------------------------------
    def refuse(self, to: str, error: str = constants.REFUSED_EMAIL, times: int | None = None) -> None:
        """
        WHAT:
            From now on Send() and Display() raise this error for the email with exactly this To line.

        CALLED BY:
            → the tests; tests/support/app_harness.py → run_stopped_by_three_failures(), run_with_failures()

        EDGE CASES HANDLED:
            - Said once more for the same To line → the new one counts
            - An email that waits at a hold → refused when this is said before the release

        PARAMETERS:
            to (str): the whole To line, as the app sets it: several addresses joined by "; ".
            error (str): what the app gets; it says "Error: made-up refusal" for the usual text.
            times (int | None): how often; None is always.

        RETURNS:
            None
        """
        self._refusals[to] = _Refusal(error, times)

    def accept(self, to: str) -> None:
        """WHAT: Ends the refusal of this one To line. CALLED BY: the tests. RETURNS: Nothing."""
        self._refusals.pop(to, None)

    def refuse_attachment(self, name: str) -> None:
        """
        WHAT: From now on Attachments.Add() raises for a file with this name, capitals ignored.
        CALLED BY: the tests
        PARAMETERS: name (str): `*` stands for any text, and nothing else has a meaning of its own: "*.png" refuses a
                    picture of the letter, whose file has a random name each time.
        RETURNS: Nothing. A file that is not there is refused without being named here (plan of 0.1, P26).
        """
        self._refused_files.append(name)

    def refuse_connection(self, error: str = constants.REFUSED_CONNECTION) -> None:
        """
        WHAT: From now on every attempt to connect fails, by EnsureDispatch as well as by Dispatch.
        CALLED BY: the tests
        EDGE CASES HANDLED: during a run every further email fails, because the app connects afresh for each
        RETURNS: Nothing.
        """
        self._connection_refusal = error

    def allow_connection(self) -> None:
        """WHAT: Ends that. A window connects again only when it is asked to. CALLED BY: the tests."""
        self._connection_refusal = None

    def refuse_account(self, error: str = constants.REFUSED_MAILBOX) -> None:
        """
        WHAT: From now on the mailbox of an email cannot be set. Today the app only writes a warning into its log (G7).
        CALLED BY: the tests
        RETURNS: Nothing.
        """
        self._account_refusal = error

    def accept_everything(self) -> None:
        """
        WHAT: Ends every refusal above, that of the connection too. A file that is not there stays refused.
        CALLED BY: the tests
        RETURNS: Nothing. Holds are not touched.
        """
        self._refusals.clear()
        self._refused_files.clear()
        self._connection_refusal = None
        self._account_refusal = None

    # -------------------------------------------------------------------------
    # What a test holds
    # -------------------------------------------------------------------------
    def hold_send(self, n: int) -> Hold:
        """
        WHAT:
            The n-th Send() or Display() from now waits, whichever run or test email it belongs to.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - A refused email is counted; one that never gets as far (no address, a file that cannot be attached) is not
            - While it waits, the email counts as not handed and has no `handed_at`
            - release() → it goes on as asked: sent, shown, or refused when a refusal for it is set at that moment. A
              Cancel does not take it back: the app looks at Cancel only before the next email
            - Its window is closed or dies → the driver lets it go, and it is handed all the same: Outlook has it
              already. The end of the test → it is dropped (release_holds)

        PARAMETERS:
            n (int): 1 is the next one.

        RETURNS:
            Hold
        """
        with self._lock:
            position = self._hand_overs + n
            if position not in self._send_holds:
                self._send_holds[position] = self._new_hold(f"hold_send({n})")
            return self._send_holds[position]

    def hold_connection(self) -> Hold:
        """
        WHAT: The next attempt to connect waits: that of a window that is connecting or, during a run, that of the
              next email. Asked for twice, the two next attempts wait, each at its own.
        CALLED BY: the tests
        EDGE CASES HANDLED: the app connects a second time while it reads the mailboxes, and once more in the
              window's own thread to ask whether Outlook is online: only the first of them waits
        RETURNS: Hold
        """
        with self._lock:
            hold = self._new_hold("hold_connection()")
            self._connection_holds.append(hold)
            return hold

    def release_holds(self, drop: bool = False) -> None:
        """
        WHAT:
            Lets go every worker this pretend Outlook holds or was told to hold.

        WHY ADDED:
            A worker that still stands at a hold when its test has ended would stand there for 30 seconds.

        CALLED BY:
            → tests/conftest.py → at the end of the fixture `outlook`
            → tests/support/app_harness.py → AppHarness.finish()

        EDGE CASES HANDLED:
            - A hold nobody has come to yet → stops nobody any more
            - drop → an email in hand is dropped: its Send() or Display() ends with an error, and it counts neither as
              sent nor as shown. That holds as well for one that comes to its hold only now

        PARAMETERS:
            drop (bool): True at the end of a test.

        RETURNS:
            None
        """
        with self._lock:
            held = [hold for hold in self._holds if hold.is_set]
            if drop:
                self._dropping.extend(held)
        for hold in held:
            hold.release()

    def _new_hold(self, name: str) -> Hold:
        """WHAT: One more hold of this pretend Outlook. CALLED BY: hold_send(), hold_connection(). RETURNS: Hold."""
        hold = Hold(name)
        self._holds.append(hold)
        return hold

    # -------------------------------------------------------------------------
    # For the driver of the window alone (not locked)
    # -------------------------------------------------------------------------
    def holds(self) -> list[Hold]:
        """WHAT: Every hold a test has asked for so far. CALLED BY: tests/support/app_harness.py. RETURNS: A copy."""
        return list(self._holds)

    def cut_off(self, workers: list[QThread]) -> None:
        """
        WHAT:
            Whatever these workers still ask for is refused, but for an email that is in hand already.

        WHY ADDED:
            When a window is closed or dies, nothing after the email in hand may be handed over. A refused attempt to
            connect alone does not do: the app at once tries its second way (tried).

        CALLED BY:
            → tests/support/app_harness.py → when a window is closed, dies or is finished

        EDGE CASES HANDLED:
            - A hold that nobody has come to yet → a worker that is cut off does not take it, so it stays in force for
              the next window

        PARAMETERS:
            workers (list[QThread]): the workers of that window. They are kept here, so that no later worker can be
                taken for one of them.

        RETURNS:
            None
        """
        self._cut_off.extend(workers)

    def _refuse_if_cut_off(self) -> None:
        """WHAT: Raises when the worker that asks belongs to a window that has ended. RETURNS: Nothing."""
        asking = QThread.currentThread()
        if any(worker is asking for worker in self._cut_off):
            raise MadeUpRefusal(constants.CUT_OFF)

    # -------------------------------------------------------------------------
    # What the app does with it
    # -------------------------------------------------------------------------
    def connect(self, how: str) -> "_Application":
        """
        WHAT:
            One attempt of the app to connect: waits if a hold is set, then hands out the pretend application or raises
            the refusal.

        CALLED BY:
            → tests/support/fence.py → OutlookGate, at every EnsureDispatch and Dispatch of the app

        EDGE CASES HANDLED:
            - Refused → the app tries the other way at once: two attempts are written down
            - The refusal is set while the attempt waits → it counts
            - The window has been closed, or has died, meanwhile → refused, by either way

        PARAMETERS:
            how (str): EnsureDispatch or Dispatch; both are alike here. A check that needs one of them refused puts a
                connect() of its own around this one.

        RETURNS:
            _Application: for the thread that asks, and for no other.
        """
        self._refuse_if_cut_off()
        with self._lock:
            self.connection_threads.append(threading.get_ident())
            number = len(self.connection_threads)
            hold = self._connection_holds.pop(0) if self._connection_holds else None
        if hold is not None:
            hold.stop_here()
            self._refuse_if_cut_off()
        if self._connection_refusal is not None:
            raise MadeUpRefusal(self._connection_refusal)
        return _Application(_Connection(self, number))

    def _create(self, connection: "_Connection") -> FakeMailItem:
        """WHAT: Begins a new email. CALLED BY: _Application.CreateItem(). RETURNS: What is written down about it."""
        self._refuse_if_cut_off()
        item = FakeMailItem(connection=connection.number, thread_id=threading.get_ident())
        self.items.append(item)
        return item

    def _attach(self, item: FakeMailItem, path: Any) -> "_File":
        """
        WHAT:
            Adds one file to an email, as Outlook does: it takes a copy at once.

        CALLED BY:
            → _Attachments.Add()

        EDGE CASES HANDLED:
            - The file is not there, or another program holds it for itself alone → refused, as by the real one (P26)
            - Its name was refused by the test → refused
            - The practice window looks while the file is being read → `file` stands there. With `file refused` until it
              was read, its list called an email refused that went out (tried)

        RETURNS:
            _File: the entry in `attachments`, and the bytes. Raises MadeUpRefusal, or the error of the file itself.
        """
        name = os.path.basename(str(path))
        entry = {"path": path, "name": name, "refused": False, "content_id": None, "data": None}
        item.attachments.append(entry)
        item.events.append("file")
        try:
            if any(_is_named(name, pattern) for pattern in self._refused_files):
                raise MadeUpRefusal(constants.REFUSED_FILE)
            with open(path, "rb") as file:
                content = file.read()
        except Exception:
            entry["refused"], item.events[-1] = True, "file refused"
            raise
        return _File(entry, content)

    def _set_account(self, item: FakeMailItem, address: str) -> None:
        """WHAT: The mailbox an email goes from. CALLED BY: _OleObject.Invoke(). RETURNS: Nothing."""
        if self._account_refusal is not None:
            item.events.append("account refused")
            raise MadeUpRefusal(self._account_refusal)
        item.account = address
        item.events.append("account")

    def _hand_over(self, item: FakeMailItem, step: str) -> None:
        """
        WHAT:
            Send() or Display() of one email: waits if a hold is set, then notes it, or raises the refusal.

        WHY ADDED:
            Both are counted, held and refused alike, so they meet here.

        CALLED BY:
            → _Mail.Send(), _Mail.Display()

        EDGE CASES HANDLED:
            - Its window has ended before it got here → refused, and the hold stays for the next one
            - Its window ends while it waits → it goes on as asked: Outlook has it already
            - The test ends while it waits, or before it has got there → dropped

        PARAMETERS:
            item (FakeMailItem): the email.
            step (str): send or display.

        RETURNS:
            None
        """
        self._refuse_if_cut_off()
        with self._lock:
            self._hand_overs += 1
            hold = self._send_holds.get(self._hand_overs)
        if hold is not None:
            hold.stop_here()
            if any(dropping is hold for dropping in self._dropping):
                item.events.append(f"{step} dropped")
                raise MadeUpRefusal(constants.DROPPED)

        with self._lock:
            refusal = self._refusals.get(item.to)
            is_refused = refusal is not None and refusal.holds_once_more()
        if is_refused:
            item.events.append(f"{step} refused")
            raise MadeUpRefusal(refusal.error)

        if step == "send":
            item.send_count += 1
        else:
            item.display_count += 1
        item.handed_at = datetime.now()
        item.events.append(step)


@dataclass
class _Refusal:
    """What a test has said with refuse(): the error, and for how many times it still holds (None: always)."""

    error: str
    times: int | None

    def holds_once_more(self) -> bool:
        """WHAT: Counts one more email with this To line. RETURNS: Whether it is refused, or is one too many."""
        if self.times is None:
            return True
        self.times -= 1
        return self.times >= 0


@dataclass
class _File:
    """One file of an email: its entry in `attachments`, and the copy Outlook has taken of it."""

    entry: dict[str, Any]
    content: bytes


def _is_named(name: str, pattern: str) -> bool:
    """
    WHAT: Whether a file has this name, capitals ignored; in the pattern `*` stands for any text.
    CALLED BY: FakeOutlook._attach()
    RETURNS: True or False. (Not fnmatch: for it the brackets of `201_a [1].pdf` would have a meaning.)
    """
    parts = (re.escape(part) for part in pattern.split("*"))
    return re.fullmatch(".*".join(parts), name, re.IGNORECASE | re.DOTALL) is not None


# =============================================================================
# WHAT THE APP GETS IN ITS HAND
# Each class has the names the app uses today and no others: any other name, read or set, raises AttributeError.
# The names are Outlook's own, so they are not written as Standard 2 asks.
# =============================================================================
_thread = threading.local()


def _mark_of_this_thread() -> object:
    """
    WHAT: An object that belongs to the running thread alone.
    WHY ADDED: Windows gives the number of a thread that has ended to a later one (tried); then a run that uses the
               connection of the start-up thread could go unnoticed.
    CALLED BY: _Connection
    """
    if not hasattr(_thread, "mark"):
        _thread.mark = object()
    return _thread.mark


class _Connection:
    """What all objects share that one attempt to connect has handed out."""

    __slots__ = ("outlook", "number", "_mark")

    def __init__(self, outlook: FakeOutlook, number: int) -> None:
        """WHAT: Belongs to the thread that connects now. CALLED BY: FakeOutlook.connect()."""
        self.outlook = outlook
        self.number = number
        self._mark = _mark_of_this_thread()

    def look(self, item: FakeMailItem | None = None) -> None:
        """
        WHAT: Raises in any other thread; and, for a name of an email, when that email has been sent already.
        WHY ADDED: A letter or a file that is set behind Send() reaches nobody. Written down all the same, it made an
                   app that does so look right (tried).
        CALLED BY: every name below
        ASSUMPTIONS: ASSUMPTION(28-12-2026): the real Outlook answers so after Send(), and not after Display(), whose
                     window the person still has. Known of Outlook, not tried: no test sends anything through it.
        RETURNS: Nothing.
        """
        if self._mark is not _mark_of_this_thread():
            raise WrongOutlookCall(constants.WRONG_THREAD)
        if item is not None and item.send_count:
            raise WrongOutlookCall(constants.EMAIL_HAS_GONE)


class _Application:
    """Outlook.Application."""

    __slots__ = ("_connection",)

    def __init__(self, connection: _Connection) -> None:
        """WHAT: The application of one connection. CALLED BY: FakeOutlook.connect()."""
        self._connection = connection

    def GetNamespace(self, name: str) -> "_Namespace":
        """WHAT: Where the mailboxes are. CALLED BY: the app, with "MAPI" alone. RETURNS: The namespace."""
        self._connection.look()
        if name != constants.OUTLOOK_NAMESPACE:
            raise WrongOutlookCall(constants.WRONG_CALL.format(call=f"GetNamespace({name!r})"))
        return _Namespace(self._connection)

    def CreateItem(self, kind: int) -> "_Mail":
        """WHAT: A new email. CALLED BY: the app, with 0 alone. RETURNS: The email; a new one each time."""
        self._connection.look()
        if kind != constants.KIND_OF_AN_EMAIL:
            raise WrongOutlookCall(constants.WRONG_CALL.format(call=f"CreateItem({kind!r})"))
        return _Mail(self._connection, self._connection.outlook._create(self._connection))


class _Namespace:
    """The mailboxes, and whether Outlook is online."""

    __slots__ = ("_connection",)

    def __init__(self, connection: _Connection) -> None:
        """WHAT: The namespace of one connection. CALLED BY: _Application.GetNamespace()."""
        self._connection = connection

    @property
    def Accounts(self) -> "_Accounts":
        """WHAT: The mailboxes as they stand now. CALLED BY: the app."""
        self._connection.look()
        return _Accounts(self._connection)

    @property
    def Offline(self) -> bool:
        """WHAT: Whether Outlook works offline. CALLED BY: the app."""
        self._connection.look()
        return self._connection.outlook.offline


class _Accounts:
    """The list of the mailboxes."""

    __slots__ = ("_connection",)

    def __init__(self, connection: _Connection) -> None:
        """WHAT: The list of one connection. CALLED BY: _Namespace.Accounts."""
        self._connection = connection

    @property
    def Count(self) -> int:
        """WHAT: How many there are. CALLED BY: the app."""
        self._connection.look()
        return len(self._connection.outlook.accounts)

    def Item(self, position: int) -> "_Account":
        """WHAT: One mailbox, counted from 1. CALLED BY: the app. RETURNS: It; raises when there is none there."""
        self._connection.look()
        accounts = self._connection.outlook.accounts
        if not 1 <= position <= len(accounts):
            raise MadeUpRefusal(constants.NO_SUCH_MAILBOX)
        return _Account(self._connection, *accounts[position - 1])


class _Account:
    """One mailbox."""

    __slots__ = ("_connection", "_name", "_address")

    def __init__(self, connection: _Connection, name: str, address: str) -> None:
        """WHAT: One mailbox of one connection. CALLED BY: _Accounts.Item()."""
        self._connection = connection
        self._name = name
        self._address = address

    @property
    def DisplayName(self) -> str:
        """WHAT: Its name. CALLED BY: the app."""
        self._connection.look()
        return self._name

    @property
    def SmtpAddress(self) -> str:
        """WHAT: Its address. CALLED BY: the app."""
        self._connection.look()
        return self._address

    @property
    def AccountType(self) -> int:
        """WHAT: Its kind, a number the app only keeps. CALLED BY: the app."""
        self._connection.look()
        return constants.MADE_UP_ACCOUNT_TYPE


class _Mail:
    """One email. Its fields can be set but not read, because the app never reads them back."""

    __slots__ = ("_connection", "_item")

    def __init__(self, connection: _Connection, item: FakeMailItem) -> None:
        """WHAT: One email of one connection. CALLED BY: _Application.CreateItem()."""
        self._connection = connection
        self._item = item

    def _set(self, field_name: str, text: str) -> None:
        """WHAT: Writes down a field the app has set. CALLED BY: the five fields below. RETURNS: Nothing."""
        self._connection.look(self._item)
        setattr(self._item, field_name, text)
        self._item.events.append(field_name)

    To = property(fset=lambda self, text: self._set("to", text))
    CC = property(fset=lambda self, text: self._set("cc", text))
    BCC = property(fset=lambda self, text: self._set("bcc", text))
    Subject = property(fset=lambda self, text: self._set("subject", text))
    HTMLBody = property(fset=lambda self, text: self._set("html_body", text))

    @property
    def _oleobj_(self) -> "_OleObject":
        """WHAT: pywin32's own way in, by which the app sets the mailbox. CALLED BY: the app."""
        self._connection.look(self._item)
        return _OleObject(self._connection, self._item)

    @property
    def Attachments(self) -> "_Attachments":
        """WHAT: Its files. CALLED BY: the app."""
        self._connection.look(self._item)
        return _Attachments(self._connection, self._item)

    def Send(self) -> None:
        """WHAT: Sends it. CALLED BY: the app. RETURNS: Nothing; raises when it is refused or dropped."""
        self._connection.look(self._item)
        self._connection.outlook._hand_over(self._item, "send")

    def Display(self) -> None:
        """WHAT: Shows it in Outlook (Preview mode). CALLED BY: the app. RETURNS: Nothing; raises as Send() does."""
        self._connection.look(self._item)
        self._connection.outlook._hand_over(self._item, "display")


class _OleObject:
    """The one call by which the app sets the mailbox of an email."""

    __slots__ = ("_connection", "_item")

    def __init__(self, connection: _Connection, item: FakeMailItem) -> None:
        """WHAT: The way in of one email. CALLED BY: _Mail._oleobj_."""
        self._connection = connection
        self._item = item

    def Invoke(self, *arguments: Any) -> None:
        """
        WHAT: Sets the mailbox, when it is called with exactly the numbers of today and a mailbox of this Outlook.
        CALLED BY: the app (core/outlook_sender.py:313)
        RETURNS: Nothing; raises for any other number, and without a mailbox.
        """
        self._connection.look(self._item)
        *numbers, account = arguments or (None,)
        if tuple(numbers) != constants.CALL_THAT_SETS_THE_MAILBOX or not isinstance(account, _Account):
            raise WrongOutlookCall(constants.WRONG_CALL.format(call=f"Invoke{arguments!r}"))
        self._connection.outlook._set_account(self._item, account.SmtpAddress)


class _Attachments:
    """The files of an email."""

    __slots__ = ("_connection", "_item")

    def __init__(self, connection: _Connection, item: FakeMailItem) -> None:
        """WHAT: The files of one email. CALLED BY: _Mail.Attachments."""
        self._connection = connection
        self._item = item

    def Add(self, path: str) -> "_Attachment":
        """WHAT: One more file. CALLED BY: the app. RETURNS: The file in the email; raises when it is refused."""
        self._connection.look(self._item)
        return _Attachment(self._connection, self._item, self._connection.outlook._attach(self._item, path))


class _Attachment:
    """One file in an email. The app uses it only for a picture of the letter."""

    __slots__ = ("_connection", "_item", "_file")

    def __init__(self, connection: _Connection, item: FakeMailItem, file: _File) -> None:
        """WHAT: One file of one email. CALLED BY: _Attachments.Add()."""
        self._connection = connection
        self._item = item
        self._file = file

    @property
    def PropertyAccessor(self) -> "_PropertyAccessor":
        """WHAT: The way to its properties. CALLED BY: the app."""
        self._connection.look(self._item)
        return _PropertyAccessor(self._connection, self._item, self._file)


class _PropertyAccessor:
    """The one property the app sets: the name by which the letter shows a picture."""

    __slots__ = ("_connection", "_item", "_file")

    def __init__(self, connection: _Connection, item: FakeMailItem, file: _File) -> None:
        """WHAT: The properties of one file. CALLED BY: _Attachment.PropertyAccessor."""
        self._connection = connection
        self._item = item
        self._file = file

    def SetProperty(self, tag: str, value: str) -> None:
        """
        WHAT: Makes a file a picture of the letter: notes its content id, and its bytes, which the app is about to
              delete from the disk.
        CALLED BY: the app (core/outlook_sender.py:417)
        RETURNS: Nothing; raises for any other tag than that of the content id.
        """
        self._connection.look(self._item)
        if tag != constants.TAG_OF_A_PICTURE:
            raise WrongOutlookCall(constants.WRONG_CALL.format(call=f"SetProperty({tag!r})"))
        self._file.entry["content_id"] = value
        self._file.entry["data"] = self._file.content
        self._item.events.append("content_id")
