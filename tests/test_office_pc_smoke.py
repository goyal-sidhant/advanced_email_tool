"""
FILE: tests/test_office_pc_smoke.py

PURPOSE: T7, the one check that uses the real Outlook: it opens one made-up email there, for a person to look at, and
         never sends one (plan of 0.1, 10.11).

CONTAINS:
- test_one_made_up_email_opens_in_the_real_outlook() — T7 itself; skipped unless its switch is on
- open_one_made_up_email()    — its steps, in a function of their own: so they can be tried with the pretend Outlook
- let_nothing_be_sent()       — the first step: from then on Send() raises, whoever asks for it
- WithoutSend, SendRefused    — what the app then gets in its hand, and the refusal
- a_blue_square()             — the picture of the letter
- complaints_in_the_log()     — the warnings and errors the app has written into its log

DEPENDS ON:
- tests/support/fence.py      → real_outlook(), the only way to the PC's own pywin32; whether the switch is on
- tests/support/constants.py  → the address, the subject, T7's own words
- core/outlook_sender.py, core/email_builder.py, config.py → the app itself, loaded only inside the steps

USED BY:
- tests/manual/Run T7.bat          → a double-click by the author
- tests/test_safety_net_tools.py   → takes the same steps with the pretend Outlook and the switch off

WHO RUNS IT:
- The author alone, by that double-click in the second working copy; once also on one office PC (Decided 45 and 46).
  Nobody and nothing else ever runs it with its switch on, not even in a copy in which Outlook is blocked.

WHAT THE AUTHOR SEES:
- Outlook opens one email. Look at four things: the mailbox it goes from, the address, the blue square inside the
  letter, and the attached file. Then close that window with its X, without saving. A click on Send there cannot be
  stopped by T7, but no mail can reach the address (P29).

CHANGE LOG:
| Date       | Change  | Why                                                                             |
|------------|---------|---------------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part E: a pretend Outlook cannot show whether the real one still |
|            |         | takes what the app hands it                                                     |
"""

# Group 1: Python standard library
import base64
import html
import re
import tempfile
from collections.abc import Callable
from pathlib import Path
from typing import Any, NoReturn

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import QBuffer, QIODevice, Qt
from PyQt5.QtGui import QImage

# Group 3: This project's modules
from support import constants, fence

SQUARE_SIZE = 48  # points on each side

# {picture} is the blue square. The same four things are printed for whoever has started T7
LETTER = (
    "<p>This made-up email was opened by T7, a test of the Advanced Email Tool. Please look at four things:</p>"
    "<p>1. It goes from the mailbox {mailbox}.<br>2. It goes to {address}.<br>"
    "3. A small blue square stands here: {picture}<br>4. One file is attached: {file}.</p>"
    "<p>Then close this window with its X, without saving. Please do not click Send.</p>"
)
WHAT_TO_LOOK_AT = """
Outlook has opened one made-up email (its window may lie behind the others). Please look at four things:
  1. It goes from the mailbox {mailbox}.
  2. It goes to {address}.
  3. A small blue square stands inside the letter.
  4. One file is attached: {file}.
Then close that window with its X, without saving. Please do not click Send.
"""


@pytest.mark.office_pc
@pytest.mark.skipif(not fence.T7_IS_SWITCHED_ON, reason=constants.T7_SKIP_REASON)
def test_one_made_up_email_opens_in_the_real_outlook(monkeypatch):
    """T7: the app's own code connects to the real Outlook, names every mailbox and opens one email. It sends none."""
    with fence.real_outlook():
        open_one_made_up_email(monkeypatch)


# =============================================================================
# STEP 1: NOTHING CAN BE SENT
# =============================================================================
class SendRefused(Exception):
    """T7's refusal. A plain Exception, so the app takes it for an answer of Outlook and goes on in its usual way."""


def refuse_to_send(*_arguments: Any, **_options: Any) -> NoReturn:
    """WHAT: Stands in the place of Send(). CALLED BY: the app, if it asks for it. RETURNS: Nothing; it raises."""
    raise SendRefused(constants.T7_NEVER_SENDS)


class WithoutSend:
    """
    Stands before Outlook's application, and before every email that is made through it. Each name is passed on, whether
    it is read or set, so the app's own code meets what it always meets. Send() alone raises.
    """

    __slots__ = ("_genuine",)

    def __init__(self, genuine: Any) -> None:
        """WHAT: Stands before this object. CALLED BY: let_nothing_be_sent(), and itself for an email."""
        object.__setattr__(self, "_genuine", genuine)

    def __getattr__(self, name: str) -> Any:
        """
        WHAT:
            What Outlook has under this name; a refusal for Send, and for CreateItem a function whose email is again one
            without Send.

        CALLED BY:
            → the app, and pywin32 itself (gencache.EnsureDispatch asks for `CLSID` and `_oleobj_`)

        EDGE CASES HANDLED:
            - Capitals → ignored, as pywin32 ignores them for an object it knows no names of
            - Outlook has no such name → its own AttributeError

        RETURNS:
            Any
        """
        if name.lower() == "send":
            return refuse_to_send
        value = getattr(self._genuine, name)
        if name.lower() == "createitem":
            return lambda *arguments: WithoutSend(value(*arguments))
        return value

    def __setattr__(self, name: str, value: Any) -> None:
        """WHAT: Sets it on Outlook's own object, such as To or Subject. CALLED BY: the app. RETURNS: Nothing."""
        setattr(self._genuine, name, value)


def let_nothing_be_sent(monkeypatch: pytest.MonkeyPatch) -> None:
    """
    WHAT:
        From now on whatever EnsureDispatch and Dispatch hand out for Outlook has no Send() that works.

    WHY ADDED:
        T7 reaches the real Outlook, with the office's real mailboxes. No mistake, here or in the app, may send.

    CALLED BY:
        → self → open_one_made_up_email(), first of all

    CALLS:
        → win32com.client → the two ways in which the app connects

    EDGE CASES HANDLED:
        - The first way fails, as with a damaged pywin32 → the app takes the second; both are guarded
        - pywin32 uses Dispatch itself, for every object Outlook gives back (win32com/client/__init__.py:612, read on
          28-12-2026, version 312) → such an object is not asked for by a name, and goes through untouched
        - EnsureDispatch calls Dispatch by name (gencache.py:640) → gets one without Send, which passes on whatever it
          asks for
        - Without T7's switch the look-alikes of the fence stand there → guarded in the same way: so this can be tried

    ASSUMPTIONS:
        - Set by the monkeypatch of the test, never by plain assignment: the look-alikes are the same for the whole run,
          and no later check could send an email any more (tried by a checker).
        - The app makes an email by CreateItem, its only way today (core/outlook_sender.py:307).

    PARAMETERS:
        monkeypatch (pytest.MonkeyPatch): that of the test.

    RETURNS:
        None
    """
    import win32com.client

    def without_send(genuine: Callable[..., Any]) -> Callable[..., Any]:
        """WHAT: The guarded form of one of the two ways. RETURNS: A function with the same words."""

        def hand_out(program: Any, *rest: Any, **options: Any) -> Any:
            """WHAT: Connects as always. CALLED BY: the app, pywin32. RETURNS: An application without Send."""
            handed_out = genuine(program, *rest, **options)
            return WithoutSend(handed_out) if isinstance(program, str) else handed_out

        return hand_out

    for owner, name in ((win32com.client.gencache, "EnsureDispatch"), (win32com.client, "Dispatch")):
        monkeypatch.setattr(owner, name, without_send(getattr(owner, name)))


# =============================================================================
# STEPS 2 TO 4
# =============================================================================
def a_blue_square() -> dict[str, str]:
    """
    WHAT: One picture inside a letter, in the form in which the app's own editor hands it over
          (ui/components/rich_text_editor.py, get_embedded_images).
    CALLED BY: open_one_made_up_email()
    RETURNS: Its kind, its bytes in letters, the name by which the letter shows it, and its place in the letter.
    """
    square = QImage(SQUARE_SIZE, SQUARE_SIZE, QImage.Format_RGB32)
    square.fill(Qt.blue)
    file = QBuffer()
    file.open(QIODevice.WriteOnly)
    square.save(file, "PNG")
    coded = base64.b64encode(bytes(file.data())).decode("ascii")
    tag = f'<img src="data:image/png;base64,{coded}">'
    return {"mime_type": "image/png", "data": coded, "cid": "image_t7square", "original_tag": tag}


def complaints_in_the_log() -> list[str]:
    """
    WHAT: Every line of the app's log of this test that is a warning or an error.
    WHY ADDED: A picture that could not be put in, or a mailbox that could not be set, is only a warning there; the app
               answers that all went well (tried).
    CALLED BY: open_one_made_up_email()
    RETURNS: Mostly nothing. Without a log it raises: then nobody could say that it holds none.
    """
    import config

    lines = (config.LOGS_DIR / config.LOG_FILE_NAME).read_text(encoding="utf-8").splitlines()
    return [line for line in lines if re.search(" - (WARNING|ERROR|CRITICAL) - ", line)]


def open_one_made_up_email(monkeypatch: pytest.MonkeyPatch) -> None:
    """
    WHAT:
        The four steps of T7, through the app's own code: nothing can be sent; connect and print every mailbox; open one
        made-up email; look into the app's log.

    WHY ADDED:
        In a function of their own the steps can be tried with the pretend Outlook before the author's sitting: nobody
        else ever runs T7 itself.

    CALLED BY:
        → self → test_one_made_up_email_opens_in_the_real_outlook(), with the real Outlook
        → tests/test_safety_net_tools.py → with the pretend one

    CALLS:
        → core/outlook_sender.py → OutlookSender.initialize(), get_accounts(), send_email(…, display_only=True)
        → self → let_nothing_be_sent(), a_blue_square(), complaints_in_the_log()

    EDGE CASES HANDLED:
        - Outlook cannot be reached, or has no mailbox → fails, and says so in plain words
        - The answer is right, but the picture or the mailbox is missing in the email → the log says it, and T7 fails
        - The made-up file is thrown away with the folder of the test → Outlook has taken its own copy by then

    PARAMETERS:
        monkeypatch (pytest.MonkeyPatch): that of the test; it takes the refusal of Send() away again.

    RETURNS:
        None
    """
    let_nothing_be_sent(monkeypatch)

    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    sender = OutlookSender()
    is_connected, why_not = sender.initialize()
    assert is_connected, f"Outlook could not be reached. Does classic Outlook open on this PC? The app says: {why_not}"
    print("\n")
    for mailbox in sender.get_accounts():
        print(f"Mailbox found: {mailbox.email} ({mailbox.name})")
    chosen = sender.get_selected_account()
    assert chosen is not None, f"Outlook was reached, but no mailbox. The app's log says: {complaints_in_the_log()}"

    file = Path(tempfile.mkdtemp()) / constants.T7_ATTACHED_FILE
    file.write_text("This made-up file belongs to T7, a test of the Advanced Email Tool.\n", encoding="utf-8")
    picture = a_blue_square()
    four_things = {"mailbox": chosen.email, "address": constants.T7_ADDRESS, "file": constants.T7_ATTACHED_FILE}
    letter = LETTER.format(
        picture=picture["original_tag"], **{name: html.escape(text) for name, text in four_things.items()}
    )
    email = Email(
        to=[constants.T7_ADDRESS],
        subject=constants.T7_SUBJECT,
        body_html=letter,
        attachments=[str(file)],
        embedded_images=[picture],
    )
    # Never without display_only=True
    assert sender.send_email(email, display_only=True) == (True, "Email displayed in Outlook")

    complaints = complaints_in_the_log()
    assert complaints == [], "The email has opened, but not as it should. Please close it without sending."
    print(WHAT_TO_LOOK_AT.format(**four_things))
