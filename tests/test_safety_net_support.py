"""
FILE: tests/test_safety_net_support.py

PURPOSE: Proves the helpers on which every later check stands: the pretend Outlook, the holds, the made-up office and
         the driver of the window (plan of 0.1, Sections 8.4 to 8.7 and 10.3).

CONTAINS:
- the tables of the made-up office, typed a second time from Section 9 of the plan
- the checks of Section 10.3, in its order
- checks the plan does not name, for the names of Section 8 that no row of 10.3 uses
- at the end, what sub-phase 1.1 has brought to the helpers (Section 10.1 of its own plan)

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `data_folder`, `gate`
- tests/support/    → what is proved here
- the app itself    → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- These checks prove the helpers, not the app. Where one meets a known fault of the app all the same, it carries the
  marker pins_today.
- A number such as 8.6 is a section of the plan of 0.1; those at the end name the rules of the plan of 1.1 (P51, P61),
  the author's answers (Q34) and the contracts (C30).

CHANGE LOG:
| Date       | Change  | Why                                   |
|------------|---------|---------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B (the helpers)   |
| 28-12-2026 | Changed | What a checker for steadiness found:  |
|            |         | five more checks (points 135 to 142)  |
| 28-12-2026 | Changed | What three checkers found (plan of    |
|            |         | 0.1, 16.8): nine more checks, and     |
|            |         | more seen by the earlier ones; seven  |
|            |         | go round what 1.1, 1.2 or Change 2    |
|            |         | will repair                           |
| 28-12-2026 | Changed | What Codex found (step .7): one more  |
|            |         | check, for the made-up office         |
| 02-01-2027 | Changed | Sub-phase 1.1: what its checks lean   |
|            |         | on. From now on nothing of a folder   |
|            |         | counts before it has been read, and   |
|            |         | closing finishes the email in hand    |
"""

# Group 1: Python standard library
import base64
import contextlib
import json
import os
import re
import shutil
import sys
import threading
import time
import zipfile
from datetime import datetime
from pathlib import Path

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5.QtCore import QObject, Qt, QThread, QTimer, pyqtSignal
from PyQt5.QtTest import QTest
from PyQt5.QtWidgets import (
    QAction,
    QCheckBox,
    QColorDialog,
    QComboBox,
    QGroupBox,
    QLabel,
    QLineEdit,
    QListWidget,
    QMessageBox,
    QPushButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness, ProgressSaveSwitch, _texts_a_person_sees
from support.dummy_office import DummyOffice
from support.fake_outlook import NEVER_ASSIGNED, FakeOutlook, MadeUpRefusal, WrongOutlookCall, plain_text
from support.fence import OutlookBlockedError, fingerprint
from support.hold import Hold, let_the_window_work, wait_until
from support.small_copy import SmallCopy

pins_today = pytest.mark.pins_today

ALL_EIGHT = list(range(8))
FLOW_ADDRESSES = [
    "asha@example.com",
    "bharat@example.com",
    "chandra@example.com",
    "deepak@example.com",
    "eshan@example.com",
    "farida@example.com",
    "gopal@example.com",
    "harsha@example.com",
]
OTHER_ADDRESSES = [
    "indus@example.org",
    "jaya@example.org",
    "kiran@example.org",
    "lotus@example.org",
    "mohan@example.org",
]
OFFICE_ADDRESS = "office@example.com"
SECOND_ADDRESS = "second@example.com"

# The smallest picture there is: one point
SMALL_PICTURE = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=="
)


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
def connected_sender(outlook, mailbox=None):
    """The app's own sender, connected to the pretend Outlook; with a second mailbox chosen when one is named."""
    from core.outlook_sender import OutlookSender

    if mailbox is not None:
        outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    sender = OutlookSender()
    assert sender.initialize() == (True, "")
    assert mailbox is None or sender.select_account(mailbox)
    return sender


def an_email(to="asha@example.com", **parts):
    """One of the app's own emails, with a subject and a letter unless they are given."""
    from core.email_builder import Email

    parts = {"subject": "Reminder", "body_html": "<p>Hello</p>"} | parts
    return Email(to=[to] if isinstance(to, str) else to, **parts)


def in_a_thread_of_its_own(work):
    """Does the work in another thread, waits for it, and gives back its number and what came of it."""
    came_of_it = {}

    def run():
        came_of_it["thread"] = threading.get_ident()
        try:
            came_of_it["answer"] = work()
        except Exception as error:
            came_of_it["error"] = error

    thread = threading.Thread(target=run)
    thread.start()
    thread.join(constants.WAIT_SECONDS)
    assert not thread.is_alive()
    return came_of_it


def log_lines():
    """The lines of the app's log of this test."""
    import config

    return (config.LOGS_DIR / config.LOG_FILE_NAME).read_text(encoding="utf-8").splitlines()


def saved_files(data_folder):
    """What the app has saved, byte for byte; the log, which goes on, is left out."""
    return {name: content for name, content in fingerprint(data_folder).items() if not name.startswith("logs/")}


def file_names_of_all(app):
    """The names of the files in every email the Send tab holds, by row."""
    return {email.row_index: app.file_names(email.row_index) for email in app.emails()}


# =============================================================================
# THE PRETEND OUTLOOK
# =============================================================================
def test_pretend_outlook_notes_everything_in_order(qapp, outlook, tmp_path):
    """8.4: four emails through the app's own sender: every field stands there as handed over, and every step."""
    sender = connected_sender(outlook, SECOND_ADDRESS)
    one, two = tmp_path / "one.pdf", tmp_path / "two.pdf"
    one.write_text("one")
    two.write_text("two")
    letter = "<p>Dear Asha,</p><p>Your <b>return</b> is attached.</p>"
    coded = base64.b64encode(SMALL_PICTURE).decode()
    tag = f'<img src="data:image/png;base64,{coded}">'
    picture = {"mime_type": "image/png", "data": coded, "cid": "image_0a1b2c3d", "original_tag": tag}

    first = an_email(
        ["asha@example.com", "asha.two@example.com"],
        cc=["cc@example.com"],
        bcc=["records@example.com", "audit@example.com"],
        subject="GST return",
        body_html=letter,
        attachments=[str(one), two.as_posix()],
    )
    assert sender.send_email(first) == (True, "Email sent successfully")
    in_a_thread = in_a_thread_of_its_own(lambda: sender.send_email(an_email("bharat@example.com")))
    assert in_a_thread["answer"] == (True, "Email sent successfully")
    shown = an_email("chandra@example.com")
    assert sender.send_email(shown, display_only=True) == (True, "Email displayed in Outlook")
    with_picture = an_email(
        "deepak@example.com", body_html=f"<p>See {tag}</p>", embedded_images=[picture], attachments=[str(one)]
    )
    assert sender.send_email(with_picture) == (True, "Email sent successfully")

    assert len(outlook.items) == 4
    asha, bharat, chandra, deepak = outlook.items
    assert (asha.to, asha.cc) == ("asha@example.com; asha.two@example.com", "cc@example.com")
    assert asha.bcc == "records@example.com; audit@example.com"
    assert (asha.subject, asha.html_body) == ("GST return", letter)
    assert asha.body_text == "Dear Asha,\nYour return is attached."
    no_picture = {"refused": False, "content_id": None, "data": None}
    assert asha.attachments == [
        {"path": str(one), "name": "one.pdf"} | no_picture,
        {"path": two.as_posix(), "name": "two.pdf"} | no_picture,
    ]
    assert bharat.cc is NEVER_ASSIGNED
    assert bharat.bcc is NEVER_ASSIGNED
    assert [item.account for item in outlook.items] == [SECOND_ADDRESS] * 4
    assert [item.events for item in outlook.items] == [
        ["account", "to", "cc", "bcc", "subject", "html_body", "file", "file", "send"],
        ["account", "to", "subject", "html_body", "send"],
        ["account", "to", "subject", "html_body", "display"],
        ["account", "to", "subject", "file", "content_id", "html_body", "file", "send"],
    ]
    assert [(item.send_count, item.display_count) for item in outlook.items] == [(1, 0), (1, 0), (0, 1), (1, 0)]
    assert all(isinstance(item.handed_at, datetime) for item in outlook.items)

    here = threading.get_ident()
    assert bharat.thread_id == in_a_thread["thread"] != here
    assert [asha.thread_id, chandra.thread_id, deepak.thread_id] == [here] * 3
    assert len({item.connection for item in outlook.items}) == 4
    for item in outlook.items:
        assert outlook.connection_threads[item.connection - 1] == item.thread_id

    in_the_letter, file = deepak.attachments
    assert (in_the_letter["content_id"], in_the_letter["data"]) == ("image_0a1b2c3d", SMALL_PICTURE)
    assert (file["name"], file["content_id"]) == ("one.pdf", None)
    assert deepak.html_body == '<p>See <img src="cid:image_0a1b2c3d" /></p>'

    assert outlook.sent_to() == [asha.to, "bharat@example.com", "deepak@example.com"]
    assert outlook.displayed_to() == ["chandra@example.com"]
    assert outlook.send_count("bharat@example.com") == 1
    assert outlook.send_count("chandra@example.com") == 0


def mailbox_of(application):
    """The one mailbox, as the app gets it in its hand."""
    return application.GetNamespace("MAPI").Accounts.Item(1)


def with_a_picture(application, folder):
    """A file of an email, as the app gets it in its hand to make it a picture of the letter."""
    path = folder / "picture.png"
    path.write_bytes(SMALL_PICTURE)
    return application.CreateItem(0).Attachments.Add(str(path)).PropertyAccessor


def raise_what_comes_of(work):
    """Does the work in another thread, and raises here what it has raised there."""
    came_of_it = in_a_thread_of_its_own(work)
    if "error" in came_of_it:
        raise came_of_it["error"]


def the_application():
    """What the app gets in its hand when it asks for Outlook without any call before."""
    import win32com.client

    return win32com.client.Dispatch("Outlook.Application")


# For each variant: the call the app never makes, and the error
CALLS_THE_APP_NEVER_MAKES = {
    "item kind": (lambda app, _folder: app.CreateItem(1), WrongOutlookCall),
    "mailbox number": (
        lambda app, _folder: app.CreateItem(0)._oleobj_.Invoke(64208, 0, 8, 0, mailbox_of(app)),
        WrongOutlookCall,
    ),
    "mailbox missing": (lambda app, _folder: app.CreateItem(0)._oleobj_.Invoke(64209, 0, 8, 0), WrongOutlookCall),
    "name set": (lambda app, _folder: setattr(app.CreateItem(0), "Importance", 2), AttributeError),
    "name read": (lambda app, _folder: app.CreateItem(0).SentOnBehalfOfName, AttributeError),
    "picture tag": (
        lambda app, folder: with_a_picture(app, folder).SetProperty(
            "http://schemas.microsoft.com/mapi/proptag/0x3712001E", "image_0a1b2c3d"
        ),
        WrongOutlookCall,
    ),
    "another thread": (lambda app, _folder: raise_what_comes_of(lambda: app.CreateItem(0)), WrongOutlookCall),
    "no CoInitialize": (lambda _app, _folder: raise_what_comes_of(the_application), OutlookBlockedError),
}


@pytest.mark.parametrize("call", CALLS_THE_APP_NEVER_MAKES)
def test_pretend_outlook_accepts_only_the_calls_of_today(call, qapp, outlook, tmp_path):
    """P33: a wrong call raises, so that it cannot pass for a right one; and so it is without CoInitialize()."""
    application = the_application()
    make_the_call, error = CALLS_THE_APP_NEVER_MAKES[call]

    with pytest.raises(error):
        make_the_call(application, tmp_path)

    assert outlook.sent_to() == outlook.displayed_to() == []
    assert [item.account for item in outlook.items if item.account is not None] == []
    assert [file["content_id"] for item in outlook.items for file in item.attachments if file["content_id"]] == []
    if call in ("item kind", "another thread", "no CoInitialize"):
        assert outlook.items == []


# What an app could still ask of an email that has been sent
AFTER_SEND = {
    "to": lambda mail, _app: setattr(mail, "To", "bharat@example.com"),
    "cc": lambda mail, _app: setattr(mail, "CC", "bharat@example.com"),
    "bcc": lambda mail, _app: setattr(mail, "BCC", "records@example.com"),
    "subject": lambda mail, _app: setattr(mail, "Subject", "Another one"),
    "letter": lambda mail, _app: setattr(mail, "HTMLBody", "<p>Another one</p>"),
    "mailbox": lambda mail, app: mail._oleobj_.Invoke(64209, 0, 8, 0, mailbox_of(app)),
    "file": lambda mail, _app: mail.Attachments.Add(__file__),
    "send": lambda mail, _app: mail.Send(),
    "display": lambda mail, _app: mail.Display(),
}


def test_email_that_has_been_sent_takes_no_more(qapp, outlook):
    """8.4: Outlook has taken it away: what the app sets behind Send() reaches nobody. One only shown is still there."""
    application = the_application()
    sent, shown = application.CreateItem(0), application.CreateItem(0)
    files_of_it = sent.Attachments
    for mail in (sent, shown):
        mail.To = "asha@example.com"
    outlook.refuse("asha@example.com", times=1)
    with pytest.raises(MadeUpRefusal):
        sent.Send()
    sent.Subject = "Reminder"  # a refused email has not gone
    sent.Send()
    shown.Display()

    for what, ask in AFTER_SEND.items():
        with pytest.raises(WrongOutlookCall, match="moved or deleted"):
            ask(sent, application)
            pytest.fail(f"it still takes: {what}")
    with pytest.raises(WrongOutlookCall, match="moved or deleted"):
        files_of_it.Add(__file__)

    assert outlook.items[0].events == ["to", "send refused", "subject", "send"]
    assert (outlook.sent_to(), outlook.displayed_to()) == (["asha@example.com"], ["asha@example.com"])
    shown.Subject = "Reminder"
    assert outlook.items[1].events == ["to", "display", "subject"]


@pytest.mark.parametrize(
    "what",
    [
        "address",
        "once",
        "file",
        "missing file",
        pytest.param("mailbox", marks=pins_today(gap="G7", closes_in="Change 8")),
        "connection",
    ],
)
def test_pretend_outlook_refuses_what_it_is_told_to(what, qapp, outlook, tmp_path):
    """
    8.4: each refusal reaches the app, and ends when it should. (`mailbox` pins today's behaviour — G7; change only
    through the Brief: the email goes from the default mailbox, and only the log says so.)
    """
    from core.outlook_sender import OutlookSender

    sender = connected_sender(outlook)
    one, two = tmp_path / "one.pdf", tmp_path / "two.pdf"
    one.write_text("one")
    two.write_text("two")
    email = an_email(attachments=[str(one), str(two)])
    is_sent = (True, "Email sent successfully")
    not_attached = (False, "Not sent - could not attach: two.pdf (file may be open, moved, or renamed)")

    if what == "address":
        outlook.refuse("asha@example.com")
        assert sender.send_email(email) == (False, "Error: made-up refusal")
        assert sender.send_email(email, display_only=True) == (False, "Error: made-up refusal")
        assert sender.send_email(an_email("bharat@example.com")) == is_sent
        assert [item.events[-1] for item in outlook.items] == ["send refused", "display refused", "send"]
        assert outlook.sent_to() == ["bharat@example.com"]
        assert outlook.displayed_to() == []
        assert outlook.items[0].handed_at is None
        outlook.accept("asha@example.com")
        assert sender.send_email(email) == is_sent
        outlook.refuse("asha@example.com", "another text")
        assert sender.send_email(email) == (False, "Error: another text")
    elif what == "once":
        outlook.refuse("asha@example.com", times=1)
        assert sender.send_email(email) == (False, "Error: made-up refusal")
        assert sender.send_email(email) == is_sent
        assert outlook.sent_to() == ["asha@example.com"]
        outlook.refuse("asha@example.com", times=5)
    elif what == "file":
        outlook.refuse_attachment("TWO.pdf")
        assert sender.send_email(email) == not_attached
        assert [file["refused"] for file in outlook.items[0].attachments] == [False, True]
        assert outlook.items[0].events[-2:] == ["file", "file refused"]
        outlook.accept_everything()
        outlook.refuse_attachment("*.PDF")
        assert sender.send_email(email)[1].startswith("Not sent - could not attach: one.pdf, two.pdf")
        outlook.accept_everything()
        outlook.refuse_attachment("t*.pdf")
        assert sender.send_email(email) == not_attached
        outlook.accept_everything()
        outlook.refuse_attachment("two [1].pdf")  # brackets mean nothing special
        assert sender.send_email(email) == is_sent
        two = two.rename(tmp_path / "two [1].pdf")
        assert not sender.send_email(an_email(attachments=[str(two)]))[0]
        two.rename(tmp_path / "two.pdf")
    elif what == "missing file":
        two.unlink()
        assert sender.send_email(email) == not_attached
        outlook.accept_everything()
        assert sender.send_email(email) == not_attached
        two.write_text("two")
    elif what == "mailbox":
        outlook.refuse_account()
        assert sender.send_email(email) == is_sent
        assert outlook.items[0].account is None
        assert outlook.items[0].events[0] == "account refused"
        warnings = [line for line in log_lines() if "Could not set sender account" in line]
        assert len(warnings) == 1
        assert warnings[0].endswith(" - WARNING - Could not set sender account: made-up mailbox refusal")
    else:
        outlook.refuse_connection()
        attempts = len(outlook.connection_threads)
        assert OutlookSender().initialize() == (False, "Failed to connect to Outlook: made-up connection refusal")
        assert len(outlook.connection_threads) == attempts + 2  # the app tries its second way as well
        assert sender.send_email(email) == (False, "Error: made-up connection refusal")
        outlook.allow_connection()
        assert OutlookSender().initialize() == (True, "")
        outlook.refuse_connection("another text")
        assert OutlookSender().initialize() == (False, "Failed to connect to Outlook: another text")

    outlook.accept_everything()
    handed_before = len(outlook.sent_to())
    assert sender.send_email(email) == is_sent
    assert len(outlook.sent_to()) == handed_before + 1
    assert outlook.items[-1].account == OFFICE_ADDRESS


@pytest.mark.parametrize("what", ["sent", "displayed", "refused", "connection"])
def test_pretend_outlook_holds_until_released(what, app, outlook, dialogs):
    """8.4: an email, or an attempt to connect, waits while the window goes on; after release() it goes on as asked."""
    tabs = app.window.tab_widget
    if what == "connection":
        app.open_send_tab()
        hold = outlook.hold_connection()
        app.connect_outlook(succeeds=False)
        tabs.setCurrentWidget(app.window.tab_compose)
        assert hold.reached
        assert app.online_text() == "⏳ Connecting to Outlook…"
        assert app.buttons()["mailbox"]["text"] == ""
        assert not app.buttons()["start"]["enabled"]

        hold.release()
        app.wait_connection_end()
        assert app.online_text() == "✓ Online"
        assert app.buttons()["start"]["enabled"]
        return

    app.ready_to_send()
    is_preview = what == "displayed"
    app.set_preview_mode(is_preview)
    hold = outlook.hold_send(2)
    app.click_start()
    hold.wait_until_reached()
    tabs.setCurrentWidget(app.window.tab_compose)
    if what == "refused":
        outlook.refuse("bharat@example.com")

    handed, handed_the_other_way = outlook.sent_to(), outlook.displayed_to()
    if is_preview:
        handed, handed_the_other_way = handed_the_other_way, handed
    assert handed == ["asha@example.com"]
    assert handed_the_other_way == []
    assert [item.to for item in outlook.items] == FLOW_ADDRESSES[:2]
    held = outlook.items[1]
    assert held.handed_at is None
    assert held.events[-1] == "file"
    if not is_preview:  # today a Preview run says `Sending to` as well (G73): that is the app's, not the helper's
        assert app.status_text() == "Sending to bharat@example.com (2/8)…"

    hold.release()
    app.wait_run_end({
        "sent": constants.TITLE_COMPLETE,
        "displayed": constants.TITLE_COMPLETE_IN_PREVIEW_MODE,
        "refused": constants.TITLE_COMPLETE_WITH_ERRORS,
    }[what])
    if what == "refused":
        assert outlook.sent_to() == [address for address in FLOW_ADDRESSES if address != "bharat@example.com"]
        assert held.events[-1] == "send refused"
        assert held.handed_at is None
    else:
        assert (outlook.displayed_to() if is_preview else outlook.sent_to()) == FLOW_ADDRESSES
        assert (outlook.sent_to() if is_preview else outlook.displayed_to()) == []


# In a small copy, because the first of these two must fail
FORGETS_A_HOLD = '''
import threading

from support import constants


def test_forgets_a_hold(qapp, outlook, monkeypatch):
    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    monkeypatch.setattr(constants, "HOLD_SECONDS", 0.2)
    sender = OutlookSender()
    assert sender.initialize() == (True, "")
    outlook.hold_send(1)
    thread = threading.Thread(target=lambda: sender.send_email(Email(to=["asha@example.com"])))
    thread.start()
    thread.join(constants.WAIT_SECONDS)
    assert outlook.sent_to() == ["asha@example.com"], "the worker did not go on by itself"


def test_harmless():
    pass
'''


def test_a_hold_nobody_releases_fails_its_test(tmp_path):
    """8.4, F9: the worker goes on by itself, as after release(), and the fence tells the test that has forgotten it."""
    run = SmallCopy.make(tmp_path, {"test_inner.py": FORGETS_A_HOLD}).run()

    forgetful = run.outcomes["test_forgets_a_hold"]
    assert forgetful.word == "failed"
    # The words of the fence come first, so the body itself was content: the email went out
    assert forgetful.message.startswith("Failed: " + constants.HOLD_RAN_OUT.format(hold="hold_send(1)"))
    assert run.outcomes["test_harmless"].word == "passed"


# =============================================================================
# THE MADE-UP OFFICE
# Typed a second time from Section 9 of the plan, and never taken from tests/support/dummy_office.py
# =============================================================================
HEADINGS = ("Client Code", "Client Name", "Email")
FLOW_TABLE = [
    HEADINGS,
    (201, "Asha Traders", "asha@example.com"),
    (202, "Bharat Steels", "bharat@example.com"),
    (203, "Chandra Motors", "chandra@example.com"),
    (204, "Deepak Textiles", "deepak@example.com"),
    (205, "Eshan Foods", "eshan@example.com"),
    (206, "Farida Exports", "farida@example.com"),
    (207, "Gopal Agencies", "gopal@example.com"),
    (208, "Harsha Pharma", "harsha@example.com"),
]
OTHER_TABLE = [
    HEADINGS,
    (301, "Indus Mills", "indus@example.org"),
    (302, "Jaya Prints", "jaya@example.org"),
    (303, "Kiran Tools", "kiran@example.org"),
    (304, "Lotus Papers", "lotus@example.org"),
    (305, "Mohan Cables", "mohan@example.org"),
]
DUE = datetime(2026, 4, 20)
GOLDEN_TABLE = [
    ("Client Code", "Client Name", "Email", "CC", "BCC", "Return Type", "Amount", "Rate", "Due Date", "Remark"),
    (101, "Asha Traders", "asha@example.com", None, None, "GSTR3B", 150000, 0.18, DUE, "first reminder"),
    (1010, "Bharat & Sons <Exports>", "bharat@example.com", "accounts@example.com", None, "GSTR3B", 1234.56, 0.05, DUE,
     None),
    (202, "Chandra Motors", "chandra@example.com ; chandra.two@example.com;", None, "records@example.com", "GSTR1",
     0, 0.12, DUE, None),
    (303, "Deepak Textiles", "deepak@example.com, deepak.two@example.com", None, "Records@example.com", "GSTR3B",
     99.5, 0.28, DUE, None),
    (None,) * 10,
    (404, "Eshan Foods", None, None, None, "GSTR3B", 10, 0.18, DUE, None),
    (505, "Farida Exports", "farida@example.com", "farida.cc@example.com; farida.two@example.com", None, None, 20,
     0.18, DUE, None),
    ("abc77", "Gopal Agencies", "gopal@example.com", None, None, "GSTR1", 30, 0.18, DUE, None),
    (606, "Harsha Pharma", "harsha@example.com", None, None, "GSTR3B", 40, 0.18, DUE, None),
    (None, "Isha Stores", "isha@example.com", None, None, "GSTR1", 50, 0.18, DUE, None),
    (707, "Jaya Mills", "asha@example.com", None, None, "GSTR3B", 60, 0.18, DUE, None),
]
BLANK_ROW_OF_THE_GOLDEN_SHEET = 6
FLOW_FILES = {f"{code}_GSTR3B.pdf" for code in (201, 202, 203, 204, 205, 206, 207, 208)}
OTHER_FILES = {"301_Audit.pdf", "302_Audit.pdf", "303_Audit.pdf", "304_Audit.pdf", "305_Audit.pdf"}
GOLDEN_FILES = {
    "101_GSTR3B.pdf",
    "1010_GSTR3B.pdf",
    "202_GSTR1.pdf",
    "303_GSTR3B.pdf",
    "404_GSTR3B.pdf",
    "505_GSTR3B.pdf",
    "505_GSTR1.pdf",
    "ABC77_GSTR1.PDF",
    "707_GSTR3B.pdf",
    "Challan_20261010.pdf",
    "old/101_GSTR3B_2025.pdf",
    "303/GSTR3B_summary.pdf",
}
TEXTS = {
    "flow_subject": "GST return for {Client Name}",
    "flow_body": "<p>Dear {Client Name},</p><p>Your return is attached. Client code: {Client Code}.</p>",
    "other_subject": "Audit papers for {Client Name}",
    "other_body": "<p>Dear {Client Name},</p><p>Please send the audit papers. Client code: {Client Code}.</p>",
    "golden_subject": "{Return Type} for {Client Name} - Rs. {Amount}",
    "golden_body": "<p>Dear {Client Name},</p><p>Amount {Amount}, rate {Rate}, due {Due Date}. Code {Client Code}.</p>"
    "<p>[{client name}] [{ Client Name }] [{Remark}] [{NoSuchColumn}]</p>",
    "golden_bcc": "records@example.com",
}
MADE_UP_DOMAINS = {"example.com", "example.org", "example.net"}  # reserved for examples: no mail can reach them


def test_made_up_office_is_what_the_plan_says(app, office):
    """Section 9, SP5: the workbooks, folders and texts are those of the plan, and the app holds them as said there."""
    lists = {
        "clients_flow.xlsx": (office.flow_list, FLOW_TABLE, office.flow_clients),
        "clients_other.xlsx": (office.other_list, OTHER_TABLE, office.other_clients),
        "clients_golden.xlsx": (office.golden_list, GOLDEN_TABLE, office.golden_clients),
    }
    for name, (workbook, table, clients) in lists.items():
        assert workbook == office.folder / name
        book = openpyxl.load_workbook(workbook)
        assert book.sheetnames == ["Clients"]
        rows = [tuple(cell.value for cell in row) for row in book.active.iter_rows()]
        assert rows == table, name

        app.browse_list(workbook)
        assert app.window.tab_excel.get_data() == clients, name
        headings = table[0]
        as_the_app_holds_them = [
            {heading: "" if value is None else value for heading, value in zip(headings, row)}
            for row in table[1:]
            if any(value is not None for value in row)
        ]
        assert clients == as_the_app_holds_them, name
        # 201 and 201.0 are equal, but no file name holds "201.0" (spike SP5)
        codes = [str(client["Client Code"]) for client in app.window.tab_excel.get_data()]
        assert codes == [str(client["Client Code"]) for client in as_the_app_holds_them], name

    golden_sheet = openpyxl.load_workbook(office.golden_list).active
    assert [cell.value for cell in golden_sheet[BLANK_ROW_OF_THE_GOLDEN_SHEET]] == [None] * 10
    assert [golden_sheet[f"{column}2"].number_format for column in "GHI"] == ["#,##0.00", "0%", "DD-MM-YYYY"]

    folders = {office.flow_folder: FLOW_FILES, office.other_folder: OTHER_FILES, office.golden_folder: GOLDEN_FILES}
    assert [folder.name for folder in folders] == ["flow_files", "other_files", "golden_files"]
    for folder, names in folders.items():
        assert set(fingerprint(folder)) == names
    notices = {office.notice_file: "Office_Notice.pdf", office.other_notice: "Audit_Checklist.pdf",
               office.golden_notice: "Golden_Notice.pdf"}
    for notice, name in notices.items():
        assert notice == office.folder / name
        assert notice.stat().st_size > 0
    assert {name: getattr(office, name) for name in TEXTS} == TEXTS

    # The profile of the other campaign (9.2) names all of it, and no Universal BCC
    assert office.other_profile == office.folder / "audit.json"
    profile = json.loads(office.other_profile.read_text(encoding="utf-8"))
    assert profile["excel"]["file_path"] == office.other_list.as_posix()
    assert profile["compose"] == {
        "subject_template": TEXTS["other_subject"], "body_template": TEXTS["other_body"], "universal_bcc": ""
    }
    assert profile["attachments"]["static_attachments"] == [office.other_notice.as_posix()]
    assert profile["attachments"]["attachment_folder"] == office.other_folder.as_posix()

    texts = " ".join(str(cell) for _, table, _ in lists.values() for row in table for cell in row)
    assert set(re.findall(r"@([\w.-]+)", texts)) <= MADE_UP_DOMAINS
    codes = [str(client["Client Code"]) for client in office.flow_clients]
    for code in codes:
        assert [name for name in FLOW_FILES if code in name] == [f"{code}_GSTR3B.pdf"]
    assert len(set(codes)) == 8


# =============================================================================
# THE DRIVER: GETTING READY, AND CLICKS
# =============================================================================
class Doorbell(QObject):
    """A worker rings it and waits until the window's own thread has heard: it can end only while the window works."""

    rung = pyqtSignal()
    ROUNDS = 50  # one alone proves nothing: a step in passing lets the window hear up to nine (tried on a busy PC)

    def __init__(self):
        super().__init__()
        self.heard = threading.Event()
        self.is_over = False  # whether a worker has had all its rounds answered
        self.rung.connect(lambda: self.heard.set())

    def ring_and_wait(self):
        for _ in range(self.ROUNDS):
            self.heard.clear()
            self.rung.emit()
            assert self.heard.wait(constants.HOLD_SECONDS), "the window did not work while a worker was going"
        self.is_over = True


@pytest.mark.parametrize("speed", ["at once", "slow workbook", "slow folder"])
def test_driver_reaches_office_ready(speed, app, outlook, dialogs, monkeypatch):
    """8.6: ready_to_send() comes back only when everything has been read, however long that takes."""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler

    app.connect_outlook()  # so that nothing else is left to wait for
    bell = Doorbell()
    genuine_load, genuine_scan = ExcelHandler.load_file, attachment_matcher.scan_directory

    def slow_load(reader, *arguments):
        bell.ring_and_wait()
        return genuine_load(reader, *arguments)

    def slow_scan(*arguments):
        bell.ring_and_wait()
        yield from genuine_scan(*arguments)

    if speed == "slow workbook":
        monkeypatch.setattr(ExcelHandler, "load_file", slow_load)
    elif speed == "slow folder":
        monkeypatch.setattr(attachment_matcher, "scan_directory", slow_scan)

    assert app.ready_to_send() is app

    assert bell.is_over is (speed != "at once")
    assert app.ticked() == ALL_EIGHT
    assert app.status_text() == "Ready: 8 emails to send"
    assert app.buttons()["start"]["enabled"]
    assert app.window.tab_widget.currentWidget() is app.send_tab
    assert file_names_of_all(app) == {row: ["Office_Notice.pdf", f"{201 + row}_GSTR3B.pdf"] for row in ALL_EIGHT}
    assert [email.subject for email in app.emails()][0] == "GST return for Asha Traders"
    assert dialogs.shown == []


@pytest.mark.parametrize("why", ["not shown", "greyed out", "another tab in front"])
def test_driver_refuses_a_click_a_person_could_not_make(why, app, outlook, dialogs):
    """8.6: the test fails at once and says which button, and nothing has happened in the app."""
    if why == "not shown":
        app.open_send_tab()
        click, words = app.click_resume, "`Resume Previous` now: it is not shown"
    elif why == "greyed out":
        app.open_send_tab()
        click, words = app.click_start, "`Start Sending` now: it is greyed out"
    else:
        app.ready_to_send()
        app.window.tab_widget.setCurrentWidget(app.window.tab_compose)
        assert not app.send_tab.start_btn.isHidden()
        assert app.send_tab.start_btn.isEnabled()
        click, words = app.click_start, "`Start Sending` now: another tab is in front"

    with pytest.raises(AssertionError, match=re.escape(words)):
        click()

    let_the_window_work()
    assert dialogs.shown == []
    assert dialogs.unused_answers() == []
    assert app.worker is None
    assert app.run_record() is None
    assert outlook.items == []


# =============================================================================
# THE DRIVER: RUNS
# =============================================================================
@pytest.mark.parametrize("beside_it", ["one after the other", "two windows"])
def test_driver_parks_at_a_pause(beside_it, app, office, outlook, dialogs, monkeypatch):
    """8.6: a run stands still where the test has asked for it, and no other run does."""
    app.ready_to_send()
    park = app.park_at_pause(3)
    app.click_start()
    park.wait_until_reached()
    first_run = app.worker

    assert outlook.sent_to() == FLOW_ADDRESSES[:3]
    assert app.progress_lines()[-1] == "✓ Sent to: chandra@example.com"
    record = app.run_record()
    assert (record["open"], record["planned"], record["sent"]) == (True, ALL_EIGHT, [0, 1, 2])
    with pytest.raises(AssertionError, match="has pause 2 behind it already"):
        app.park_at_pause(2)

    if beside_it == "one after the other":
        later = app.park_at_pause(5, next_run=True)
        park.release()
        assert app.wait_run_end().text == "Successfully sent 8 emails!"  # past its own fifth pause
        assert not later.reached

        app.click_start()
        later.wait_until_reached()
        assert len(outlook.sent_to()) == 13
        later.release()
        assert app.wait_run_end().text == "Successfully sent 8 emails!"
        assert app.worker is not first_run
        assert app.pauses(first_run) == app.pauses() == [1] * 7
        return

    later = app.park_at_pause(2, next_run=True)
    beside = AppHarness.start(office, outlook, dialogs, monkeypatch)
    beside.ready_to_send("other")
    beside.click_start()
    assert beside.wait_run_end().text == "Successfully sent 5 emails!"
    assert not later.reached
    assert first_run.isRunning()
    assert outlook.sent_to() == FLOW_ADDRESSES[:3] + OTHER_ADDRESSES

    park.release()
    assert app.wait_run_end().text == "Successfully sent 8 emails!"
    assert outlook.sent_to() == FLOW_ADDRESSES[:3] + OTHER_ADDRESSES + FLOW_ADDRESSES[3:]
    assert app.pauses() == [1] * 7
    assert beside.pauses() == [1] * 4


@pytest.mark.parametrize(
    "how, at",
    [
        pytest.param("kill", "parked", id="kill parked"),
        pytest.param("kill", "in hand", id="kill with an email in hand"),
        pytest.param("restart", "parked", id="restart parked"),
        pytest.param("restart", "in hand", id="restart with an email in hand"),
    ],
)
def test_restart_and_kill_differ(how, at, app, outlook, dialogs, data_folder):
    """
    8.6, C30: a kill leaves the saved files as they were and asks nothing; a normal close saves the session. An email in
    hand goes out in both, once, and nothing after it: closing finishes it and notes it first, a death notes nothing.
    """
    app.window.show()  # as after a restart: otherwise it would be hidden anyway
    app.ready_to_send()
    app.save_session()
    hold = app.park_at_pause(2) if at == "parked" else outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    app.compose(subject="Another subject")
    old_run, boxes_before, saved_before = app.worker, dialogs.titles(), saved_files(data_folder)
    assert "sessions/current_session.json" in saved_before
    assert app.run_record()["sent"] == [0, 1]  # in whichever file: 1.2 brings another one

    if how == "kill":
        again = app.kill_and_restart("no")
        assert saved_files(data_folder) == saved_before
        assert again.session()["subject_template"] == "GST return for {Client Name}"
        assert dialogs.titles() == boxes_before + [constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION]
    else:
        again = app.restart("no")
        assert again.session()["subject_template"] == "Another subject"
        assert dialogs.titles() == boxes_before + [
            constants.TITLE_SENDING_IN_PROGRESS,
            constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION,
        ]

    assert boxes_before == [constants.TITLE_CONFIRM_SEND]
    assert not old_run.isRunning()
    assert app.window.isHidden()
    assert again.window.isVisible()
    assert again.window is not app.window
    assert outlook.sent_to() == FLOW_ADDRESSES[: 2 if at == "parked" else 3]
    record = again.run_record()
    is_noted = how == "restart" and at == "in hand"
    assert (record["open"], record["sent"], record["failed"]) == (True, [0, 1, 2] if is_noted else [0, 1], [])


def test_only_progress_saves_fail_when_told(app, data_folder):
    """8.6: the app's own save function, asked directly; no run, because from 1.3 on a failed save stops it."""
    import config
    from utils import file_utils

    progress, another = config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE, data_folder / "another.json"
    file_utils.write_json_atomic(progress, {"turn": 1}, indent=2)
    before = progress.read_bytes()

    app.fail_progress_saves(True)
    for _ in range(2):
        everything = saved_files(data_folder)
        with pytest.raises(PermissionError):
            file_utils.write_json_atomic(progress, {"turn": 2}, indent=2)
        assert saved_files(data_folder) == everything
        assert list(data_folder.rglob("*.tmp")) == []
    file_utils.write_json_atomic(another, {"turn": 2})
    app.save_session()
    assert app.window.tab_recipients.list_storage.save_list("Small list", [0])[0]
    file_utils.save_preference("last_dir/excel", "C:/made-up")
    assert set(saved_files(data_folder)) == {
        "another.json",
        "checkpoints/send_checkpoint.json",
        "preferences.json",
        "recipient_lists/Small list.json",
        "sessions/current_session.json",
    }
    assert progress.read_bytes() == before

    app.fail_progress_saves(False)
    file_utils.write_json_atomic(progress, {"turn": 3})
    app.fail_progress_saves(True, times=1)
    with pytest.raises(PermissionError):
        file_utils.write_json_atomic(progress, {"turn": 4})
    assert progress.read_text() == '{"turn": 3}'
    file_utils.write_json_atomic(progress, {"turn": 5})
    assert progress.read_text() == '{"turn": 5}'


def test_driver_leaves_no_thread_and_no_timer_behind(app, office, outlook, dialogs, monkeypatch):
    """8.6: finish() ends two windows, one with a parked run and one that still reads a workbook, and tells of that."""
    from core.excel_handler import ExcelHandler

    genuine_open, may_go_on = ExcelHandler._open_workbook, threading.Event()

    def slow_open(reader, path):
        may_go_on.wait(constants.HOLD_SECONDS)
        time.sleep(0.5)
        return genuine_open(reader, path)

    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    beside = AppHarness.start(office, outlook, dialogs, monkeypatch)
    monkeypatch.setattr(ExcelHandler, "_open_workbook", slow_open)
    beside.browse_list(office.other_list, wait=False)
    run, reading = app.worker, beside.window.tab_excel._load_worker
    assert run.isRunning()
    assert reading.isRunning()

    may_go_on.set()
    with pytest.raises(AssertionError, match="Nobody has waited for the end of the reading of a workbook"):
        app.finish()

    assert not run.isRunning()
    assert not reading.isRunning()
    for driver in (app, beside):
        assert not driver.window.auto_save_manager._timer.isActive()
        assert driver.window.isHidden()
    assert outlook.sent_to() == FLOW_ADDRESSES[:2]


KEPT_BY_THE_FIRST_TURN = []


def places_of_the_app():
    """What stands at the places where the driver puts something of its own; is the first a static method?"""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler
    from core.outlook_sender import OutlookSender
    from ui.main_window import MainWindow
    from utils import file_utils

    pause = vars(OutlookSender)["_interruptible_sleep"]
    return isinstance(pause, staticmethod), {
        "the pause": OutlookSender._interruptible_sleep,
        "the save of the progress": file_utils.write_json_atomic,
        "the reading of a workbook": ExcelHandler.load_file,
        "the reading of a workbook from a later row": ExcelHandler.load_file_with_offset,
        "the reading of a folder": attachment_matcher.scan_directory,
        "the end of the program": getattr(MainWindow, "_end_program", None),  # None in version 1.8.0
    } | {f"Python's own os.{name}": getattr(os, name) for name in ("replace", "rename", "remove", "unlink")}


def those_of_the_app(places):
    """The names of the places at which no function of the driver stands, but the app's own, or Python's."""
    from support import app_harness

    files = {name: getattr(function, "__code__", None) for name, function in places.items()}
    return {name for name, code in files.items() if code is None or code.co_filename != app_harness.__file__}


@pytest.mark.parametrize("turn", ["first", "second"])
def test_drivers_stand_ins_end_with_the_test(turn, office, outlook, dialogs, monkeypatch):
    """8.6, F9: the same twice; a driver that was started by hand and never finished leaves nothing behind."""
    is_static, places = places_of_the_app()
    assert is_static
    assert those_of_the_app(places) == set(places)
    if turn == "second" and KEPT_BY_THE_FIRST_TURN:  # empty when this turn is run alone
        assert not KEPT_BY_THE_FIRST_TURN[0].window.auto_save_manager._timer.isActive()

    driver = AppHarness.start(office, outlook, dialogs, monkeypatch)
    KEPT_BY_THE_FIRST_TURN.append(driver)

    is_static, places = places_of_the_app()
    assert is_static
    assert those_of_the_app(places) == set()
    assert driver.window.auto_save_manager._timer.isActive()


# =============================================================================
# THE DRIVER: READINGS
# =============================================================================
@pytest.mark.parametrize("what", ["workbook", "folder before its first file", "folder after three files"])
def test_readings_wait_at_their_hold(what, app, office, monkeypatch):
    """8.6: one reading waits where it was told to; the first three files are those of 201 to 203 on every PC."""
    app.ready_to_send()
    if what == "workbook":
        hold = app.hold_next_load()
        app.browse_list(office.other_list)
        assert hold.reached
        assert app.window.tab_excel.get_data() == office.flow_clients
        assert app.window.tab_excel.row_count_label.text() == "Loading clients_other.xlsx…"

        hold.release()
        app.wait_for_reads()
        assert app.window.tab_excel.get_data() == office.other_clients
        app.browse_list(office.flow_list)
        assert app.window.tab_excel.get_data() == office.flow_clients
        return

    genuine_scandir = os.scandir

    def back_to_front(path="."):
        if Path(path) != office.flow_folder:
            return genuine_scandir(path)
        return iter(sorted(genuine_scandir(path), key=lambda entry: entry.name, reverse=True))

    monkeypatch.setattr(os, "scandir", back_to_front)
    folder_line = app.window.tab_attachments.scan_status_label
    after_files = 3 if what == "folder after three files" else 0
    hold = app.hold_next_scan(after_files) if after_files else app.hold_next_scan()
    app.rescan()
    assert hold.reached
    assert folder_line.text() == "Scanning..."
    assert app.files_taken_in() == [f"{201 + row}_GSTR3B.pdf" for row in range(after_files)]

    hold.release()
    app.wait_for_reads()
    assert folder_line.text().startswith("Found 8 files (")
    app.rescan()
    assert folder_line.text().startswith("Found 8 files (")
    # Without a hold the files come as Windows, or here the test, lists them
    listed = [name for _, name, _ in app.window.tab_attachments.attachment_matcher.file_index]
    assert listed == sorted(FLOW_FILES, reverse=True)


def test_profile_brings_the_folder_before_the_workbook(app, office, monkeypatch):
    """8.6, P31: which of the two ends first is chance in the app (G50); the driver lets the folder come first."""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler

    app.ready_to_send()
    moments, workbook_was_opened = [], threading.Event()
    genuine_open, genuine_scan = ExcelHandler._open_workbook, attachment_matcher.scan_directory
    files = app.window.tab_attachments

    def note_the_opening(reader, path):
        moments.append("the workbook was opened")
        workbook_was_opened.set()
        return genuine_open(reader, path)

    def give_the_workbook_a_chance(*arguments):
        workbook_was_opened.wait(0.5)
        yield from genuine_scan(*arguments)

    def note_the_folder():
        if files.scan_status_label.text().startswith("Found 5 files ("):
            moments.append("the folder was taken over")

    monkeypatch.setattr(ExcelHandler, "_open_workbook", note_the_opening)
    monkeypatch.setattr(attachment_matcher, "scan_directory", give_the_workbook_a_chance)
    files.attachments_changed.connect(note_the_folder)

    app.load_profile(office.other_profile)

    assert moments[:2] == ["the folder was taken over", "the workbook was opened"]
    app.open_send_tab()
    assert file_names_of_all(app) == {row: ["Audit_Checklist.pdf", f"{301 + row}_Audit.pdf"] for row in range(5)}


# =============================================================================
# THE DRIVER: THE END OF A TEST
# =============================================================================
def slow_to_come(genuine, may_go_on):
    """A stand-in that lets its caller go on only half a second after the test has said so."""

    def later(*arguments):
        assert may_go_on.wait(constants.HOLD_SECONDS)
        time.sleep(0.5)
        return genuine(*arguments)

    return later


@pytest.mark.parametrize("at", ["last pause", "last send", "test email", "connection", "folder"])
def test_end_of_a_test_is_silent(at, app, office, outlook, dialogs, monkeypatch):
    """8.6: whatever a window has in hand when its test ends, no box opens after that and no email is handed over."""
    from core import attachment_matcher

    may_go_on = threading.Event()
    if at == "connection":
        monkeypatch.setattr(outlook, "connect", slow_to_come(outlook.connect, may_go_on))
        outlook.hold_connection()
        app.send_tab.start_outlook_init()
        worker = app.send_tab._init_worker
    else:
        app.ready_to_send()
    if at == "last pause":
        hold = app.park_at_pause(7)
        app.click_start()
    elif at == "last send":
        hold = outlook.hold_send(8)
        app.click_start()
    elif at == "test email":
        hold = outlook.hold_send(1)
        app.click_test_email()
    elif at == "folder":
        scan = slow_to_come(attachment_matcher.scan_directory, may_go_on)
        monkeypatch.setattr(attachment_matcher, "scan_directory", scan)
        app.hold_next_scan(3)
        app.rescan(wait=False)
        worker = app.window.tab_attachments._scan_worker
    if at in ("last pause", "last send", "test email"):
        hold.wait_until_reached()
        worker = app.send_tab._test_worker if at == "test email" else app.worker
    handed_before, boxes_before = outlook.sent_to(), dialogs.titles()
    assert worker.isRunning()

    began = time.monotonic()
    may_go_on.set()
    app.finish()

    assert time.monotonic() - began < constants.WAIT_SECONDS
    assert not worker.isRunning()
    let_the_window_work()
    assert dialogs.titles() == boxes_before
    assert outlook.sent_to() == handed_before
    assert outlook.displayed_to() == []
    if at in ("last send", "test email"):
        in_hand = outlook.items[-1]
        assert (in_hand.send_count, in_hand.display_count, in_hand.handed_at) == (0, 0, None)
        assert in_hand.events[-1] == "send dropped"


@pytest.mark.parametrize("what", ["run", "test email"])
def test_a_run_nobody_waited_for_fails_its_test(what, app, outlook, dialogs, monkeypatch):
    """8.6, P36: whether its box would still have come is chance, so the test is told; all is ended just the same."""
    app.ready_to_send()
    genuine_connect = outlook.connect

    def slow_connect(how):
        time.sleep(0.1)  # so that the run is surely still going
        return genuine_connect(how)

    monkeypatch.setattr(outlook, "connect", slow_connect)
    if what == "run":
        app.click_start()
        worker = app.worker
    else:
        app.click_test_email()
        worker = app.send_tab._test_worker
    boxes_before = dialogs.titles()

    with pytest.raises(AssertionError, match=f"Nobody has waited for the end of a {what}"):
        app.finish()

    assert not worker.isRunning()
    handed = outlook.sent_to()
    let_the_window_work()
    assert dialogs.titles() == boxes_before
    assert outlook.sent_to() == handed == []


@pytest.mark.parametrize("is_over", [False, True], ids=["at work", "over but not heard of"])
@pytest.mark.parametrize(
    "what", ["the reading of a workbook", "the reading of a client folder", "an attempt to connect"]
)
def test_other_work_nobody_waited_for_fails_its_test(what, is_over, app, office, outlook, monkeypatch):
    """8.6, P44: a test that forgets wait_for_reads() has looked at the old state, and would be green for nothing."""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler

    may_go_on = threading.Event()
    if not is_over:  # then it works on for half a second when finish() has been called
        for owner, name in (
            (ExcelHandler, "_open_workbook"), (attachment_matcher, "scan_directory"), (outlook, "connect")
        ):
            monkeypatch.setattr(owner, name, slow_to_come(getattr(owner, name), may_go_on))
    if what == "the reading of a workbook":
        app.browse_list(office.flow_list, wait=False)
        worker = app.window.tab_excel._load_worker
    elif what == "the reading of a client folder":
        app.browse_folder(office.flow_folder, wait=False)
        worker = app.window.tab_attachments._scan_worker
    else:
        app.send_tab.start_outlook_init()
        worker = app.send_tab._init_worker
    if is_over:
        assert worker.wait(1000 * constants.WAIT_SECONDS)  # Qt's own wait, during which the window stands still

    may_go_on.set()
    with pytest.raises(AssertionError, match=f"Nobody has waited for the end of {what}"):
        app.finish()
    assert not worker.isRunning()


@pytest.mark.parametrize("hold", ["for a folder", "of the window before", "it has not come to yet"])
def test_only_a_hold_of_its_own_excuses_a_run(hold, app, outlook, monkeypatch):
    """8.6: a run that comes to a hold gets no further; beside a hold it does not come to, its end is chance."""
    app.ready_to_send()
    if hold == "for a folder":
        app.hold_next_scan()
    elif hold == "of the window before":
        app.park_at_pause(2, next_run=True)
        app = app.restart("yes")
        app.open_send_tab()
    else:
        outlook.hold_send(9)  # the last of the run; the test email below is the first
    app.click_test_email()
    app.wait_test_email_end()
    may_go_on = threading.Event()
    monkeypatch.setattr(outlook, "connect", slow_to_come(outlook.connect, may_go_on))
    app.click_start()
    for held_back in (app.send_tab.test_btn, app.window.tab_excel.browse_btn):
        held_back.setEnabled(False)  # as 1.1 is to do during every run: that says nothing of a test email or a reading

    may_go_on.set()
    if hold == "it has not come to yet":
        app.finish()
    else:
        with pytest.raises(AssertionError, match="Nobody has waited for the end of a run") as told:
            app.finish()
        assert "test email" not in str(told.value)
        assert "reading" not in str(told.value)
    assert not app.worker.isRunning()


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# For the names of Section 8 that no row of 10.3 uses, and above all for the places where a helper has to fail its test:
# a helper that kept silent there would let a later check be green for the wrong reason. They go round the faults of
# version 1.8.0, so that no repair of the app turns a helper's proof red.
# =============================================================================
@pytest.mark.parametrize("what", ["released early", "reached by the window", "nobody comes", "something still queued"])
def test_hold_says_what_has_happened(what, qapp, monkeypatch):
    """8.4: a hold that is not simply reached by a worker and then released."""
    hold = Hold("a made-up hold")
    if what == "released early":
        hold.release()
        assert "error" not in in_a_thread_of_its_own(hold.stop_here)  # which would still stand there
        assert hold.reached
        hold.release()  # twice does no harm
    elif what == "reached by the window":
        hold.stop_here()
        with pytest.raises(AssertionError, match="a made-up hold was reached in the window's own thread"):
            hold.wait_until_reached()
    elif what == "nobody comes":
        monkeypatch.setattr(constants, "WAIT_SECONDS", 0.2)
        with pytest.raises(AssertionError, match="Waited 0.2 seconds in vain for a worker to come to a made-up hold"):
            hold.wait_until_reached()
        assert not hold.reached
    else:
        bell = Doorbell()
        worker = threading.Thread(target=lambda: (bell.rung.emit(), hold.stop_here()))
        worker.start()
        ends_at = time.monotonic() + constants.WAIT_SECONDS
        while not hold.reached and time.monotonic() < ends_at:
            time.sleep(0.01)  # the window does not work meanwhile
        assert not bell.heard.is_set()
        hold.wait_until_reached()
        assert bell.heard.is_set()  # such as the line of the last email, which is told just before the pause
        hold.release()
        worker.join(constants.WAIT_SECONDS)


@pytest.mark.parametrize("what", ["emails", "attempts to connect"])
def test_pretend_outlook_counts_what_waits(what, qapp, outlook, tmp_path):
    """8.4: a refused email counts, one that never gets as far as Send() does not; two holds stop two attempts."""
    from core.outlook_sender import OutlookSender

    if what == "attempts to connect":
        first, second = outlook.hold_connection(), outlook.hold_connection()
        workers = [threading.Thread(target=lambda: OutlookSender().initialize()) for _ in range(2)]
        workers[0].start()
        first.wait_until_reached()
        assert not second.reached
        workers[1].start()
        second.wait_until_reached()
        first.release()
        second.release()
        for worker in workers:
            worker.join(constants.WAIT_SECONDS)
            assert not worker.is_alive()
        return

    sender = connected_sender(outlook)
    outlook.refuse("asha@example.com")
    hold = outlook.hold_send(2)
    assert outlook.hold_send(2) is hold
    assert sender.send_email(an_email()) == (False, "Error: made-up refusal")
    assert not sender.send_email(an_email([]))[0]
    assert not sender.send_email(an_email("bharat@example.com", attachments=[str(tmp_path / "gone.pdf")]))[0]
    assert not hold.reached
    worker = threading.Thread(target=lambda: sender.send_email(an_email("chandra@example.com")))
    worker.start()
    hold.wait_until_reached()
    outlook.accept_everything()  # ends refusals, not holds
    assert sender.send_email(an_email("deepak@example.com"))[0]
    assert outlook.sent_to() == ["deepak@example.com"]

    outlook.release_holds()  # not at the end of a test, so nothing is dropped
    worker.join(constants.WAIT_SECONDS)
    assert outlook.sent_to() == ["chandra@example.com", "deepak@example.com"]  # in the order of their creation
    outlook.hold_send(1)
    outlook.release_holds(drop=True)  # as at the end of a test: this counts for one that comes to its hold only now
    assert not sender.send_email(an_email("eshan@example.com"))[0]
    steps = ["send refused", "file refused", "send", "send", "send dropped"]
    assert [item.events[-1] for item in outlook.items] == steps


KEPT_FROM_A_TEST_THAT_ENDED = []


@pytest.mark.parametrize("turn", ["first", "second"])
def test_holds_are_let_go_when_their_test_ends(turn, qapp, outlook):
    """8.7: the first turn leaves a thread at a hold, without a driver; its email is dropped when that turn ends."""
    if turn == "second" and KEPT_FROM_A_TEST_THAT_ENDED:  # empty when this turn is run alone
        earlier, thread = KEPT_FROM_A_TEST_THAT_ENDED.pop()
        thread.join(constants.WAIT_SECONDS)
        assert not thread.is_alive()
        assert earlier.items[0].events[-1] == "send dropped"
        assert earlier.sent_to() == []
        return

    sender, hold = connected_sender(outlook), outlook.hold_send(1)
    thread = threading.Thread(target=lambda: sender.send_email(an_email()))
    thread.start()
    hold.wait_until_reached()
    KEPT_FROM_A_TEST_THAT_ENDED.append((outlook, thread))
    assert outlook.sent_to() == []


def test_pretend_outlook_has_the_mailboxes_of_now(app, outlook):
    """8.4: it keeps a list of its own; mailboxes and `offline` may change later: the app sees it when it asks again."""
    mailboxes = [constants.OFFICE_MAILBOX]
    pretend = FakeOutlook(mailboxes, offline=True)
    mailboxes.append(constants.SECOND_MAILBOX)
    assert pretend.accounts == FakeOutlook().accounts == [("Office", "office@example.com")]
    assert FakeOutlook([]).accounts == []
    assert (pretend.offline, FakeOutlook().offline) == (True, False)

    app.open_send_tab()
    outlook.refuse_connection()
    app.connect_outlook(succeeds=False)
    outlook.allow_connection()
    app.refresh_mailboxes()  # which connects anew here; below it only asks for the mailboxes
    assert app.online_text() == "✓ Online"
    outlook.accounts = mailboxes
    app.refresh_mailboxes()
    app.choose_mailbox(SECOND_ADDRESS)
    assert app.buttons()["mailbox"]["text"] == "second@example.com (Second)"
    outlook.offline = True
    assert app.send_tab.outlook_sender.is_online() == (False, "Outlook is in offline mode")


@pytest.mark.parametrize("how", ["closed", "died"])
def test_window_that_ends_leaves_unused_holds_in_force(how, app, outlook):
    """8.6: a hold nobody has come to is still there for the next window; the run of a dead one takes none with it."""
    app.ready_to_send()
    app.save_session()
    if how == "died":
        park = app.park_at_pause(2)
        app.click_start()
        park.wait_until_reached()
    at_the_start = [outlook.hold_connection(), app.hold_next_load(), app.hold_next_scan()]
    at_the_next_email = outlook.hold_send(1)

    app = app.restart("yes") if how == "closed" else app.kill_and_restart("yes")

    assert [hold.reached for hold in at_the_start] == [True] * 3
    assert app.online_text() == "⏳ Connecting to Outlook…"
    assert app.window.tab_excel.get_data() == []
    assert app.window.tab_attachments.scan_status_label.text() == "Scanning..."
    for hold in at_the_start:
        hold.release()
    app.wait_connection_end()
    app.wait_for_reads()
    app.open_send_tab()
    assert not at_the_next_email.reached

    handed_before = outlook.sent_to()
    assert handed_before == (FLOW_ADDRESSES[:2] if how == "died" else [])
    app.click_resume() if how == "died" else app.click_start()
    at_the_next_email.wait_until_reached()
    assert outlook.sent_to() == handed_before
    at_the_next_email.release()
    app.wait_run_end()
    assert outlook.sent_to() == FLOW_ADDRESSES


def test_worker_cut_off_while_it_connects_does_not_get_through(app, outlook):
    """8.6: the app tries its second way at once when the first is refused; a run whose window has died gets neither."""
    app.ready_to_send()
    app.save_session()  # as a run does by itself from 1.1 on: so the question of the new window comes in any version
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    connection, dead_run = outlook.hold_connection(), app.worker
    park.release()
    connection.wait_until_reached()

    app.kill_and_restart("no")

    assert not dead_run.isRunning()
    assert len(outlook.items) == 2
    assert outlook.sent_to() == FLOW_ADDRESSES[:2]


@pytest.mark.parametrize(
    "habit", ["saves by a name of its own", "removes a record that is done", "puts the record before it aside"]
)
def test_dead_run_stays_away_from_the_saved_files(habit, office, outlook, dialogs, monkeypatch, data_folder):
    """
    8.6: "the saved files stay byte for byte as they were", whatever a later version does to them. Here the app's class
    of 1.8.0 is given three habits that 1.2 may have. (Without the fixture `app`: the app's own function is needed.)
    """
    from data.checkpoint import CheckpointManager
    from utils import file_utils

    genuine_write, genuine_save = file_utils.write_json_atomic, CheckpointManager._save_checkpoint

    def save_by_its_own_name(manager, record):  # as after `from utils.file_utils import write_json_atomic`
        genuine_write(manager.checkpoint_file, record, indent=2)
        manager._checkpoint_cache = record

    def save_or_remove(manager, record):
        genuine_save(manager, record)
        if set(manager.planned) == set(manager.completed):
            manager.checkpoint_file.unlink()

    def put_aside_and_save(manager, record):
        if manager.checkpoint_file.exists():
            manager.checkpoint_file.replace(manager.checkpoint_file.with_suffix(".before"))
        genuine_save(manager, record)

    app = AppHarness.start(office, outlook, dialogs, monkeypatch)
    monkeypatch.setattr(CheckpointManager, "_save_checkpoint", {
        "saves by a name of its own": save_by_its_own_name,
        "removes a record that is done": save_or_remove,
        "puts the record before it aside": put_aside_and_save,
    }[habit])
    app.ready_to_send()
    app.save_session()
    app.tick([0, 1, 2])
    app.open_send_tab()
    in_hand = outlook.hold_send(3)
    app.click_start()
    in_hand.wait_until_reached()
    saved_before = saved_files(data_folder)

    again = app.kill_and_restart("no")

    assert outlook.sent_to() == FLOW_ADDRESSES[:3]  # Outlook has taken the one in hand, and nobody knows it
    assert saved_files(data_folder) == saved_before
    assert again.run_record()["sent"] == [0, 1]


@pytest.mark.parametrize("what", ["asks nothing during a run", "still asks after its end"])
def test_close_knows_by_itself_whether_a_run_goes(what, app, dialogs, monkeypatch):
    """8.6: the app's own is_sending() may be wrong: the driver goes by the worker, and by what the test waited for."""
    question, is_wrong = constants.TITLE_SENDING_IN_PROGRESS, what == "still asks after its end"
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    if is_wrong:
        park.release()
        app.wait_run_end()
    else:
        park.release_soon()  # from 1.1 on the app waits for the thread of its run before it closes (P61)
    monkeypatch.setattr(type(app.send_tab), "is_sending", lambda _tab: is_wrong)

    has_closed = app.close_normally()

    if is_wrong:
        assert not has_closed  # nobody has announced the question, so it was answered with No
        assert [box.title for box in dialogs.take_unanswered()] == [question]
        with pytest.raises(AssertionError, match="although the test has waited for the end of every run"):
            app.finish()
    else:
        assert has_closed
        assert dialogs.take_unused_answers() == [question]


# --- The made-up office ---
def cells_of(workbook):
    """Every sheet of a workbook, cell by cell."""
    book = openpyxl.load_workbook(workbook)
    return {sheet.title: [[cell.value for cell in row] for row in sheet.iter_rows()] for sheet in book}


def test_made_up_office_writes_more_lists(app, office):
    """8.5: a list of the test's own, a change as a person makes it in Excel, and what openpyxl cannot write."""
    rows = [[7, None, "x@example.com"], None, [None, "y", DUE]]
    small = office.write_list("small.xlsx", ["Code", None, "Email"], rows, sheet="March")
    assert small == office.folder / "small.xlsx"
    assert cells_of(small) == {
        "March": [["Code", None, "Email"], [7, None, "x@example.com"], [None] * 3, [None, "y", DUE]]
    }
    assert office.write_list("small.xlsx", ["Code"], [[8]]) == small
    assert cells_of(small) == {"Clients": [["Code"], [8]]}

    app.browse_list(office.flow_list)
    app.tick([0])  # the one who stays: Change 2 is to name the ticked clients who are gone
    assert office.edit_workbook(office.flow_list, lambda book: book.active.delete_rows(3, 7)) == office.flow_list
    app.refresh_list()
    assert app.window.tab_excel.get_data() == office.flow_clients[:1]

    before = small.read_bytes()
    copy = office.rewrite_sheet(small, lambda xml: xml.replace(">8<", ">9<"))
    assert copy == office.folder / "small_rewritten.xlsx"
    assert cells_of(copy) == {"Clients": [["Code"], [9]]}
    assert small.read_bytes() == before
    with zipfile.ZipFile(small) as old, zipfile.ZipFile(copy) as new:
        assert [part for part in old.namelist() if new.read(part) != old.read(part)] == ["xl/worksheets/sheet1.xml"]
    with pytest.raises(AssertionError, match="Nothing was changed in the sheet"):
        office.rewrite_sheet(small, lambda xml: xml.replace("not there", ""))


def test_made_up_office_writes_more_files(office):
    """8.5: another client folder, with subfolders; no file is empty, and no two are alike, even of the same name."""
    folder = office.write_files("more", ["201_a.pdf", "old/201_b.pdf"])
    assert folder == office.folder / "more"
    assert office.write_files("more", ["202_a.pdf"]) == folder
    assert set(fingerprint(folder)) == {"201_a.pdf", "old/201_b.pdf", "202_a.pdf"}
    assert len({path.read_bytes() for path in folder.rglob("*.pdf")} - {b""}) == 3
    namesake = office.write_files("another", ["201_GSTR3B.pdf"]) / "201_GSTR3B.pdf"
    assert namesake.read_bytes() != (office.flow_folder / "201_GSTR3B.pdf").read_bytes()
    assert list(office.write_files("empty", []).iterdir()) == []


def test_made_up_office_writes_nowhere_else(office, tmp_path):
    """8.5: a whole path, or one with `..`, may name somebody's real document: refused before anything is opened."""
    elsewhere = tmp_path / "elsewhere.xlsx"
    shutil.copyfile(office.flow_list, elsewhere)  # a good workbook: nothing is wrong with it but its place
    before = fingerprint(tmp_path)

    for name in (str(elsewhere), "../elsewhere.xlsx"):
        for write in (
            lambda: office.write_list(name, ["Code"], []),
            lambda: office.edit_workbook(name, lambda book: book.active.delete_rows(2)),
            lambda: office.rewrite_sheet(name, lambda xml: xml.replace("201", "202")),
            lambda: office.write_files(name, []),
            lambda: office.write_files(".", [name]),
            lambda: office.write_profile(name),
        ):
            with pytest.raises(AssertionError, match="This does not lie in the made-up office: "):
                write()
    assert fingerprint(tmp_path) == before


def test_made_up_office_keeps_what_is_there(tmp_path):
    """8.5: keep=True, for the practice window: what a person has changed stays, and what is missing comes back."""
    office = DummyOffice.build(tmp_path)
    office.write_list("clients_flow.xlsx", ["Mine"], [])
    office.other_profile.write_text("mine")
    (office.flow_folder / "201_GSTR3B.pdf").write_text("mine")
    for gone in (office.golden_list, office.golden_folder / "old" / "101_GSTR3B_2025.pdf", office.notice_file):
        gone.unlink()
    before = fingerprint(tmp_path)

    DummyOffice.build(tmp_path, keep=True)

    after = fingerprint(tmp_path)
    assert {name: after[name] for name in before} == before
    assert set(after) - set(before) == {
        "clients_golden.xlsx", "golden_files/old/101_GSTR3B_2025.pdf", "Office_Notice.pdf"
    }
    DummyOffice.build(tmp_path)
    assert cells_of(office.flow_list)["Clients"][0] == list(HEADINGS)


def what_a_profile_says(path):
    """What stands in a profile file, without the moment it was written; the letter as a reader sees it."""
    profile = json.loads(path.read_text(encoding="utf-8"))
    del profile["_profile_metadata"]["created_at"]
    profile["compose"]["body_template"] = plain_text(profile["compose"]["body_template"])
    return profile


@pytest.mark.parametrize("what", ["everything", "nothing"])
def test_made_up_profile_is_like_one_of_the_app(what, app, office):
    """8.5: the app's own Save Profile writes the same, key by key: a check with a made-up one is a check of the app."""
    saved = office.folder / "saved.json"
    if what == "everything":
        choices = {"cc": "Client Name", "identifier2": "Client Name", "identifier_logic": "AND"}
        app.load_list(office.other_list, choices)
        app.compose(office.other_subject, office.other_body, "records@example.com")
        app.set_attachments([office.other_notice, office.notice_file], office.other_folder, recursive=True)
        app.switch_files(everyone=False, client_files=True)
        app.connect_outlook()
        app.save_profile(saved)
        made_up = office.write_profile(
            "made_up.json",
            workbook=office.other_list,
            mapping=choices,
            subject=office.other_subject,
            body=office.other_body,
            universal_bcc="records@example.com",
            everyone=[office.other_notice, office.notice_file],
            client_folder=office.other_folder,
            recursive=True,
            enable_static=False,
            account=OFFICE_ADDRESS,
        )
        assert what_a_profile_says(made_up) == what_a_profile_says(saved)
        return

    app.save_profile(saved)
    made_up = office.write_profile("made_up")
    assert made_up == office.folder / "made_up.json"
    ours, that_of_the_app = what_a_profile_says(made_up), what_a_profile_says(saved)
    assert ours["excel"].pop("column_mapping") == constants.USUAL_COLUMNS  # as in load_list(); the app has no list yet
    assert set(that_of_the_app["excel"].pop("column_mapping")) == set(constants.USUAL_COLUMNS)
    assert ours == that_of_the_app
    app.compose("Something", "<p>Something</p>", "records@example.com")
    app.load_profile(made_up)
    now = app.set_up()
    assert (now["subject"], now["body_text"], now["universal_bcc"]) == ("", "", "")


# What `py -3.14 -B -m support.dummy_office <folder>` does when it is started in the folder `tests`
STARTED_IN_TESTS = (
    "import os, runpy, sys; os.chdir('tests'); sys.argv[1:] = {words}; "
    "runpy.run_module('support.dummy_office', run_name='__main__', alter_sys=True)"
)


def test_made_up_office_can_be_written_by_hand(tmp_path):
    """8.5: for the office-PC checks; it writes into the folder that is named and nowhere else."""
    copy, folder = SmallCopy.make(tmp_path, {}), tmp_path / "by hand"

    run = copy.run_program("-c", STARTED_IN_TESTS.format(words=[str(folder)]))
    without_a_folder = copy.run_program("-c", STARTED_IN_TESTS.format(words=[]))

    assert (run.exit_code, run.new_files) == (0, []), run.output
    assert f"The made-up office lies in {folder}" in run.output
    assert set(fingerprint(folder)) == set(fingerprint(DummyOffice.build(tmp_path / "again").folder))
    assert without_a_folder.exit_code == 2
    assert "Say into which folder: " in without_a_folder.output


# --- The driver: where every check begins ---
def test_fixtures_give_an_empty_office_window(app, office, outlook, dialogs, tmp_path):
    """8.7: nothing is loaded, typed, ticked, connected or saved; the driver holds the fixtures of the same names."""
    assert (app.office, app.outlook, app.dialogs) == (office, outlook, dialogs)
    assert app.send_tab is app.window.tab_send
    assert office.folder == (tmp_path / "office").resolve()
    assert app.set_up() == {
        "workbook": None,
        "rows": [],
        "columns": dict.fromkeys(("to", "cc", "bcc", "identifier", "identifier2")) | {"identifier_logic": "OR"},
        "subject": "",
        "body_text": "",
        "universal_bcc": "",
        "everyone": [],
        "client_folder": "",
        "subfolders": False,
        "everyone_on": True,
        "client_files_on": True,
        "ticked": [],
    }
    assert app.emails() == app.progress_lines() == dialogs.shown == outlook.items == outlook.connection_threads == []
    assert (app.worker, app.run_record(), app.checkpoint(), app.session()) == (None,) * 4
    assert not app.buttons()["start"]["enabled"]
    assert (app.has_closed, app.ended_at_once, app.close_wait_runs, app.files_taken_in()) == (False, False, False, [])


@pytest.mark.parametrize("which", ["other", "golden or", "golden and"])
def test_driver_reaches_every_campaign(which, app, office):
    """8.6, 9.2, 9.3: ready_to_send() for the other lists; and back at the flow list, nothing of them has stayed."""
    letter, bcc_at_each_take_over = app.window.tab_compose, []
    letter.template_changed.connect(lambda: bcc_at_each_take_over.append(letter.universal_bcc_input.text()))

    app.ready_to_send(which)
    now, is_and = app.set_up(), which == "golden and"
    if which == "other":
        assert now["rows"] == office.other_clients
        assert now["columns"] == constants.USUAL_COLUMNS
        assert (now["subject"], now["body_text"]) == (office.other_subject, plain_text(office.other_body))
        assert file_names_of_all(app) == {row: ["Audit_Checklist.pdf", f"{301 + row}_Audit.pdf"] for row in range(5)}
    else:
        assert now["rows"] == office.golden_clients
        assert now["columns"] == constants.USUAL_COLUMNS | {"cc": "CC", "bcc": "BCC"} | (
            {"identifier2": "Return Type", "identifier_logic": "AND"} if is_and else {}
        )
        assert (now["subject"], now["body_text"]) == (office.golden_subject, plain_text(office.golden_body))
        # Typed before the letter in the one, and after it was taken over in the other: G4 is about this order
        assert bcc_at_each_take_over[0] == ("" if is_and else "records@example.com")
        assert now["universal_bcc"] == "records@example.com"
        assert app.file_names(0)[0] == "Golden_Notice.pdf"
        assert ("101_GSTR3B_2025.pdf" in app.file_names(0)) is is_and  # it lies in a subfolder
    assert now["ticked"] == list(range(len(now["rows"])))
    assert app.buttons()["start"]["enabled"]
    assert app.window.tab_widget.currentWidget() is app.send_tab

    app.switch_files(everyone=False, client_files=False)
    app.ready_to_send()
    assert app.set_up() == {
        "workbook": office.flow_list.as_posix(),
        "rows": office.flow_clients,
        "columns": constants.USUAL_COLUMNS,
        "subject": office.flow_subject,
        "body_text": plain_text(office.flow_body),
        "universal_bcc": "",
        "everyone": [office.notice_file.as_posix()],
        "client_folder": office.flow_folder.as_posix(),
        "subfolders": False,
        "everyone_on": True,
        "client_files_on": True,
        "ticked": ALL_EIGHT,
    }


# --- The driver: where it has to fail its test ---
def search_for(app, text):
    """Types into the search box of the Recipients tab, and waits until the table shows only what it finds."""
    recipients = app.window.tab_recipients.recipient_list
    recipients.search_input.setText(text)
    wait_until(lambda: recipients.table.rowCount() < len(app.window.tab_excel.get_data()), "the search")


def load_a_damaged_list(app, office, dialogs, _monkeypatch):
    """The app says that it cannot, and keeps the list it has: a check that went on would be about the wrong list."""
    damaged = office.folder / "damaged.xlsx"
    damaged.write_text("this is no workbook")
    dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")
    app.load_list(damaged)


def wait_for_a_list_nobody_loads(app, office, _dialogs, monkeypatch):
    """After five seconds usually."""
    monkeypatch.setattr(constants, "WAIT_SECONDS", 0.2)
    app.wait_for_list(office.other_list)


def compose_beside_a_dead_timer(app, *_rest):
    """The window's own timer is joined to nothing: the letter stands in its box, and no email will have it."""
    app.window.tab_compose._change_timer.timeout.disconnect()
    app.compose(subject="Something")


def tick_a_row_the_search_hides(app, *_rest):
    """Only row 0 stands in the table."""
    app.tick([0])
    search_for(app, "asha")
    app.tick([0, 3])


def tick_all_beside_a_search(app, *_rest):
    """Select All ticks only what the search shows."""
    app.tick([])
    search_for(app, "asha")
    app.tick_all()


def ask_for_an_email_nobody_gets(app, *_rest):
    """Row 2 is not ticked."""
    app.tick([0, 1])
    app.open_send_tab()
    app.file_names(2)


def connect_to_an_outlook_that_refuses(app, *_rest):
    """Start Sending stays greyed out."""
    app.outlook.refuse_connection()
    app.connect_outlook()


def choose_a_mailbox_that_came_too_late(app, *_rest):
    """The app has read the mailboxes when it connected."""
    app.open_send_tab()
    app.connect_outlook()
    app.outlook.accounts.append(constants.SECOND_MAILBOX)
    app.choose_mailbox(SECOND_ADDRESS)


def read_a_damaged_progress_file(app, *_rest):
    """None would look like no file at all."""
    import config

    (config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE).write_text('{"status": "in_pro')
    app.checkpoint()


def choose_an_entry_that_is_greyed_out(app, *_rest):
    """Qt would do nothing, and say nothing."""
    entries = app.window.findChildren(QAction)
    next(entry for entry in entries if entry.text().endswith("Session") and "Save" in entry.text()).setEnabled(False)
    app.save_session()


def choose_an_entry_that_stands_in_no_menu(app, *_rest):
    """It was made, but nobody in the office could find it."""
    [entry] = [entry for entry in app.window.findChildren(QAction) if entry.text() == "&Save Session"]
    app.window.menuBar().actions()[0].menu().removeAction(entry)
    app.save_session()


def choose_an_entry_of_a_greyed_out_menu(app, *_rest):
    """The entry itself is not greyed out."""
    app.window.menuBar().actions()[0].setEnabled(False)
    app.save_session()


def load_the_same_list_damaged_meanwhile(app, office, dialogs, _monkeypatch):
    """Its old path still stands there, and its old clients."""
    office.flow_list.write_text("this is no workbook")
    dialogs.answer(constants.TITLE_ERROR_LOADING_FILE, "ok")
    app.load_list(office.flow_list)


def load_the_same_list_beside_a_hold(app, office, *_rest):
    """The same, while the new reading has not begun."""
    app.hold_next_load()
    app.load_list(office.flow_list)


def load_the_same_list_beside_another_load(app, office, *_rest):
    """The app drops this one without a word (G66)."""
    app.hold_next_load()
    app.refresh_list()
    app.load_list(office.flow_list)


def tick_in_a_table_of_the_list_before(app, office, _dialogs, monkeypatch):
    """The app holds the new clients; the person sees the old ones."""
    monkeypatch.setattr(app.window.tab_recipients.recipient_list, "_rebuild_table", lambda: None)
    app.load_list(office.other_list)
    app.tick([0])


def tick_a_greyed_out_box(app, *_rest):
    """Qt itself would tick it."""
    app.window.tab_recipients.recipient_list.table.item(0, 0).setFlags(Qt.ItemIsUserCheckable)
    app.tick([1])


def choose_a_mailbox_under_another_name(app, *_rest):
    """The person would choose the first one."""
    app.outlook.accounts.append(constants.SECOND_MAILBOX)
    app.open_send_tab()
    app.connect_outlook()
    app.send_tab.account_combo.setItemText(1, "office@example.com (Office)")
    app.choose_mailbox(SECOND_ADDRESS)


def preview_a_client_under_another_name(app, _office, _dialogs, monkeypatch):
    """Each entry names the first client."""
    monkeypatch.setattr(app.window.tab_preview, "_format_recipient", lambda *_: "1. asha@example.com")
    app.preview(1)


def write_a_letter_whose_code_is_shown(app, *_rest):
    """While the code of the letter is shown, its box only shows it."""
    app.window.tab_compose.body_editor.source_toggle_btn.click()
    app.compose(body_html="<p>Something</p>")


def grey_out(part, then):
    """A mistake of the kind: the app holds something back, and the check goes on as if it did not."""
    return lambda app, office, *_: (part(app.window).setEnabled(False), then(app, office))


def fire_a_timer_that_stands_still(app, *_rest):
    """As after a close."""
    app.window.auto_save_manager.stop()
    app.fire_auto_save()


# For each mistake: what a check does in a window that holds the flow list, and what the driver says to it
MISTAKES = {
    "a list that cannot be loaded": (load_a_damaged_list, "damaged.xlsx was not loaded; the window holds "),
    "a list nobody loads": (wait_for_a_list_nobody_loads, "seconds in vain for clients_other.xlsx; the window holds "),
    "a heading that is not there": (
        lambda app, office, *_: app.load_list(office.flow_list, {"cc": "Copy"}),
        "The column boxes show {'to': 'Email', 'cc': None, ",
    ),
    "a choice the app does not know": (
        lambda app, office, *_: app.load_list(office.flow_list, {"identifier_2": "Email"}),
        "No column choice of the app has this name: ['identifier_2']",
    ),
    "a heading in other capitals": (
        lambda app, *_: app.choose_columns(cc="EMAIL"),
        "`EMAIL` is not offered in the box CC, only [",
    ),
    "a sheet that is not there": (
        lambda app, *_: app.choose_sheet("March"),
        "`March` is not offered in the box Worksheet, only ['Clients']",
    ),
    "the sheet that is shown": (
        lambda app, *_: app.choose_sheet("Clients"),
        "The Worksheet box shows `Clients` already",
    ),
    "a start before the first row": (
        lambda app, *_: app.apply_start(0),
        "The boxes take only (1, 1) in the place of (0, 1)",
    ),
    "a letter nobody takes over": (compose_beside_a_dead_timer, "The window has not taken the letter over: "),
    "a folder that is not there": (
        lambda app, office, *_: app.set_attachments(client_folder=office.folder / "nowhere"),
        "The app has not taken this client folder: ",
    ),
    "a row the search hides": (tick_a_row_the_search_hides, "Nobody can click the box of row 3: it is not in the"),
    "Select All beside a search": (tick_all_beside_a_search, "Ticked are only [0] of 8 rows"),
    "a saved list that is not there": (
        lambda app, *_: app.load_saved_list("March"),
        "`March` is not offered in the box Saved Lists, only [",
    ),
    "Preview of an unticked client": (
        lambda app, *_: (app.tick([0, 1]), app.preview(2)),
        "Preview does not offer the client of row 2; ticked are [0, 1]",
    ),
    "the email of an unticked client": (
        ask_for_an_email_nobody_gets,
        "The Send tab holds no email for row 2, only for [0, 1]",
    ),
    "a campaign that is not there": (
        lambda app, *_: app.ready_to_send("golden"),
        "The made-up office has no campaign `golden`",
    ),
    "no attempt to connect": (lambda app, *_: app.wait_connection_end(), "This window has not tried to connect yet"),
    "a connection that is refused": (
        connect_to_an_outlook_that_refuses,
        "After the attempt to connect Start Sending is greyed out: `",
    ),
    "a connection that is not refused": (
        lambda app, *_: app.connect_outlook(succeeds=False),
        "After the attempt to connect Start Sending is switched on: `",
    ),
    "a mailbox that is not offered": (
        choose_a_mailbox_that_came_too_late,
        "The mailbox second@example.com is not offered in `Send from`, only [",
    ),
    "the end of no run": (lambda app, *_: app.wait_run_end(), "No run was started in this window"),
    "the pauses of no run": (lambda app, *_: app.pauses(), "No run was started in this window"),
    "the end of no test email": (
        lambda app, *_: app.wait_test_email_end(),
        "No test email was sent from this window",
    ),
    "a kind of work that is not noted": (
        lambda app, *_: app.threads("excel"),
        "`excel` is none of ['connection', 'email', 'folder', 'workbook']",
    ),
    "half the name of a menu entry": (
        lambda app, *_: app.choose_in_menu("Load Profile"),
        "Not exactly one entry of the menus ends in `Load Profile`: [",
    ),
    "a menu entry that is greyed out": (choose_an_entry_that_is_greyed_out, "Nobody could choose `Save Session` now"),
    "a menu entry in no menu": (
        choose_an_entry_that_stands_in_no_menu,
        "Not exactly one entry of the menus ends in `Save Session`: [",
    ),
    "an entry of a greyed-out menu": (
        choose_an_entry_of_a_greyed_out_menu,
        "Not exactly one entry of the menus ends in `Save Session`: [",
    ),
    "a timer that stands still": (fire_a_timer_that_stands_still, "The timer of the automatic save stands still"),
    "a damaged progress file": (read_a_damaged_progress_file, "send_checkpoint.json cannot be read ("),
    "a button that is greyed out": (
        lambda app, *_: app.rescan(),
        "Nobody could click `Rescan` now: it is greyed out",
    ),
    "the same list, damaged meanwhile": (
        load_the_same_list_damaged_meanwhile,
        "clients_flow.xlsx was not loaded; the window holds ",
    ),
    "the same list, held": (load_the_same_list_beside_a_hold, "clients_flow.xlsx was not loaded; the window holds "),
    "the same list beside another load": (
        load_the_same_list_beside_another_load,
        "clients_flow.xlsx was not loaded; the window holds ",
    ),
    "a table of the list before": (
        tick_in_a_table_of_the_list_before,
        "Line 1 of the Recipients table shows {'Email': 'asha@example.com', 'Client Code': '201', ",
    ),
    "a mailbox under another name": (
        choose_a_mailbox_under_another_name,
        "The entry of `Send from` that stands for second@example.com reads `office@example.com (Office)`",
    ),
    "a client in Preview under another name": (
        preview_a_client_under_another_name,
        "The entry of Preview that stands for row 1 (bharat@example.com) reads `1. asha@example.com`",
    ),
    "a letter that takes no text": (write_a_letter_whose_code_is_shown, "`Email Body` now: it takes no text"),
    "a greyed-out box in the table": (tick_a_greyed_out_box, "Nobody can click the box of row 0: it is greyed out"),
    "a greyed-out table": (
        grey_out(lambda window: window.tab_recipients, lambda app, _: app.tick([0])),
        "`a box in the Recipients table` now: it is greyed out",
    ),
    "a greyed-out Select All": (
        grey_out(lambda window: window.tab_recipients, lambda app, _: app.tick_all()),
        "`Select All` now: it is greyed out",
    ),
    "a greyed-out list": (
        grey_out(lambda window: window.tab_excel, lambda app, office: app.load_list(office.other_list)),
        "Nobody could load a list now: the Excel tab is greyed out",
    ),
    "a greyed-out start": (
        grey_out(lambda window: window.tab_excel.start_row_spin, lambda app, _: app.apply_start(1)),
        "`Data starts at, Row` now: it is greyed out",
    ),
    "a greyed-out subject": (
        grey_out(lambda window: window.tab_compose, lambda app, _: app.compose(subject="Something")),
        "`Subject Line` now: it is greyed out",
    ),
    "a greyed-out letter": (
        grey_out(lambda window: window.tab_compose, lambda app, _: app.compose(body_html="<p>Something</p>")),
        "`Email Body` now: it is greyed out",
    ),
    "a greyed-out Universal BCC": (
        grey_out(lambda window: window.tab_compose, lambda app, _: app.compose(universal_bcc="records@example.com")),
        "`Universal BCC` now: it is greyed out",
    ),
    "files for everyone while they are switched off": (
        lambda app, office, *_: (app.switch_files(everyone=False), app.set_attachments([office.notice_file])),
        "`Add Files...` now: it is greyed out",
    ),
    "a client folder while client files are switched off": (
        lambda app, office, *_: (app.switch_files(client_files=False), app.set_attachments((), office.flow_folder)),
        "`Browse... on the Attachments tab` now: it is greyed out",
    ),
    "a greyed-out Test Matching": (
        grey_out(lambda window: window.tab_attachments.test_input, lambda app, _: app.test_matching("201")),
        "`Test Matching` now: it is greyed out",
    ),
    "a greyed-out Send tab": (
        lambda app, *_: (app.window.tab_widget.setTabEnabled(5, False), app.open_send_tab()),
        "Nobody could go to the Send tab now: it is greyed out or not shown",
    ),
    "a hidden Preview tab": (
        lambda app, *_: (app.window.tab_widget.setTabVisible(4, False), app.preview(0)),
        "Nobody could go to the Preview tab now: it is greyed out or not shown",
    ),
    "a file the Excel tab does not take": (
        lambda app, office, *_: app.load_list(office.notice_file),
        "Nobody could drop Office_Notice.pdf now: the Excel tab does not take it",
    ),
    "a clock of closing that stands still": (
        lambda app, *_: app.fire_close_wait(),
        "The window does not wait for the email in hand: no clock of closing runs",
    ),
    "a kind of worker that is not there": (
        lambda app, *_: app.hold_after_result("excel"),
        "`excel` is none of ['connection', 'folder', 'run', 'test email', 'workbook']",
    ),
}


@pytest.mark.parametrize("mistake", MISTAKES)
def test_driver_fails_a_check_that_makes_a_mistake(mistake, app, office, dialogs, monkeypatch):
    """8.6: at once, with an AssertionError that says what is wrong; it never goes on as if nothing had happened."""
    make_it, words = MISTAKES[mistake]
    app.load_list(office.flow_list)
    with pytest.raises(AssertionError, match=re.escape(words)):
        make_it(app, office, dialogs, monkeypatch)


@pytest.mark.parametrize("what", ["it still goes", "another box", "no box", "it came before"])
def test_wait_for_a_run_says_what_came_instead(what, app, outlook, dialogs, monkeypatch):
    """8.6: wait_run_end() names the hold at which the run stands, or the boxes that came in the place of its own."""
    app.ready_to_send()
    in_vain = f"`{constants.TITLE_COMPLETE}` should have come at the end of the run; what came was "
    if what == "it still goes":
        hold = outlook.hold_send(2)
        app.click_start()
        hold.wait_until_reached()
        monkeypatch.setattr(constants, "WAIT_SECONDS", 0.3)
        words = "Waited 0.3 seconds in vain for the end of the run, which stands at hold_send(2)"
    elif what == "another box":
        outlook.refuse("bharat@example.com")
        dialogs.answer(constants.TITLE_COMPLETE_WITH_ERRORS, "ok")
        app.click_start()
        words = f"{in_vain}`{constants.TITLE_COMPLETE_WITH_ERRORS}` ("
    elif what == "no box":
        park = app.park_at_pause(2)
        app.click_start()
        park.wait_until_reached()
        app.click_cancel()
        park.release()
        words = f"{in_vain}no box at all"
    else:
        app.click_start()
        wait_until(lambda: not app.worker.isRunning(), "the end of the run")
        let_the_window_work()
        words = f"{in_vain}no box at all. It had come already, before anybody waited for it"

    with pytest.raises(AssertionError, match=re.escape(words)):
        app.wait_run_end()

    # Otherwise the fence would fail this test for the answer nobody used, and for the box nobody answered
    assert dialogs.take_unused_answers() == [constants.TITLE_COMPLETE]
    assert len(dialogs.take_unanswered()) == (1 if what == "it came before" else 0)


@pytest.mark.parametrize("asked_by", ["its own window", "another window"])
def test_progress_file_is_not_read_while_it_is_written(asked_by, app, office, outlook, dialogs, monkeypatch):
    """8.6: read then, the file could make a save fail; so the test is told, whichever window's driver it asks."""
    app.ready_to_send()
    reader = app if asked_by == "its own window" else AppHarness.start(office, outlook, dialogs, monkeypatch)
    genuine_connect, may_go_on = outlook.connect, threading.Event()

    def slow_connect(how):
        assert may_go_on.wait(constants.HOLD_SECONDS)  # so the run is surely still going, at no hold of the helpers
        return genuine_connect(how)

    monkeypatch.setattr(outlook, "connect", slow_connect)
    app.click_start()
    for read in (reader.checkpoint, reader.run_record):
        with pytest.raises(AssertionError, match="A run is going and stands at no hold: the progress file cannot be"):
            read()

    may_go_on.set()
    app.wait_run_end()
    assert reader.run_record()["sent"] == ALL_EIGHT


def test_run_whose_end_nobody_has_seen_fails_its_test(app, dialogs):
    """8.6, P36: its thread has ended, but the window has not worked since: its box would still have come."""
    app.ready_to_send()
    app.click_start()
    assert app.worker.wait(1000 * constants.WAIT_SECONDS)  # Qt's own wait, during which the window stands still
    with pytest.raises(AssertionError, match="Nobody has waited for the end of a run"):
        app.finish()
    let_the_window_work()
    assert dialogs.titles() == [constants.TITLE_CONFIRM_SEND]


def test_refused_save_of_the_progress_is_printed(app, monkeypatch, capsys):
    """8.6, Section 15: now and then Windows refuses a save, and a check that is red for that must say so."""
    def refuse(_old, _new):
        raise PermissionError(5, "Access is denied", "C:/made-up/ग्राहक")

    def begin_a_record():  # by the app's own class, without a run: from 1.3 on a failed save stops it
        with contextlib.suppress(Exception):
            app.send_tab.checkpoint_manager.start_session([0, 1])

    app.fail_progress_saves(True, times=1)
    begin_a_record()
    with monkeypatch.context() as patch:
        patch.setattr(os, "replace", refuse)
        begin_a_record()
    assert len([line for line in app.app_log() if constants.LOG_OF_A_FAILED_SAVE in line]) == 2
    capsys.readouterr()

    assert app.run_record() is None

    printed = capsys.readouterr().out.splitlines()
    assert len(printed) == 1
    assert printed[0].startswith("Windows has refused a save of the progress file: ")
    assert "Access is denied: 'C:/made-up/\\u0917" in printed[0]


@pytest.mark.parametrize("what", ["the window stays open", "the question comes", "the question does not come"])
def test_restart_says_when_it_goes_another_way(what, app, office, dialogs, monkeypatch):
    """8.6: a window that does not close, or a question that comes unasked or not at all, fails the test there."""
    if what == "the window stays open":
        monkeypatch.setattr(type(app.window), "closeEvent", lambda _window, event: event.ignore())
        assert app.close_normally() is False
        assert app.window.auto_save_manager._timer.isActive()  # so the window goes on working
        with pytest.raises(AssertionError, match="The window has stayed open, so nothing can start again"):
            app.restart(None)
    elif what == "the question comes":
        app.load_list(office.flow_list)  # so that there is something to restore
        with pytest.raises(AssertionError, match=re.escape("The question `Restore Previous Session?` has come")):
            app.restart(None)
        assert [box.title for box in dialogs.take_unanswered()] == ["Restore Previous Session?"]
    else:
        with pytest.raises(AssertionError, match=re.escape("The question `Restore Previous Session?` has not come")):
            app.kill_and_restart("yes")  # nothing was ever saved
        assert dialogs.take_unused_answers() == ["Restore Previous Session?"]


# What a test does next that has forgotten the `app = ` in front of a restart: each step that clicks nothing by itself,
# and one click for all the others
STEPS_IN_THE_OLD_WINDOW = {
    "another list": lambda app, office: app.load_list(office.other_list),
    "another letter": lambda app, _office: app.compose(subject="Something"),
    "another notice": lambda app, office: app.set_attachments([office.other_notice]),
    "a tick": lambda app, _office: app.tick([0]),
    "Select All": lambda app, _office: app.tick_all(),
    "the Send tab": lambda app, _office: app.open_send_tab(),
    "the connection": lambda app, _office: app.connect_outlook(),
    "a click": lambda app, _office: app.rescan(),
    "Preview": lambda app, _office: app.preview(0),
    "the menu": lambda app, _office: app.save_session(),
    "a close": lambda app, _office: app.close_normally(),
    "the end of a close": lambda app, _office: app.wait_until_closed(),
    "the clock of closing": lambda app, _office: app.fire_close_wait(),
    "a restart": lambda app, _office: app.restart("yes"),
    "a death": lambda app, _office: app.kill_and_restart(None),
}


def test_nobody_can_go_on_in_a_window_that_has_ended(app, office):
    """8.6: the old window still holds everything: a check that went on there would be green beside any fault."""
    app.ready_to_send()
    before = app.set_up()
    app.restart("yes")

    went_through = []
    for step, take_it in STEPS_IN_THE_OLD_WINDOW.items():
        try:
            take_it(app, office)
        except AssertionError as refusal:
            if str(refusal).startswith("The window of this driver has ended"):
                continue
        went_through.append(step)

    assert went_through == []
    assert app.set_up() == before  # it can still be read


@pytest.mark.parametrize("closed_by", ["the driver", "the test itself"])
def test_restart_after_a_close_only_starts_the_app_again(closed_by, app, office):
    """8.6: so a check can change something while the app is closed; closed twice, the app would save over it."""
    import config

    app.load_list(office.flow_list)
    app.compose(subject="Typed before the close")
    assert app.close_normally() if closed_by == "the driver" else app.window.close()
    session = app.session() | {"subject_template": "Changed while the app was closed"}
    (config.SESSIONS_DIR / config.SESSION_FILE).write_text(json.dumps(session), encoding="utf-8")

    app = app.restart("yes")

    assert app.set_up()["subject"] == "Changed while the app was closed"
    assert app.ticked() == ALL_EIGHT


@pytest.mark.parametrize("slow", ["workbook", "folder", "connection"])
def test_restart_comes_back_when_everything_is_in_place(slow, app, office, outlook, monkeypatch):
    """8.6: whichever takes longest; the slow one here can end only while the driver waits and lets the window work."""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler

    app.ready_to_send()
    bell = Doorbell()
    genuine_load, genuine_scan = ExcelHandler.load_file, attachment_matcher.scan_directory
    genuine_connect = outlook.connect

    def slow_load(reader, *arguments):
        bell.ring_and_wait()
        return genuine_load(reader, *arguments)

    def slow_scan(*arguments):
        bell.ring_and_wait()
        yield from genuine_scan(*arguments)

    def slow_connect(how):
        if threading.current_thread() is not threading.main_thread():
            bell.ring_and_wait()
        return genuine_connect(how)

    if slow == "workbook":
        monkeypatch.setattr(ExcelHandler, "load_file", slow_load)
    elif slow == "folder":
        monkeypatch.setattr(attachment_matcher, "scan_directory", slow_scan)
    else:
        monkeypatch.setattr(outlook, "connect", slow_connect)

    app = app.restart("yes")

    assert bell.is_over
    assert app.window.tab_excel.get_data() == office.flow_clients
    assert app.window.tab_attachments.scan_status_label.text().startswith("Found 8 files (")
    assert app.online_text() == "✓ Online"
    assert app.ticked() == ALL_EIGHT


# --- The driver: what it reads ---
def test_every_text_is_what_a_person_sees(qapp):
    """8.6: preview() reads its tab as a person does: no hidden part, no code, of a drop-down box only the choice."""
    part, group, hidden_group = QWidget(), QGroupBox("Files"), QGroupBox("Hidden group")
    QVBoxLayout(group).addWidget(QLabel("in the group"))
    QVBoxLayout(hidden_group).addWidget(QLabel("in the hidden group"))
    choices, lines, letter = QComboBox(), QListWidget(), QTextBrowser()
    choices.addItems(["chosen", "behind it"])
    lines.addItems(["one.pdf", "two.pdf"])
    letter.setHtml("<p>Dear Asha,</p><p>Bye</p>")
    empty, hidden = QLineEdit(), QLabel("BCC: hidden")
    empty.setPlaceholderText("a hint")
    layout = QVBoxLayout(part)
    for widget in (QLabel("CC: nobody"), QLabel("<b>To:</b> Bharat &amp; Sons"), hidden, QPushButton("Send"),
                   QCheckBox("Tick"), choices, lines, letter, QLineEdit("typed"), empty, group, hidden_group):
        layout.addWidget(widget)
    hidden.hide()
    hidden_group.hide()

    assert sorted(_texts_a_person_sees(part)) == sorted([
        "CC: nobody", "To: Bharat & Sons", "Send", "Tick", "chosen", "one.pdf", "two.pdf", "Dear Asha,\nBye", "typed",
        "a hint", "Files", "in the group",
    ])


def test_preview_shows_what_holds_now(app):
    """8.6: one client as the Preview tab shows it; asked once more, the tab is opened afresh."""
    app.ready_to_send()
    seen = app.preview(1)
    assert (seen["to"], seen["subject"]) == ("bharat@example.com", "GST return for Bharat Steels")
    assert seen["body_text"] == "Dear Bharat Steels,\nYour return is attached. Client code: 202."
    assert [line.split()[1] for line in seen["files"]] == ["Office_Notice.pdf", "202_GSTR3B.pdf"]
    assert {seen["to"], seen["subject"], seen["body_text"], *seen["files"]} <= set(seen["every_text"])

    app.compose(subject="Another letter for {Client Name}")
    assert app.preview(1)["subject"] == "Another letter for Bharat Steels"


# For each change a person can make: how, and which keys of set_up() then hold something else
CHANGES = {
    "another list": (lambda app, office: app.load_list(office.other_list), {"workbook", "rows", "ticked"}),
    "a column": (lambda app, _office: app.choose_columns(cc="Client Name"), {"columns"}),
    "the subject": (lambda app, _office: app.compose(subject="Something"), {"subject"}),
    "the letter": (lambda app, _office: app.compose(body_html="<p>Something</p>"), {"body_text"}),
    "the Universal BCC": (lambda app, _office: app.compose(universal_bcc="records@example.com"), {"universal_bcc"}),
    "the files for everyone": (lambda app, office: app.set_attachments([office.other_notice]), {"everyone"}),
    "the client folder": (lambda app, office: app.browse_folder(office.other_folder), {"client_folder"}),
    "the subfolders": (lambda app, _office: app.window.tab_attachments.recursive_check.click(), {"subfolders"}),
    "no files for everyone": (lambda app, _office: app.switch_files(everyone=False), {"everyone_on"}),
    "no client files": (lambda app, _office: app.switch_files(client_files=False), {"client_files_on"}),
    "the ticks": (lambda app, _office: app.tick([1, 2, 3]), {"ticked"}),
    "a client, by the app itself": (lambda app, _: app.window.tab_excel.get_data()[0].update(Email=""), {"rows"}),
}


@pytest.mark.parametrize("change", CHANGES)
def test_set_up_shows_every_change(change, app, office):
    """8.6: many checks compare set_up() before and after: whatever a person changes must stand in it, and only that."""
    make_it, keys = CHANGES[change]
    app.ready_to_send()
    before = app.set_up()

    make_it(app, office)

    after = app.set_up()
    assert len(before) == 12
    assert set(after) == set(before)
    assert {key for key in before if after[key] != before[key]} == keys


def shown_in(table, columns):
    """What stands in these columns of a table, line by line."""
    return [[table.item(line, column).text() for column in columns] for line in range(table.rowCount())]


def test_second_list_stands_on_every_tab(app, office):
    """
    8.6: most names read what the app holds, so a tab that went on showing the first campaign would be seen by nobody
    (tried). Here a second one is set up, and every tab is read as a person reads it.
    """
    app.outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send()
    app.preview(0)
    app.ready_to_send("other")
    clients = [[str(cell) for cell in client] for client in OTHER_TABLE[1:]]

    excel, files, preview = app.window.tab_excel, app.window.tab_attachments, app.window.tab_preview
    assert excel.file_label.text() == "clients_other.xlsx"
    assert excel.row_count_label.text() == "5 rows"
    assert shown_in(excel.preview_table, range(3)) == clients
    # The address comes first there, then Identifier 1
    in_the_table = shown_in(app.window.tab_recipients.recipient_list.table, range(1, 4))
    assert in_the_table == [[address, code, name] for code, name, address in clients]
    lines = files.static_file_list.list_widget
    assert [lines.item(line).text().split()[0] for line in range(lines.count())] == ["Audit_Checklist.pdf"]
    assert files.folder_input.text() == office.other_folder.as_posix()
    mailboxes = app.send_tab.account_combo
    assert [mailboxes.itemText(place) for place in range(2)] == [
        "office@example.com (Office)", "second@example.com (Second)"
    ]
    app.preview(4)
    offered = [preview.recipient_combo.itemText(place) for place in range(preview.recipient_combo.count())]
    assert offered == [f"{row + 1}. {address}" for row, address in enumerate(OTHER_ADDRESSES)]


def test_button_in_a_hidden_part_is_not_shown(app):
    """8.6: buttons() says what a person sees: a button whose whole part is hidden is not shown."""
    assert app.buttons()["test"]["shown"]
    app.send_tab.test_btn.parentWidget().hide()
    assert not app.buttons()["test"]["shown"]


def test_refresh_beside_the_mailbox_is_one_of_the_buttons(app):
    """Q29: during a run only Cancel can be clicked; for that the driver names every button of the tab, this one too."""
    assert app.buttons()["refresh"] == {"shown": True, "enabled": True, "text": "Refresh"}
    app.send_tab.refresh_accounts_btn.setEnabled(False)
    assert app.buttons()["refresh"] == {"shown": True, "enabled": False, "text": "Refresh"}


def test_ticks_in_the_app_and_on_screen(app, office):
    """8.6: a search hides rows that stay ticked: ticked() names them all, ticked(on_screen=True) only those seen."""
    app.load_list(office.flow_list)
    app.tick([0, 3])
    search_for(app, "asha")
    assert (app.ticked(), app.ticked(on_screen=True)) == ([0, 3], [0])
    app.tick([3])
    assert (app.ticked(), app.ticked(on_screen=True)) == ([3], [])


def test_progress_history_keeps_what_was_wiped(app):
    """8.6: the progress list can be wiped, here by its own button Clear; progress_history() still has every line."""
    app.ready_to_send()
    before = app.progress_lines()
    assert before == app.progress_history() == ["✓ Outlook connected"]
    app.send_tab.progress_log.clear_btn.click()
    assert app.progress_lines() == []

    app.run_with_failures([1])

    of_the_run = app.progress_lines()
    assert "✗ Failed: bharat@example.com - Error: made-up refusal" in of_the_run
    assert app.progress_history() == before + of_the_run


def test_two_runs_of_one_window_are_told_apart(app, outlook):
    """8.6: .worker, pauses() and wait_run_end() mean the newest run, or the one that is handed to them."""
    app.ready_to_send()
    app.click_start()
    app.wait_run_end()
    first = app.worker
    park = app.park_at_pause(5)
    app.click_start()
    park.wait_until_reached()

    second = app.worker
    assert second is not first
    assert app.pauses(first) == [1] * 7
    assert app.pauses() == app.pauses(second) == [1] * 5
    assert app.wait_run_end(box=None, worker=first) is None  # at once, although the second still stands at its pause
    assert second.isRunning()

    later_in_the_same_run = app.park_at_pause(7)
    park.release()
    later_in_the_same_run.wait_until_reached()
    assert len(outlook.sent_to()) == 15
    later_in_the_same_run.release()
    app.wait_run_end()
    assert len(outlook.sent_to()) == 16


def test_threads_tell_who_did_the_work(app, office, outlook):
    """8.6, C11: in the window a worker does it; what the test does with its own hands is written down as the test's."""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler

    here = threading.get_ident()
    app.ready_to_send()
    before_the_run = len(app.threads("connection"))
    app.click_start()
    app.wait_run_end()
    assert [len(app.threads(work)) for work in ("workbook", "folder", "email")] == [1, 1, 8]
    assert app.threads("connection")[before_the_run:] == app.threads("email")
    assert here not in app.threads("workbook") + app.threads("folder") + app.threads("email")

    ExcelHandler().load_file(str(office.flow_list))
    ExcelHandler().load_file_with_offset(str(office.flow_list), "Clients", 1, 1)
    list(attachment_matcher.scan_directory(str(office.flow_folder), False))
    connected_sender(outlook).send_email(an_email())
    assert app.threads("workbook")[1:] == [here, here]
    assert app.threads("folder")[1:] == [here]
    assert app.threads("connection")[-1] == here
    assert app.threads("email")[8:] == [here]


@pytest.mark.parametrize("box", ["to", "cc", "bcc", "identifier", "identifier2", "identifier_logic"])
def test_every_column_box_reaches_the_emails(box, app, office):
    """
    8.6: load_list() sets the columns by the function that also restores them, and that one tells the emails by itself:
    a box that is joined to nothing would be seen by nobody (tried). So here only this one is chosen, as by hand.
    """
    headings = ["Client Code", "Other Code", "Email", "Other Email"]
    small = office.write_list("small.xlsx", headings, [[201, 301, "asha@example.com", "partner@example.com"]])
    folder = office.write_files("small", ["201_a.pdf", "301_b.pdf", "201_301_c.pdf"])
    app.load_list(small, {"identifier2": "Other Code"} if box == "identifier_logic" else None)
    app.set_attachments(client_folder=folder)
    expected = {"to": ["asha@example.com"], "cc": [], "bcc": [], "files": ["201_301_c.pdf", "201_a.pdf"]}

    if box in ("to", "cc", "bcc"):
        app.choose_columns(**{box: "Other Email"})
        expected[box] = ["partner@example.com"]
    elif box == "identifier_logic":
        app.choose_columns(identifier_logic="AND")
        expected["files"] = ["201_301_c.pdf"]
    else:
        app.choose_columns(**{box: "Other Code"})
        expected["files"] = ["201_301_c.pdf", "301_b.pdf"] if box == "identifier" else [
            "201_301_c.pdf", "201_a.pdf", "301_b.pdf"
        ]

    app.open_send_tab()
    [email] = app.emails()
    assert {"to": email.to, "cc": email.cc, "bcc": email.bcc, "files": sorted(app.file_names(0))} == expected


def test_driver_chooses_an_entry_as_a_person_does(app, outlook):
    """8.6: Qt tells the change, and then that a person has made it; a version may listen to the second alone."""
    outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send()
    heard = []
    for name, box in {
        "mailbox": app.send_tab.account_combo,
        "column": app.window.tab_excel.cc_combo,
        "client": app.window.tab_preview.recipient_combo,
    }.items():
        box.currentIndexChanged.connect(lambda place, name=name: heard.append((name, "changed", place)))
        box.activated.connect(lambda place, name=name: heard.append((name, "chosen", place)))
        box.textActivated.connect(lambda entry, name=name: heard.append((name, "chosen", entry)))

    app.choose_mailbox(SECOND_ADDRESS)
    app.choose_columns(cc="Client Name")
    app.preview(2)

    assert heard == [
        ("mailbox", "changed", 1), ("mailbox", "chosen", 1), ("mailbox", "chosen", "second@example.com (Second)"),
        ("column", "changed", 2), ("column", "chosen", 2), ("column", "chosen", "Client Name"),
        ("client", "changed", 2), ("client", "chosen", 2), ("client", "chosen", "3. chandra@example.com"),
    ]


def test_choice_that_the_app_takes_back_is_told_as_qt_tells_it(qapp):
    """
    Q34: after a No the Worksheet box names the old sheet again. Qt looks only then what stands there, and says that
    this one was chosen: so it is with a key pressed in the box, and so it must be with the driver.
    """
    box, heard = QComboBox(), []
    box.addItems(["Clients", "Second"])

    def put_it_back(_place):
        box.blockSignals(True)
        box.setCurrentIndex(0)
        box.blockSignals(False)

    box.currentIndexChanged.connect(put_it_back)
    box.activated.connect(lambda place: heard.append(place))
    box.textActivated.connect(lambda entry: heard.append(entry))

    QTest.keyClick(box, Qt.Key_Down)
    AppHarness._choose(box, 1)

    assert heard == [0, "Clients"] * 2


def test_other_tabs_do_what_their_names_say(app, office, dialogs):
    """8.6: a walk through the names of the first four tabs and the menu that the checks above have not used."""
    def second_sheet_of_three(book):
        sheet = book.copy_worksheet(book.active)
        sheet.title = "Second"
        sheet.delete_rows(5, 5)

    workbook = office.write_list("two_sheets.xlsx", HEADINGS, FLOW_TABLE[1:])
    app.browse_list(office.edit_workbook(workbook, second_sheet_of_three))
    app.tick([0, 1, 2])  # those of both sheets: Change 2 is to name the ticked clients who are gone
    app.choose_sheet("Second")
    assert app.window.tab_excel.get_data() == office.flow_clients[:3]
    app.choose_sheet("Clients")
    assert app.window.tab_excel.get_data() == office.flow_clients
    app.choose_columns(identifier2="Client Name", identifier_logic="AND")
    assert (app.columns()["identifier2"], app.columns()["identifier_logic"]) == ("Client Name", "AND")
    app.choose_columns(identifier2=None, identifier_logic="OR")
    assert app.columns() == constants.USUAL_COLUMNS
    assert app.validate_emails(constants.TITLE_VALIDATION_COMPLETE).text == "All 8 email addresses are valid!"

    app.browse_folder(office.flow_folder)
    office.write_files("flow_files", ["201_more.pdf"])
    title, lines = app.test_matching("201")
    assert (title, [line.split()[0] for line in lines]) == ("Matched Files for: 201", ["201_GSTR3B.pdf"])
    app.rescan()
    assert [line.split()[0] for line in app.test_matching("201")[1]] == ["201_GSTR3B.pdf", "201_more.pdf"]
    report = office.folder / "report.xlsx"
    assert app.match_report(report).title == "Report Generated"
    assert report.exists()

    app.tick([0, 2])
    app.save_ticked_as("March")
    app.tick_all()
    app.load_saved_list("March")
    assert app.ticked() == [0, 2]

    assert app.session() is None
    app.fire_auto_save()
    assert app.session()["excel_file_path"] == workbook.as_posix()
    assert " - DEBUG - Session saved to " in app.app_log()[-1]
    before = app.set_up()
    app.new_session("no")
    assert app.set_up() == before
    app.new_session()
    assert app.set_up()["workbook"] is None
    assert app.bottom_line() == "New session started"
    assert app.session() is None


# --- The driver: readings, saves and the end ---
def test_driver_waits_for_a_reading_that_another_one_starts(app, office, monkeypatch):
    """8.6: here the end of one reading starts a Rescan; browse_list() comes back only when that has ended too."""
    from core import attachment_matcher

    app.set_attachments(client_folder=office.flow_folder)
    bell, genuine_scan, files = Doorbell(), attachment_matcher.scan_directory, app.window.tab_attachments

    def slow_scan(*arguments):
        bell.ring_and_wait()
        yield from genuine_scan(*arguments)

    monkeypatch.setattr(attachment_matcher, "scan_directory", slow_scan)
    app.window.tab_excel.data_loaded.connect(lambda *_: files.scan_btn.click())

    app.browse_list(office.flow_list)

    assert bell.is_over
    assert not files._scan_worker.isRunning()
    assert files.scan_status_label.text().startswith("Found 8 files (")


def test_readings_that_come_to_no_end_fail_their_test(app, office):
    """8.6: here the end of every reading starts the next one; the driver gives up after ten, and says so."""
    app.set_attachments(client_folder=office.flow_folder)
    files, readings_left = app.window.tab_attachments, iter(range(50 * constants.READINGS_IN_A_ROW))

    def read_once_more():
        files._scan_worker.wait(1000 * constants.WAIT_SECONDS)  # the app drops a request while the thread still ends
        if next(readings_left, None) is not None:  # so that this check comes to an end whatever the driver does
            files.scan_btn.click()

    files.attachments_changed.connect(read_once_more)
    with pytest.raises(AssertionError, match="The readings come to no end: 10 times in a row"):
        app.rescan()

    assert list(readings_left) != []  # and now nothing more is begun
    app.wait_for_reads()


def test_every_way_to_read_a_workbook_waits(app, office):
    """8.6: Apply reads by another function of the app than Browse…; two holds stop the two next readings, in order."""
    # The headings stand there twice, and only a client of both readings is ticked: no change of the app names anybody
    app.load_list(office.write_list("twice.xlsx", HEADINGS, FLOW_TABLE))
    app.tick([1])
    first, second = app.hold_next_load(), app.hold_next_load()
    app.apply_start(2)
    assert (first.reached, second.reached) == (True, False)
    assert len(app.window.tab_excel.get_data()) == 9
    first.release()
    app.wait_for_reads()
    assert app.window.tab_excel.get_data() == office.flow_clients
    app.browse_list(office.other_list)
    assert second.reached
    assert app.window.tab_excel.get_data() == office.flow_clients


def test_reading_of_a_small_folder_waits_at_its_end(app):
    """8.6: hold_next_scan(20) in a folder of eight files: all eight are taken in, and the reading has not ended."""
    app.ready_to_send()
    folder_line = app.window.tab_attachments.scan_status_label
    hold, later = app.hold_next_scan(after_files=20), app.hold_next_scan()
    app.rescan()
    assert (hold.reached, later.reached) == (True, False)
    assert app.files_taken_in() == sorted(FLOW_FILES)
    assert folder_line.text() == "Scanning..."

    hold.release()
    app.wait_for_reads()
    assert folder_line.text().startswith("Found 8 files (")
    app.rescan()
    assert later.reached


def test_held_folder_hands_out_its_files_by_name(app, office):
    """8.6: by the name alone, wherever the file lies, capitals ignored: so it is the same order on every PC."""
    folder = office.write_files("mixed", ["201_B.pdf", "201_a.pdf", "zz/201_0.pdf", "zz/201_c.pdf"])
    app.window.tab_attachments.recursive_check.click()
    hold = app.hold_next_scan(after_files=3)
    app.browse_folder(folder)
    assert hold.reached
    assert app.files_taken_in() == ["201_0.pdf", "201_a.pdf", "201_B.pdf"]


@pytest.mark.parametrize("why", ["no workbook is named", "answered with No"])
def test_profile_holds_no_later_reading(why, app, office):
    """8.6: load_profile() holds the workbook back; when none is read, that hold is taken off and stops nothing."""
    app.load_list(office.flow_list)
    if why == "no workbook is named":
        app.load_profile(office.write_profile("letter.json", subject="Something"))
        assert app.set_up()["subject"] == "Something"
    else:
        app.load_profile(office.other_profile, answer="no")
        assert app.set_up()["subject"] == ""

    hold = app.hold_next_load()
    app.browse_list(office.other_list)
    assert hold.reached
    assert app.window.tab_excel.get_data() == office.flow_clients


def test_files_for_everyone_are_touched_only_when_they_differ(app, office):
    """8.6: the app would send a signal that no click sends."""
    signals = []
    app.window.tab_attachments.attachments_changed.connect(lambda: signals.append("changed"))
    app.set_attachments()
    assert signals == []
    app.set_attachments([office.notice_file])
    so_far = len(signals)
    assert so_far > 0
    app.set_attachments([office.notice_file])
    assert len(signals) == so_far
    app.set_attachments()
    assert app.set_up()["everyone"] == []


def test_failing_saves_hold_for_every_window(app, office, outlook, dialogs, monkeypatch):
    """8.6: whichever window's driver fail_progress_saves() is asked through. No run, as in the row above."""
    import config
    from utils import file_utils

    progress = config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE
    beside = AppHarness.start(office, outlook, dialogs, monkeypatch)
    beside.fail_progress_saves(True)
    with pytest.raises(PermissionError):
        file_utils.write_json_atomic(progress, {})
    app.fail_progress_saves(False)
    file_utils.write_json_atomic(progress, {})
    app.fail_progress_saves(True)
    with pytest.raises(PermissionError):
        file_utils.write_json_atomic(progress, {})


def test_switch_for_failing_saves_works_without_a_driver(data_folder):
    """8.6, 10.11: the practice window puts the switch in place, and the app's own function back, by itself."""
    import config
    from utils import file_utils

    genuine = file_utils.write_json_atomic
    config.ensure_directories()
    progress = config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE
    switch = ProgressSaveSwitch.install()
    try:
        assert not switch.fails
        file_utils.write_json_atomic(progress, {"turn": 1})
        switch.turn(True)
        assert switch.fails
        with pytest.raises(PermissionError):
            file_utils.write_json_atomic(progress, {"turn": 2})
        file_utils.write_json_atomic(data_folder / "another.json", {"turn": 2})
        switch.turn(True, times=1)
        with pytest.raises(PermissionError):
            file_utils.write_json_atomic(progress, {"turn": 3})
        assert not switch.fails
        assert progress.read_text() == '{"turn": 1}'
        switch.turn(True)
    finally:
        switch.put_back()
        switch.put_back()  # twice does no harm
    assert file_utils.write_json_atomic is genuine


def test_finish_may_come_early_and_twice(app, office, outlook, dialogs, monkeypatch):
    """8.6: through the driver of an earlier window too; and a window that is started after it works like any other."""
    app.ready_to_send()
    again = app.restart("yes")
    again.open_send_tab()
    park = again.park_at_pause(2)
    again.click_start()
    park.wait_until_reached()
    letter = again.window.tab_compose
    letter.set_subject_template("Typed a moment ago")
    assert letter._change_timer.isActive()

    app.finish()
    again.finish()

    assert not again.worker.isRunning()
    assert not letter._change_timer.isActive()
    assert again.window.isHidden()
    of_its_own = FakeOutlook([constants.SECOND_MAILBOX])
    beside = AppHarness.start(office, of_its_own, dialogs, monkeypatch, show=True)
    assert beside.window.isVisible()
    beside.ready_to_send("other")
    beside.click_start()
    beside.wait_run_end()
    assert beside.pauses() == [1] * 4
    assert outlook.sent_to() == FLOW_ADDRESSES[:2]
    assert of_its_own.sent_to() == OTHER_ADDRESSES


def test_shortened_wait_does_not_count_for_the_end_of_a_window(app, office, monkeypatch):
    """8.6: whoever shortens WAIT_SECONDS, to see a wait in vain, is not red because a worker needs a moment longer."""
    from core import attachment_matcher

    may_go_on = threading.Event()
    scan = slow_to_come(attachment_matcher.scan_directory, may_go_on)
    monkeypatch.setattr(attachment_matcher, "scan_directory", scan)
    app.set_attachments(client_folder=office.flow_folder, wait=False)
    reading = app.window.tab_attachments._scan_worker
    monkeypatch.setattr(constants, "WAIT_SECONDS", 0.1)

    may_go_on.set()  # half a second later it goes on
    assert app.close_normally()

    assert not reading.isRunning()


class LateSaver(QThread):
    """What a later version may bring: a worker of a new kind, which saves a file when its work is done."""

    def __init__(self, path):
        super().__init__()
        self.path = path

    def run(self):
        from utils import file_utils

        time.sleep(0.3)
        file_utils.write_json_atomic(self.path, {"written by": "a window that has died"})


def test_worker_of_a_new_kind_ends_with_its_window(app, data_folder):
    """8.6, P46: whatever the window, or one of its tabs, calls it: it saves nothing beside the next window."""
    of_the_window = app.window._worker_of_a_later_version = LateSaver(data_folder / "of the window.json")
    of_a_tab = app.window.tab_recipients._another_worker = LateSaver(data_folder / "of a tab.json")
    of_the_window.start()
    of_a_tab.start()

    app.kill_and_restart(None)

    assert (of_the_window.isRunning(), of_a_tab.isRunning()) == (False, False)
    assert [path.name for path in data_folder.glob("of *.json")] == []


# =============================================================================
# SUB-PHASE 1.1: WHAT ITS CHECKS LEAN ON (its plan, Section 10.1)
# These prove the helpers, before the app has what they are for. Where a later habit of the app matters, the check gives
# it to the window itself: so each is green beside version 1.8.0 and beside 1.9.0 alike
# =============================================================================
@pytest.mark.parametrize("button", ["resume", "retry"])
def test_resume_and_retry_answer_their_question(button, app, dialogs):
    """C4: each click announces its question, and with answer=None nothing. Here the button is joined to it by hand."""
    app.open_send_tab()
    title = {"resume": "Confirm Resume", "retry": "Confirm Retry"}[button]
    widget, replies = getattr(app.send_tab, f"{button}_btn"), []
    click = app.click_resume if button == "resume" else app.click_retry
    widget.clicked.disconnect()
    widget.clicked.connect(lambda: replies.append(QMessageBox.question(None, title, "Made up?")))
    widget.setEnabled(True)
    widget.show()

    click()
    click("no")
    assert replies == [QMessageBox.Yes, QMessageBox.No]

    widget.clicked.disconnect()
    click(answer=None)
    assert dialogs.unused_answers() == []


def a_second_sheet(book):
    """The flow list gets a second sheet with its first three clients."""
    sheet = book.create_sheet("Second")
    for row in FLOW_TABLE[:4]:
        sheet.append(row)


# Every step of the driver that opens another list, or may do so
STEPS_TO_ANOTHER_LIST = {
    "a dropped file": lambda app, office, answer: app.load_list(office.other_list, answer=answer),
    "Browse": lambda app, office, answer: app.browse_list(office.other_list, answer=answer),
    "Worksheet": lambda app, _office, answer: app.choose_sheet("Second", answer=answer),
    "Apply": lambda app, _office, answer: app.apply_start(2, answer=answer),
    "Refresh": lambda app, _office, answer: app.refresh_list(answer=answer),
    "another campaign": lambda app, _office, answer: app.ready_to_send("other", answer=answer),
}


@pytest.mark.parametrize("step", STEPS_TO_ANOTHER_LIST)
def test_steps_to_another_list_answer_for_failed_clients(step, app, office, dialogs):
    """Q34: each announces the answer to message 14 when it is given one. Nobody has failed here, so nobody asks."""
    office.edit_workbook(office.flow_list, a_second_sheet)
    for answer, announced in ((None, []), ("yes", ["Failed Emails Left"])):
        app.load_list(office.flow_list)
        STEPS_TO_ANOTHER_LIST[step](app, office, answer)
        assert dialogs.take_unused_answers() == announced


def test_standard_starts_know_the_boxes_of_preview_mode(app, monkeypatch):
    """C16: a Preview run ends in boxes of its own, and the two starts that wait for the end of theirs say so."""
    waited_for = []
    app.ready_to_send()
    monkeypatch.setattr(app, "click_start", lambda: None)  # no run: in version 1.8.0 these boxes do not exist
    monkeypatch.setattr(app, "wait_run_end", waited_for.append)
    for preview_mode in (False, True):
        app.set_preview_mode(preview_mode)
        app.run_stopped_by_three_failures()
        app.run_with_failures()
    assert waited_for == [
        "Sending Stopped", "Complete with Errors", "Preview Stopped", "Preview Finished with Errors"
    ]


def ask_for_a_name():
    """The app's own box for a name."""
    from ui.components.dialogs import InputDialog

    return InputDialog.get_text(None, "The box", "Name:")


# How each kind of box is opened, the answer announced for it, and what its caller then gets
BOXES = {
    "message": (lambda: QMessageBox.question(None, "The box", "Made up?"), "yes", QMessageBox.Yes),
    "about": (lambda: QMessageBox.about(None, "The box", "Made up"), "ok", None),
    "input": (ask_for_a_name, "March", ("March", True)),
    "colour": (lambda: QColorDialog.getColor(title="The box").name(), "#ff0000", "#ff0000"),
}


@pytest.mark.parametrize("kind", BOXES)
def test_something_happens_while_a_box_stands_open(kind, qapp, dialogs):
    """10.1: it is done before the caller gets its answer; a box that comes meanwhile gets the answer of its own."""
    open_it, answer, given = BOXES[kind]
    seen = []

    def another_box_comes():
        seen.append(QMessageBox.question(None, "Meanwhile", "Made up?"))

    dialogs.answer("The box", answer, meanwhile=another_box_comes)
    dialogs.answer("Meanwhile", "no")
    seen.append(open_it())

    assert seen == [QMessageBox.No, given]
    # An input box alone is noted when it is closed: only then does the guard know what became of it
    assert dialogs.titles() == (["Meanwhile", "The box"] if kind == "input" else ["The box", "Meanwhile"])


def test_error_while_a_box_stands_open_is_no_error_of_the_app(qapp, dialogs, monkeypatch):
    """10.1, F8: the app might swallow it. It goes to the hook the fence holds, and the box still gets its answer."""
    told = []
    monkeypatch.setattr(sys, "excepthook", lambda _kind, error, _trace: told.append(str(error)))
    dialogs.answer("The box", "yes", meanwhile=lambda: pytest.fail("made-up failure"))

    try:
        assert QMessageBox.question(None, "The box", "Made up?") == QMessageBox.Yes
    except pytest.fail.Exception:
        told.append("it has reached the app")
    assert told == ["made-up failure"]


@pytest.mark.parametrize("when", ["it stands here already", "it comes later"])
def test_hold_lets_its_worker_go_soon(when, qapp):
    """P61: by itself, while the test stands still; but not before the worker has come, and not at once."""
    hold = Hold("a made-up hold")
    moments = []
    worker = threading.Thread(target=lambda: (moments.append(time.monotonic()), hold.stop_here()))
    if when == "it comes later":
        hold.release_soon()
        time.sleep(1.5 * constants.RELEASED_SOON_SECONDS)
        assert hold.is_set
    worker.start()
    if when == "it stands here already":
        hold.wait_until_reached()
        moments[0] = time.monotonic()
        hold.release_soon()

    worker.join(constants.WAIT_SECONDS)

    assert not worker.is_alive()
    assert time.monotonic() - moments[0] >= 0.9 * constants.RELEASED_SOON_SECONDS  # two clocks, so not to the last bit


# For each kind of worker: the step that starts one, the worker, what the window shows once it has taken the result in,
# and the box that comes with it
TELLS_ITS_RESULT = {
    "run": (
        lambda app, _: app.click_start(), lambda app: app.worker, lambda app: app.status_text(),
        "Complete: 8 sent, 0 failed", constants.TITLE_COMPLETE,
    ),
    "test email": (
        lambda app, _: app.click_test_email(), lambda app: app.send_tab._test_worker,
        lambda app: app.progress_lines()[-1], "✓ Test email sent to office@example.com", constants.TITLE_TEST_SENT,
    ),
    "connection": (
        lambda app, _: app.send_tab.start_outlook_init(), lambda app: app.send_tab._init_worker,
        lambda app: app.online_text(), "✓ Online", None,
    ),
    "workbook": (
        lambda app, office: app.browse_list(office.other_list, wait=False),
        lambda app: app.window.tab_excel._load_worker,
        lambda app: app.window.tab_excel.row_count_label.text(), "5 rows", None,
    ),
    "folder": (
        lambda app, office: app.browse_folder(office.other_folder, wait=False),
        lambda app: app.window.tab_attachments._scan_worker,
        lambda app: app.window.tab_attachments.scan_status_label.text().partition(" (")[0], "Found 5 files", None,
    ),
}


@pytest.mark.parametrize("work", TELLS_ITS_RESULT)
def test_worker_is_held_when_it_has_told_its_result(work, app, office, dialogs):
    """P61: its thread goes on while its result lies in the window's queue. The next one of its kind is not held."""
    start, worker_of, seen, result, box = TELLS_ITS_RESULT[work]
    if work != "connection":
        app.ready_to_send()
    if box is not None:
        dialogs.answer(box, "ok", times=2)
    hold = app.hold_after_result(work)
    start(app, office)
    first, ends_at = worker_of(app), time.monotonic() + constants.WAIT_SECONDS
    while not hold.reached and time.monotonic() < ends_at:
        time.sleep(0.01)  # the window does not work meanwhile
    assert first.isRunning()
    assert seen(app) != result

    hold.release_soon()  # a window that waits for the thread as soon as it takes the result in would stand still here
    let_the_window_work()
    assert seen(app) == result
    wait_until(lambda: not first.isRunning(), "the end of the thread that was held")
    if work == "connection":
        return  # a window that is connected does not connect once more
    start(app, office)
    assert worker_of(app) is not first
    wait_until(lambda: not worker_of(app).isRunning(), "the end of the next one, which nobody holds")
    let_the_window_work()


def test_two_workers_are_held_each_at_its_own_hold(app):
    """P61: asked for twice, the two next runs are held, one after the other, and not one of them twice."""
    app.ready_to_send()
    holds = [app.hold_after_result("run") for _ in range(2)]
    for hold in holds:
        hold.release_soon()
    for reached in ([True, False], [True, True]):
        app.click_start()
        app.wait_run_end()
        assert [hold.reached for hold in holds] == reached


@pytest.mark.parametrize("then", ["it goes on", "its window dies"])
def test_save_of_the_progress_waits_at_its_hold(then, app, outlook, data_folder):
    """P51: Outlook has answered, and the app is still noting it down. A dead window's save is not made at all."""
    from utils import file_utils

    app.ready_to_send()
    app.save_session()
    in_hand = outlook.hold_send(3)
    app.click_start()
    in_hand.wait_until_reached()
    save = app.hold_next_save()
    file_utils.save_preference("last_dir/excel", "C:/made-up")
    assert not save.reached  # that was another file
    in_hand.release()
    save.wait_until_reached()
    assert outlook.sent_to() == FLOW_ADDRESSES[:3]
    assert app.run_record()["sent"] == [0, 1]

    if then == "it goes on":
        save.release()
        app.wait_run_end()
        assert app.run_record()["sent"] == ALL_EIGHT
    else:
        saved_before = saved_files(data_folder)
        app.kill_and_restart("no")
        assert saved_files(data_folder) == saved_before


def close_by_itself_later(app, monkeypatch):
    """
    Gives this window the habit of 1.1 (its plan, 8.8): a Yes during a run only cancels the run, and the window closes
    by itself when that has ended, and its thread as well.
    """
    tab = app.send_tab

    def close_event(window, event):
        event.setAccepted(not tab.is_sending())
        if event.isAccepted():
            return
        answer = QMessageBox.question(window, "Sending in Progress", "Made up?", QMessageBox.Yes | QMessageBox.No)
        if answer == QMessageBox.Yes:
            run = app.worker
            tab.cancel_btn.click()
            tab.send_completed.connect(lambda _results: (run.wait(), window.close()))

    monkeypatch.setattr(type(app.window), "closeEvent", close_event)


@pytest.mark.parametrize("at", ["an email in hand", "a pause", "its last email"])
def test_close_waits_for_a_window_that_closes_by_itself(at, app, outlook, dialogs, monkeypatch):
    """C30: after a Yes the driver lets the run go on, as an Outlook that answers would, and waits for the window."""
    handed = {"an email in hand": 3, "a pause": 2, "its last email": 8}[at]
    close_by_itself_later(app, monkeypatch)
    app.ready_to_send()
    hold = app.park_at_pause(handed) if at == "a pause" else outlook.hold_send(handed)
    app.click_start()
    hold.wait_until_reached()
    if at == "its last email":  # Cancel comes too late for it: the run reaches its end, and says so
        dialogs.answer(constants.TITLE_COMPLETE, "ok")

    assert app.close_normally()

    assert app.has_closed
    assert not app.worker.isRunning()
    assert outlook.sent_to() == FLOW_ADDRESSES[:handed]
    assert app.run_record()["sent"] == ALL_EIGHT[:handed]


def test_close_with_no_lets_nobody_go(app, outlook):
    """C30: after a No the run stands where it stood, and the window is as open as before."""
    app.ready_to_send()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()

    assert app.close_normally("no") is False

    assert (hold.is_set, app.worker.isRunning(), app.has_closed) == (True, True, False)
    hold.release()
    app.wait_run_end()
    assert outlook.sent_to() == FLOW_ADDRESSES


@pytest.mark.parametrize("app_waits", [True, False], ids=["the app waits", "the app does not wait"])
def test_close_shows_whose_thread_was_left(app_waits, app, outlook, dialogs, monkeypatch):
    """P61: whoever is at work when the close is accepted is named. That the window is hidden says nothing."""
    app.ready_to_send()
    app.hold_after_result("run").release_soon()  # so that the thread does not end by luck before anybody looks
    in_hand = outlook.hold_send(3)
    app.click_start()
    in_hand.wait_until_reached()
    assert app.window.isHidden()
    assert not app.has_closed

    if app_waits:
        close_by_itself_later(app, monkeypatch)
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    else:
        monkeypatch.setattr(type(app.window), "closeEvent", lambda _window, event: event.accept())
    assert app.window.close() is app.has_closed is not app_waits
    in_hand.release()

    assert app.wait_until_closed() == ([] if app_waits else ["SendWorker"])
    assert app.has_closed
    with pytest.raises(AssertionError, match="The window of this driver has ended"):
        app.open_send_tab()


def test_window_that_never_closes_says_who_is_left(app, outlook, dialogs, monkeypatch):
    """C30: wait_until_closed() lets nobody go; in vain it names the worker, and the hold at which he stands."""
    close_by_itself_later(app, monkeypatch)
    app.ready_to_send()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes")
    assert not app.window.close()
    monkeypatch.setattr(constants, "WAIT_SECONDS", 0.2)

    words = "the window to close by itself; still at work: SendWorker, which stands at hold_send(3)"
    with pytest.raises(AssertionError, match=re.escape(f"Waited 0.2 seconds in vain for {words}")):
        app.wait_until_closed()
    assert hold.is_set


@pytest.mark.parametrize("held_as", ["a child of the window", "an attribute of the window"])
def test_clock_of_closing_fires_when_it_is_told_to(held_as, app, monkeypatch):
    """P51: its 30 seconds are over at once, by its own signal; a clock for one time then stands still, as with Qt."""
    import config

    monkeypatch.setattr(config, "CLOSE_WAIT_SECONDS", 30, raising=False)
    clock, heard = QTimer(app.window if held_as == "a child of the window" else None), []
    app.window._clock_made_up_here = clock if held_as == "an attribute of the window" else None
    clock.setInterval(30_000)
    clock.timeout.connect(lambda: heard.append(clock.isActive()))
    app.window.tab_compose.set_subject_template("Typed a moment ago")
    assert app.window.tab_compose._change_timer.isActive()
    assert not app.close_wait_runs  # another clock of the window runs, and is not taken for it

    clock.start()
    assert app.close_wait_runs
    app.fire_close_wait()
    clock.setSingleShot(True)
    app.fire_close_wait()
    assert heard == [True, False]
    assert not app.close_wait_runs

    clock.start()
    app.finish()
    assert not clock.isActive()  # or it would ring in the middle of a later check


def test_program_that_ends_at_once_ends_its_window_alone(app, outlook):
    """P51: the window's `_end_program()` would end the run of the tests. Here it is noted, and the window is dead."""
    app.ready_to_send()
    app.save_session()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    assert not app.ended_at_once

    app.window._end_program()

    assert app.ended_at_once
    assert not app.has_closed
    hold.release()  # Outlook answers after all: it has taken this email, and nobody is left who could note it
    wait_until(lambda: not app.worker.isRunning(), "the end of the thread")
    assert outlook.sent_to() == FLOW_ADDRESSES[:3]
    app = app.kill_and_restart("yes")
    assert not app.ended_at_once
    assert app.run_record()["sent"] == [0, 1]
