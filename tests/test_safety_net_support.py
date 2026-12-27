"""
FILE: tests/test_safety_net_support.py

PURPOSE: Proves the helpers on which every later check stands: the pretend Outlook, the holds, the made-up office and
         the driver of the window (plan of 0.1, Sections 8.4 to 8.7 and 10.3).

CONTAINS:
- the tables of the made-up office, typed a second time from Section 9 of the plan
- the checks of Section 10.3, in its order
- checks the plan does not name, for the names of Section 8 that no row of 10.3 uses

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

CHANGE LOG:
| Date       | Change  | Why                                   |
|------------|---------|---------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part B (the helpers)   |
"""

# Group 1: Python standard library
import base64
import contextlib
import json
import os
import re
import threading
import time
import zipfile
from datetime import datetime
from pathlib import Path

# Group 2: Third-party libraries
import openpyxl
import pytest
from PyQt5.QtCore import QObject, pyqtSignal
from PyQt5.QtWidgets import (
    QAction,
    QCheckBox,
    QComboBox,
    QGroupBox,
    QLabel,
    QLineEdit,
    QListWidget,
    QPushButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness, ProgressSaveSwitch, _texts_a_person_sees
from support.dummy_office import DummyOffice
from support.fake_outlook import NEVER_ASSIGNED, FakeOutlook, WrongOutlookCall, plain_text
from support.fence import fingerprint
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
}


@pytest.mark.parametrize("call", CALLS_THE_APP_NEVER_MAKES)
def test_pretend_outlook_accepts_only_the_calls_of_today(call, qapp, outlook, tmp_path):
    """P33: a wrong call raises, so that it cannot pass for a right one."""
    import win32com.client

    application = win32com.client.Dispatch("Outlook.Application")
    make_the_call, error = CALLS_THE_APP_NEVER_MAKES[call]

    with pytest.raises(error):
        make_the_call(application, tmp_path)

    assert outlook.sent_to() == outlook.displayed_to() == []
    assert [item.account for item in outlook.items if item.account is not None] == []
    assert [file["content_id"] for item in outlook.items for file in item.attachments if file["content_id"]] == []
    if call in ("item kind", "another thread"):
        assert outlook.items == []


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
    assert app.status_text() == "Sending to bharat@example.com (2/8)…"

    hold.release()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS if what == "refused" else constants.TITLE_COMPLETE)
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


CLOSED_DURING_A_RUN = pins_today(gap="G10", closes_in="1.1", note="question 4")


@pytest.mark.parametrize(
    "how, at",
    [
        pytest.param("kill", "parked", id="kill parked"),
        pytest.param("kill", "in hand", id="kill with an email in hand"),
        pytest.param("restart", "parked", id="restart parked", marks=CLOSED_DURING_A_RUN),
        pytest.param("restart", "in hand", id="restart with an email in hand", marks=CLOSED_DURING_A_RUN),
    ],
)
def test_restart_and_kill_differ(how, at, app, outlook, dialogs, data_folder):
    """
    8.6: a kill leaves the saved files as they were and asks nothing; a normal close saves the session. An email in
    hand goes out in both, once, and nothing after it. (The two restarts pin today's behaviour — G10; change only
    through the Brief: the window can be closed during a run.)
    """
    app.window.show()  # as after a restart: otherwise it would be hidden anyway
    app.ready_to_send()
    app.save_session()
    hold = app.park_at_pause(2) if at == "parked" else outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    app.compose(subject="Another subject")
    old_run, boxes_before, saved_before = app.worker, dialogs.titles(), saved_files(data_folder)
    assert set(saved_before) == {"sessions/current_session.json", "checkpoints/send_checkpoint.json"}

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
    record = again.run_record()
    assert (record["open"], record["sent"], record["failed"]) == (True, [0, 1], [])
    assert outlook.sent_to() == FLOW_ADDRESSES[: 2 if at == "parked" else 3]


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
    """8.6: finish() ends two windows, one with a parked run and one that is still reading a workbook."""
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
    app.finish()

    assert not run.isRunning()
    assert not reading.isRunning()
    for driver in (app, beside):
        assert not driver.window.auto_save_manager._timer.isActive()
        assert driver.window.isHidden()
    assert outlook.sent_to() == FLOW_ADDRESSES[:2]


KEPT_BY_THE_FIRST_TURN = []


def places_of_the_app():
    """What stands at the four places where the driver puts something of its own; is the first a static method?"""
    from core import attachment_matcher
    from core.excel_handler import ExcelHandler
    from core.outlook_sender import OutlookSender
    from utils import file_utils

    pause = vars(OutlookSender)["_interruptible_sleep"]
    return isinstance(pause, staticmethod), {
        "the pause": OutlookSender._interruptible_sleep,
        "the save of the progress": file_utils.write_json_atomic,
        "the reading of a workbook": ExcelHandler.load_file,
        "the reading of a workbook from a later row": ExcelHandler.load_file_with_offset,
        "the reading of a folder": attachment_matcher.scan_directory,
    }


def those_of_the_app(places):
    """The names of the places at which a function stands that is written in the app itself."""
    from support import app_harness

    return {name for name, function in places.items() if function.__code__.co_filename != app_harness.__file__}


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
    app.open_send_tab()
    assert folder_line.text() == "Scanning..."
    own_files = {row: [f"{201 + row}_GSTR3B.pdf"] if row < after_files else [] for row in ALL_EIGHT}
    assert file_names_of_all(app) == {row: ["Office_Notice.pdf", *own_files[row]] for row in ALL_EIGHT}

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
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    connection, dead_run = outlook.hold_connection(), app.worker
    park.release()
    connection.wait_until_reached()

    app.kill_and_restart(None)

    assert not dead_run.isRunning()
    assert len(outlook.items) == 2
    assert outlook.sent_to() == FLOW_ADDRESSES[:2]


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
    """8.5: another client folder, with subfolders; no file is empty, and no two are alike."""
    folder = office.write_files("more", ["201_a.pdf", "old/201_b.pdf"])
    assert folder == office.folder / "more"
    assert office.write_files("more", ["202_a.pdf"]) == folder
    assert set(fingerprint(folder)) == {"201_a.pdf", "old/201_b.pdf", "202_a.pdf"}
    assert len({path.read_bytes() for path in folder.rglob("*.pdf")} - {b""}) == 3
    assert list(office.write_files("empty", []).iterdir()) == []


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
    "a timer that stands still": (fire_a_timer_that_stands_still, "The timer of the automatic save stands still"),
    "a damaged progress file": (read_a_damaged_progress_file, "send_checkpoint.json cannot be read ("),
    "a button that is greyed out": (
        lambda app, *_: app.rescan(),
        "Nobody could click `Rescan` now: it is greyed out",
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
    app.run_cancelled_after(2)
    first = app.worker
    park = app.park_at_pause(5)
    app.click_start()
    park.wait_until_reached()

    second = app.worker
    assert second is not first
    assert app.pauses(first) == [1, 1]
    assert app.pauses() == app.pauses(second) == [1] * 5
    assert app.wait_run_end(box=None, worker=first) is None  # at once, although the second still stands at its pause
    assert second.isRunning()

    later_in_the_same_run = app.park_at_pause(7)
    park.release()
    later_in_the_same_run.wait_until_reached()
    assert len(outlook.sent_to()) == 9
    later_in_the_same_run.release()
    app.wait_run_end()
    assert len(outlook.sent_to()) == 10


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


def test_other_tabs_do_what_their_names_say(app, office, dialogs):
    """8.6: a walk through the names of the first four tabs and the menu that the checks above have not used."""
    def second_sheet_of_three(book):
        sheet = book.copy_worksheet(book.active)
        sheet.title = "Second"
        sheet.delete_rows(5, 5)

    workbook = office.write_list("two_sheets.xlsx", HEADINGS, FLOW_TABLE[1:])
    app.browse_list(office.edit_workbook(workbook, second_sheet_of_three))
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


def test_every_way_to_read_a_workbook_waits(app, office):
    """8.6: Apply reads by another function of the app than Browse…; two holds stop the two next readings, in order."""
    app.load_list(office.flow_list)
    first, second = app.hold_next_load(), app.hold_next_load()
    app.apply_start(2)
    assert (first.reached, second.reached) == (True, False)
    assert app.window.tab_excel.get_data() == office.flow_clients
    first.release()
    app.wait_for_reads()
    assert app.window.tab_excel.get_columns() == ["201", "Asha Traders", "asha@example.com"]
    app.browse_list(office.other_list)
    assert second.reached
    assert len(app.window.tab_excel.get_data()) == 7


def test_reading_of_a_small_folder_waits_at_its_end(app):
    """8.6: hold_next_scan(20) in a folder of eight files: all eight are taken in, and the reading has not ended."""
    app.ready_to_send()
    folder_line = app.window.tab_attachments.scan_status_label
    hold, later = app.hold_next_scan(after_files=20), app.hold_next_scan()
    app.rescan()
    assert (hold.reached, later.reached) == (True, False)
    app.open_send_tab()
    assert file_names_of_all(app) == {row: ["Office_Notice.pdf", f"{201 + row}_GSTR3B.pdf"] for row in ALL_EIGHT}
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
    taken_in = [name for _, name, _ in app.window.tab_attachments.attachment_matcher.file_index]
    assert taken_in == ["201_0.pdf", "201_a.pdf", "201_B.pdf"]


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
