"""
FILE: tests/test_safety_net_send_flow.py

PURPOSE: Writes down how the Send tab of version 1.8.0 works: what a run hands to Outlook, what each button does and
         when it can be clicked, and what the tab says (T6; plan of 0.1, Section 10.4).

CONTAINS:
- what the checks compare with: the eight clients, the Send tab when it is ready, small readers
- the checks of Section 10.4, in its order:
    a full run and the three standard starts; the buttons at every moment; a run continued after a restart
    the Pre-Send Summary; the mailbox; blank addresses; nobody ticked; Preview mode; the delay
    Cancel and an email in hand; what a person changes while a run is going or stands still
    the connection to Outlook, and what the app says about Outlook's errors
    the test email; Refresh beside "Send from"; closing during a run; the log
- eleven checks the plan does not name, two of them for faults that nobody had written down

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `programs`, `new_outlook_calls`
- tests/support/    → the driver of the window, the pretend Outlook, the titles of the boxes
- the app itself    → each module is loaded inside a test, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0. "Handed" is handed to Outlook.
- A check with the marker pins_today writes down a known fault exactly as it is. The repair that its marker names
  replaces the check, on purpose; every other check here must stay green.
- After Resume Previous and Retry Failed no check compares the whole list of boxes: 1.1 makes both ask first.
- Only the full run and the three standard starts look into the progress file. Every other check reads run_record().

CHANGE LOG:
| Date       | Change  | Why                                                                                |
|------------|---------|------------------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part B: a later change of the Send tab must show up as a difference |
|            |         | with a name                                                                        |
| 28-12-2026 | Changed | What the checkers of these rows found (points 174, 197, 198, 204, 205 and 207)     |
| 28-12-2026 | Changed | What Codex found (step .7): five checks look closer whether, and how often, each   |
|            |         | email was really sent                                                              |
"""

# Group 1: Python standard library
import importlib.util
import re
import subprocess
import sys
import time
from datetime import datetime
from types import SimpleNamespace

# Group 2: Third-party libraries
import pytest

# Group 3: This project's modules
from support import constants
from support.fake_outlook import plain_text

pins_today = pytest.mark.pins_today

# =============================================================================
# WHAT THE CHECKS COMPARE WITH
# =============================================================================
# The flow list of the made-up office (plan of 0.1, 9.1): address, name and code of each client, in its order
CLIENTS = [
    ("asha@example.com", "Asha Traders", 201),
    ("bharat@example.com", "Bharat Steels", 202),
    ("chandra@example.com", "Chandra Motors", 203),
    ("deepak@example.com", "Deepak Textiles", 204),
    ("eshan@example.com", "Eshan Foods", 205),
    ("farida@example.com", "Farida Exports", 206),
    ("gopal@example.com", "Gopal Agencies", 207),
    ("harsha@example.com", "Harsha Pharma", 208),
]
ADDRESSES = [address for address, _, _ in CLIENTS]
ALL_EIGHT = list(range(8))

OFFICE_ADDRESS = "office@example.com"
SECOND_ADDRESS = "second@example.com"
TWO_MAILBOXES = (constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX)

ONLINE = "✓ Online"
CONNECTING = "⏳ Connecting to Outlook…"
NOT_AVAILABLE = "⚠ Outlook not available — click Refresh to retry"
OFFLINE = "Outlook is in offline mode"
CONNECTED_LINE = "✓ Outlook connected"
STARTING_LINE = "ℹ Starting: Sending emails"
CANCELLING_LINE = "⚠ Cancelling — finishing the email currently being sent…"
STOP_TEXT = (
    "Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue."
)
SEND_QUESTION = ("question", constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?")
ALL_SENT_BOX = ("information", constants.TITLE_COMPLETE, "Successfully sent 8 emails!")

FILE_WINDOWS = ("open file", "open files", "folder", "save file")  # noted by the guard, but nobody counts them as boxes
IN_TIME = "a time of this run"  # stands in the place of every time of the progress file that has proved right


def boxes(dialogs, already=0):
    """Every box since `already` of them had come, as its kind, title and text."""
    return [(box.kind, box.title, box.text) for box in dialogs.shown[already:] if box.kind not in FILE_WINDOWS]


def sent_lines(rows):
    """The lines of the progress list for clients whose email has gone."""
    return [f"✓ Sent to: {ADDRESSES[row]}" for row in rows]


LINES_OF_A_FULL_RUN = [STARTING_LINE, *sent_lines(ALL_EIGHT), "✓ Completed: Email sending (8 successful)"]


def failed_line(row):
    """The line of the progress list for a client whose email the pretend Outlook has refused."""
    return f"✗ Failed: {ADDRESSES[row]} - Error: made-up refusal"


def what_a_person_sees(app):
    """
    The buttons and boxes of the Send tab, each as its caption or content; `greyed out: ` stands in front when nobody
    can click it, and one that is not shown is only `hidden`: what else it may be, nobody sees.
    """
    seen = {}
    for name, control in app.buttons().items():
        text = control["text"] if control["enabled"] else f"greyed out: {control['text']}"
        seen[name] = text if control["shown"] else "hidden"
    return seen


# With Outlook connected, eight emails ready and nothing going on; the other moments say what differs from it
READY = {
    "start": "▶ Start Sending",
    "cancel": "greyed out: ⬛ Cancel",
    "resume": "hidden",
    "retry": "hidden",
    "test": "📧 Send Test Email First",
    "mailbox": "office@example.com (Office)",
    "delay": "1 seconds",
    "preview": "unticked",
}


def progress_file(app, began):
    """
    The progress file, key by key, with IN_TIME in the place of its times. That is looked at here: each lies between the
    moment before the click and now, in the order in which the app writes them.
    """
    saved = app.checkpoint()
    session_began = datetime.strptime(saved["session_id"], "%Y%m%d_%H%M%S")  # it knows whole seconds only
    of_the_others = [name for name in ("started_at", "last_updated", "completed_at") if name in saved]
    moments = [datetime.fromisoformat(saved[name]) for name in of_the_others]
    # ASSUMPTION(28-12-2026): nobody sets the PC's clock back while a check that comes here is running
    in_their_order = [began.replace(microsecond=0), session_began, *moments, datetime.now()]
    assert in_their_order == sorted(in_their_order)
    assert began <= moments[0]
    return saved | dict.fromkeys(["session_id", *of_the_others], IN_TIME)


def as_handed(item):
    """An email as Outlook was handed it: to whom, subject, letter, its files; how often it was sent, and only shown."""
    files = [file["name"] for file in item.attachments]
    return item.to, item.subject, item.body_text, files, item.send_count, item.display_count


def flow_email(row):
    """What the client of this row must be handed by the flow campaign, once (plan of 0.1, 9.1); as as_handed()."""
    address, name, code = CLIENTS[row]
    letter = f"Dear {name},\nYour return is attached. Client code: {code}."
    return address, f"GST return for {name}", letter, ["Office_Notice.pdf", f"{code}_GSTR3B.pdf"], 1, 0


def mailboxes_used(outlook):
    """The mailbox of every email the app has created, in order; None where it set none."""
    return [item.account for item in outlook.items]


def mailboxes_offered(app):
    """What stands in the box "Send from", line by line."""
    box = app.send_tab.account_combo
    return [box.itemText(line) for line in range(box.count())]


def warnings_in_the_log(app):
    """Every message of the app's log that is a warning or an error, without the time, the name and the level."""
    entries = [line.split(" - ", 3) for line in app.app_log()]
    return [entry[3] for entry in entries if len(entry) == 4 and entry[2] in ("WARNING", "ERROR")]


# =============================================================================
# A FULL RUN, AND THE THREE STANDARD STARTS
# These four alone compare the progress file key by key; 1.2, which saves a run in another file, replaces them
# =============================================================================
def test_full_run_from_start_to_complete(app, outlook, dialogs):
    """R25, R30, C3: each of the eight is handed the own email once, in the order of the list, one second apart."""
    app.ready_to_send()
    began = datetime.now()
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert len(outlook.items) == 8
    assert mailboxes_used(outlook) == [OFFICE_ADDRESS] * 8
    files = [[file["name"] for file in item.attachments] for item in outlook.items]
    assert files == [["Office_Notice.pdf", f"{code}_GSTR3B.pdf"] for _, _, code in CLIENTS]
    assert app.pauses() == [1] * 7

    assert app.progress_lines() == LINES_OF_A_FULL_RUN
    assert app.progress_summary() == "Done: 8/8"
    assert app.status_text() == "Complete: 8 sent, 0 failed"
    assert boxes(dialogs) == [SEND_QUESTION, ALL_SENT_BOX]
    assert progress_file(app, began) == {
        "session_id": IN_TIME,
        "started_at": IN_TIME,
        "total_recipients": 8,
        "planned_indices": ALL_EIGHT,
        "excel_file": "",
        "sending_account": OFFICE_ADDRESS,
        "completed_indices": ALL_EIGHT,
        "failed_indices": [],
        "last_updated": IN_TIME,
        "status": "completed",
        "progress_percent": 100.0,
        "completed_at": IN_TIME,
        "final_completed": 8,
        "final_failed": 0,
    }


@pins_today(gap="G116", closes_in="1.2")
def test_standard_start_cancelled(app, outlook, dialogs):
    """
    Pins today's behaviour — G116; change only through the Brief: the list says `Completed` although the run was
    cancelled. That is met in passing: the whole end state of S-CANCEL2 stands here ([19] 1.7; R31, R33, C5).
    """
    app.ready_to_send()
    began = datetime.now()
    app.run_cancelled_after(2)

    assert [item.to for item in outlook.items] == outlook.sent_to() == ADDRESSES[:2]
    assert app.progress_lines() == [
        STARTING_LINE,
        *sent_lines([0, 1]),
        CANCELLING_LINE,
        "✓ Completed: Email sending (2 successful)",
        "⚠ Operation cancelled by user",
    ]
    assert app.progress_summary() == "Done: 2/2"
    assert app.status_text() == "Cancelled: 2 sent, 0 failed"
    assert what_a_person_sees(app) == READY | {"resume": "Resume Previous"}
    assert boxes(dialogs) == [SEND_QUESTION]
    assert progress_file(app, began) == {
        "session_id": IN_TIME,
        "started_at": IN_TIME,
        "total_recipients": 8,
        "planned_indices": ALL_EIGHT,
        "excel_file": "",
        "sending_account": OFFICE_ADDRESS,
        "completed_indices": [0, 1],
        "failed_indices": [],
        "last_updated": IN_TIME,
        "status": "in_progress",
        "progress_percent": 25.0,
    }


@pins_today(gap="G116", closes_in="1.2")
def test_standard_start_stopped(app, outlook, dialogs):
    """
    Pins today's behaviour — G116; change only through the Brief: the list says `Completed` although the run has stopped
    itself. That is met in passing: the whole end state of S-STOP3 stands here ([19] 1.7; R32, R33, C6).
    """
    app.ready_to_send()
    began = datetime.now()
    app.run_stopped_by_three_failures()

    assert outlook.sent_to() == ADDRESSES[:2]
    assert [item.to for item in outlook.items] == ADDRESSES[:5]  # rows 2 to 4 were refused, 5 to 7 never tried
    assert app.progress_lines() == [
        STARTING_LINE,
        *sent_lines([0, 1]),
        *[failed_line(row) for row in (2, 3, 4)],
        "⚠ Completed: Email sending (2 successful, 3 failed)",
        f"✗ {STOP_TEXT}",
    ]
    assert app.progress_summary() == "Done: 2/5"
    assert app.status_text() == "Stopped: 2 sent, 3 failed"
    assert what_a_person_sees(app) == READY | {"resume": "Resume Previous", "retry": "↻ Retry 3 Failed"}
    assert boxes(dialogs) == [SEND_QUESTION, ("warning", constants.TITLE_SENDING_STOPPED, STOP_TEXT)]
    assert progress_file(app, began) == {
        "session_id": IN_TIME,
        "started_at": IN_TIME,
        "total_recipients": 8,
        "planned_indices": ALL_EIGHT,
        "excel_file": "",
        "sending_account": OFFICE_ADDRESS,
        "completed_indices": [0, 1],
        "failed_indices": [2, 3, 4],
        "last_updated": IN_TIME,
        "status": "in_progress",
        "progress_percent": 62.5,
    }


@pins_today(gap="G75", closes_in="1.2")
def test_standard_start_with_errors(app, outlook, dialogs):
    """
    Pins today's behaviour — G75; change only through the Brief: the run is saved as `completed` although two clients
    failed. That is met in passing: the whole end state of S-ERRORS2 stands here ([19] 1.7; R33).
    """
    app.ready_to_send()
    began = datetime.now()
    app.run_with_failures()

    assert [item.to for item in outlook.items] == ADDRESSES
    assert outlook.sent_to() == [ADDRESSES[row] for row in (0, 2, 3, 5, 6, 7)]
    assert app.pauses() == [1] * 7  # one follows a refused email too
    assert app.progress_lines() == [
        STARTING_LINE,
        *sent_lines([0]),
        failed_line(1),
        *sent_lines([2, 3]),
        failed_line(4),
        *sent_lines([5, 6, 7]),
        "⚠ Completed: Email sending (6 successful, 2 failed)",
    ]
    assert app.progress_summary() == "Done: 6/8"
    assert app.status_text() == "Complete: 6 sent, 2 failed"
    assert what_a_person_sees(app) == READY | {"retry": "↻ Retry 2 Failed"}
    text = "Sent: 6\nFailed: 2\n\nUse 'Retry 2 Failed' to send again to just those recipients."
    assert boxes(dialogs) == [SEND_QUESTION, ("warning", constants.TITLE_COMPLETE_WITH_ERRORS, text)]
    assert progress_file(app, began) == {
        "session_id": IN_TIME,
        "started_at": IN_TIME,
        "total_recipients": 8,
        "planned_indices": ALL_EIGHT,
        "excel_file": "",
        "sending_account": OFFICE_ADDRESS,
        "completed_indices": [0, 2, 3, 5, 6, 7],
        "failed_indices": [1, 4],
        "last_updated": IN_TIME,
        "status": "completed",
        "progress_percent": 100.0,
        "completed_at": IN_TIME,
        "final_completed": 6,
        "final_failed": 2,
    }


# =============================================================================
# THE BUTTONS AT EVERY MOMENT
# =============================================================================
NOT_CONNECTED = READY | {"start": "greyed out: ▶ Start Sending", "mailbox": ""}
DURING_A_RUN = READY | {
    "start": "greyed out: ▶ Start Sending",
    "cancel": "⬛ Cancel",
    "mailbox": "greyed out: office@example.com (Office)",
    "delay": "greyed out: 1 seconds",
    "preview": "greyed out: unticked",
}

# The rows of the table in [Send], Section 3: what a person sees then, and the line beside the mailbox
MOMENTS = {
    "built": (NOT_CONNECTED, "Not connected"),
    "connecting": (NOT_CONNECTED, CONNECTING),
    "refused": (NOT_CONNECTED, NOT_AVAILABLE),
    "ready": (READY, ONLINE),
    "running": (DURING_A_RUN, ONLINE),
    "cancelling": (DURING_A_RUN | {"cancel": "greyed out: ⬛ Cancel"}, ONLINE),
    "cancelled": (READY | {"resume": "Resume Previous"}, ONLINE),
    "cancelled with a failure": (READY | {"resume": "Resume Previous", "retry": "↻ Retry 1 Failed"}, ONLINE),
    "stopped": (READY | {"resume": "Resume Previous", "retry": "↻ Retry 3 Failed"}, ONLINE),
    "complete": (READY, ONLINE),
    "with errors": (READY | {"retry": "↻ Retry 2 Failed"}, ONLINE),
    "after preview mode": (READY | {"preview": "ticked"}, ONLINE),
    "worker error": (READY, ONLINE),
}
CAN_BE_CLICKED_DURING_A_RUN = pins_today(gap="G40", closes_in="1.1", note="question 2")


def check_that_only_cancel_can_be_used(app):
    """
    [Send] 3, C5: whatever else has happened in the middle of a run, nobody can start a second one, this one can be
    stopped, and the app knows that it is sending, so that the X still asks. Resume, Retry and the test button are left
    out: 1.1 changes what they do during a run (G43, G40).
    """
    buttons = app.buttons()
    five = "start", "cancel", "mailbox", "delay", "preview"
    assert [name for name in five if buttons[name]["shown"] and buttons[name]["enabled"]] == ["cancel"]
    assert app.send_tab.is_sending()


def raise_a_made_up_error(*_arguments, **_named):
    """Stands in the place of send_emails_batch(): an error that belongs to no single email ([Send] 4.5)."""
    raise RuntimeError("made-up error")


def bring_to(moment, app, outlook, monkeypatch):
    """Goes to one of the MOMENTS, by the clicks that lead there."""
    if moment == "built":
        return
    if moment in ("connecting", "refused"):
        hold = outlook.hold_connection()
        app.connect_outlook(succeeds=False)
        if moment == "refused":
            outlook.refuse_connection()
            hold.release()
            app.wait_connection_end()
        return

    app.ready_to_send()
    if moment in ("running", "cancelling"):
        park = app.park_at_pause(2)
        app.click_start()
        park.wait_until_reached()
        if moment == "cancelling":
            app.click_cancel()
    elif moment in ("cancelled", "cancelled with a failure"):
        if moment == "cancelled with a failure":
            outlook.refuse(ADDRESSES[1])
        app.run_cancelled_after(2)
    elif moment == "stopped":
        app.run_stopped_by_three_failures()
    elif moment == "with errors":
        app.run_with_failures()
    elif moment in ("complete", "after preview mode"):
        app.set_preview_mode(moment == "after preview mode")
        app.click_start()
        app.wait_run_end()
    elif moment == "worker error":
        monkeypatch.setattr(app.send_tab.outlook_sender, "send_emails_batch", raise_a_made_up_error)
        app.click_start()
        app.wait_run_end(constants.TITLE_SEND_ERROR)


@pytest.mark.parametrize(
    "moment",
    [
        pytest.param(moment, marks=CAN_BE_CLICKED_DURING_A_RUN) if moment in ("running", "cancelling") else moment
        for moment in MOMENTS
    ],
)
def test_buttons_in_every_state(moment, app, outlook, monkeypatch):
    """
    `running` and `cancelling` pin today's behaviour — G40; change only through the Brief: the test email can be sent
    during a run (met in passing). Otherwise [Send] 3: what is shown, what can be clicked, and what stands there.
    """
    bring_to(moment, app, outlook, monkeypatch)
    seen, online = MOMENTS[moment]
    assert what_a_person_sees(app) == seen
    assert app.online_text() == online


def test_run_continued_after_a_restart(app, outlook):
    """R33, R34, C3: a cancelled run is on offer again after a restart, and Resume hands the six who are waiting."""
    app.ready_to_send()
    app.run_cancelled_after(2)
    app = app.restart("yes")
    app.open_send_tab()
    assert what_a_person_sees(app)["resume"] == "Resume Previous"
    assert "⚠ Found incomplete session: 2/8 sent" in app.progress_lines()

    app.click_resume()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    record = app.run_record()
    assert (record["open"], record["sent"], record["failed"]) == (False, ALL_EIGHT, [])


# =============================================================================
# THE PRE-SEND SUMMARY
# =============================================================================
def delete_two_client_files(office):
    """The files of 207 and 208, rows 6 and 7, are gone before anybody reads the folder."""
    for code in (207, 208):
        (office.flow_folder / f"{code}_GSTR3B.pdf").unlink()


@pytest.mark.parametrize("which", ["all", "some without"])
def test_pre_send_summary(which, app, office, dialogs):
    """Feature F17: how many get files; whoever gets none stands in a red line, and by address behind View List."""
    red_line = app.send_tab.warning_frame
    if which == "all":
        app.ready_to_send()
        assert app.before_sending() == ["Recipients: 8", "With attachments: 8", "✓ All have attachments"]
        assert red_line.isHidden()
        return

    delete_two_client_files(office)
    app.load_list(office.flow_list)
    app.compose(office.flow_subject, office.flow_body)
    app.set_attachments(client_folder=office.flow_folder)
    app.connect_outlook()
    app.open_send_tab()
    assert app.before_sending() == ["Recipients: 8", "With attachments: 6", "⚠ 2 without attachments"]
    assert not red_line.isHidden()
    assert app.send_tab.warning_label.text() == "2 recipient(s) have no attachments"

    view_list = app.send_tab.view_warnings_btn
    assert view_list.isVisibleTo(app.window)
    assert view_list.isEnabled()
    dialogs.answer(constants.TITLE_RECIPIENTS_WITHOUT_ATTACHMENTS, "ok")
    view_list.click()
    text = "Recipients without attachments:\n\n1. gopal@example.com\n2. harsha@example.com\n"
    assert boxes(dialogs) == [("information", constants.TITLE_RECIPIENTS_WITHOUT_ATTACHMENTS, text)]


@pins_today(gap="G41", closes_in="not decided")
def test_notice_for_everyone_hides_missing_client_files(app, office):
    """
    Pins today's behaviour — G41; change only through the Brief: two clients get the notice alone, and the Send tab says
    that all have attachments.
    """
    delete_two_client_files(office)
    app.load_list(office.flow_list)
    app.compose(office.flow_subject, office.flow_body)
    app.set_attachments([office.notice_file], office.flow_folder)
    app.connect_outlook()
    app.open_send_tab()

    assert app.file_names(5) == ["Office_Notice.pdf", "206_GSTR3B.pdf"]
    assert app.file_names(6) == app.file_names(7) == ["Office_Notice.pdf"]
    assert app.before_sending() == ["Recipients: 8", "With attachments: 8", "✓ All have attachments"]
    assert app.send_tab.warning_frame.isHidden()


# =============================================================================
# THE MAILBOX
# =============================================================================
def test_chosen_mailbox_is_used(app, outlook):
    """R36: the box offers both mailboxes; every email goes from the one chosen, and the run notes it."""
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    assert mailboxes_offered(app) == ["office@example.com (Office)", "second@example.com (Second)"]
    app.choose_mailbox(SECOND_ADDRESS)
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [SECOND_ADDRESS] * 8
    assert app.run_record()["account"] == SECOND_ADDRESS


@pins_today(gap="G7", closes_in="Change 8")
def test_refused_mailbox_sends_from_the_default_one(app, outlook, dialogs):
    """
    Pins today's behaviour — G7; change only through the Brief: Outlook refuses the chosen mailbox, and the email goes
    all the same, from whatever mailbox Outlook takes; only the log says so.
    """
    app.ready_to_send()
    app.tick([0])
    app.open_send_tab()
    outlook.refuse_account()
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == [ADDRESSES[0]]
    assert mailboxes_used(outlook) == [None]
    completed = "✓ Completed: Email sending (1 successful)"
    assert app.progress_lines() == [STARTING_LINE, *sent_lines([0]), completed]
    assert app.status_text() == "Complete: 1 sent, 0 failed"
    assert boxes(dialogs) == [
        ("question", constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 1 emails?"),
        ("information", constants.TITLE_COMPLETE, "Successfully sent 1 emails!"),
    ]
    assert app.run_record()["account"] == OFFICE_ADDRESS
    assert warnings_in_the_log(app) == ["Could not set sender account: made-up mailbox refusal"]


@pytest.mark.parametrize(
    "when",
    [
        "from the start",
        pytest.param("after a Refresh that failed", marks=pins_today(gap="G200", closes_in="Change 8")),
    ],
)
def test_no_mailbox_found(when, app, outlook, dialogs):
    """
    `after a Refresh that failed` pins today's behaviour — G200; change only through the Brief: the app goes on with the
    first mailbox, although the box is empty and another one was chosen. R36: where Outlook has no mailbox at all, no
    test email can be sent, and a run goes with none set.
    """
    if when == "from the start":
        outlook.accounts = []
        app.ready_to_send()
    else:
        outlook.accounts = list(TWO_MAILBOXES)
        app.ready_to_send()
        app.choose_mailbox(SECOND_ADDRESS)
        outlook.refuse_connection()
        app.refresh_mailboxes()
        outlook.allow_connection()
    assert mailboxes_offered(app) == ["No accounts found"]
    assert what_a_person_sees(app)["start"] == "▶ Start Sending"

    if when == "from the start":
        dialogs.answer(constants.TITLE_ERROR, "ok")
        app.click_test_email(answer=None)
        assert boxes(dialogs) == [("critical", constants.TITLE_ERROR, "No Outlook account selected.")]
        assert outlook.items == []
        its_line, used, trace = [], [None] * 8, []
    else:
        app.click_test_email()
        app.wait_test_email_end()
        its_boxes = boxes(dialogs)
        assert [title for _, title, _ in its_boxes] == [constants.TITLE_SEND_TEST_EMAIL, constants.TITLE_TEST_SENT]
        assert "\nTo: office@example.com\n" in its_boxes[0][2]
        assert outlook.sent_to() == [OFFICE_ADDRESS]
        its_line, used = ["✓ Test email sent to office@example.com"], [OFFICE_ADDRESS] * 9
        trace = ["Error loading accounts: made-up connection refusal"]

    app.click_start()
    app.wait_run_end()
    assert outlook.sent_to()[-8:] == ADDRESSES
    assert mailboxes_used(outlook) == used
    assert app.run_record()["account"] == ""
    assert app.progress_history() == [CONNECTED_LINE, *its_line, *LINES_OF_A_FULL_RUN]
    assert warnings_in_the_log(app) == trace


@pins_today(gap="G104", closes_in="Change 8")
def test_mailbox_is_taken_by_its_place_in_outlooks_list(app, outlook, dialogs):
    """
    Pins today's behaviour — G104; change only through the Brief: Outlook has got one more mailbox since, and all emails
    go from the one that now stands in the place of the chosen one.
    """
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    outlook.accounts.insert(0, ("Third", "third@example.com"))
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [OFFICE_ADDRESS] * 8
    assert app.buttons()["mailbox"]["text"] == "second@example.com (Second)"
    assert app.run_record()["account"] == SECOND_ADDRESS
    assert boxes(dialogs) == [SEND_QUESTION, ALL_SENT_BOX]
    assert app.progress_lines() == LINES_OF_A_FULL_RUN


@pins_today(gap="G7", closes_in="Change 8")
@pins_today(gap="G7", closes_in="1.2", note="question 13")
def test_resume_after_a_restart_goes_from_the_first_mailbox(app, outlook, dialogs):
    """
    Pins today's behaviour — G7; change only through the Brief: the chosen mailbox is forgotten at a restart, the rest
    of the run goes from the first one, and nothing says so.
    """
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    app.run_cancelled_after(2)
    app = app.restart("yes")
    app.open_send_tab()
    assert app.buttons()["mailbox"]["text"] == "office@example.com (Office)"

    boxes_before, lines_before = len(dialogs.shown), len(app.progress_history())
    app.click_resume()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [SECOND_ADDRESS] * 2 + [OFFICE_ADDRESS] * 6
    assert app.run_record()["account"] == SECOND_ADDRESS
    said = [text for _, _, text in boxes(dialogs, boxes_before)] + app.progress_history()[lines_before:]
    assert [text for text in said if OFFICE_ADDRESS in text or SECOND_ADDRESS in text] == []


# =============================================================================
# WHO IS LEFT OUT, WHAT IS ONLY SHOWN, AND THE DELAY
# =============================================================================
@pins_today(gap="G6", closes_in="Change 7")
def test_three_blank_addresses_stop_the_run(app, office, outlook, dialogs):
    """
    Pins today's behaviour — G6; change only through the Brief: a client without an address fails like any other, and
    three of them in a row stop the run, although Outlook has refused nothing.
    """
    rows = [(code, name, None if row in (2, 3, 4) else address) for row, (address, name, code) in enumerate(CLIENTS)]
    app.load_list(office.write_list("three_blank.xlsx", ["Client Code", "Client Name", "Email"], rows))
    app.compose("Reminder", "<p>Please reply.</p>")
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end(constants.TITLE_SENDING_STOPPED)

    assert boxes(dialogs) == [SEND_QUESTION, ("warning", constants.TITLE_SENDING_STOPPED, STOP_TEXT)]
    assert [item.to for item in outlook.items] == outlook.sent_to() == ADDRESSES[:2]
    assert app.progress_lines().count("✗ Failed: Unknown - No recipients specified") == 3
    record = app.run_record()
    assert (record["open"], record["planned"]) == (True, ALL_EIGHT)
    assert (record["sent"], record["failed"]) == ([0, 1], [2, 3, 4])


def test_nobody_ticked_starts_nothing(app, outlook, dialogs):
    """Features F17 and F18: with nobody ticked both buttons only say so; the run that was stopped before stays."""
    app.ready_to_send()
    app.run_cancelled_after(2)
    record_before = app.run_record()
    app.tick([])
    app.open_send_tab()
    assert app.before_sending() == ["Recipients: 0", "With attachments: 0", ""]
    assert app.status_text() == "Ready: 0 emails to send"

    boxes_before = len(dialogs.shown)
    dialogs.answer(constants.TITLE_ERROR, "ok", times=2)
    app.click_start(answer=None)
    app.click_test_email(answer=None)

    assert boxes(dialogs, boxes_before) == [
        ("critical", constants.TITLE_ERROR, "No emails to send."),
        ("critical", constants.TITLE_ERROR, "No emails to test."),
    ]
    assert len(outlook.items) == 2
    assert app.run_record() == record_before


def test_preview_mode_only_displays(app, outlook, dialogs):
    """R35: with Preview mode ticked Outlook shows the eight emails and sends none."""
    app.ready_to_send()
    app.set_preview_mode(True)
    app.click_start()
    app.wait_run_end()

    text = "Are you sure you want to display 8 emails?"
    assert boxes(dialogs)[0] == ("question", constants.TITLE_CONFIRM_DISPLAY, text)
    assert outlook.displayed_to() == ADDRESSES
    assert outlook.sent_to() == []


def test_delay_box_reaches_the_run(app):
    """R30: one second at first, 1 to 30 to choose from; the pauses are as long as the box says."""
    box = app.send_tab.interval_spin
    assert (box.value(), box.minimum(), box.maximum(), box.suffix()) == (1, 1, 30, " seconds")

    app.ready_to_send()
    box.setValue(5)
    app.click_start()
    app.wait_run_end()
    assert app.pauses() == [5] * 7


def test_pause_lasts_as_long_as_the_delay_says(monkeypatch):
    """R30: the app's own pause, asked for 5 seconds: it is made of short pieces, and they are 5 seconds together."""
    from core.outlook_sender import OutlookSender

    pieces = []
    monkeypatch.setattr(time, "sleep", pieces.append)
    OutlookSender._interruptible_sleep(5, lambda: False)

    assert max(pieces) <= 0.1
    assert sum(pieces) == pytest.approx(5)


# =============================================================================
# CANCEL, AND AN EMAIL IN HAND
# =============================================================================
def test_cancel_during_the_last_email_counts_as_complete(app, outlook):
    """[Send] 4.6: nobody looks at Cancel after the last email: it goes, and the run has reached its end."""
    app.ready_to_send()
    app.tick([0, 1])
    app.open_send_tab()
    hold = outlook.hold_send(2)
    app.click_start()
    hold.wait_until_reached()
    app.click_cancel()
    hold.release()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES[:2]
    assert app.status_text() == "Complete: 2 sent, 0 failed"
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, [0, 1])


def test_cancel_while_an_email_is_going_out(app, outlook, dialogs):
    """R31, C3, C5: the email in hand still goes, and is noted; Resume then hands the others, so each gets one."""
    app.ready_to_send()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    assert app.status_text() == "Sending to chandra@example.com (3/8)…"
    app.click_cancel()
    hold.release()
    app.wait_run_end(box=None)

    assert outlook.sent_to() == ADDRESSES[:3]
    lines = app.progress_lines()
    assert lines.index(CANCELLING_LINE) < lines.index("✓ Sent to: chandra@example.com")
    assert app.status_text() == "Cancelled: 3 sent, 0 failed"
    record = app.run_record()
    assert (record["open"], record["sent"]) == (True, [0, 1, 2])
    assert boxes(dialogs) == [SEND_QUESTION]

    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES


@pins_today(gap="G10", closes_in="1.2", note="question 9")
def test_email_in_hand_when_the_app_dies_goes_out_twice(app, outlook, dialogs):
    """
    Pins today's behaviour — G10; change only through the Brief: Outlook has the third email already when the app dies,
    the record does not know it, and Resume hands it a second time without a word (the first limit of C30).
    """
    app.ready_to_send()
    app.save_session()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    boxes_before = len(dialogs.shown)

    app = app.kill_and_restart("yes")
    assert outlook.sent_to() == ADDRESSES[:3]
    assert app.run_record()["sent"] == [0, 1]
    app.open_send_tab()
    app.click_resume()
    assert app.wait_run_end().text == "Successfully sent 6 emails!"

    assert outlook.sent_to() == ADDRESSES[:3] + ADDRESSES[2:]
    said = [text for _, _, text in boxes(dialogs, boxes_before)] + app.progress_history()
    assert [text for text in said if "chandra" in text.lower()] == ["✓ Sent to: chandra@example.com"]


# =============================================================================
# WHAT A PERSON CHANGES WHILE A RUN IS GOING, OR STANDS STILL
# =============================================================================
NEW_SUBJECT = "GST papers for {Client Name}"
NEW_LETTER = "<p>Dear {Client Name},</p><p>Your papers are attached. Client code: {Client Code}.</p>"

# How each line begins that the app writes between the change and the end of the run. None speaks of the letter
USUAL_LINES = (
    "⚠ Found incomplete session: ",
    "ℹ Resuming with ",
    "ℹ Retrying ",
    "ℹ Starting: ",
    "✓ Sent to: ",
    "✓ Completed: ",
)
# Words by which a box could say that the email is another one now. A question about the number of emails has none
WORDS_OF_A_CHANGE = re.compile("chang|differ|correct|another|not the same|no longer", re.IGNORECASE)


def new_email(row):
    """What the client of this row must be handed once letter, subject and file for everyone are other ones."""
    address, name, code = CLIENTS[row]
    letter = f"Dear {name},\nYour papers are attached. Client code: {code}."
    return address, f"GST papers for {name}", letter, ["Audit_Checklist.pdf", f"{code}_GSTR3B.pdf"], 1, 0


@pytest.mark.parametrize(
    "when",
    [
        pytest.param("during the run", marks=pins_today(gap="G160", closes_in="1.1", note="new question")),
        pytest.param("before resume", marks=pins_today(gap="G201", closes_in="1.3")),
        pytest.param("before retry", marks=pins_today(gap="G201", closes_in="1.3")),
    ],
)
def test_letter_changed_after_start(when, app, office, outlook, dialogs):
    """
    Pins today's behaviour — G160, G201; change only through the Brief: a correction made during the run looks accepted,
    but the run goes on with the old letter; one made after a stop is sent to those who are left (as Change 1 (h) wants
    it, Q24), and nothing says that the clients of one run have got two versions.
    """
    app.ready_to_send()
    if when == "during the run":
        park = app.park_at_pause(2)
        app.click_start()
        park.wait_until_reached()
    elif when == "before resume":
        app.run_cancelled_after(2)
    else:
        app.run_with_failures()
        outlook.accept_everything()
    boxes_before, lines_before = len(dialogs.shown), len(app.progress_history())

    app.compose(NEW_SUBJECT, NEW_LETTER)
    app.set_attachments([office.other_notice])
    app.open_send_tab()
    now = app.set_up()
    assert (now["subject"], now["body_text"]) == (NEW_SUBJECT, plain_text(NEW_LETTER))
    assert now["everyone"] == [office.other_notice.as_posix()]
    assert boxes(dialogs, boxes_before) == []

    if when == "during the run":
        check_that_only_cancel_can_be_used(app)
        park.release()
        app.wait_run_end()
        assert [as_handed(item) for item in outlook.items] == [flow_email(row) for row in ALL_EIGHT]
        return

    assert [email.subject for email in app.emails()] == [new_email(row)[1] for row in ALL_EIGHT]
    assert [app.file_names(row) for row in ALL_EIGHT] == [new_email(row)[3] for row in ALL_EIGHT]
    if when == "before resume":
        first, waiting = [0, 1], [2, 3, 4, 5, 6, 7]
        app.click_resume()
    else:
        first, waiting = [0, 2, 3, 5, 6, 7], [1, 4]
        app.click_retry()
    app.wait_run_end()
    handed = [as_handed(item) for item in outlook.items if item.handed_at]  # without those Outlook has refused
    assert handed == [flow_email(row) for row in first] + [new_email(row) for row in waiting]
    assert [line for line in app.progress_history()[lines_before:] if not line.startswith(USUAL_LINES)] == []
    assert [text for _, _, text in boxes(dialogs, boxes_before) if WORDS_OF_A_CHANGE.search(text)] == []


@pytest.mark.parametrize("by", ["new session", "load profile", "another workbook"])
@pins_today(gap="G160", closes_in="1.1", note="question 1")
def test_setup_replaced_during_a_run(by, app, office, outlook, dialogs):
    """
    Pins today's behaviour — G160; change only through the Brief: during a run the app takes a new session, a profile or
    another list without a word about the run, which goes on with the campaign it began with.
    """
    app.ready_to_send()
    flow_campaign = app.set_up()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    boxes_before = len(dialogs.shown)

    other_list = {
        "workbook": office.other_list.as_posix(),
        "rows": office.other_clients,
        "ticked": [0, 1, 2, 3, 4],
    }
    if by == "new session":
        app.new_session()
        its_boxes = [constants.TITLE_NEW_SESSION_QUESTION]
        differs = {"workbook": None, "rows": [], "ticked": [], "subject": "", "body_text": "", "everyone": [],
                   "client_folder": "", "columns": dict.fromkeys(flow_campaign["columns"]) | {"identifier_logic": "OR"}}
    elif by == "load profile":
        app.load_profile(office.other_profile)
        its_boxes = [constants.TITLE_LOAD_PROFILE_QUESTION, constants.TITLE_PROFILE_LOADED]
        differs = other_list | {
            "subject": office.other_subject,
            "body_text": plain_text(office.other_body),
            "everyone": [office.other_notice.as_posix()],
            "client_folder": office.other_folder.as_posix(),
        }
    else:
        app.browse_list(office.other_list)
        its_boxes = []
        differs = other_list
    assert [title for _, title, _ in boxes(dialogs, boxes_before)] == its_boxes
    assert app.set_up() == flow_campaign | differs
    check_that_only_cancel_can_be_used(app)

    park.release()
    assert app.wait_run_end().text == "Successfully sent 8 emails!"
    assert [as_handed(item) for item in outlook.items] == [flow_email(row) for row in ALL_EIGHT]
    record = app.run_record()
    assert (record["open"], record["planned"], record["sent"]) == (False, ALL_EIGHT, ALL_EIGHT)


# =============================================================================
# THE CONNECTION TO OUTLOOK
# =============================================================================
@pytest.mark.parametrize(
    "story",
    [
        "refused then connected",
        "offline",
        pytest.param("start was on", marks=pins_today(gap="G46", closes_in="1.1")),
    ],
)
def test_connection_states(story, app, outlook):
    """
    `start was on` pins today's behaviour — G46; change only through the Brief: a run begun before the connection leaves
    Start on (met in passing). Feature F16: what stands beside the mailbox, and when Start can be clicked.
    """
    def start_can_be_clicked():
        return app.buttons()["start"]["enabled"]

    refused_line = "✗ Outlook not available: Failed to connect to Outlook: made-up connection refusal"
    if story == "offline":
        outlook.offline = True
        app.connect_outlook()
        assert app.online_text() == f"⚠ {OFFLINE}"
        assert start_can_be_clicked()
        return

    if story == "refused then connected":
        assert (app.online_text(), start_can_be_clicked()) == ("Not connected", False)
        hold = outlook.hold_connection()
        app.connect_outlook(succeeds=False)
        assert (app.online_text(), start_can_be_clicked()) == (CONNECTING, False)
        outlook.refuse_connection()
        hold.release()
        app.wait_connection_end()
        assert (app.online_text(), start_can_be_clicked()) == (NOT_AVAILABLE, False)
        assert app.progress_lines() == [refused_line]

        outlook.allow_connection()
        app.open_send_tab()
        app.refresh_mailboxes()
        assert (app.online_text(), start_can_be_clicked()) == (ONLINE, True)
        assert app.progress_lines() == [refused_line, CONNECTED_LINE]
        return

    app.ready_to_send()
    app.run_cancelled_after(2)
    outlook.refuse_connection()
    app = app.restart("yes")
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end(constants.TITLE_SENDING_STOPPED)
    assert (app.online_text(), start_can_be_clicked()) == (NOT_AVAILABLE, True)
    hold = outlook.hold_connection()
    app.refresh_mailboxes()
    assert (app.online_text(), start_can_be_clicked()) == (CONNECTING, False)
    hold.release()
    app.wait_connection_end()
    assert (app.online_text(), start_can_be_clicked()) == (NOT_AVAILABLE, False)


@pins_today(gap="G8", closes_in="not decided")
def test_online_line_is_never_brought_up_to_date(app, outlook):
    """
    Pins today's behaviour — G8; change only through the Brief: Outlook has gone offline, the line still says `Online`,
    and a run counts as sent although its email only waits in Outlook.
    """
    app.ready_to_send()
    assert app.online_text() == ONLINE
    outlook.offline = True
    app.refresh_mailboxes()
    assert app.online_text() == ONLINE
    app.tick([0])
    app.open_send_tab()
    assert app.online_text() == ONLINE

    app.click_start()
    assert app.wait_run_end().text == "Successfully sent 1 emails!"
    assert app.online_text() == ONLINE
    assert app.send_tab.outlook_sender.is_online() == (False, OFFLINE)  # so the pretend one really was offline


def test_new_outlook_is_explained(app, outlook, dialogs, monkeypatch):
    """R38: when the PC has New Outlook, a refused connection brings one box that says how to switch back."""
    monkeypatch.setattr("ui.tab_send.detect_new_outlook", lambda: True)
    outlook.refuse_connection()
    dialogs.answer(constants.TITLE_NEW_OUTLOOK_DETECTED, "ok")
    app.connect_outlook(succeeds=False)

    text = (
        "This app requires Outlook Classic — New Outlook cannot be automated.\n\n"
        "To switch back:\n1. Open Outlook\n2. Go to Settings (gear icon)\n3. Toggle OFF 'New Outlook'\n\n"
        "Then click Refresh on the Send tab to reconnect."
    )
    assert boxes(dialogs) == [("warning", constants.TITLE_NEW_OUTLOOK_DETECTED, text)]


# R37: by the words that its advice must hold, the words and numbers in Outlook's own error that must lead to it
ERRORS_WHEN_SENDING = {
    "security prompt": ("-2147467260", "operation aborted"),
    "restart Outlook": ("-2147023174", "rpc server", "server unavailable"),
    "not installed": ("not registered", "invalid class string"),
    "address was rejected": ("unknown recipient", "address is not valid"),
}
# The same for a connection that is refused: the word in the error, and what the app must then say
ERRORS_WHEN_CONNECTING = {
    "no Outlook": ("not registered", "is not installed"),
    "Outlook does not start": ("cannot start", "Cannot start Outlook"),
}


@pytest.mark.parametrize("which", [*ERRORS_WHEN_SENDING, *ERRORS_WHEN_CONNECTING])
def test_each_outlook_error_leads_to_its_advice(which, outlook):
    """R37: each known error of Outlook brings its own advice, never that of another one or the raw text."""
    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    sender = OutlookSender()
    if which in ERRORS_WHEN_CONNECTING:
        error, advice = ERRORS_WHEN_CONNECTING[which]
        outlook.refuse_connection(f"made-up error: {error}")
        is_connected, answer = sender.initialize()
        assert not is_connected
        assert advice in answer
        assert "Failed to connect" not in answer
        return

    assert sender.initialize() == (True, "")
    for error in ERRORS_WHEN_SENDING[which]:
        outlook.refuse(ADDRESSES[0], f"made-up error: {error}")
        is_sent, answer = sender.send_email(Email(to=[ADDRESSES[0]]))
        assert not is_sent
        assert [advice for advice in ERRORS_WHEN_SENDING if advice in answer] == [which], f"{error}: {answer}"
        assert "made-up error" not in answer


# What the list of programs says, the entry in the registry (None: it is not there), and whether New Outlook is found
OLK_RUNS = "olk.exe                      12345 Console                    1    250,000 K\n"
NOTHING_RUNS = "INFO: No tasks are running which match the specified criteria.\n"
SIGNS_OF_NEW_OUTLOOK = {
    "runs": (OLK_RUNS, 0, True),
    "switched on": (NOTHING_RUNS, 1, True),
    "switched off": (NOTHING_RUNS, 0, False),
    "no entry": (NOTHING_RUNS, None, False),
    "list of programs fails": (OSError("made-up: no list of programs"), 1, True),
}


@pytest.mark.parametrize("sign", SIGNS_OF_NEW_OUTLOOK)
def test_new_outlook_is_found_out(sign, monkeypatch, programs, new_outlook_calls):
    """R38: New Outlook is found when its program runs, or when this Windows user has switched it on."""
    import core.outlook_sender

    # F5 has put a stand-in in the place of the function: so the same file is loaded once more, under another name.
    # ASSUMPTION(28-12-2026): the checks run on Windows; elsewhere the app answers no before it asks anybody
    file = importlib.util.spec_from_file_location("outlook_sender_once_more", core.outlook_sender.__file__)
    once_more = importlib.util.module_from_spec(file)
    file.loader.exec_module(once_more)
    listed, entry, is_found = SIGNS_OF_NEW_OUTLOOK[sign]
    asked = []

    def run(command, **options):
        asked.append((subprocess.list2cmdline(command), options["timeout"]))
        if isinstance(listed, OSError):
            raise listed
        return SimpleNamespace(stdout=listed)

    def open_key(root, place):
        asked.append((root, place))
        return "that place"

    def query_value(key, name):
        asked.append((key, name))
        if entry is None:
            raise FileNotFoundError("made-up: no such entry")
        return entry, 4  # Windows says as well that it is a number (REG_DWORD); the app passes over it

    registry = SimpleNamespace(
        HKEY_CURRENT_USER="current user", OpenKey=open_key, QueryValueEx=query_value, CloseKey=lambda key: None
    )
    monkeypatch.setattr(subprocess, "run", run)
    monkeypatch.setitem(sys.modules, "winreg", registry)

    assert once_more.detect_new_outlook() is is_found

    the_registry = [
        ("current user", "Software\\Microsoft\\Office\\16.0\\Outlook\\Preferences"),
        ("that place", "UseNewOutlook"),
    ]
    assert asked == [('tasklist /FI "IMAGENAME eq olk.exe"', 5)] + ([] if sign == "runs" else the_registry)
    assert programs == new_outlook_calls == []


def test_error_outside_an_email_frees_the_buttons(app, dialogs, monkeypatch):
    """[Send] 4.5: an error that belongs to no email ends the run: the app says so, and Start can be clicked again."""
    app.ready_to_send()
    completed = []
    app.send_tab.send_completed.connect(completed.append)
    monkeypatch.setattr(app.send_tab.outlook_sender, "send_emails_batch", raise_a_made_up_error)
    app.click_start()
    app.wait_run_end(constants.TITLE_SEND_ERROR)

    assert boxes(dialogs) == [SEND_QUESTION, ("critical", constants.TITLE_SEND_ERROR, "made-up error")]
    assert app.progress_lines() == [STARTING_LINE, "✗ Error: made-up error"]
    assert app.status_text() == "Error occurred"
    assert what_a_person_sees(app) == READY
    assert app.run_record()["open"]
    assert completed == []


# =============================================================================
# THE TEST EMAIL, AND REFRESH BESIDE "SEND FROM"
# =============================================================================
@pins_today(gap="G40", closes_in="1.1", note="question 2")
def test_test_email_during_a_run(app, outlook, dialogs):
    """
    Pins today's behaviour — G40; change only through the Brief: a test email can be sent in the middle of a run, and
    the status line then says `Ready` although the run is going. The run itself is not disturbed.
    """
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    app.click_test_email()
    app.wait_test_email_end()
    assert outlook.sent_to() == [*ADDRESSES[:2], OFFICE_ADDRESS]
    assert app.status_text() == "Ready: 8 emails to send"
    assert app.worker.isRunning()
    check_that_only_cancel_can_be_used(app)

    park.release()
    app.wait_run_end()
    assert outlook.sent_to() == [*ADDRESSES[:2], OFFICE_ADDRESS, *ADDRESSES[2:]]
    titles = [constants.TITLE_SEND_TEST_EMAIL, constants.TITLE_TEST_SENT, constants.TITLE_COMPLETE]
    assert [title for _, title, _ in boxes(dialogs)] == [constants.TITLE_CONFIRM_SEND, *titles]
    assert app.status_text() == "Complete: 8 sent, 0 failed"
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)


@pytest.mark.parametrize("why", ["no", "refused"])
def test_test_email_that_does_not_go_out(why, app, outlook, dialogs):
    """C14, feature F18: answered with No nothing happens; a refused one is told, and can be sent once more."""
    app.ready_to_send()
    lines_before = app.progress_lines()
    if why == "no":
        app.click_test_email("no")
        assert what_a_person_sees(app) == READY
        assert outlook.items == []
        assert app.progress_lines() == lines_before
        assert [title for _, title, _ in boxes(dialogs)] == [constants.TITLE_SEND_TEST_EMAIL]
        return

    outlook.refuse(OFFICE_ADDRESS)
    app.click_test_email()
    box = app.wait_test_email_end(constants.TITLE_TEST_FAILED)
    assert box.text == "Could not send test email:\nError: made-up refusal"
    assert app.progress_lines() == [*lines_before, "✗ Test email failed: Error: made-up refusal"]
    assert app.status_text() == "Ready: 8 emails to send"
    assert what_a_person_sees(app) == READY
    assert app.run_record() is None
    assert outlook.sent_to() == []


@pins_today(gap="G103", closes_in="1.1", note="question 2")
def test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox(app, outlook):
    """
    Pins today's behaviour — G103; change only through the Brief: Refresh beside "Send from" can be clicked during a
    run, and the emails that are left go from the first mailbox.
    """
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    app.refresh_mailboxes()
    check_that_only_cancel_can_be_used(app)
    park.release()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [SECOND_ADDRESS] * 2 + [OFFICE_ADDRESS] * 6
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)


@pins_today(gap="G103", closes_in="Change 8")
def test_refresh_between_runs_goes_back_to_the_first_mailbox(app, outlook, dialogs):
    """
    Pins today's behaviour — G103; change only through the Brief: Refresh beside "Send from" forgets the chosen mailbox
    without a word, and the next run goes from the first one.
    """
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    lines_before = app.progress_lines()
    app.refresh_mailboxes()
    assert app.buttons()["mailbox"]["text"] == "office@example.com (Office)"
    assert boxes(dialogs) == []
    assert app.progress_lines() == lines_before

    app.click_start()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [OFFICE_ADDRESS] * 8


# =============================================================================
# CLOSING DURING A RUN, AND THE LOG
# =============================================================================
@pytest.mark.parametrize(
    "answer", ["no", pytest.param("yes", marks=pins_today(gap="G10", closes_in="1.1", note="question 4"))]
)
def test_closing_during_a_run(answer, app, office, outlook, dialogs):
    """
    `yes` pins today's behaviour — G10; change only through the Brief: the window closes, and nobody stops the run or
    waits for the email in hand. `no` is sound: the window stays, and the run goes on. (What becomes of the run when the
    program itself ends, no check can show.)
    """
    import config

    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    (config.SESSIONS_DIR / config.SESSION_FILE).unlink(missing_ok=True)  # from 1.1 on a run saves one when it starts

    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, answer)
    has_closed = app.window.close()

    text = "Emails are still being sent. Are you sure you want to exit?\n\nProgress will be saved and can be resumed."
    assert boxes(dialogs) == [SEND_QUESTION, ("question", constants.TITLE_SENDING_IN_PROGRESS, text)]
    stays_open = answer == "no"
    assert has_closed is not stays_open
    assert app.window.auto_save_manager._timer.isActive() is stays_open
    session = app.session()
    if stays_open:
        assert session is None
        check_that_only_cancel_can_be_used(app)
    else:
        assert session is not None, "no session was saved at the close"
        assert session["excel_file_path"] == office.flow_list.as_posix()
        assert session["selected_recipients"] == ALL_EIGHT
    assert app.worker.isRunning()

    park.release()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)


@pins_today(gap="G112", closes_in="Change 9")
def test_log_lines_of_a_run(app):
    """
    Pins today's behaviour — G112; change only through the Brief: the log does not hold the subject. Otherwise feature
    F24: who was sent the email, who was not and why, and how the run ended.
    """
    app.ready_to_send()
    app.run_with_failures([1, 4])

    log = app.app_log()
    for end in (
        r"Send session started: \d{8}_\d{6}",
        r"Checkpoint: sent #1 to asha@example\.com",
        r"Checkpoint: failed #2 \(bharat@example\.com\): Error: made-up refusal",
        r"Batch complete: 6 sent, 2 failed, cancelled=False",
        r"Session complete: 6/8 sent, 2 failed",
    ):
        assert len([line for line in log if re.search(f" - {end}$", line)]) == 1, end
    assert [line for line in log if "GST return" in line] == []


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# Nine hold sound behaviour of the Send tab that no row of Sections 10.4 and 10.5 holds: every later version must keep
# it. The last two pin faults that came to light while this file was written: G205 and G206
# =============================================================================
@pytest.mark.parametrize("how", ["in one go", "cancelled and resumed"])
def test_only_ticked_clients_get_an_email(how, app, outlook, dialogs):
    """Feature F17, C3: three of the eight are ticked, the last one first: these three get theirs, in list order."""
    app.ready_to_send()
    app.tick([])
    for rows in ([6], [6, 4], [6, 4, 1]):
        app.tick(rows)
    app.open_send_tab()
    assert app.status_text() == "Ready: 3 emails to send"
    if how == "in one go":
        app.click_start()
    else:
        app.run_cancelled_after(1)
        app.click_resume()
    app.wait_run_end()

    question = ("question", constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 3 emails?")
    assert boxes(dialogs)[0] == question
    assert [as_handed(item) for item in outlook.items] == [flow_email(row) for row in (1, 4, 6)]
    record = app.run_record()
    assert (record["planned"], record["sent"]) == ([1, 4, 6], [1, 4, 6])


def test_summary_follows_the_ticks(app, office):
    """Feature F17: the red line comes with the first client who would go without a file, and goes with the last one."""
    delete_two_client_files(office)
    app.load_list(office.flow_list)
    app.set_attachments(client_folder=office.flow_folder)
    for rows, lines, has_red_line in (
        ([0, 6], ["Recipients: 2", "With attachments: 1", "⚠ 1 without attachments"], True),
        ([0], ["Recipients: 1", "With attachments: 1", "✓ All have attachments"], False),
        ([7], ["Recipients: 1", "With attachments: 0", "⚠ 1 without attachments"], True),
        ([], ["Recipients: 0", "With attachments: 0", ""], False),
    ):
        app.tick(rows)
        app.open_send_tab()
        assert app.before_sending() == lines
        assert app.send_tab.warning_frame.isHidden() is not has_red_line


def test_view_list_names_fifty_and_counts_the_rest(app, office, dialogs):
    """[Send] 2.5, no. 2: of 51 clients without a file View List names 50, and says that there is 1 more."""
    rows = [(1000 + number, f"Client {number}", f"client{number}@example.com") for number in range(1, 52)]
    app.load_list(office.write_list("fifty_one.xlsx", ["Client Code", "Client Name", "Email"], rows))
    for ticked, end in ((51, "\n50. client50@example.com\n\n... and 1 more"), (50, "\n50. client50@example.com\n")):
        app.tick(range(ticked))
        app.open_send_tab()
        dialogs.answer(constants.TITLE_RECIPIENTS_WITHOUT_ATTACHMENTS, "ok")
        app.send_tab.view_warnings_btn.click()
        assert boxes(dialogs)[-1][2].endswith(end)


def test_run_hides_resume_and_retry(app, outlook):
    """R33: both are on offer after a stop, and gone while the run goes on: nobody can click them a second time."""
    app.ready_to_send()
    app.run_stopped_by_three_failures()
    outlook.accept_everything()
    park = app.park_at_pause(1, next_run=True)
    app.click_resume()
    park.wait_until_reached()
    seen = what_a_person_sees(app)
    assert (seen["resume"], seen["retry"]) == ("hidden", "hidden")


def test_progress_is_shown_while_a_run_is_going(app, outlook):
    """Feature F17: whose email is going out now, how many have gone, and how long it will take."""
    app.ready_to_send()
    bar = app.send_tab.progress_log.progress_bar
    assert bar.isHidden()
    first, park, fifth = outlook.hold_send(1), app.park_at_pause(3), outlook.hold_send(5)
    app.click_start()
    first.wait_until_reached()
    assert app.status_text() == "Sending to asha@example.com (1/8)…"
    assert (app.progress_summary(), bar.isHidden()) == ("Progress: 0/8 (0%)", False)

    first.release()
    park.wait_until_reached()
    # ASSUMPTION(28-12-2026): some time has passed since the click, for the clock of Python 3.13 and later counts parts
    # of a millisecond. The app leaves the time that is left out when none has
    assert re.fullmatch(r"Sending: 3/8 — about \d+s left", app.status_text())
    assert app.progress_summary() == "Progress: 3/8 (38%)"
    assert (bar.isHidden(), bar.value(), bar.maximum()) == (False, 3, 8)

    park.release()
    fifth.wait_until_reached()
    assert app.status_text() == "Sending to eshan@example.com (5/8)…"
    assert app.progress_summary() == "Progress: 4/8 (50%)"
    fifth.release()
    app.wait_run_end()
    assert bar.isHidden()


def test_copy_log_takes_the_whole_list(app):
    """
    Copy Log, which the staff note leans on after a stopped run, puts every line of the list on the clipboard, with its
    time. Clear empties the list and nothing else: the run can still be resumed.
    """
    from PyQt5.QtWidgets import QApplication

    app.ready_to_send()
    app.run_stopped_by_three_failures()
    lines, record = app.progress_lines(), app.run_record()
    app.send_tab.progress_log.copy_btn.click()
    on_the_clipboard = QApplication.clipboard().text().splitlines()
    assert [re.sub(r"^\[\d\d:\d\d:\d\d\]", "at its time:", line) for line in on_the_clipboard] == [
        f"at its time: {line}" for line in lines
    ]

    app.send_tab.progress_log.clear_btn.click()
    assert (app.progress_lines(), app.progress_summary()) == ([], "Ready")
    assert app.run_record() == record
    assert what_a_person_sees(app)["resume"] == "Resume Previous"


@pytest.mark.parametrize("button", ["resume", "retry"])
def test_mailbox_chosen_after_a_run_is_used(button, app, outlook):
    """R36: Resume and Retry send from the mailbox that stands in the box at their click, not from that of Start."""
    outlook.accounts = list(TWO_MAILBOXES)
    app.ready_to_send()
    if button == "resume":
        app.run_cancelled_after(2)
    else:
        app.run_with_failures()
        outlook.accept_everything()
    handed_before = len(outlook.items)
    app.choose_mailbox(SECOND_ADDRESS)
    app.click_resume() if button == "resume" else app.click_retry()
    app.wait_run_end()

    waiting = [2, 3, 4, 5, 6, 7] if button == "resume" else [1, 4]
    assert [as_handed(item) for item in outlook.items[handed_before:]] == [flow_email(row) for row in waiting]
    assert mailboxes_used(outlook) == [OFFICE_ADDRESS] * handed_before + [SECOND_ADDRESS] * len(waiting)


def test_refresh_offers_a_new_mailbox(app, outlook):
    """Feature F16: a mailbox that Outlook has got since the app was started is offered after a Refresh, and works."""
    app.ready_to_send()
    outlook.accounts.append(constants.SECOND_MAILBOX)
    app.refresh_mailboxes()
    assert mailboxes_offered(app) == ["office@example.com (Office)", "second@example.com (Second)"]
    app.choose_mailbox(SECOND_ADDRESS)
    app.click_start()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [SECOND_ADDRESS] * 8


def test_finished_run_is_not_offered_again(app):
    """R33: when everybody has the email nothing is left to resume or retry, now, at a new visit or after a restart."""
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    app.open_send_tab()  # version 1.8.0 offers Resume here, in the middle of the run (G43); the end takes it away
    check_that_only_cancel_can_be_used(app)
    park.release()
    app.wait_run_end()
    assert what_a_person_sees(app) == READY
    app.open_send_tab()
    assert what_a_person_sees(app) == READY

    app = app.restart("yes")
    app.open_send_tab()
    assert what_a_person_sees(app) == READY
    assert app.status_text() == "Ready: 8 emails to send"
    # From 1.1 on a list that arrives empties the progress list; whether before the connection or after it is chance
    assert [line for line in app.progress_lines() if line != CONNECTED_LINE] == []


@pins_today(gap="G205", closes_in="Change 8")
def test_mailbox_without_an_address_is_passed_over(app, outlook, dialogs):
    """
    Pins today's behaviour — G205; change only through the Brief: a mailbox for which Outlook gives no address can be
    chosen, but every email goes from the first one, and neither the screen nor the log says so.
    """
    outlook.accounts = [constants.OFFICE_MAILBOX, ("Local", "")]
    app.ready_to_send()
    assert mailboxes_offered(app) == ["office@example.com (Office)", " (Local)"]
    app.choose_mailbox("")
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == ADDRESSES
    assert mailboxes_used(outlook) == [OFFICE_ADDRESS] * 8
    assert app.buttons()["mailbox"]["text"] == " (Local)"
    assert app.run_record()["account"] == ""
    assert boxes(dialogs) == [SEND_QUESTION, ALL_SENT_BOX]
    assert app.progress_lines() == LINES_OF_A_FULL_RUN
    assert warnings_in_the_log(app) == []


@pins_today(gap="G206", closes_in="1.1", note="question 2")
def test_run_begun_during_a_test_email(app, outlook):
    """
    Pins today's behaviour — G206; change only through the Brief: while a test email is still going out, only its own
    button is off; Start can be clicked, and when that email ends, the status line says `Ready` in the middle of the run
    (G40 the other way round).
    """
    app.ready_to_send()
    hold = outlook.hold_send(1)
    app.click_test_email()
    hold.wait_until_reached()
    assert app.status_text() == "Sending test email..."
    assert what_a_person_sees(app) == READY | {"test": "greyed out: 📧 Send Test Email First"}
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    assert outlook.sent_to() == ADDRESSES[:2]

    hold.release()
    app.wait_test_email_end()
    assert app.status_text() == "Ready: 8 emails to send"
    assert app.worker.isRunning()
    check_that_only_cancel_can_be_used(app)
    park.release()
    app.wait_run_end()
    assert outlook.sent_to() == [OFFICE_ADDRESS, *ADDRESSES]
