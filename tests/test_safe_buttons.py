"""
FILE: tests/test_safe_buttons.py

PURPOSE: What the four send buttons ask before they send, what they send, when the session is saved, and that a run in
         Preview mode never counts as sent (sub-phase 1.1; its plan, Section 10.4).

CONTAINS:
- the clients of the made-up office, the email each of them gets, and what several checks need
- the checks of Section 10.4, in its order:
    questions         — Resume Previous and Retry Failed ask first, and a No changes nothing
    what is sent      — the list, ticks, letter, files and Universal BCC as they stand at the click
    the saved session — saved first and last, and never in between
    Preview mode      — it opens emails, leaves every record alone, and never says that it has sent anything
- six checks that Section 10.4 does not name, and that say so: Retry counts those who failed before a Resume, and stays
  there when nobody fails in it (8.6); a run that has gone on elsewhere is not continued (P68); a click keeps its emails
  while its question stands open (8.6); the pointer says that the app is busy (P53); the two locks that keep a run in
  Preview mode out of the record (8.6)

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`, `data_folder`
- tests/support/    → the driver of the window, the pretend Outlook, the made-up office, the golden emails
- the app itself    → each module is loaded inside a check, never at the top of this file

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- Two beginnings come again and again. "Waiting" is a run that was cancelled after two emails: rows 0 and 1 have
  theirs, rows 2 to 7 wait for Resume Previous. "Failed" is a run in which Outlook has refused rows 1 and 4 and takes
  them now: they wait for Retry Failed. A third one, a run that has stopped itself, leaves both buttons: rows 0 and 1
  sent, 2 to 4 failed, 5 to 7 waiting.
- Words a person sees are typed here as Section 7 of the plan has them. They are never taken from the app.
- "Record" is what the app has saved about a run (app.run_record()). "As before, byte for byte" means the files
  themselves.
- The marker pins_today stands where a check leans on a known fault that a later repair takes away: then it changes too.

CHANGE LOG:
| Date       | Change  | Why                                                                                  |
|------------|---------|--------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1, step .2: written before the code, from the plan and the Brief         |
|            |         | (Change 1 (a), (c), (g), (k), (l); Q24 to Q37; C4 extended, C16, C18, C31, C33)      |
| 02-01-2027 | Changed | The coverage pass: three rules had no check that could notice their loss (P53; whom  |
|            |         | Retry counts; each of two locks alone); is_preview_run() is asked when the tick is   |
|            |         | gone; a session that cannot be saved at the end may leave more than one line         |
| 02-01-2027 | Changed | Step .4, dispute D1: one check more, for a Resume in which nobody fails              |
| 02-01-2027 | Changed | Step .8: corrections made during a run must be in the session that is saved at its   |
|            |         | end, however it ends (Codex's review, 8). And what steps .6 and .7 have added to the |
|            |         | plan: a run in Preview mode that breaks off, the signs in front of its lines, a run  |
|            |         | that has gone on elsewhere (P68)                                                     |
"""

# Group 1: Python standard library
import re
from collections.abc import Callable, Iterable
from datetime import datetime
from pathlib import Path
from typing import Any, NamedTuple, NoReturn

# Group 2: Third-party libraries
import pytest

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness
from support.dialog_guard import DialogGuard
from support.dummy_office import DummyOffice
from support.fake_outlook import NEVER_ASSIGNED, FakeMailItem, FakeOutlook, plain_text
from support.fence import fingerprint
from support.golden_emails import HANDED, differences_from, golden_entries


# =============================================================================
# THE CLIENTS, AND THE EMAIL EACH OF THEM GETS (plan of 0.1, 9.1)
# =============================================================================
class Client(NamedTuple):
    """One row of the flow list, in the order of its headings."""

    code: int
    name: str
    address: str


class Handed(NamedTuple):
    """One email as Outlook was handed it, and as the client finds it."""

    to: str
    subject: str
    letter: str
    files: list[str]


HEADINGS = ("Client Code", "Client Name", "Email")
FLOW_CLIENTS = (
    Client(201, "Asha Traders", "asha@example.com"),
    Client(202, "Bharat Steels", "bharat@example.com"),
    Client(203, "Chandra Motors", "chandra@example.com"),
    Client(204, "Deepak Textiles", "deepak@example.com"),
    Client(205, "Eshan Foods", "eshan@example.com"),
    Client(206, "Farida Exports", "farida@example.com"),
    Client(207, "Gopal Agencies", "gopal@example.com"),
    Client(208, "Harsha Pharma", "harsha@example.com"),
)
ALL_EIGHT = list(range(8))
WAITING_ROWS = [2, 3, 4, 5, 6, 7]  # after a run that was cancelled after two emails
FAILED_ROWS = [1, 4]  # after a run in which Outlook has refused these two

OFFICE_ADDRESS, SECOND_ADDRESS = constants.OFFICE_MAILBOX[1], constants.SECOND_MAILBOX[1]
RECORDS, OLD_RECORDS = "records@example.com", "old.records@example.com"

# Another letter, for the checks in which somebody corrects it
NEW_SUBJECT = "GST papers for {Client Name}"
NEW_LETTER = "<p>Dear {Client Name},</p><p>Your papers are attached. Client code: {Client Code}.</p>"


def flow_email(client: Client) -> Handed:
    """What a client gets in the flow campaign: the own letter, the notice for everyone and the own file."""
    letter = f"Dear {client.name},\nYour return is attached. Client code: {client.code}."
    return Handed(
        client.address, f"GST return for {client.name}", letter, ["Office_Notice.pdf", f"{client.code}_GSTR3B.pdf"]
    )


def with_the_notice_alone(client: Client) -> Handed:
    """The same email for a client without a file of its own, or while the client files are switched off."""
    return flow_email(client)._replace(files=["Office_Notice.pdf"])


def flow_emails(rows: Iterable[int]) -> list[Handed]:
    """The emails of these rows of the flow list, in this order."""
    return [flow_email(FLOW_CLIENTS[row]) for row in rows]


def with_the_new_letter(client: Client) -> Handed:
    """The same email once NEW_SUBJECT and NEW_LETTER stand on the Compose tab."""
    letter = f"Dear {client.name},\nYour papers are attached. Client code: {client.code}."
    return flow_email(client)._replace(subject=f"GST papers for {client.name}", letter=letter)


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
def as_the_client_finds_it(item: FakeMailItem) -> Handed:
    """One email of the pretend Outlook, without what no client sees."""
    return Handed(item.to, item.subject, item.body_text, [file["name"] for file in item.attachments])


def sent(outlook: FakeOutlook, since: int = 0) -> list[Handed]:
    """Every email that was really sent, from the `since`-th one the app has created; one sent twice is there twice."""
    return [as_the_client_finds_it(item) for item in outlook.items[since:] for _ in range(item.send_count)]


def opened(outlook: FakeOutlook, since: int = 0) -> list[Handed]:
    """The same for the emails that were only opened in Outlook (Preview mode): no client gets them."""
    return [as_the_client_finds_it(item) for item in outlook.items[since:] for _ in range(item.display_count)]


def boxes(dialogs: DialogGuard, since: int = 0) -> list[tuple[str, str]]:
    """The title and the text of every box, from the `since`-th one on."""
    return [(box.title, box.text) for box in dialogs.shown[since:]]


def on_offer(app: AppHarness) -> list[str]:
    """What stands on Resume Previous and on Retry Failed, of each that a person could click now."""
    buttons = app.buttons()
    return [button["text"] for button in (buttons["resume"], buttons["retry"]) if button["shown"] and button["enabled"]]


def what_stands_there(app: AppHarness) -> dict[str, Any]:
    """Everything the Send tab shows: its status line, the summary, the progress list and all buttons."""
    return {
        "status": app.status_text(),
        "summary": app.before_sending(),
        "lines": app.progress_lines(),
        "done": app.progress_summary(),
        "buttons": app.buttons(),
    }


def saved_files(data_folder: Path, but_not: tuple[str, ...] = ("logs/",)) -> dict[str, tuple[int, str]]:
    """Every file the app has saved, by size and content, without the log: equal means equal byte for byte."""
    return {name: mark for name, mark in fingerprint(data_folder).items() if not name.startswith(but_not)}


def session_file() -> Path:
    """Where the session is saved."""
    import config

    return config.SESSIONS_DIR / config.SESSION_FILE


def raise_a_made_up_error(*_arguments: Any, **_named: Any) -> NoReturn:
    """Stands in the place of a function of the sender: an error that belongs to no single email."""
    raise RuntimeError("made-up error")


def start_as_people_write_it(app: AppHarness) -> str:
    """When the saved run was started, such as `28-12-2026 at 22:08`: read from its file, which 1.2 is to replace."""
    return f"{datetime.fromisoformat(app.checkpoint()['started_at']):%d-%m-%Y at %H:%M}"


def leave_somebody(app: AppHarness, button: str) -> list[int]:
    """
    Before a click on "resume" a run that was cancelled after two emails; before one on "retry" a run with two failures,
    which Outlook would take now; before any other nothing. Gives back the rows that this button then reaches.
    """
    if button == "resume":
        app.run_cancelled_after(2)
        return WAITING_ROWS
    if button == "retry":
        app.run_with_failures(FAILED_ROWS)
        app.outlook.accept_everything()
        return FAILED_ROWS
    return ALL_EIGHT


def click(app: AppHarness, button: str, answer: str | None = "yes") -> None:
    """A click on "start", "resume", "retry" or "test email", with the answer to its question."""
    clicks = {
        "start": app.click_start, "resume": app.click_resume, "retry": app.click_retry,
        "test email": app.click_test_email,
    }
    clicks[button](answer=answer)


def type_another_letter(app: AppHarness) -> None:
    """
    Types NEW_SUBJECT and NEW_LETTER into their boxes, and nothing else: the window takes a letter over a moment after
    the last key, by a short clock, and app.compose() would let that clock fire.
    """
    tab = app.window.tab_compose
    tab.set_subject_template(NEW_SUBJECT)
    tab.set_body_template(NEW_LETTER)
    assert tab._change_timer.isActive(), "the window has taken the letter over already, so this would prove nothing"


# =============================================================================
# QUESTIONS: RESUME PREVIOUS AND RETRY FAILED ASK FIRST
# =============================================================================
@pytest.mark.parametrize(
    "button, mode, title, question",
    [
        pytest.param(
            "resume",
            "send",
            constants.TITLE_CONFIRM_RESUME,
            "Send 6 emails to the clients who are still waiting?\n\n"
            "This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, deepak@example.com, eshan@example.com and 3 more",
            id="resume-send",
        ),
        pytest.param(
            "retry",
            "send",
            constants.TITLE_CONFIRM_RETRY,
            "Send 2 emails again, to the clients whose email failed?\n\nbharat@example.com, eshan@example.com",
            id="retry-send",
        ),
        pytest.param(
            "resume",
            "display",
            constants.TITLE_CONFIRM_RESUME,
            "Open 6 emails in Outlook, for the clients who are still waiting? Nothing is sent, and they stay waiting."
            "\n\nIf you send some of them yourself from Outlook, this app does not note it.",
            id="resume-display",
        ),
        pytest.param(
            "retry",
            "display",
            constants.TITLE_CONFIRM_RETRY,
            "Open 2 emails in Outlook, for the clients whose email failed? Nothing is sent, and they stay waiting."
            "\n\nIf you send some of them yourself from Outlook, this app does not note it.",
            id="retry-display",
        ),
    ],
)
def test_question_before_resume_and_retry(button, mode, title, question, app, outlook, dialogs):
    """
    C4 (extended), Change 1 (a): the question says how many emails, to whom and since when, or that nothing is sent; and
    exactly the clients it speaks of are then handed their email, or have it opened. (Up to version 1.8.0: G2.)
    """
    app.ready_to_send()
    rows = leave_somebody(app, button)
    start = start_as_people_write_it(app)
    app.set_preview_mode(mode == "display")
    boxes_before, items_before = len(dialogs.shown), len(outlook.items)

    click(app, button)

    assert boxes(dialogs, boxes_before) == [(title, question.format(start=start))]
    if mode == "send":
        app.wait_run_end()
        assert (sent(outlook, items_before), opened(outlook)) == (flow_emails(rows), [])
    else:
        app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
        assert (sent(outlook, items_before), opened(outlook)) == ([], flow_emails(rows))


@pytest.mark.parametrize(
    "button, mode, title, question",
    [
        pytest.param(
            "start", "send", constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?", id="start-send"
        ),
        pytest.param(
            "start",
            "display",
            constants.TITLE_CONFIRM_DISPLAY,
            "Open 8 emails in Outlook? Nothing is sent.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="start-display",
        ),
        pytest.param(
            "resume",
            "send",
            constants.TITLE_CONFIRM_RESUME,
            "Send 3 emails to the clients who are still waiting?\n\n"
            "This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: farida@example.com, gopal@example.com, harsha@example.com",
            id="resume-send",
        ),
        pytest.param(
            "resume",
            "display",
            constants.TITLE_CONFIRM_RESUME,
            "Open 3 emails in Outlook, for the clients who are still waiting? Nothing is sent, and they stay waiting."
            "\n\nIf you send some of them yourself from Outlook, this app does not note it.",
            id="resume-display",
        ),
        pytest.param(
            "retry",
            "send",
            constants.TITLE_CONFIRM_RETRY,
            "Send 3 emails again, to the clients whose email failed?\n\n"
            "chandra@example.com, deepak@example.com, eshan@example.com",
            id="retry-send",
        ),
        pytest.param(
            "retry",
            "display",
            constants.TITLE_CONFIRM_RETRY,
            "Open 3 emails in Outlook, for the clients whose email failed? Nothing is sent, and they stay waiting."
            "\n\nIf you send some of them yourself from Outlook, this app does not note it.",
            id="retry-display",
        ),
    ],
)
def test_no_changes_nothing(button, mode, title, question, app, outlook, dialogs, data_folder):
    """
    C4 (extended), point 178: a run has stopped itself, so both buttons stand there. After a No to any of the three the
    record, the session, the buttons, the lines and the status line are as before, and nothing was started.
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures()
    start = start_as_people_write_it(app)
    app.save_session()  # so that version 1.8.0 has a session to lose as well
    app.set_preview_mode(mode == "display")
    boxes_before, items_before, worker_before = len(dialogs.shown), len(outlook.items), app.worker
    seen_before, saved_before = what_stands_there(app), saved_files(data_folder)
    assert on_offer(app) == ["Resume Previous", "↻ Retry 3 Failed"]

    click(app, button, answer="no")

    assert boxes(dialogs, boxes_before) == [(title, question.format(start=start))]
    assert app.worker is worker_before, "a run was started"
    assert len(outlook.items) == items_before
    assert what_stands_there(app) == seen_before
    assert saved_files(data_folder) == saved_before


def test_question_comes_every_time(app, outlook, dialogs):
    """C4 (extended): a Yes counts for one click: Resume is cancelled, and the next Resume asks again, for one less."""
    app.ready_to_send()
    app.run_cancelled_after(2)
    start = start_as_people_write_it(app)
    boxes_before = len(dialogs.shown)

    park = app.park_at_pause(1, next_run=True)
    app.click_resume()
    park.wait_until_reached()
    app.click_cancel()
    park.release()
    app.wait_run_end(box=None)
    app.click_resume()
    app.wait_run_end()

    assert [box for box in boxes(dialogs, boxes_before) if box[0] == constants.TITLE_CONFIRM_RESUME] == [
        (
            constants.TITLE_CONFIRM_RESUME,
            "Send 6 emails to the clients who are still waiting?\n\n"
            f"This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, deepak@example.com, eshan@example.com and 3 more",
        ),
        (
            constants.TITLE_CONFIRM_RESUME,
            "Send 5 emails to the clients who are still waiting?\n\n"
            f"This run was started on {start}. Sent so far: 3 of 8.\n"
            "Next: deepak@example.com, eshan@example.com, farida@example.com and 2 more",
        ),
    ]
    assert sent(outlook) == flow_emails(ALL_EIGHT)


@pytest.mark.parametrize(
    "button, its_row, its_address, question",
    [
        pytest.param(
            "resume",
            None,
            None,
            "Send 4 emails to the clients who are still waiting?\n\n"
            "This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, eshan@example.com, farida@example.com and 1 more\n\n"
            "Attention: 6 clients are still waiting, but only 4 of them are ticked in the list on the screen. "
            "The other 2 would get no email.",
            id="resume-an address each",
        ),
        pytest.param(
            "resume",
            4,
            "chandra@example.com",
            "Send 4 emails to the clients who are still waiting?\n\n"
            "This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, chandra@example.com, farida@example.com and 1 more\n\n"
            "Attention: 6 clients are still waiting, but only 4 of them are ticked in the list on the screen. "
            "The other 2 would get no email.",
            id="resume-two clients with one address",
        ),
        pytest.param(
            "resume",
            2,
            "chandra@example.com; chandra.two@example.com",
            "Send 4 emails to the clients who are still waiting?\n\n"
            "This run was started on {start}. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com; chandra.two@example.com, eshan@example.com, farida@example.com and 1 more\n\n"
            "Attention: 6 clients are still waiting, but only 4 of them are ticked in the list on the screen. "
            "The other 2 would get no email.",
            id="resume-one client with two addresses",
        ),
        pytest.param(
            "retry",
            None,
            None,
            "Send 1 email again, to the client whose email failed?\n\nbharat@example.com\n\n"
            "Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
            id="retry-an address each",
        ),
        pytest.param(
            "retry",
            4,
            "bharat@example.com",
            "Send 1 email again, to the client whose email failed?\n\nbharat@example.com\n\n"
            "Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
            id="retry-two clients with one address",
        ),
        pytest.param(
            "retry",
            1,
            "bharat@example.com; bharat.two@example.com",
            "Send 1 email again, to the client whose email failed?\n\nbharat@example.com; bharat.two@example.com\n\n"
            "Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
            id="retry-one client with two addresses",
        ),
    ],
)
def test_question_says_who_is_not_ticked(button, its_row, its_address, question, app, office, outlook, dialogs):
    """
    C4 (extended), Q23: some of the clients who are left are not ticked any more. The question says how many would get
    no email, and counts clients, never addresses; after a Yes only the ticked ones get theirs.
    """
    clients = list(FLOW_CLIENTS)
    if its_row is not None:
        clients[its_row] = clients[its_row]._replace(address=its_address)
        office.write_list(constants.FLOW_LIST, HEADINGS, clients)
    app.ready_to_send()
    rows = leave_somebody(app, button)
    start = start_as_people_write_it(app)
    ticked = [0, 1, 2, 4, 5, 7] if button == "resume" else [0, 1, 2, 3, 5, 6, 7]
    app.tick(ticked)
    app.open_send_tab()
    boxes_before, items_before = len(dialogs.shown), len(outlook.items)

    click(app, button)

    title = constants.TITLE_CONFIRM_RESUME if button == "resume" else constants.TITLE_CONFIRM_RETRY
    assert boxes(dialogs, boxes_before) == [(title, question.format(start=start))]
    app.wait_run_end()
    assert sent(outlook, items_before) == [flow_email(clients[row]) for row in rows if row in ticked]


def test_retry_with_nobody_ticked_keeps_its_button(app, outlook, dialogs, data_folder):
    """
    P56: none of the two failed clients is ticked. Retry says so, sends nothing and stays: it is the only note of these
    clients. Once they are ticked it reaches both.
    """
    app.ready_to_send()
    app.run_with_failures()
    outlook.accept_everything()
    app.tick([0, 2])
    app.open_send_tab()
    boxes_before, items_before, worker_before = len(dialogs.shown), len(outlook.items), app.worker
    saved_before = saved_files(data_folder)

    dialogs.answer(constants.TITLE_NOTHING_TO_RETRY, "ok")
    app.click_retry(answer=None)

    assert boxes(dialogs, boxes_before) == [
        (
            constants.TITLE_NOTHING_TO_RETRY,
            "None of the clients whose email failed is ticked in the list on the screen.\n\n"
            "If they are still in the list, tick them on the Recipients tab and click Retry again.",
        )
    ]
    assert app.worker is worker_before, "a run was started"
    assert on_offer(app) == ["↻ Retry 2 Failed"]
    assert saved_files(data_folder) == saved_before

    app.tick([1, 4])
    app.open_send_tab()
    app.click_retry()
    app.wait_run_end()
    assert sent(outlook, items_before) == flow_emails([1, 4])


def test_retry_counts_those_who_failed_before_a_resume(app, outlook, dialogs):
    """
    8.6, Q34 (not in the plan's table): Bharat's email fails, the run is cancelled, he is unticked, and Resume goes on
    with it. Both he and Eshan, whose email fails then, are behind Retry, and its question says that he is not ticked:
    nobody whose email failed falls out without a word.
    """
    app.ready_to_send()
    outlook.refuse("bharat@example.com")
    app.run_cancelled_after(3)
    app.tick([0, 2, 3, 4, 5, 6, 7])
    outlook.refuse("eshan@example.com")
    app.click_resume()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    assert on_offer(app) == ["↻ Retry 2 Failed"]

    boxes_before = len(dialogs.shown)
    app.click_retry(answer="no")
    assert boxes(dialogs, boxes_before) == [
        (
            constants.TITLE_CONFIRM_RETRY,
            "Send 1 email again, to the client whose email failed?\n\neshan@example.com\n\n"
            "Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
        )
    ]


@pytest.mark.pins_today(gap="G44", closes_in="1.2")
@pytest.mark.parametrize("when", ["in the same sitting", "after a restart"])
def test_retry_stays_when_nobody_fails_in_the_resume(when, app, outlook):
    """
    8.6, BH1, Q34 (not in the plan's table; dispute D1): the app has stopped itself after three failures, and in the
    Resume that goes on with this run every email goes out. The three are behind Retry all the same, and they are the
    ones the app names before another list is opened; by Retry they get their email, and so everybody has exactly one.
    (Pins today's behaviour in passing — G44; change only through the Brief: from 1.2 on the box behind this Resume is
    no longer `Complete`.)
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures()
    outlook.accept_everything()
    if when == "after a restart":
        app = app.restart("yes")
        app.open_send_tab()

    app.click_resume()
    app.wait_run_end()
    assert on_offer(app) == ["↻ Retry 3 Failed"]
    assert app.send_tab.get_failed_clients() == ["chandra@example.com", "deepak@example.com", "eshan@example.com"]

    app.click_retry()
    app.wait_run_end()
    assert sent(outlook) == flow_emails([0, 1]) + flow_emails([5, 6, 7]) + flow_emails([2, 3, 4])
    assert on_offer(app) == []


def test_run_that_has_gone_on_elsewhere_is_not_continued(app, outlook, dialogs):
    """
    P68, C3 (not in the plan's table): until Change 9 all PCs share the saved progress of a run. While the question of
    Resume stands open, another PC goes on with this run and sends to the next two clients. After the Yes nothing is
    sent, or these two would get their email twice; the next click asks anew, about the four who are left then.
    (Hangs on data/checkpoint.py, which 1.2 replaces.)
    """
    from data.checkpoint import CheckpointManager

    app.ready_to_send()
    app.run_cancelled_after(2)

    def another_pc_goes_on() -> None:
        """What the app on that PC notes down: rows 2 and 3 have their email now."""
        progress = CheckpointManager()
        progress.resume_session()
        progress.record_success(2)
        progress.record_success(3)
        progress.suspend_session()

    worker_before = app.worker
    dialogs.answer(constants.TITLE_CONFIRM_RESUME, "yes", meanwhile=another_pc_goes_on)
    dialogs.answer(constants.TITLE_RESUME_FAILED, "ok")
    app.click_resume(answer=None)
    assert app.worker is worker_before, "the run goes on, also to the two who have their email already"
    assert on_offer(app) == ["Resume Previous"]

    boxes_before = len(dialogs.shown)
    app.click_resume()
    app.wait_run_end()
    question = boxes(dialogs, boxes_before)[0][1]
    assert question.startswith("Send 4 emails to the clients who are still waiting?\n\n")
    assert sent(outlook) == flow_emails([0, 1, 4, 5, 6, 7])


def test_start_asks_as_before(app, dialogs):
    """C4, Section 7.2: before a real run Start asks in the words it always had, once."""
    app.ready_to_send()
    app.click_start()
    app.wait_run_end()

    questions = [(box.title, box.text) for box in dialogs.shown if box.kind == "question"]
    assert questions == [(constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?")]


# =============================================================================
# WHAT IS SENT: WHAT STANDS ON THE SCREEN AT THE CLICK
# =============================================================================
# The office has saved the flow list once more: every client has another name, and a ninth has come, without a file
LIST_SAVED_AGAIN = (
    *(client._replace(name=f"{client.name} Ltd") for client in FLOW_CLIENTS),
    Client(209, "Ishan Paints Ltd", "ishan@example.com"),
)


def add_the_notice(app: AppHarness, office: DummyOffice) -> None:
    """The notice becomes the file for everyone, on the Attachments tab."""
    app.set_attachments([office.notice_file])


def tick_three_clients(app: AppHarness, _office: DummyOffice) -> None:
    """Of the eight only rows 3, 4 and 6 stay ticked."""
    app.tick([3, 4, 6])


def read_the_list_anew(app: AppHarness, office: DummyOffice) -> None:
    """
    The office saves the flow list once more, and Refresh reads it. The Send tab does not hear of it: the signal by
    which the window makes that tab anew after a reading (P58) is cut off, so only the click can know the new list.
    """
    office.write_list(constants.FLOW_LIST, HEADINGS, LIST_SAVED_AGAIN)
    app.window.tab_excel.reading_ended.disconnect()
    app.refresh_list()


class Change(NamedTuple):
    """One change made while the Send tab is in front, and what must be handed over after it."""

    make: Callable[[AppHarness, DummyOffice], None]
    clients: tuple[Client, ...]  # the list on the screen afterwards
    ticked: list[int]  # the rows that are ticked then
    email: Callable[[Client], Handed]  # what a client gets then
    summary: list[str]  # the Pre-Send Summary


CHANGES = {
    "letter": Change(
        lambda app, _office: type_another_letter(app),
        FLOW_CLIENTS,
        ALL_EIGHT,
        with_the_new_letter,
        ["Recipients: 8", "With attachments: 8", "✓ All have attachments"],
    ),
    "file for everyone": Change(
        add_the_notice,
        FLOW_CLIENTS,
        ALL_EIGHT,
        with_the_notice_alone,
        ["Recipients: 8", "With attachments: 8", "✓ All have attachments"],
    ),
    "ticks": Change(
        tick_three_clients,
        FLOW_CLIENTS,
        [3, 4, 6],
        flow_email,
        ["Recipients: 3", "With attachments: 3", "✓ All have attachments"],
    ),
    "list": Change(
        read_the_list_anew,
        LIST_SAVED_AGAIN,
        list(range(9)),
        lambda client: with_the_notice_alone(client) if client.code == 209 else flow_email(client),
        ["Recipients: 9", "With attachments: 9", "✓ All have attachments"],
    ),
}


@pytest.mark.parametrize("what", CHANGES)
@pytest.mark.parametrize("button", ["start", "resume", "retry", "test email"])
def test_buttons_send_what_is_on_the_screen(button, what, app, office, outlook, dialogs):
    """
    C31, Q25 (G48): the Send tab is in front with its emails when the letter, the files, the ticks or the list change.
    It is not opened again, and yet each button asks about, shows and sends what stands on the screen at the click.
    """
    change = CHANGES[what]
    app.ready_to_send()
    if what == "file for everyone":  # nobody has any file before: so the summary can show that one has come
        app.set_attachments([])
        app.switch_files(client_files=False)
        app.open_send_tab()
        assert app.before_sending() == ["Recipients: 8", "With attachments: 0", "⚠ 8 without attachments"]
    left = leave_somebody(app, button)
    boxes_before, items_before = len(dialogs.shown), len(outlook.items)

    emails_before = app.emails()
    change.make(app, office)
    assert [id(email) for email in app.emails()] == [id(email) for email in emails_before], (
        "the Send tab has put its emails together already, so the click would prove nothing"
    )
    click(app, button)

    rows = {"start": change.ticked, "test email": change.ticked[:1]}.get(
        button, [row for row in change.ticked if row in left]
    )
    expected = [change.email(change.clients[row]) for row in rows]
    if button == "test email":
        app.wait_test_email_end()
        expected = [email._replace(to=OFFICE_ADDRESS, subject=f"[TEST] {email.subject}") for email in expected]
    else:
        app.wait_run_end()
    assert sent(outlook, items_before) == expected
    assert app.before_sending() == change.summary
    line = {
        "start": f"Are you sure you want to send {len(rows)} emails?",
        "resume": f"Send {len(rows)} emails to the clients who are still waiting?",
        "retry": "Send 1 email again, to the client whose email failed?" if what == "ticks" else
        "Send 2 emails again, to the clients whose email failed?",
        "test email": f"Subject: {expected[0].subject}...",
    }[button]
    assert line in boxes(dialogs, boxes_before)[0][1].splitlines()


@pytest.mark.parametrize("button", ["start", "resume", "retry", "test email"])
def test_click_keeps_its_emails_while_its_question_stands_open(button, app, outlook, dialogs):
    """
    C31, Section 8.6 (not in the plan's table): while the question stands open the Send tab is given other emails, as
    when a reading ends (P58). After the Yes exactly those go out that the click has put together.
    """
    app.ready_to_send()
    rows = leave_somebody(app, button)
    items_before = len(outlook.items)
    title = {
        "start": constants.TITLE_CONFIRM_SEND, "resume": constants.TITLE_CONFIRM_RESUME,
        "retry": constants.TITLE_CONFIRM_RETRY, "test email": constants.TITLE_SEND_TEST_EMAIL,
    }[button]

    dialogs.answer(title, "yes", meanwhile=lambda: app.send_tab.set_emails([]))
    click(app, button, answer=None)

    if button == "test email":
        app.wait_test_email_end()
        [asha] = flow_emails([0])
        assert sent(outlook) == [asha._replace(to=OFFICE_ADDRESS, subject=f"[TEST] {asha.subject}")]
        return
    app.wait_run_end()
    assert sent(outlook, items_before) == flow_emails(rows)


@pytest.mark.parametrize("when", ["the tab is opened", "start is clicked"])
def test_pointer_is_busy_while_the_emails_are_put_together(when, app, dialogs, monkeypatch):
    """
    P53 (not in the plan's table; G95): with a long list this takes a while, and the window stands still. Meanwhile the
    pointer says that the app is busy; when the question comes, or the tab is there, it is the usual one again.
    """
    from core.email_builder import EmailBuilder
    from PyQt5.QtCore import Qt
    from PyQt5.QtWidgets import QApplication

    def is_busy() -> bool:
        """Whether a person sees the pointer of a busy program, over the whole app or over the tab in front."""
        pointer = QApplication.overrideCursor() or app.window.tab_widget.currentWidget().cursor()
        return pointer.shape() in (Qt.WaitCursor, Qt.BusyCursor)

    app.ready_to_send()
    genuine, seen = EmailBuilder.build_email, []

    def build_and_look(*arguments: Any, **named: Any) -> Any:
        """In the place of the function that makes one email."""
        seen.append(is_busy())
        return genuine(*arguments, **named)

    monkeypatch.setattr(EmailBuilder, "build_email", build_and_look)
    if when == "the tab is opened":
        app.open_send_tab()
    else:
        dialogs.answer(constants.TITLE_CONFIRM_SEND, "no", meanwhile=lambda: seen.append(is_busy()))
        app.click_start(answer=None)
        assert seen.pop() is False, "the pointer is still that of a busy program while the question stands there"
    assert seen == [True] * 8
    assert not is_busy()


@pytest.mark.parametrize("button", ["start", "resume", "retry"])
@pytest.mark.parametrize(
    "in_the_box_before, in_the_box_now",
    [
        pytest.param("", RECORDS, id="typed last"),
        pytest.param(OLD_RECORDS, "", id="emptied"),
        pytest.param(OLD_RECORDS, RECORDS, id="replaced"),
    ],
)
def test_universal_bcc_as_it_stands_at_the_click(in_the_box_before, in_the_box_now, button, app, outlook):
    """
    C18, Q31 (G4, G61): only the Universal BCC box has changed since the letter was written. Every email of the click
    carries what stands in it then, or no BCC at all; the address that was there before gets nothing any more.
    """
    app.ready_to_send()
    app.compose(subject="GST return of {Client Name}", universal_bcc=in_the_box_before)
    app.open_send_tab()
    rows = leave_somebody(app, button)
    items_before = len(outlook.items)
    assert [item.bcc for item in outlook.items] == [in_the_box_before or NEVER_ASSIGNED] * items_before

    app.compose(universal_bcc=in_the_box_now)
    click(app, button)
    app.wait_run_end()

    assert [item.to for item in outlook.items[items_before:]] == [FLOW_CLIENTS[row].address for row in rows]
    assert [item.bcc for item in outlook.items[items_before:]] == [in_the_box_now or NEVER_ASSIGNED] * len(rows)


def differences_from_the_golden_file(
    rows: list[int], items: list[FakeMailItem], office: DummyOffice, **how_often: int
) -> list[str]:
    """
    Every field in which these emails, which belong to these rows, are not what the golden file says of the campaign
    `or`. An email that was handed over does not say any more for which row it was: so their order has to say it.
    """
    entries = golden_entries("or")
    return [
        difference
        for row, item in zip(rows, items, strict=True)
        for difference in differences_from(entries[row], item, office.golden_clients[row], **how_often)
    ]


def test_golden_emails_through_resume_and_retry(app, office, outlook, dialogs):
    """
    C3, C31, point 160: a campaign that went out in three goes, by Start, Resume and Retry, is email by email the one of
    the golden file, with CC, BCC and files, each sent once. Only the client without an address is left.
    """
    app.ready_to_send("golden or")
    outlook.refuse("bharat@example.com")
    app.run_cancelled_after(3)
    assert on_offer(app) == ["Resume Previous", "↻ Retry 1 Failed"]

    app.click_resume()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    assert on_offer(app) == ["↻ Retry 2 Failed"]

    outlook.accept_everything()
    boxes_before = len(dialogs.shown)
    app.click_retry()
    assert boxes(dialogs, boxes_before) == [
        (
            constants.TITLE_CONFIRM_RETRY,
            "Send 2 emails again, to the clients whose email failed?\n\nbharat@example.com, (no address)",
        )
    ]
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    assert on_offer(app) == ["↻ Retry 1 Failed"]

    went = [item for item in outlook.items if item.send_count or item.display_count]
    differences = differences_from_the_golden_file([0, 2, 3, 5, 6, 7, 8, 9, 1], went, office)
    assert not differences, "\n".join(["What was sent is not what the golden file says:", *differences])


def test_golden_emails_in_preview_mode(app, office, outlook):
    """
    C16, R35, point 161: in Preview mode the same nine emails are opened in Outlook, each once and with everything that
    belongs to it, and none is sent. The client without an address fails before Outlook is asked.
    """
    rows = [entry["row"] for entry in golden_entries("or") if entry["outcome"] == HANDED]
    assert rows == [0, 1, 2, 3, 5, 6, 7, 8, 9]
    app.ready_to_send("golden or")
    app.set_preview_mode(True)
    app.click_start()
    box = app.wait_run_end(constants.TITLE_PREVIEW_FINISHED_WITH_ERRORS)

    assert box.text == "9 emails were opened in Outlook, 1 could not be opened. Nothing was sent."
    assert [line for line in app.progress_lines() if line.startswith("✗")] == [
        "✗ Failed: Unknown - No recipients specified"
    ]
    differences = differences_from_the_golden_file(rows, outlook.items, office, sent=0, displayed=1)
    assert not differences, "\n".join(["What was opened is not what the golden file says:", *differences])


def test_delay_holds_for_resume_and_retry(app, outlook):
    """R30, point 199: the delay box counts for every run: after Resume and Retry, too, each pause is that long."""
    app.ready_to_send()
    app.send_tab.interval_spin.setValue(5)
    app.run_cancelled_after(2)
    app.click_resume()
    app.wait_run_end()
    assert app.pauses() == [5] * 5

    app.run_with_failures()
    outlook.accept_everything()
    app.click_retry()
    app.wait_run_end()
    assert app.pauses() == [5]


@pytest.mark.parametrize("meanwhile", ["corrected letter", "coming back to the tab"])
def test_mailbox_stays_through_a_run(meanwhile, app, outlook):
    """
    R36, point 200: the second mailbox was chosen. Whatever a person does on the tabs before and during the run, all
    eight emails go from that one.
    """
    outlook.accounts = [constants.OFFICE_MAILBOX, constants.SECOND_MAILBOX]
    app.ready_to_send()
    app.choose_mailbox(SECOND_ADDRESS)
    app.open_send_tab()  # another tab, and back again
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    if meanwhile == "corrected letter":
        app.compose(NEW_SUBJECT, NEW_LETTER)
    else:
        app.open_send_tab()
    park.release()
    app.wait_run_end()

    assert sent(outlook) == flow_emails(ALL_EIGHT)
    assert [item.account for item in outlook.items] == [SECOND_ADDRESS] * 8
    assert app.buttons()["mailbox"]["text"] == "second@example.com (Second)"


# =============================================================================
# THE SAVED SESSION: SAVED WHEN A RUN STARTS AND WHEN IT ENDS, AND NEVER IN BETWEEN
# =============================================================================
def write_the_order_down(monkeypatch: pytest.MonkeyPatch) -> list[str]:
    """
    From now on a list fills up: `session` when the session file has been written, `record` when a run opens its record
    or goes on with the one there is, `worker` when the thread of a run is started.
    """
    import config
    from data.checkpoint import CheckpointManager
    from ui.tab_send import SendWorker
    from utils import file_utils

    order: list[str] = []
    write = file_utils.write_json_atomic

    def write_and_note(path: Any, *arguments: Any, **named: Any) -> None:
        """One save of the app, by whatever stands there already."""
        write(path, *arguments, **named)
        if Path(path).name == config.SESSION_FILE:
            order.append("session")

    def note_and_do(word: str, genuine: Callable[..., Any]) -> Callable[..., Any]:
        """The same function, which first writes its word down."""

        def do(*arguments: Any, **named: Any) -> Any:
            order.append(word)
            return genuine(*arguments, **named)

        return do

    monkeypatch.setattr(file_utils, "write_json_atomic", write_and_note)
    for name in ("start_session", "resume_session"):
        monkeypatch.setattr(CheckpointManager, name, note_and_do("record", getattr(CheckpointManager, name)))
    # Through super(), so that the fence, which notes every worker at this very method of Qt's, hears of it too
    monkeypatch.setattr(
        SendWorker, "start", note_and_do("worker", lambda worker, *how: super(SendWorker, worker).start(*how))
    )
    return order


def saved_campaign(app: AppHarness) -> tuple[str, str, list[str], list[int]] | None:
    """Subject, letter, files for everyone and ticks in the saved session: what a person can correct during a run."""
    saved = app.session()
    if saved is None:
        return None
    letter = plain_text(saved["body_template"])
    return saved["subject_template"], letter, saved["static_attachments"], saved["selected_recipients"]


@pytest.mark.parametrize(
    "button, its_end, box",
    [
        pytest.param("start", "complete", constants.TITLE_COMPLETE, id="start"),
        pytest.param("resume", "complete", constants.TITLE_COMPLETE, id="resume"),
        pytest.param("retry", "complete", constants.TITLE_COMPLETE, id="retry"),
        pytest.param("preview", "complete", constants.TITLE_COMPLETE_IN_PREVIEW_MODE, id="preview"),
        pytest.param("start", "cancelled", None, id="cancelled"),
        pytest.param("start", "stopped", constants.TITLE_SENDING_STOPPED, id="stopped"),
        pytest.param("start", "worker error", constants.TITLE_SEND_ERROR, id="worker error"),
    ],
)
def test_session_is_saved_first_and_last(button, its_end, box, app, office, outlook, dialogs, monkeypatch):
    """
    C33, Change 1 (k) (G70): the session of the click is saved before the run opens its record and before its first
    email, and nothing that is corrected during the run touches it. However the run ends, the session is saved once more
    then, now with the corrections, before a box says so. A run in Preview mode opens no record.
    """
    app.ready_to_send()
    leave_somebody(app, button)
    app.tick([1, 2, 3, 4, 5])
    app.set_preview_mode(button == "preview")
    order = write_the_order_down(monkeypatch)
    park = app.park_at_pause(1, next_run=True)

    click(app, "start" if button == "preview" else button)
    park.wait_until_reached()
    in_this_order = ["session", "worker"] if button == "preview" else ["session", "record", "worker"]
    notice = office.notice_file.as_posix()
    of_the_click = (office.flow_subject, plain_text(office.flow_body), [notice], [1, 2, 3, 4, 5])
    assert (order, saved_campaign(app)) == (in_this_order, of_the_click)

    app.compose(NEW_SUBJECT, NEW_LETTER)
    app.set_attachments([])
    app.tick([0, 6])
    assert (order, saved_campaign(app)) == (in_this_order, of_the_click), "a correction was saved during the run"

    if its_end == "cancelled":
        app.click_cancel()
    elif its_end == "stopped":
        for row in (2, 3, 4):
            outlook.refuse(FLOW_CLIENTS[row].address)
    elif its_end == "worker error":
        monkeypatch.setattr(app.send_tab.outlook_sender, "send_email", raise_a_made_up_error)
    behind_the_box = []
    if box is not None:
        dialogs.answer(box, "ok", meanwhile=lambda: behind_the_box.append(saved_campaign(app)))
    park.release()
    app.wait_run_end(box=None)
    corrected = (NEW_SUBJECT, plain_text(NEW_LETTER), [], [0, 6])
    assert behind_the_box == ([] if box is None else [corrected])
    assert (order, saved_campaign(app)) == ([*in_this_order, "session"], corrected)


def test_session_that_cannot_be_saved_at_the_end_harms_nothing(app, outlook, dialogs):
    """
    P55: another program holds the session file while a run ends. The run ends as always, with its box, its words and
    its buttons, and no box speaks of it: only the app's log does.
    """
    app.ready_to_send()
    boxes_before = len(dialogs.shown)
    park = app.park_at_pause(7)
    app.click_start()
    park.wait_until_reached()
    assert app.session() is not None, "the run has saved no session when it started"

    # ASSUMPTION(02-01-2027): Windows lets nobody put a file in the place of one that a program holds open
    with session_file().open("rb"):
        park.release()
        app.wait_run_end()

    assert boxes(dialogs, boxes_before) == [
        (constants.TITLE_CONFIRM_SEND, "Are you sure you want to send 8 emails?"),
        (constants.TITLE_COMPLETE, "Successfully sent 8 emails!"),
    ]
    assert app.status_text() == "Complete: 8 sent, 0 failed"
    assert app.progress_lines()[-1] == "✓ Completed: Email sending (8 successful)"
    usable = [name for name, button in app.buttons().items() if button["shown"] and button["enabled"]]
    assert usable == ["start", "test", "refresh", "mailbox", "delay", "preview"]
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)
    assert sent(outlook) == flow_emails(ALL_EIGHT)
    errors = [line.partition(" - ERROR - ")[2] for line in app.app_log() if " - ERROR - " in line]
    assert "Error saving session" in [error.partition(": ")[0] for error in errors]


@pytest.mark.parametrize("how", ["save session", "closed anyway"])
def test_saved_session_is_not_touched_during_a_run(how, app, office, outlook, dialogs):
    """
    C33, P60: during a run the letter and the ticks are changed. Neither File › Save Session nor a forced end of the app
    puts them in the place of what is being sent: after a restart Resume goes on with the campaign of the run.
    """
    app.ready_to_send()
    hold = app.park_at_pause(2) if how == "save session" else outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    app.compose(NEW_SUBJECT, NEW_LETTER)
    app.tick([0, 1, 2])
    boxes_before = len(dialogs.shown)

    if how == "save session":
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "ok")
        app.save_session()
        text = "Emails are going out. Please wait until the run has ended, or click Cancel on the Send tab first."
        assert boxes(dialogs, boxes_before) == [(constants.TITLE_SENDING_IN_PROGRESS, text)]
        handed_by_then = [0, 1]
    else:
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes", times=2)  # to the close, and 30 seconds later
        assert not app.window.close(), "the window has closed while Outlook still had an email in hand"
        app.fire_close_wait()
        assert app.ended_at_once
        handed_by_then = [0, 1, 2]  # Outlook has the third one and sends it after all; nobody could note it any more
    app = app.kill_and_restart("yes")

    now = app.set_up()
    assert (now["subject"], now["ticked"]) == (office.flow_subject, ALL_EIGHT)
    assert app.run_record()["sent"] == [0, 1]
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()
    assert sent(outlook) == flow_emails(handed_by_then) + flow_emails(WAITING_ROWS)


@pytest.mark.parametrize("button", ["start", "resume", "retry", "preview"])
def test_run_does_not_start_when_the_session_cannot_be_saved(button, app, outlook, dialogs, data_folder):
    """
    C33, Q33: another program holds the session file. After the Yes the app says that nothing was sent and why, no run
    begins, and no record is touched; as soon as the file is free the same click works.
    """
    app.ready_to_send()
    rows = leave_somebody(app, button)
    app.save_session()  # so that version 1.8.0 has a session file as well
    app.set_preview_mode(button == "preview")
    the_click = "start" if button == "preview" else button
    boxes_before, items_before, worker_before = len(dialogs.shown), len(outlook.items), app.worker
    buttons_before, saved_before = app.buttons(), saved_files(data_folder)

    # ASSUMPTION(02-01-2027): Windows lets nobody put a file in the place of one that a program holds open
    with session_file().open("rb"):
        dialogs.answer(constants.TITLE_NOT_STARTED, "ok")
        click(app, the_click)
        assert app.worker is worker_before, "a run was started"

    came = boxes(dialogs, boxes_before)
    assert len(came) == 2  # its question, and then this one
    assert came[1] == (
        constants.TITLE_NOT_STARTED,
        "Nothing was sent. The app could not save your work (list, letter, files and ticks), so the run was not "
        "started.\n\nPlease check that the disk is not full, then try again.",
    )
    assert len(outlook.items) == items_before
    assert app.buttons() == buttons_before
    left_by_the_save = f"sessions/{session_file().name}.tmp"  # of the save that Windows has refused
    now_saved = {name: mark for name, mark in saved_files(data_folder).items() if name != left_by_the_save}
    assert now_saved == saved_before

    click(app, the_click)
    if button == "preview":
        app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
        assert (opened(outlook), sent(outlook)) == (flow_emails(rows), [])
    else:
        app.wait_run_end()
        assert sent(outlook, items_before) == flow_emails(rows)


def test_crash_brings_back_what_was_being_sent(app, outlook):
    """
    C33, Change 1 (k) (G70): the app dies in the middle of a run. An older session was saved before, with another
    subject and fewer ticks; the restored one is that of the run, and Resume sends the rest what the first clients got.
    """
    app.ready_to_send()
    app.compose(subject="OLD return for {Client Name}")
    app.tick([0, 1, 2, 3, 4, 5])
    app.save_session()
    app.compose(subject="NEW return for {Client Name}")
    app.tick_all()
    app.open_send_tab()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()

    app = app.kill_and_restart("yes")
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()

    assert sent(outlook) == [
        flow_email(client)._replace(subject=f"NEW return for {client.name}") for client in FLOW_CLIENTS
    ]


def test_automatic_save_goes_on_after_a_run(app):
    """R39, C33, point 189: the automatic save rests while a run goes, whatever is ticked then, and not after it."""
    app.ready_to_send()
    app.fire_auto_save()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    saved_before = session_file().read_bytes()
    app.tick([0, 1, 2])
    app.fire_auto_save()
    assert session_file().read_bytes() == saved_before
    assert app.session()["selected_recipients"] == ALL_EIGHT

    park.release()
    app.wait_run_end()
    app.tick([5, 6])
    app.fire_auto_save()
    assert app.session()["selected_recipients"] == [5, 6]


# =============================================================================
# PREVIEW MODE: OPENED IN OUTLOOK, NEVER SENT, AND NEVER CALLED SENT
# =============================================================================
def run_that_breaks_off(app: AppHarness) -> None:
    """
    A run whose worker fails after two emails, by an error that belongs to no email. Up to version 1.8.0 the app went on
    noting into the record of a real one whatever came next.
    """
    sender = app.send_tab.outlook_sender
    genuine = sender.send_emails_batch

    def send_two_and_fail(emails: list[Any], *arguments: Any, **named: Any) -> None:
        """Stands in the place of send_emails_batch() for this one run."""
        genuine(emails[:2], *arguments, **named)
        raise RuntimeError("made-up error")

    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(sender, "send_emails_batch", send_two_and_fail)
        app.click_start()
        app.wait_run_end(constants.TITLE_SEND_ERROR)


def look_in_preview_mode(app: AppHarness, how: str) -> list[int]:
    """
    Preview mode, Start, Yes: "to the end", "cancelled" after the first email, "stopped" by three failures in a row, or
    "broken off" by an error of the worker. Then the tick is taken away, and Outlook takes everything. Gives back the
    rows whose email was opened.
    """
    app.set_preview_mode(True)
    if how == "to the end":
        app.click_start()
        app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
        rows = ALL_EIGHT
    elif how == "cancelled":
        app.run_cancelled_after(1)
        rows = [0]
    elif how == "broken off":
        run_that_breaks_off(app)
        rows = [0, 1]
    else:
        app.run_stopped_by_three_failures()
        app.outlook.accept_everything()
        rows = [0, 1]
    app.set_preview_mode(False)
    return rows


@pytest.mark.parametrize("how", ["to the end", "cancelled", "stopped", "broken off"])
@pytest.mark.parametrize("before", ["no run before", "waiting", "failed", "worker error before"])
def test_preview_run_leaves_every_record_alone(before, how, app, outlook, data_folder):
    """
    C16, Change 1 (c) (G3, G145, G146): whatever a run has left behind, a look at the emails in Preview mode leaves its
    record as it was, byte for byte, and its buttons too. The real run that follows reaches exactly whoever was left.
    """
    app.ready_to_send()
    button = {"waiting": "resume", "failed": "retry", "worker error before": "resume"}.get(before, "start")
    if before == "worker error before":
        run_that_breaks_off(app)
        rows = WAITING_ROWS
    else:
        rows = leave_somebody(app, button)
    record = saved_files(data_folder, but_not=("logs/", "sessions/"))
    assert (app.run_record() is None) is (before == "no run before")
    buttons, items_before = app.buttons(), len(outlook.items)

    looked_at = look_in_preview_mode(app, how)

    assert (opened(outlook), sent(outlook, items_before)) == (flow_emails(looked_at), [])
    assert saved_files(data_folder, but_not=("logs/", "sessions/")) == record
    assert app.buttons() == buttons
    app.open_send_tab()  # after an error Resume comes back only here (plan, 8.6)
    offered = {"resume": ["Resume Previous"], "retry": ["↻ Retry 2 Failed"], "start": []}[button]
    assert on_offer(app) == offered

    items_before = len(outlook.items)
    click(app, button)
    app.wait_run_end()
    assert sent(outlook, items_before) == flow_emails(rows)
    assert sorted(sent(outlook)) == flow_emails(ALL_EIGHT)


def test_two_locks_keep_a_preview_run_out_of_the_record(app):
    """
    C16, 8.6 (not in the plan's table; Codex, point 5): after an error of the worker nothing more is noted into the
    record; and a run in Preview mode notes and closes nothing, even where the app still holds a record open. Each lock
    is looked at alone, for the other one would hide that it is gone. (Both hang on data/checkpoint.py, which 1.2
    replaces.)
    """
    app.ready_to_send()
    run_that_breaks_off(app)
    manager, record = app.send_tab.checkpoint_manager, app.run_record()
    manager.record_success(WAITING_ROWS[0])
    assert app.run_record() == record, "after the error the app goes on noting"

    manager.is_active = True
    look_in_preview_mode(app, "to the end")
    assert app.run_record() == record, "the run in Preview mode has noted something, or closed the record"


@pytest.mark.parametrize("button", ["resume", "retry"])
def test_preview_run_by_resume_or_retry_changes_nothing(button, app, outlook, data_folder):
    """
    C16 (G3): Resume or Retry with Preview mode ticked only opens the emails of whoever is left. They stay waiting: the
    same click without the tick then sends them.
    """
    app.ready_to_send()
    rows = leave_somebody(app, button)
    record, buttons = saved_files(data_folder, but_not=("logs/", "sessions/")), app.buttons()
    items_before = len(outlook.items)

    app.set_preview_mode(True)
    click(app, button)
    app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
    app.set_preview_mode(False)

    assert (opened(outlook), sent(outlook, items_before)) == (flow_emails(rows), [])
    assert saved_files(data_folder, but_not=("logs/", "sessions/")) == record
    assert app.buttons() == buttons

    click(app, button)
    app.wait_run_end()
    assert opened(outlook) == flow_emails(rows)
    assert sent(outlook, items_before) == flow_emails(rows)


def messages_in_the_log(since: int = 0) -> list[str]:
    """What stands behind time, name and level in the lines of the app's log, from the `since`-th line on."""
    import config

    log = config.LOGS_DIR / config.LOG_FILE_NAME
    lines = log.read_text(encoding="utf-8").splitlines() if log.exists() else []
    return [line.split(" - ", 3)[-1] for line in lines[since:]]


def says_sent(text: str) -> bool:
    """Whether the word `sent` stands there in any other way than `not sent`, `none sent` or `Nothing was sent`."""
    return re.search(r"\bsent\b", re.sub("not sent|none sent|Nothing was sent", "", text), re.IGNORECASE) is not None


class PreviewRun(NamedTuple):
    """What a run in Preview mode must say, word for word (plan, 7.1 and 7.2)."""

    lines: list[str]  # the progress list, each line with the sign in front of it
    done: str  # the small text above it
    status: str
    box: tuple[str, str] | None
    log: list[str]  # lines of the app's log, each exactly once


PREVIEW_RUNS = {
    "all opened": PreviewRun(
        lines=[
            "ℹ Starting: Displaying emails",
            "ℹ Opened in Outlook, not sent: asha@example.com",
            "ℹ Opened in Outlook, not sent: bharat@example.com",
            "ℹ Opened in Outlook, not sent: chandra@example.com",
            "ℹ Opened in Outlook, not sent: deepak@example.com",
            "ℹ Opened in Outlook, not sent: eshan@example.com",
            "ℹ Opened in Outlook, not sent: farida@example.com",
            "ℹ Opened in Outlook, not sent: gopal@example.com",
            "ℹ Opened in Outlook, not sent: harsha@example.com",
            "ℹ 8 emails were opened in Outlook. Nothing was sent.",
        ],
        done="Opened: 8/8",
        status="8 emails were opened in Outlook. Nothing was sent.",
        box=("Preview Finished", "8 emails were opened in Outlook. Nothing was sent."),
        log=["Batch complete: 8 displayed, none sent, 0 failed, cancelled=False"],
    ),
    "two refused": PreviewRun(
        lines=[
            "ℹ Starting: Displaying emails",
            "ℹ Opened in Outlook, not sent: asha@example.com",
            "✗ Failed: bharat@example.com - Error: made-up refusal",
            "ℹ Opened in Outlook, not sent: chandra@example.com",
            "ℹ Opened in Outlook, not sent: deepak@example.com",
            "✗ Failed: eshan@example.com - Error: made-up refusal",
            "ℹ Opened in Outlook, not sent: farida@example.com",
            "ℹ Opened in Outlook, not sent: gopal@example.com",
            "ℹ Opened in Outlook, not sent: harsha@example.com",
            "⚠ 6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
        ],
        done="Opened: 6/8",
        status="6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
        box=(
            "Preview Finished with Errors",
            "6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
        ),
        log=["Batch complete: 6 displayed, none sent, 2 failed, cancelled=False"],
    ),
    "cancelled": PreviewRun(
        lines=[
            "ℹ Starting: Displaying emails",
            "ℹ Opened in Outlook, not sent: asha@example.com",
            "ℹ Opened in Outlook, not sent: bharat@example.com",
            "⚠ Cancelling — finishing the email that is being opened…",
            "ℹ 2 emails were opened in Outlook, then the run was cancelled. Nothing was sent.",
        ],
        done="Opened: 2/2",
        status="2 emails were opened in Outlook, then the run was cancelled. Nothing was sent.",
        box=None,
        log=["Batch complete: 2 displayed, none sent, 0 failed, cancelled=True"],
    ),
    "stopped": PreviewRun(
        lines=[
            "ℹ Starting: Displaying emails",
            "ℹ Opened in Outlook, not sent: asha@example.com",
            "ℹ Opened in Outlook, not sent: bharat@example.com",
            "✗ Failed: chandra@example.com - Error: made-up refusal",
            "✗ Failed: deepak@example.com - Error: made-up refusal",
            "✗ Failed: eshan@example.com - Error: made-up refusal",
            "✗ Three emails in a row could not be opened, so the app stopped.",
        ],
        done="Opened: 2/5",
        status="2 emails were opened in Outlook, 3 could not be opened. Nothing was sent.",
        box=(
            "Preview Stopped",
            "Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. "
            "Nothing was sent.\n\nPlease check Outlook, then click Start Sending again.",
        ),
        log=[
            "Stopped after 3 consecutive failures — Outlook may be unavailable. Nothing was sent.",
            "Batch complete: 2 displayed, none sent, 3 failed, cancelled=False",
        ],
    ),
    "broken off": PreviewRun(
        lines=[
            "ℹ Starting: Displaying emails",
            "ℹ Opened in Outlook, not sent: asha@example.com",
            "✗ Failed: bharat@example.com - Error: made-up refusal",
            "✗ Error: made-up error",
            "⚠ 1 email was opened in Outlook, 1 could not be opened. Nothing was sent.",
        ],
        done="Opened: 1/2",
        status="1 email was opened in Outlook, 1 could not be opened. Nothing was sent.",
        box=(
            "Send Error",
            "made-up error\n\n1 email was opened in Outlook, 1 could not be opened. Nothing was sent.",
        ),
        log=[],  # the plan names no line for it
    ),
}


@pytest.mark.parametrize("how", PREVIEW_RUNS)
def test_preview_run_never_says_sent(how, app, outlook, dialogs):
    """
    C16, Change 1 (l) (G73): the progress list, the status line, the box at the end and the app's log say that emails
    were opened, and that nothing was sent. In no other way does the word `sent` stand anywhere.
    """
    said = PREVIEW_RUNS[how]
    app.ready_to_send()
    app.set_preview_mode(True)
    boxes_before, history_before = len(dialogs.shown), len(app.progress_history())
    log_before = len(messages_in_the_log())
    status_lines = []
    if how == "all opened":
        in_hand, pause = outlook.hold_send(3), app.park_at_pause(3)
        app.click_start()
        in_hand.wait_until_reached()
        status_lines.append(app.status_text())
        in_hand.release()
        pause.wait_until_reached()
        status_lines.append(app.status_text())
        pause.release()
        app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
        assert status_lines[0] == "Opening the email to chandra@example.com (3/8)…"
        assert re.fullmatch(r"Opening: 3/8( — about \d+s left)?", status_lines[1])
    elif how == "two refused":
        app.run_with_failures()
    elif how == "cancelled":
        app.run_cancelled_after(2)
    elif how == "broken off":
        outlook.refuse("bharat@example.com")
        run_that_breaks_off(app)
    else:
        app.run_stopped_by_three_failures()

    lines = app.progress_lines()
    if how == "stopped":  # the plan leaves open whether the line with the numbers stands there as well, and where
        lines = [line for line in lines if line != f"⚠ {said.status}"]
    assert lines == said.lines
    assert (app.progress_summary(), app.status_text()) == (said.done, said.status)
    at_the_end = boxes(dialogs, boxes_before + 1)  # the first one was the question
    assert at_the_end == ([] if said.box is None else [said.box])
    log = messages_in_the_log(log_before)
    assert [(line, log.count(line)) for line in said.log] == [(line, 1) for line in said.log]

    everything = [
        *app.progress_history()[history_before:], app.progress_summary(), *status_lines, app.status_text(),
        *(text for box in at_the_end for text in box), *log,
    ]
    assert [text for text in everything if says_sent(text)] == []


def test_preview_then_a_real_run(app, outlook):
    """
    C16 (G73): a look in Preview mode, the tick taken away, and Start: every client's email is opened once and sent
    once, and the second run speaks as a real run always has.
    """
    app.ready_to_send()
    app.set_preview_mode(True)
    app.click_start()
    app.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)
    app.set_preview_mode(False)
    assert app.send_tab.is_preview_run()  # it speaks of the newest run, whatever is ticked now

    app.click_start()
    box = app.wait_run_end()

    assert not app.send_tab.is_preview_run()
    assert (opened(outlook), sent(outlook)) == (flow_emails(ALL_EIGHT), flow_emails(ALL_EIGHT))
    assert app.progress_lines() == [
        "ℹ Starting: Sending emails",
        "✓ Sent to: asha@example.com",
        "✓ Sent to: bharat@example.com",
        "✓ Sent to: chandra@example.com",
        "✓ Sent to: deepak@example.com",
        "✓ Sent to: eshan@example.com",
        "✓ Sent to: farida@example.com",
        "✓ Sent to: gopal@example.com",
        "✓ Sent to: harsha@example.com",
        "✓ Completed: Email sending (8 successful)",
    ]
    assert app.progress_summary() == "Done: 8/8"
    assert app.status_text() == "Complete: 8 sent, 0 failed"
    assert box.text == "Successfully sent 8 emails!"
    record = app.run_record()
    assert (record["open"], record["planned"], record["sent"]) == (False, ALL_EIGHT, ALL_EIGHT)


# =============================================================================
# TWO PARTS ALONE, WITHOUT A WINDOW (plan, Section 6, No. 4)
# =============================================================================
# For each way a batch can end: how many of the four emails Outlook refuses, the last ones, and then the lines of the
# log about a batch in Preview mode and about a real one, which stay as they were
BATCHES = {
    "to the end": (
        0,
        ["Batch complete: 4 displayed, none sent, 0 failed, cancelled=False"],
        ["Batch complete: 4 sent, 0 failed, cancelled=False"],
    ),
    "stopped": (
        3,
        [
            "Stopped after 3 consecutive failures — Outlook may be unavailable. Nothing was sent.",
            "Batch complete: 1 displayed, none sent, 3 failed, cancelled=False",
        ],
        [
            "Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to "
            "continue.",
            "Batch complete: 1 sent, 3 failed, cancelled=False",
        ],
    ),
}


@pytest.mark.parametrize("how", BATCHES)
def test_log_line_of_a_preview_batch(how, qapp, outlook):
    """
    C16, Section 7.2 (G73): a batch that only opens its emails says so in the app's log, and where it stops itself it
    does not speak of Resume. A real batch writes what it always has, to the letter.
    """
    from core.email_builder import Email
    from core.outlook_sender import OutlookSender

    refused, of_a_preview_batch, of_a_real_batch = BATCHES[how]
    sender = OutlookSender()
    assert sender.initialize() == (True, "")
    emails = [Email(to=[client.address], subject="Made up", body_html="<p>Made up.</p>") for client in FLOW_CLIENTS[:4]]
    for email in emails[4 - refused:]:
        outlook.refuse(email.to[0])

    for display_only, expected in ((True, of_a_preview_batch), (False, of_a_real_batch)):
        log_before = len(messages_in_the_log())
        results = sender.send_emails_batch(emails, display_only=display_only, interval=0)
        log = messages_in_the_log(log_before)
        assert [line for line in log if line.startswith(("Stopped after", "Batch complete"))] == expected
        assert results.get("aborted_reason", "") == (expected[0] if how == "stopped" else "")


@pytest.mark.parametrize(
    "message, opened_count, fail_count, line, done",
    [
        pytest.param(
            "8 emails were opened in Outlook. Nothing was sent.",
            8,
            0,
            "ℹ 8 emails were opened in Outlook. Nothing was sent.",
            "Opened: 8/8",
            id="without failures",
        ),
        pytest.param(
            "6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
            6,
            2,
            "⚠ 6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
            "Opened: 6/8",
            id="with failures",
        ),
    ],
)
def test_progress_list_at_the_end_of_a_preview_run(message, opened_count, fail_count, line, done, qapp):
    """C16, Section 8.5: one line with its sign, the summary in the words of Preview mode, and the bar goes."""
    from ui.components.progress_log import ProgressLog

    progress_log = ProgressLog()
    progress_log.start_operation("Displaying emails", 8)
    assert not progress_log.progress_bar.isHidden()

    progress_log.end_preview(message, opened_count, fail_count)

    lines = [re.sub(r"^\[\d\d:\d\d:\d\d\] ", "", entry) for entry in progress_log.get_log_text().splitlines()]
    assert lines == ["ℹ Starting: Displaying emails", line]
    assert progress_log.summary_label.text() == done
    assert progress_log.progress_bar.isHidden()
