"""
FILE: tests/test_one_thing_at_a_time.py

PURPOSE: Checks that on the Send tab only one thing goes out at a time, what the app holds back and says while a run is
         going, and that closing the app during a run finishes the email in hand first (plan of 1.1, Section 10.5).

CONTAINS:
- what the checks compare with: the clients, and the words of the plan's Section 7, typed in full
- what several checks need: which buttons can be used, what the tab says, the start of a run, the click on the X
- the checks of Section 10.5, in its order, and two more that say they are not in the plan:
    one thing at a time — the buttons during a run, a test email and an attempt to connect, and after every end
    during a run        — what is held back, the line above the tabs, a correction that is made meanwhile
    closing             — the email in hand, the two questions, the 30 seconds; a thread that is only ending

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the pretend Outlook, the titles of the boxes
- the app itself    → through the window alone; its settings (config.py) are loaded inside the checks that read them

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- "Parked" is a run that stands in the pause after an email: nothing is in hand. "Held" is an email inside Outlook's
  Send() or Display(): it is in hand.
- A window that is closed during a run closes by itself later. So these checks call app.window.close() themselves, and
  app.wait_until_closed() says who of the window was still at work in the moment in which it closed.

CHANGE LOG:
| Date       | Change  | Why                                                                                       |
|------------|---------|-------------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1, step .2: written before the code, from its plan and the Brief (C30, C5;    |
|            |         | Q26, Q27, Q29, Q32). It takes the place of the checks that wrote down G10, G40, G43, G46, |
|            |         | G78, G160 and G206, and the first half of G103                                            |
| 02-01-2027 | Changed | The coverage pass: a thread that is only ending, wherever another one takes its place     |
|            |         | (P61); a click that comes although its button is grey (8.6, step 1); a test email saves   |
|            |         | no session (8.6, step 6)                                                                  |
| 02-01-2027 | Changed | Step .8: when Outlook answers in the last moment after all, the log takes back that       |
|            |         | nobody knows whether the email went (8.8; Codex's review, 1)                              |
"""

# Group 1: Python standard library
from collections.abc import Callable
from typing import Any, NamedTuple, NoReturn

# Group 2: Third-party libraries
import pytest

# Group 3: This project's modules
from support import constants
from support.app_harness import AppHarness
from support.dialog_guard import DialogGuard
from support.fake_outlook import FakeMailItem
from support.hold import wait_until

# =============================================================================
# WHAT THE CHECKS COMPARE WITH
# =============================================================================
# The flow list of the made-up office (plan of 0.1, 9.1): address and name of each client, in its order
CLIENTS = [
    ("asha@example.com", "Asha Traders"),
    ("bharat@example.com", "Bharat Steels"),
    ("chandra@example.com", "Chandra Motors"),
    ("deepak@example.com", "Deepak Textiles"),
    ("eshan@example.com", "Eshan Foods"),
    ("farida@example.com", "Farida Exports"),
    ("gopal@example.com", "Gopal Agencies"),
    ("harsha@example.com", "Harsha Pharma"),
]
ADDRESSES = [address for address, _ in CLIENTS]
ALL_EIGHT = list(range(8))

ONLINE = "✓ Online"
CONNECTING = "⏳ Connecting to Outlook…"
NOT_AVAILABLE = "⚠ Outlook not available — click Refresh to retry"

# What can be used on the Send tab when nothing goes out, beside Resume and Retry where they are on offer
FREE = {"start", "test", "refresh", "mailbox", "delay", "preview"}


class Words(NamedTuple):
    """What the app says while a run is going and while it is being closed: plan of 1.1, Section 7, by its numbers."""

    on_tab_1: str  # 10
    on_tabs_2_to_5: str  # 9
    please_wait: str  # 11
    close: str  # 12
    close_anyway: str  # 13
    closing: str  # the line at the bottom, until the window closes
    in_the_log: str  # when the program has ended although Outlook had not answered


WORDS = {
    "real": Words(
        on_tab_1="Emails are going out. Another list can be opened when the run has ended.",
        on_tabs_2_to_5=(
            "Emails are going out. Changes made here do not change this run. "
            "To correct it: Cancel on the Send tab, correct, then Resume Previous."
        ),
        please_wait=(
            "Emails are going out. Please wait until the run has ended, or click Cancel on the Send tab first."
        ),
        close=(
            "Emails are still being sent. Are you sure you want to exit?\n\n"
            "The email being sent now is finished first. You can continue with the other clients later: "
            "open the app again and click Resume Previous."
        ),
        close_anyway=(
            "Outlook has not finished the last email yet (to chandra@example.com). Close the app anyway?\n\n"
            "The app then cannot know whether this client got it."
        ),
        closing="Finishing the email being sent, then the app closes…",
        in_the_log=(
            "Closed while Outlook was still busy with the email to chandra@example.com: nobody knows whether it went"
        ),
    ),
    "preview": Words(
        on_tab_1="Emails are being opened in Outlook. Another list can be opened when the run has ended.",
        on_tabs_2_to_5="Emails are being opened in Outlook. Changes made here do not change this run.",
        please_wait=(
            "Emails are being opened in Outlook. "
            "Please wait until the run has ended, or click Cancel on the Send tab first."
        ),
        close="Emails are still being opened in Outlook. Are you sure you want to exit?",
        close_anyway="Outlook has not opened the last email yet (to chandra@example.com). Close the app anyway?",
        closing="Finishing the email being opened, then the app closes…",
        in_the_log="Closed while Outlook was still opening the email to chandra@example.com; nothing was sent",
    ),
}


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
def usable(app: AppHarness) -> set[str]:
    """Which buttons and boxes of the Send tab a person could use now, by the driver's names for them."""
    return {name for name, control in app.buttons().items() if control["shown"] and control["enabled"]}


def greyed_out(app: AppHarness) -> set[str]:
    """Which of them stand there without anybody being able to use them."""
    return {name for name, control in app.buttons().items() if control["shown"] and not control["enabled"]}


def tell_every_click(app: AppHarness) -> None:
    """
    Tells the app a click on each of the four send buttons, although they are grey and nobody can make one. That is the
    second lock of the plan (8.6, step 1): something goes already, so nothing happens.
    """
    tab = app.send_tab
    for button in (tab.start_btn, tab.resume_btn, tab.retry_btn, tab.test_btn):
        button.clicked.emit(False)


def what_the_tab_says(app: AppHarness) -> dict[str, Any]:
    """The status line, the numbers, the lines and the emails of the Send tab: to compare before and after."""
    return {
        "status": app.status_text(),
        "numbers": [*app.before_sending(), app.progress_summary()],
        "lines": app.progress_lines(),
        "emails": [(email.row_index, email.subject) for email in app.emails()],
    }


def addresses(rows: list[int]) -> list[str]:
    """The addresses of these rows."""
    return [ADDRESSES[row] for row in rows]


def as_handed(item: FakeMailItem) -> tuple[str, str]:
    """One email as Outlook was handed it: to whom, and its subject."""
    return item.to, item.subject


def flow_emails(rows: list[int]) -> list[tuple[str, str]]:
    """What the clients of these rows get in the flow campaign; in the form of as_handed()."""
    return [(ADDRESSES[row], f"GST return for {CLIENTS[row][1]}") for row in rows]


def raise_a_made_up_error(*_arguments: Any, **_named: Any) -> NoReturn:
    """Stands in the place of a function of the sender: an error that belongs to no single email."""
    raise RuntimeError("made-up error")


def get_ready(begun_by: str, app: AppHarness) -> tuple[Callable[[], None], list[int]]:
    """
    Office ready, and the run that has to lie behind this kind of run. Gives back the click that begins the new one,
    and the rows it goes to. What begins with "preview" has Preview mode ticked.
    """
    app.ready_to_send()
    click, rows = app.click_start, ALL_EIGHT
    if begun_by in ("resume", "preview by resume"):
        app.run_cancelled_after(2)
        click, rows = app.click_resume, [2, 3, 4, 5, 6, 7]
    elif begun_by == "retry":
        app.run_with_failures()
        app.outlook.accept_everything()
        click, rows = app.click_retry, [1, 4]
    app.set_preview_mode(begun_by.startswith("preview"))
    return click, rows


def usable_parts(app: AppHarness) -> list[bool]:
    """For each of the six tabs, and for each menu above them: whether a person could use it now."""
    tabs, bar = app.window.tab_widget, app.window.menuBar()
    of_the_tabs = [tabs.widget(place).isEnabled() for place in range(tabs.count())]
    return of_the_tabs + [bar.isEnabled() and menu.isEnabled() for menu in bar.actions()]


def text_of_the_one_box(title: str, already: int, dialogs: DialogGuard) -> str:
    """The text of the box that has come since `already` of them had; fails when it is not this one, or not alone."""
    came = dialogs.shown[already:]
    assert [box.title for box in came] == [title]
    return came[0].text


def click_the_x(app: AppHarness, dialogs: DialogGuard, answer: str = "yes") -> str:
    """
    The window is closed while a run is going, and the app asks (message 12). The window has to stay, after a Yes too.
    Gives back the text of the question.
    """
    already = len(dialogs.shown)
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, answer)
    assert not app.window.close(), "the window has closed in the middle of the run"
    return text_of_the_one_box(constants.TITLE_SENDING_IN_PROGRESS, already, dialogs)


def after_thirty_seconds(
    app: AppHarness, dialogs: DialogGuard, answer: str, meanwhile: Callable[[], Any] | None = None
) -> str:
    """The time of closing is over, and the app asks once more (message 13). Gives back the text of that question."""
    already = len(dialogs.shown)
    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, answer, meanwhile=meanwhile)
    app.fire_close_wait()
    return text_of_the_one_box(constants.TITLE_SENDING_IN_PROGRESS, already, dialogs)


# =============================================================================
# ONE THING AT A TIME
# =============================================================================
@pytest.mark.parametrize("begun_by", ["start", "resume", "retry", "preview"])
def test_only_cancel_can_be_used_during_a_run(begun_by, app, outlook, dialogs):
    """
    C30, Q29 (G43, G78, G40, G103): whatever is changed or read during a run, only Cancel can be clicked, the tab goes
    on speaking of its run, and at the end Retry knows that run's own failed client.
    """
    click, rows = get_ready(begun_by, app)
    refused, others = rows[0], rows[1:]
    outlook.refuse(ADDRESSES[refused])
    handed_before = len(outlook.items)
    park = app.park_at_pause(1)
    click()
    park.wait_until_reached()
    run, said = app.worker, what_the_tab_says(app)
    assert usable(app) == {"cancel"}
    tell_every_click(app)  # a question would fail this check by itself
    assert (app.worker, usable(app), what_the_tab_says(app)) == (run, {"cancel"}, said)

    app.window.tab_widget.setCurrentWidget(app.window.tab_recipients)
    app.tick([row for row in ALL_EIGHT if row != refused])
    app.compose(subject="Another subject for {Client Name}")
    reading = app.hold_next_scan()
    app.rescan()
    app.open_send_tab()
    assert (usable(app), what_the_tab_says(app)) == ({"cancel"}, said)
    reading.release()
    app.wait_for_reads()  # it ends while the Send tab is in front
    assert (usable(app), what_the_tab_says(app)) == ({"cancel"}, said)

    park.release()
    if begun_by == "preview":
        text = f"{len(others)} emails were opened in Outlook, 1 could not be opened. Nothing was sent."
        assert app.wait_run_end(constants.TITLE_PREVIEW_FINISHED_WITH_ERRORS).text == text
        assert (app.status_text(), app.progress_lines()[-1]) == (text, f"⚠ {text}")
        assert outlook.displayed_to() == addresses(others)
        assert usable(app) == FREE
    else:
        sent = len(others)
        text = f"Sent: {sent}\nFailed: 1\n\nUse 'Retry 1 Failed' to send again to just those recipients."
        assert app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS).text == text
        assert app.status_text() == f"Complete: {sent} sent, 1 failed"
        its_end = f"⚠ Completed: Email sending ({sent} successful, 1 failed)"
        assert app.progress_lines() == [*said["lines"], *[f"✓ Sent to: {to}" for to in addresses(others)], its_end]
        assert usable(app) == FREE | {"retry"}
        assert app.buttons()["retry"]["text"] == "↻ Retry 1 Failed"
    # One run, with its own list and its own letter: each client was tried once
    assert app.worker is run
    assert [as_handed(item) for item in outlook.items[handed_before:]] == flow_emails(rows)

    if begun_by != "preview":
        app.tick(ALL_EIGHT)
        app.click_retry("no")
        question = f"Send 1 email again, to the client whose email failed?\n\n{ADDRESSES[refused]}"
        assert dialogs.shown[-1].text == question


def test_nothing_starts_until_a_cancelled_run_has_ended(app, outlook):
    """C30, C5: after Cancel an email is still in hand, and no button can be clicked; once it has gone Resume can."""
    app.ready_to_send()
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    app.click_cancel()
    app.open_send_tab()
    assert usable(app) == set()

    hold.release()
    app.wait_run_end(box=None)
    assert usable(app) == FREE | {"resume"}
    assert outlook.sent_to() == ADDRESSES[:3]
    record = app.run_record()
    assert (record["open"], record["sent"]) == (True, [0, 1, 2])


def test_nothing_else_starts_during_a_test_email(app, outlook):
    """
    C30, Q29 (G206): while a test email is going out no button can be clicked; after it a stopped run is on offer as
    before, by both of its buttons. A test email is no run: it saves no session.
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures()
    record, session, worker = app.run_record(), app.session(), app.worker
    hold = outlook.hold_send(1)
    app.click_test_email()
    hold.wait_until_reached()
    app.open_send_tab()
    # Whether the mailbox, the delay and the tick for Preview mode can be changed meanwhile, the plan leaves open
    assert greyed_out(app) >= {"start", "cancel", "resume", "retry", "test", "refresh"}
    tell_every_click(app)
    assert app.worker is worker
    assert app.status_text() == "Sending test email..."

    hold.release()
    app.wait_test_email_end()
    buttons = app.buttons()
    assert usable(app) == FREE | {"resume", "retry"}
    assert (buttons["resume"]["text"], buttons["retry"]["text"]) == ("Resume Previous", "↻ Retry 3 Failed")
    assert app.status_text() == "Ready: 8 emails to send"
    assert (app.run_record(), app.session()) == (record, session)
    assert outlook.sent_to() == [*ADDRESSES[:2], constants.OFFICE_MAILBOX[1]]


@pytest.mark.parametrize("story", ["connecting", "refused", "refused then connected"])
def test_resume_and_retry_wait_for_outlook(story, app, outlook, monkeypatch):
    """
    C30 (G46): as long as Outlook is not connected Resume and Retry are as grey as Start, so nobody is noted as failed;
    once it is connected Resume reaches everybody who is waiting.
    """
    app.ready_to_send()
    if story == "refused":
        # After a restart Retry is gone, so nobody can see it while the app connects. Here both buttons stand there, and
        # the answer of a refused connection is handled once more, by the signal that brings it
        app.run_stopped_by_three_failures()
        monkeypatch.setattr(app.send_tab.outlook_sender, "is_initialized", lambda: False)
        app.send_tab._init_worker.done.emit(False, constants.REFUSED_CONNECTION, False)
        assert greyed_out(app) == {"start", "cancel", "resume", "retry"}
    else:
        app.run_cancelled_after(2)
    record = app.run_record()

    if story == "connecting":
        connection = outlook.hold_connection()
    else:
        outlook.refuse_connection()
    app = app.restart("yes")
    app.open_send_tab()
    assert app.online_text() == (CONNECTING if story == "connecting" else NOT_AVAILABLE)
    assert greyed_out(app) == {"start", "cancel", "resume"}
    assert app.run_record() == record
    if story == "refused":
        return

    if story == "connecting":
        connection.release()
        app.wait_connection_end()
    else:
        outlook.allow_connection()
        app.refresh_mailboxes()
    assert app.online_text() == ONLINE
    assert usable(app) == FREE | {"resume"}
    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES
    record = app.run_record()
    assert (record["open"], record["sent"], record["failed"]) == (False, ALL_EIGHT, [])


def test_connection_that_comes_during_a_run_frees_nothing(app, outlook):
    """C30 (G46): the answer of a connection is handled in the middle of a run; Start stays grey all the same."""
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    app.send_tab._init_worker.done.emit(True, "", False)
    assert usable(app) == {"cancel"}

    park.release()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES


def test_refresh_while_connecting_starts_no_second_attempt(app, outlook):
    """Feature F16 (point 209): Refresh beside "Send from" during an attempt to connect waits for that one."""
    app.open_send_tab()
    hold = outlook.hold_connection()
    app.connect_outlook(succeeds=False)
    first = app.send_tab._init_worker
    app.refresh_mailboxes()
    assert app.send_tab._init_worker is first

    hold.release()
    app.wait_connection_end()
    assert app.online_text() == ONLINE
    assert app.progress_lines() == ["✓ Outlook connected"]


@pytest.mark.parametrize("end", ["complete", "with errors", "cancelled", "stopped", "worker error", "preview"])
def test_buttons_after_every_end(end, app, monkeypatch):
    """
    C30: however a run has ended, everything can be used again but Cancel, and what it has left behind is on offer.
    After an error of the worker Resume comes only when the tab is opened again.
    """
    on_offer: set[str] = set()
    app.ready_to_send()
    if end == "with errors":
        app.run_with_failures()
        on_offer = {"retry"}
    elif end == "cancelled":
        app.run_cancelled_after(2)
        on_offer = {"resume"}
    elif end == "stopped":
        app.run_stopped_by_three_failures()
        on_offer = {"resume", "retry"}
    else:
        box = constants.TITLE_COMPLETE
        if end == "worker error":
            monkeypatch.setattr(app.send_tab.outlook_sender, "send_emails_batch", raise_a_made_up_error)
            box = constants.TITLE_SEND_ERROR
        elif end == "preview":
            app.set_preview_mode(True)
            box = constants.TITLE_COMPLETE_IN_PREVIEW_MODE
        app.click_start()
        app.wait_run_end(box)
    assert usable(app) == FREE | on_offer
    if end == "worker error":
        app.open_send_tab()
        assert usable(app) == FREE | {"resume"}


# =============================================================================
# DURING A RUN
# =============================================================================
# The steps that would put another list in the place of the one that is being sent: the step, the way to do the same
# after the run, and the workbook that the window then holds
HELD_BACK = {
    "new session": (
        lambda app, office: app.choose_in_menu(constants.MENU_NEW_SESSION),
        lambda app, office: app.new_session(),
        lambda office: None,
    ),
    "load profile": (
        lambda app, office: app.choose_in_menu(constants.MENU_LOAD_PROFILE),
        lambda app, office: app.load_profile(office.other_profile),
        lambda office: office.other_list.as_posix(),
    ),
    "dropped file": (
        lambda app, office: app.load_list(office.other_list, wait=False),
        lambda app, office: app.load_list(office.other_list),
        lambda office: office.other_list.as_posix(),
    ),
}


@pytest.mark.parametrize("step", HELD_BACK)
def test_list_is_held_back_during_a_run(step, app, office, outlook, dialogs):
    """Q26 (G160): during a run, also one in Preview mode, the step brings message 11 alone; afterwards it works."""
    during_the_run, after_it, workbook = HELD_BACK[step]
    app.ready_to_send()
    campaign = app.set_up()
    for mode, its_end in (
        ("real", constants.TITLE_COMPLETE),
        ("preview", constants.TITLE_COMPLETE_IN_PREVIEW_MODE),
    ):
        app.set_preview_mode(mode == "preview")
        park = app.park_at_pause(2)
        app.click_start()
        park.wait_until_reached()
        already, said = len(dialogs.shown), what_the_tab_says(app)
        dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "ok")
        during_the_run(app, office)
        app.wait_for_reads()
        came = [(shown.title, shown.text) for shown in dialogs.shown[already:]]  # file windows are noted here too
        assert came == [(constants.TITLE_SENDING_IN_PROGRESS, WORDS[mode].please_wait)]
        assert (app.set_up(), what_the_tab_says(app)) == (campaign, said)
        park.release()
        app.wait_run_end(its_end)
    assert outlook.sent_to() == outlook.displayed_to() == ADDRESSES

    after_it(app, office)
    assert app.set_up()["workbook"] == workbook(office)


def test_list_buttons_are_grey_during_a_run(app):
    """Q26, P49: during a run nothing on tab 1 can bring another list; what only looks at the list, or maps it, can."""
    tab = app.window.tab_excel
    controls = {
        "Browse": tab.browse_btn,
        "Worksheet": tab.sheet_combo,
        "Refresh": tab.reload_btn,
        "Apply": tab.apply_offset_btn,
        "Validate Emails": tab.validate_btn,
        "To Email": tab.to_combo,
        "Export Blank Template": tab.export_template_btn,
    }
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    grey = [name for name, control in controls.items() if not control.isEnabled()]
    assert grey == ["Browse", "Worksheet", "Refresh", "Apply"]

    park.release()
    app.wait_run_end()
    assert [name for name, control in controls.items() if not control.isEnabled()] == []


def line_above_the_tabs(app: AppHarness) -> str:
    """What stands above the tabs now; "" when nothing does."""
    line = app.window.run_line
    return line.text() if line.isVisibleTo(app.window) else ""


def line_on_each_tab(app: AppHarness) -> list[str]:
    """Goes from tab 1 to tab 6, where it stays: what stands above the tabs on each of them."""
    tabs, seen = app.window.tab_widget, []
    for place in range(tabs.count()):
        tabs.setCurrentIndex(place)
        seen.append(line_above_the_tabs(app))
    return seen


# How the run ends, and the box that comes then: after a real run, and after one in Preview mode
BOX_AT_THE_END = {
    "complete": (constants.TITLE_COMPLETE, constants.TITLE_COMPLETE_IN_PREVIEW_MODE),
    "cancelled": (None, None),
    "stopped": (constants.TITLE_SENDING_STOPPED, constants.TITLE_PREVIEW_STOPPED),
    "worker error": (constants.TITLE_SEND_ERROR, constants.TITLE_SEND_ERROR),
}


@pytest.mark.parametrize("end", BOX_AT_THE_END)
@pytest.mark.parametrize("mode", ["real", "preview"])
def test_line_above_the_tabs(mode, end, app, outlook, dialogs, monkeypatch):
    """
    Q26, Q27 (G160): during a run a line on tabs 1 to 5 says what the run does not take over; it goes with the run,
    before anybody has closed the box about its end.
    """
    app.ready_to_send()
    app.set_preview_mode(mode == "preview")
    if end == "stopped":
        for row in (2, 3, 4):
            outlook.refuse(ADDRESSES[row])
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    words = WORDS[mode]
    assert line_on_each_tab(app) == [words.on_tab_1, *[words.on_tabs_2_to_5] * 4, ""]

    if end == "cancelled":
        app.click_cancel()
    elif end == "worker error":
        monkeypatch.setattr(app.send_tab.outlook_sender, "send_email", raise_a_made_up_error)
    app.window.tab_widget.setCurrentWidget(app.window.tab_recipients)
    assert line_above_the_tabs(app) == words.on_tabs_2_to_5  # a run that was cancelled still goes

    while_the_box_stands_open = []
    box = BOX_AT_THE_END[end][mode == "preview"]
    if box is not None:
        dialogs.answer(box, "ok", meanwhile=lambda: while_the_box_stands_open.append(line_above_the_tabs(app)))
    park.release()
    app.wait_run_end(box=None)
    assert while_the_box_stands_open == ([] if box is None else [""])
    assert line_on_each_tab(app) == [""] * 6


def test_cancelling_a_preview_run_says_what_it_does(app, outlook):
    """C16, Change 1 (l): nothing is being sent, and the email that still opens after the click is counted as well."""
    app.ready_to_send()
    app.set_preview_mode(True)
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    app.click_cancel()
    assert app.progress_lines()[-1] == "⚠ Cancelling — finishing the email that is being opened…"

    hold.release()
    app.wait_run_end(box=None)
    text = "3 emails were opened in Outlook, then the run was cancelled. Nothing was sent."
    assert (app.status_text(), app.progress_lines()[-1]) == (text, f"ℹ {text}")
    assert (outlook.displayed_to(), outlook.sent_to()) == (ADDRESSES[:3], [])


def test_correction_during_a_run_reaches_the_next_click(app, outlook, dialogs):
    """
    C31, Q27 (G160): a letter that is corrected during a run does not change that run; after Cancel Resume sends it, to
    the waiting clients who are ticked now, and its question says that the others would get none.
    """
    app.ready_to_send()
    parks = [app.park_at_pause(2), app.park_at_pause(3)]
    app.click_start()
    parks[0].wait_until_reached()
    app.compose("Corrected return for {Client Name}", "<p>Dear {Client Name},</p><p>This one is right.</p>")
    app.tick([0, 1, 2, 3, 4, 6])
    parks[0].release()
    parks[1].wait_until_reached()
    app.click_cancel()
    parks[1].release()
    app.wait_run_end(box=None)

    already = len(dialogs.shown)
    app.click_resume()
    question = text_of_the_one_box(constants.TITLE_CONFIRM_RESUME, already, dialogs)
    app.wait_run_end()

    assert question.startswith("Send 3 emails to the clients who are still waiting?\n\n")
    assert question.endswith(
        " Sent so far: 3 of 8.\nNext: deepak@example.com, eshan@example.com, gopal@example.com\n\n"
        "Attention: 5 clients are still waiting, but only 3 of them are ticked in the list on the screen. "
        "The other 2 would get no email."
    )
    corrected = [(ADDRESSES[row], f"Corrected return for {CLIENTS[row][1]}") for row in (3, 4, 6)]
    assert [as_handed(item) for item in outlook.items] == flow_emails([0, 1, 2]) + corrected
    assert outlook.items[2].body_text == "Dear Chandra Motors,\nYour return is attached. Client code: 203."
    assert outlook.items[3].body_text == "Dear Deepak Textiles,\nThis one is right."
    assert outlook.sent_to() == addresses([0, 1, 2, 3, 4, 6])


# =============================================================================
# CLOSING
# =============================================================================
@pytest.mark.parametrize("begun_by", ["start", "resume", "preview without a run before", "preview by resume"])
@pytest.mark.parametrize("at", ["an email in hand", "in a pause"])
def test_closing_finishes_the_email_in_hand(at, begun_by, app, outlook, dialogs):
    """
    C30, Q32 (G10): after a Yes the run is cancelled and the window waits, grey, until the email in hand is noted and
    the thread has ended; so Resume later sends exactly the rest, and a Preview run has changed nothing.
    """
    click, rows = get_ready(begun_by, app)
    is_preview = begun_by.startswith("preview")
    words, record = WORDS["preview" if is_preview else "real"], app.run_record()
    app.hold_after_result("run").release_soon()  # its thread goes on for a moment, so a wait that is missing is seen
    if at == "an email in hand":
        hold, went = outlook.hold_send(3), rows[:3]
    else:
        hold, went = app.park_at_pause(2), rows[:2]
    click()
    hold.wait_until_reached()

    assert click_the_x(app, dialogs) == words.close
    assert not any(usable_parts(app))
    assert app.bottom_line() == words.closing
    already = len(dialogs.shown)
    assert not app.window.close()  # a second click on the X
    assert dialogs.shown[already:] == []
    hold.release()
    assert app.wait_until_closed() == []

    if is_preview:
        assert outlook.displayed_to() == addresses(went)
        assert app.run_record() == record
    else:
        saved = app.run_record()
        assert (saved["open"], saved["sent"], saved["failed"]) == (True, [*range(went[0]), *went], [])
    app = app.restart("yes")
    app.open_send_tab()
    app.click_start() if begun_by == "preview without a run before" else app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES


def test_closing_with_no_goes_on(app, outlook, dialogs):
    """C30, Q32: answered with No the X has done nothing: no Cancel, nothing grey, no session saved. It asks again."""
    import config

    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    (config.SESSIONS_DIR / config.SESSION_FILE).unlink(missing_ok=True)  # the one that was saved when the run started

    assert click_the_x(app, dialogs, "no") == WORDS["real"].close
    assert app.session() is None
    assert all(usable_parts(app))
    assert usable(app) == {"cancel"}
    assert not app.close_wait_runs
    click_the_x(app, dialogs, "no")

    park.release()
    assert app.wait_run_end().text == "Successfully sent 8 emails!"
    assert outlook.sent_to() == ADDRESSES
    assert not app.has_closed


def test_closing_with_the_last_email_in_hand(app, outlook, dialogs):
    """C30, Q32: nobody is left to be cancelled, so the run reaches its end and says so; then the window closes."""
    app.ready_to_send()
    hold = outlook.hold_send(8)
    app.click_start()
    hold.wait_until_reached()
    click_the_x(app, dialogs)
    had_closed = []
    dialogs.answer(constants.TITLE_COMPLETE, "ok", meanwhile=lambda: had_closed.append(app.has_closed))
    hold.release()
    assert app.wait_until_closed() == []

    assert had_closed == [False]
    assert dialogs.shown[-1].text == "Successfully sent 8 emails!"
    assert outlook.sent_to() == ADDRESSES
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)


def test_closing_when_the_worker_breaks_off(app, outlook, dialogs, monkeypatch):
    """
    C30, P51 (not in the plan): an error of the worker ends the run as well, so the window closes after its box. If it
    did not, the app would stay grey for good, for the X does nothing any more.
    """
    app.ready_to_send()
    sender = app.send_tab.outlook_sender
    send_email = sender.send_email

    def break_off(*arguments: Any, **named: Any) -> NoReturn:
        """The email goes, and then comes an error that belongs to no email."""
        send_email(*arguments, **named)
        raise_a_made_up_error()

    monkeypatch.setattr(sender, "send_email", break_off)
    hold = outlook.hold_send(1)
    app.click_start()
    hold.wait_until_reached()
    click_the_x(app, dialogs)
    dialogs.answer(constants.TITLE_SEND_ERROR, "ok")
    hold.release()
    assert app.wait_until_closed() == []
    assert dialogs.titles()[-1] == constants.TITLE_SEND_ERROR
    assert outlook.sent_to() == ADDRESSES[:1]


def test_run_that_ends_while_the_closing_question_stands_open(app, outlook, dialogs):
    """C30, Q32: when the Yes comes there is no run any more to wait for, so the window closes at once."""
    app.ready_to_send()
    hold = outlook.hold_send(8)
    app.click_start()
    hold.wait_until_reached()

    def the_run_ends() -> None:
        """The last email goes, and its box is closed, before anybody answers the question."""
        hold.release()
        app.wait_run_end()

    dialogs.answer(constants.TITLE_SENDING_IN_PROGRESS, "yes", meanwhile=the_run_ends)
    assert app.window.close()
    assert app.wait_until_closed() == []
    assert outlook.sent_to() == ADDRESSES
    record = app.run_record()
    assert (record["open"], record["sent"]) == (False, ALL_EIGHT)


@pytest.mark.parametrize("mode", ["real", "preview"])
@pytest.mark.parametrize(
    "story", ["closes anyway", "stays", "finished meanwhile and Yes", "finished meanwhile and No"]
)
def test_outlook_does_not_finish_the_last_email(story, mode, app, outlook, dialogs):
    """
    C30, P51: 30 seconds after the Yes Outlook still has the email, and the app asks once more. Yes ends the program at
    once and says so in the log; No leaves the app open; and Outlook may answer while the question stands there.
    """
    from utils.file_utils import load_preference

    app.ready_to_send()
    app.set_preview_mode(mode == "preview")
    hold = outlook.hold_send(3)
    app.click_start()
    hold.wait_until_reached()
    session = app.session()
    click_the_x(app, dialogs)
    assert app.close_wait_runs

    def outlook_answers() -> None:
        """The third email is finished after all, and the cancelled run has come to its end."""
        hold.release()
        app.wait_run_end(box=None)

    is_finished = story.startswith("finished")
    answer = "yes" if story in ("closes anyway", "finished meanwhile and Yes") else "no"
    question = after_thirty_seconds(app, dialogs, answer, meanwhile=outlook_answers if is_finished else None)
    assert question == WORDS[mode].close_anyway

    if story == "closes anyway":
        assert app.ended_at_once
        assert len([line for line in app.app_log() if line.endswith(WORDS[mode].in_the_log)]) == 1
        assert load_preference("window_geometry") is not None
        assert session is not None
        assert app.session() == session
        return
    assert not app.ended_at_once
    if answer == "no":
        assert all(usable_parts(app))
        if not is_finished:
            assert click_the_x(app, dialogs, "no") == WORDS[mode].close  # the X asks again, as before the first Yes
            outlook_answers()
        assert not app.has_closed
        assert usable(app) == FREE | ({"resume"} if mode == "real" else set())
    else:
        assert app.wait_until_closed() == []
        app = app.restart("yes")
        app.open_send_tab()
    app.set_preview_mode(False)
    app.click_resume() if mode == "real" else app.click_start()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES


@pytest.mark.parametrize("when", ["when the time is over", "when 13 is answered"])
def test_slow_save_is_never_cut_off(when, app, outlook, dialogs):
    """
    C30, P51: Outlook has answered, and the app is still noting that down. It waits for it, without a question or after
    a Yes to one: ended now, it would send that email a second time. And the log does not leave it at that nobody knows
    about this email.
    """
    app.ready_to_send()
    hold, save = outlook.hold_send(3), None

    def outlook_answers() -> None:
        """The third email has gone, and the save of its success has begun."""
        nonlocal save
        save = app.hold_next_save()
        hold.release()
        save.wait_until_reached()

    app.click_start()
    hold.wait_until_reached()
    if when == "when the time is over":
        outlook_answers()
        click_the_x(app, dialogs)
        already = len(dialogs.shown)
        app.fire_close_wait()
        assert dialogs.shown[already:] == []
    else:
        click_the_x(app, dialogs)
        after_thirty_seconds(app, dialogs, "yes", meanwhile=outlook_answers)
        log = [line.split(" - ", 3)[-1] for line in app.app_log()]
        about_closing = [line for line in log if line.startswith(("Closed while Outlook", "Not closed yet"))]
        last_word = "Not closed yet: Outlook has answered after all, and that is noted down first"
        assert about_closing[-1:] == [last_word]
    assert not app.ended_at_once
    assert not app.has_closed
    assert not any(usable_parts(app))
    assert app.close_wait_runs  # it asks again in 30 seconds, should Outlook have an email in hand then

    save.release()
    assert app.wait_until_closed() == []
    record = app.run_record()
    assert (record["open"], record["sent"]) == (True, [0, 1, 2])
    app = app.restart("yes")
    app.open_send_tab()
    app.click_resume()
    app.wait_run_end()
    assert outlook.sent_to() == ADDRESSES


def test_open_box_at_the_end_of_a_run_brings_no_question(app, outlook, dialogs):
    """C30, P51: the 30 seconds are for Outlook; they stand still as soon as the run has ended, its box open or not."""
    app.ready_to_send()
    hold = outlook.hold_send(8)
    app.click_start()
    hold.wait_until_reached()
    click_the_x(app, dialogs)
    clock_runs = [app.close_wait_runs]
    dialogs.answer(constants.TITLE_COMPLETE, "ok", meanwhile=lambda: clock_runs.append(app.close_wait_runs))
    hold.release()
    assert app.wait_until_closed() == []
    assert clock_runs == [True, False]


# =============================================================================
# A CHECK THE PLAN DOES NOT NAME
# =============================================================================
@pytest.mark.parametrize("then", ["another run", "another test email", "another attempt to connect", "closing"])
def test_thread_that_is_only_ending_is_waited_for(then, app, outlook, dialogs):
    """
    P61 (Section 10.3 looks at the two readings alone): a thread has told its result and runs on for a moment. When the
    next one takes its place, or the window goes, the app waits for it, and the click of that moment counts: in the
    office Qt ends the whole program when a thread that still runs loses its object.
    """
    if then == "another attempt to connect":
        outlook.refuse_connection()
        app.open_send_tab()
        app.hold_after_result("connection").release_soon()
        app.connect_outlook(succeeds=False)
        first = app.send_tab._init_worker
        assert app.online_text() == NOT_AVAILABLE
        outlook.allow_connection()
        app.refresh_mailboxes()
        was_thrown_away = app.send_tab._init_worker is not first and first.isRunning()
        app.wait_connection_end()
        assert app.online_text() == ONLINE, "the click on Refresh was passed over"
        assert not was_thrown_away
        return

    app.ready_to_send()
    if then == "another test email":
        app.hold_after_result("test email").release_soon()
        dialogs.answer(constants.TITLE_TEST_SENT, "ok")
        app.click_test_email()
        first, its_end = app.send_tab._test_worker, "Ready: 8 emails to send"
    else:
        app.hold_after_result("run").release_soon()
        dialogs.answer(constants.TITLE_COMPLETE, "ok")
        app.click_start()
        first, its_end = app.worker, "Complete: 8 sent, 0 failed"
    wait_until(lambda: app.status_text() == its_end, "the window to take the result in")

    if then == "closing":
        assert app.window.close()
        assert app.wait_until_closed() == []
        return
    app.click_start() if then == "another run" else app.click_test_email()
    was_thrown_away = first.isRunning()
    app.wait_run_end() if then == "another run" else app.wait_test_email_end()
    assert outlook.sent_to() == (ADDRESSES if then == "another run" else [constants.OFFICE_MAILBOX[1]]) * 2
    assert not was_thrown_away
