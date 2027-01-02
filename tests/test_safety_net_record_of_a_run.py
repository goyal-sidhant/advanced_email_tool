"""
FILE: tests/test_safety_net_record_of_a_run.py

PURPOSE: Writes down how the app treats the record of a run: each fault of the first repair that 1.2 and 1.3 still have
         to close, as version 1.8.0 has it (with G145, and with G143 as far as the progress file is concerned), and
         what is right and must stay so (plan of 0.1, Section 10.5; five checks more say that they are not in the plan).
         What 1.1 closes has files of its own: test_safe_buttons, test_one_thing_at_a_time and test_another_list.

CONTAINS:
- the clients of the made-up office, and the email each of them gets
- what several checks need: the emails Outlook was handed, the saved record, the buttons on offer, a click that has to
  start a run and one that has to be refused
- the checks of Section 10.5 that are left, in its order: G1, G5, G44, G45, G71, G143, G74 to G76, G116, G129, G145; at
  the end those without a marker

DEPENDS ON:
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the pretend Outlook, the made-up office, the titles of the boxes
- the app itself    → through the window alone; three checks look into the progress file (plan of 0.1, P30)

USED BY:
- pytest
- sub-phases 1.2 and 1.3: each replaces the checks that name it, and those only. Its list:
  py -3.14 -B -m pytest --collect-only -q -m "pins_today(closes_in='1.2')"

HOW TO READ IT:
- "Office ready" is app.ready_to_send(): the flow list, its letter and files, all eight ticked, Outlook connected, the
  Send tab in front. A row is the place of a client in the list, counted from 0.
- Three standard starts: run_cancelled_after(2) leaves rows 0 and 1 sent and the others waiting;
  run_stopped_by_three_failures() rows 0 and 1 sent, 2 to 4 failed, 5 to 7 waiting; run_with_failures() rows 1 and 4
  failed and the others sent.
- "Open" is a saved run that the app takes for unfinished and offers for Resume, whether or not anybody is left to send
  to; "closed" is one it takes for finished.
- Resume and Retry ask before they send (1.1). The driver answers Yes, in click_resume() and click_retry(); what the
  questions say is the matter of test_safe_buttons. A click that ends in another box, such as `Resume Failed`, asks
  nothing: refused() says answer=None for it.

CHANGE LOG:
| Date       | Change  | Why                                                                                    |
|------------|---------|----------------------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part B: so that 1.1 to 1.3 each replace a named check with a named rule |
| 28-12-2026 | Changed | What the checkers of these rows found (points 174 and 175)                             |
| 02-01-2027 | Changed | Sub-phase 1.1, step .2 (its plan, Section 11): the 36 checks of the faults it closes   |
|            |         | are replaced in files of their own, and so is the one of Retry after another list;     |
|            |         | Resume and Retry ask; one check more, so that a promise of G46's checks is kept        |
| 02-01-2027 | Changed | Step .4, dispute D1: G44 no longer says that Retry is gone after a Resume in which     |
|            |         | nobody fails; it is gone once the app has been closed                                  |
"""

# Group 1: Python standard library
from typing import NamedTuple

# Group 2: Third-party libraries
import pytest

# Group 3: This project's modules
from support import constants

pins_today = pytest.mark.pins_today


# =============================================================================
# THE CLIENTS, AND THE EMAIL EACH OF THEM GETS (plan of 0.1, 9.1 and 9.2)
# =============================================================================
class Client(NamedTuple):
    """One row of a made-up list, in the order of its headings."""

    code: int
    name: str
    address: str | None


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
ASHA, BHARAT, CHANDRA, DEEPAK, ESHAN, FARIDA, GOPAL, HARSHA = FLOW_CLIENTS
OTHER_CLIENTS = (
    Client(301, "Indus Mills", "indus@example.org"),
    Client(302, "Jaya Prints", "jaya@example.org"),
    Client(303, "Kiran Tools", "kiran@example.org"),
    Client(304, "Lotus Papers", "lotus@example.org"),
    Client(305, "Mohan Cables", "mohan@example.org"),
)
NEW_CLIENT = Client(209, "Ishan Paints", "ishan@example.com")  # no file in the folder bears this code

ALL_EIGHT = range(8)  # the rows of the flow list
ALL_FIVE = range(5)  # those of the other list
OFFICE_ADDRESS = constants.OFFICE_MAILBOX[1]


def flow_email(client):
    """What a client gets in the flow campaign: the own letter, the notice for everyone and the own file."""
    letter = f"Dear {client.name},\nYour return is attached. Client code: {client.code}."
    files = [constants.NOTICE_FILE, f"{client.code}_GSTR3B.pdf"]
    return Handed(client.address, f"GST return for {client.name}", letter, files)


def flow_emails(rows):
    """The emails of these rows of the flow list, in this order."""
    return [flow_email(FLOW_CLIENTS[row]) for row in rows]


def other_emails(rows):
    """The same for the other list and its campaign."""
    return [
        Handed(
            client.address,
            f"Audit papers for {client.name}",
            f"Dear {client.name},\nPlease send the audit papers. Client code: {client.code}.",
            [constants.OTHER_NOTICE, f"{client.code}_Audit.pdf"],
        )
        for client in (OTHER_CLIENTS[row] for row in rows)
    ]


# =============================================================================
# WHAT SEVERAL CHECKS NEED
# =============================================================================
RESUME = "Resume Previous"
SURE_TO_SEND_ALL_EIGHT = "Are you sure you want to send 8 emails?"
NOT_IN_THE_LIST = (
    "The remaining recipients are not in the current email list.\n\n"
    "Reload the same Excel file and select the same recipients, then try Resume again."
)
STOPPED_BY_ITSELF = (
    "Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue."
)


def retry(count):
    """What stands on the button Retry Failed."""
    return f"↻ Retry {count} Failed"


def successfully_sent(count):
    """The text of the box `Complete`."""
    return f"Successfully sent {count} emails!"


def with_errors(sent, failed):
    """The text of the box `Complete with Errors`."""
    return f"Sent: {sent}\nFailed: {failed}\n\nUse 'Retry {failed} Failed' to send again to just those recipients."


def unfinished_run(count):
    """The line the Send tab writes when it is opened and the saved run is open."""
    return f"⚠ Found incomplete session: {count} sent"


def as_the_client_finds_it(item):
    """One email of the pretend Outlook, without what no client sees."""
    return Handed(item.to, item.subject, item.body_text, [file["name"] for file in item.attachments])


def handed(outlook):
    """Every email that was really sent, in the order in which the app made them; one sent twice stands there twice."""
    return [as_the_client_finds_it(item) for item in outlook.items for _ in range(item.send_count)]


def record(app):
    """What the app has saved about the newest run, without the mailbox; None when it has saved nothing."""
    saved = app.run_record()
    return saved and {name: value for name, value in saved.items() if name != "account"}


def closed(planned, sent, failed=()):
    """A record of a run that the app takes for finished."""
    return {"open": False, "planned": list(planned), "sent": list(sent), "failed": list(failed)}


def still_open(planned, sent, failed=()):
    """A record of a run for which the app offers Resume Previous."""
    return closed(planned, sent, failed) | {"open": True}


def on_offer(app):
    """Which of Resume Previous and Retry Failed a person could click on the Send tab, by the words on them."""
    buttons = app.buttons()
    return [button["text"] for button in (buttons["resume"], buttons["retry"]) if button["shown"] and button["enabled"]]


def run_to_its_end(app, click, box=constants.TITLE_COMPLETE):
    """
    A click that has to start a run: waits for the end of that run and gives back the box that comes then. When no run
    has started, it says which boxes came instead.
    """
    __tracebackhide__ = True
    run_before, boxes_before = app.worker, len(app.dialogs.shown)
    click()
    if app.worker is run_before:
        came = [f"`{shown.title}`: {shown.text}" for shown in app.dialogs.shown[boxes_before:]]
        raise AssertionError(f"The click has started no run; the boxes that came: {came}")
    return app.wait_run_end(box)


def refused(app, click, title):
    """A click on Resume or Retry that has to end in this box, without a question and a run: gives back its text."""
    __tracebackhide__ = True
    run_before, boxes_before = app.worker, len(app.dialogs.shown)
    app.dialogs.answer(title, "ok")
    click(answer=None)
    if app.worker is not run_before:
        raise AssertionError(f"The click has started a run; the box `{title}` should have come")
    came = app.dialogs.shown[boxes_before:]
    assert [shown.title for shown in came] == [title]
    return came[0].text


def last_question_of_start(dialogs):
    """The text of the question that Start Sending has asked last."""
    return [shown.text for shown in dialogs.shown if shown.title == constants.TITLE_CONFIRM_SEND][-1]


def leave_somebody_waiting(app, button):
    """
    For "resume" a run that was cancelled after two emails; for "retry" one that has ended with two failures, which
    Outlook would take now. Gives back the click on that button.
    """
    if button == "resume":
        app.run_cancelled_after(2)
        return app.click_resume
    app.run_with_failures()
    app.outlook.accept_everything()
    return app.click_retry


def stop_between_two_groups(app, how):
    """
    A run that leaves both groups behind, clients whose emails failed and clients who were not tried yet: "stopped" by
    itself after three failures, or "cancelled" after one. Outlook then takes everything again. Gives back the rows
    sent, failed and waiting.
    """
    if how == "stopped":
        app.run_stopped_by_three_failures()
        groups = [0, 1], [2, 3, 4], [5, 6, 7]
    else:
        app.outlook.refuse(BHARAT.address)
        app.run_cancelled_after(3)
        groups = [0, 2], [1], [3, 4, 5, 6, 7]
    app.outlook.accept_everything()
    return groups


def save_the_list(office, clients):
    """The office saves the flow list under its own name, with these clients."""
    office.write_list(constants.FLOW_LIST, HEADINGS, clients)


def refresh(app):
    """
    A click on Refresh on the Excel tab, and the Send tab opened again. Everyone is ticked: today Refresh does that by
    itself (G19), and no check here is about it.
    """
    app.refresh_list()
    app.tick_all()
    app.open_send_tab()


def failed_saves(app):
    """The lines of the app's log about a save of the progress that this test has made fail."""
    return [line for line in app.app_log() if line.endswith(constants.LOG_OF_A_FAILED_SAVE + constants.REFUSED_SAVE)]


def said_about_saving(app):
    """Whatever a person could have read about a save: the progress list with its wiped lines, the status, the boxes."""
    boxes = [f"{shown.title}: {shown.text}" for shown in app.dialogs.shown]
    texts = [*app.progress_history(), app.status_text(), *boxes]
    # ASSUMPTION(28-12-2026): whatever the app will say about a save that fails holds "save", "saved" or "saving"
    return [text for text in texts if "sav" in text.lower()]


def said_about_a_run(app):
    """The lines that stand in the progress list, but for the one about the connection: that one may be there or not."""
    return [line for line in app.progress_lines() if line != "✓ Outlook connected"]


def progress_file():
    """Where the progress of a run is saved: for the checks that are about the file itself (plan of 0.1, P30)."""
    import config

    return config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE


# =============================================================================
# G1: RESUME AND RETRY KNOW THE CLIENTS BY THEIR ROW NUMBERS ALONE
# =============================================================================
@pins_today(gap="G1", closes_in="1.2")
def test_today_g1_resume_sends_to_same_row_numbers_of_another_list(app, outlook):
    """
    pins today's behaviour — G1; change only through the Brief.
    With another list on the screen, Resume sends to the clients who stand at the old row numbers there; those who were
    waiting get nothing, and the run is closed.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.ready_to_send("other")

    box = run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1]) + other_emails([2, 3, 4])
    assert box.text == successfully_sent(3)
    assert record(app) == closed(planned=ALL_EIGHT, sent=[0, 1, 2, 3, 4])


@pins_today(gap="G1", closes_in="1.2")
@pytest.mark.parametrize("button", ["resume", "retry"])
def test_today_g1_rows_moved_in_the_same_list(button, app, office, outlook):
    """
    pins today's behaviour — G1; change only through the Brief.
    One new client on top of the same list moves everybody down by one row: some get their email a second time, and some
    of those who were waiting, or had failed, never.
    """
    app.ready_to_send()
    click = leave_somebody_waiting(app, button)
    save_the_list(office, [NEW_CLIENT, *FLOW_CLIENTS])
    refresh(app)

    box = run_to_its_end(app, click)

    if button == "resume":  # Bharat, row 1, for the second time; Harsha, row 7, never
        assert handed(outlook) == flow_emails([0, 1]) + flow_emails([1, 2, 3, 4, 5, 6])
        assert box.text == successfully_sent(6)
        assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)
    else:  # Asha and Deepak for the second time; Bharat and Eshan, whose emails had failed, never
        assert handed(outlook) == flow_emails([0, 2, 3, 5, 6, 7]) + flow_emails([0, 3])
        assert box.text == successfully_sent(2)
        assert record(app) == closed(planned=[1, 4], sent=[1, 4])


ESHAN_WITH_BHARATS_ADDRESS = ESHAN._replace(address=BHARAT.address)
FLOW_CLIENTS_WITH_A_SHARED_ADDRESS = (
    ASHA, BHARAT, CHANDRA, DEEPAK, ESHAN_WITH_BHARATS_ADDRESS, FARIDA, GOPAL, HARSHA
)


def leave_eshan_waiting(app, office, button):
    """
    The flow list, in which Eshan has the address of Bharat; and a run that has sent to Bharat but not to Eshan. For
    "resume" it was cancelled after two emails, for "retry" Eshan's own file was refused. Gives back the click.
    """
    save_the_list(office, FLOW_CLIENTS_WITH_A_SHARED_ADDRESS)
    app.ready_to_send()
    if button == "resume":
        app.run_cancelled_after(2)
        return app.click_resume
    app.outlook.refuse_attachment(f"{ESHAN.code}_GSTR3B.pdf")
    run_to_its_end(app, app.click_start, constants.TITLE_COMPLETE_WITH_ERRORS)
    app.outlook.accept_everything()
    return app.click_retry


@pins_today(gap="G1", closes_in="1.2")
@pytest.mark.parametrize("button", ["resume", "retry"])
def test_today_g1_clients_with_one_address_change_places(button, app, office, outlook):
    """
    pins today's behaviour — G1; change only through the Brief.
    Two clients share an address, and their rows change places: the one who had the email gets it again, the other
    never. Seen by the address alone, nothing is wrong.
    """
    click = leave_eshan_waiting(app, office, button)
    save_the_list(office, [ASHA, ESHAN_WITH_BHARATS_ADDRESS, CHANDRA, DEEPAK, BHARAT, FARIDA, GOPAL, HARSHA])
    refresh(app)

    box = run_to_its_end(app, click)

    if button == "resume":
        expected = [ASHA, BHARAT, CHANDRA, DEEPAK, BHARAT, FARIDA, GOPAL, HARSHA]
        assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)
    else:
        expected = [ASHA, BHARAT, CHANDRA, DEEPAK, FARIDA, GOPAL, HARSHA, BHARAT]
        assert record(app) == closed(planned=[4], sent=[4])
    assert handed(outlook) == [flow_email(client) for client in expected]
    assert box.text == successfully_sent(6 if button == "resume" else 1)
    assert outlook.send_count(BHARAT.address) == 2


# As version 1.8.0 leaves it after one email sent and one failed ([Data] 5.5 c); typed in full, never taken from a run
PROGRESS_FILE_OF_VERSION_1_8_0 = """{
  "session_id": "20261221_101500",
  "started_at": "2026-12-21T10:15:00.123456",
  "total_recipients": 3,
  "planned_indices": [
    0,
    2,
    4
  ],
  "excel_file": "",
  "sending_account": "office@example.com",
  "completed_indices": [
    0
  ],
  "failed_indices": [
    2
  ],
  "last_updated": "2026-12-21T10:15:02.345678",
  "status": "in_progress",
  "progress_percent": 66.66666666666666
}"""


@pins_today(gap="G1", closes_in="1.2", note="question 1")
def test_today_g1_progress_file_of_version_1_8_0_is_continued_by_row_number(app, outlook):
    """
    pins today's behaviour — G1; change only through the Brief.
    A progress file of this version names no client, only rows; Resume takes whoever stands there now.
    """
    progress_file().write_text(PROGRESS_FILE_OF_VERSION_1_8_0, encoding="utf-8")
    app.ready_to_send()
    assert app.progress_lines()[-1] == unfinished_run("1/3")

    box = run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([4])
    assert box.text == successfully_sent(1)
    assert record(app) == closed(planned=[0, 2, 4], sent=[0, 4], failed=[2])


# =============================================================================
# G5: START SENDING TAKES NO NOTICE OF AN UNFINISHED RUN
# =============================================================================
@pins_today(gap="G5", closes_in="1.2")
def test_today_g5_start_after_cancel_sends_everyone_again(app, outlook, dialogs):
    """
    pins today's behaviour — G5; change only through the Brief.
    The question of Start says nothing of the run that was cancelled, and the two clients who had their email get it
    once more.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    boxes_before = len(dialogs.shown)

    box = run_to_its_end(app, app.click_start)

    assert dialogs.titles()[boxes_before:] == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert last_question_of_start(dialogs) == SURE_TO_SEND_ALL_EIGHT
    assert handed(outlook) == flow_emails([0, 1]) + flow_emails(ALL_EIGHT)
    assert box.text == successfully_sent(8)
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


# =============================================================================
# G44 AND G45: RESUME CLOSES A RUN THAT HAS FAILED CLIENTS LEFT, AND RETRY LOSES THOSE NOT YET TRIED
# =============================================================================
@pins_today(gap="G44", closes_in="1.2")
@pytest.mark.parametrize("how", ["same sitting", "after a restart", "after Cancel"])
def test_today_g44_resume_skips_failed_clients_and_says_successfully_sent(how, app, outlook):
    """
    pins today's behaviour — G44; change only through the Brief.
    Resume sends to the clients not yet tried, says `Successfully sent` and closes the run, although some of its emails
    have failed. Since 1.1 these clients stay behind Retry all the same (its plan, 8.6; dispute D1), but only until the
    app is closed: then no button is left for them.
    """
    app.ready_to_send()
    sent, failed, waiting = stop_between_two_groups(app, "cancelled" if how == "after Cancel" else "stopped")
    if how == "after a restart":
        app = app.restart("yes")
        app.open_send_tab()

    box = run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails(sent + waiting)
    assert box.text == successfully_sent(len(waiting))
    assert record(app) == closed(planned=ALL_EIGHT, sent=sent + waiting, failed=failed)
    assert on_offer(app) == [retry(len(failed))]
    app = app.restart("yes")
    app.open_send_tab()
    assert on_offer(app) == []


@pins_today(gap="G45", closes_in="1.2")
@pytest.mark.parametrize("how", ["stopped", "cancelled"])
def test_today_g45_retry_drops_clients_not_yet_tried(how, app, outlook):
    """
    pins today's behaviour — G45; change only through the Brief.
    Retry sends to the clients whose emails had failed and puts a new record in the place of the old one: those not yet
    tried stand nowhere any more, also after a restart.
    """
    app.ready_to_send()
    sent, failed, _waiting = stop_between_two_groups(app, how)

    box = run_to_its_end(app, app.click_retry)

    assert handed(outlook) == flow_emails(sent + failed)
    assert box.text == successfully_sent(len(failed))
    assert record(app) == closed(planned=failed, sent=failed)
    app.open_send_tab()
    assert on_offer(app) == []
    app = app.restart("yes")
    app.open_send_tab()
    assert on_offer(app) == []


@pins_today(gap="G45", closes_in="1.2")
def test_today_g45_retry_that_fails_again_leaves_nobody_to_resume(app, outlook):
    """
    pins today's behaviour — G45; change only through the Brief.
    The emails of a Retry are refused once more: Resume then finds nobody, because the clients not yet tried are
    forgotten all the same.
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures()

    run_to_its_end(app, app.click_retry, constants.TITLE_SENDING_STOPPED)
    assert on_offer(app) == [RESUME, retry(3)]

    outlook.accept_everything()
    assert refused(app, app.click_resume, constants.TITLE_RESUME_FAILED) == NOT_IN_THE_LIST
    assert handed(outlook) == flow_emails([0, 1])
    assert record(app) == still_open(planned=[2, 3, 4], sent=[], failed=[2, 3, 4])


# =============================================================================
# G71 AND G143: PROGRESS THAT IS NOT SAVED, OR CANNOT BE READ, IS HIDDEN
# =============================================================================
@pins_today(gap="G71", closes_in="1.3")
def test_today_g71_failed_save_then_cancel_sends_two_clients_twice(app, outlook, dialogs):
    """
    pins today's behaviour — G71; change only through the Brief.
    The progress of two emails cannot be saved, and only the app's log says so; after Cancel, Resume goes by the older
    file and sends these two once more.
    """
    app.ready_to_send()
    second, fourth = app.park_at_pause(2), app.park_at_pause(4)
    app.click_start()
    second.wait_until_reached()
    app.fail_progress_saves(True)
    second.release()
    fourth.wait_until_reached()
    app.click_cancel()
    fourth.release()
    app.wait_run_end(box=None)
    app.fail_progress_saves(False)

    assert handed(outlook) == flow_emails([0, 1, 2, 3])
    assert dialogs.titles() == [constants.TITLE_CONFIRM_SEND]
    assert said_about_saving(app) == []
    assert len(failed_saves(app)) == 2
    assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1])

    run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1, 2, 3]) + flow_emails([2, 3, 4, 5, 6, 7])
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


@pins_today(gap="G71", closes_in="1.3")
def test_today_g71_failed_saves_to_the_end_offer_the_run_again(app, outlook):
    """
    pins today's behaviour — G71; change only through the Brief.
    No save works from the third email to the end: the run says `Successfully sent 8 emails!`, yet it is offered once
    more and then sends to six clients a second time.
    """
    app.ready_to_send()
    park = app.park_at_pause(2)
    app.click_start()
    park.wait_until_reached()
    app.fail_progress_saves(True)
    park.release()
    box = app.wait_run_end()
    app.fail_progress_saves(False)

    assert box.text == successfully_sent(8)
    assert said_about_saving(app) == []
    assert len(failed_saves(app)) == 7  # six emails, and the end of the run
    assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1])

    app.open_send_tab()
    assert on_offer(app) == [RESUME]
    run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails(ALL_EIGHT) + flow_emails([2, 3, 4, 5, 6, 7])
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


@pytest.mark.parametrize(
    "which",
    [
        pytest.param("third client", marks=pins_today(gap="G71", closes_in="1.3")),
        pytest.param("end of the run", marks=pins_today(gap="G71", closes_in="1.3", note="1.2 may cure it first")),
    ],
)
def test_today_g71_one_failed_save_passes_without_a_word(which, app, outlook):
    """
    pins today's behaviour — G71; change only through the Brief.
    A single save fails. In the middle of a run the next one makes up for it; at the very end nothing does, and a run in
    which nobody is left waiting stays on offer.
    """
    app.ready_to_send()
    if which == "third client":
        second, third, fourth = app.park_at_pause(2), app.park_at_pause(3), app.park_at_pause(4)
        app.click_start()
        second.wait_until_reached()
        app.fail_progress_saves(True, times=1)
        second.release()
        third.wait_until_reached()
        assert handed(outlook) == flow_emails([0, 1, 2])
        assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1])
        third.release()
        fourth.wait_until_reached()
        assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1, 2, 3])
        fourth.release()
        box = app.wait_run_end()
        assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)
    else:
        last = app.park_at_pause(7)
        app.click_start()
        last.wait_until_reached()
        last.release()
        # Qt's own wait, in which the window does not work: all eight are noted, but the run is not closed yet
        assert app.worker.wait(1000 * constants.WAIT_SECONDS)
        app.fail_progress_saves(True, times=1)
        box = app.wait_run_end()
        assert said_about_saving(app) == []  # now, because the tab writes a new status line when it is opened again
        assert record(app) == still_open(planned=ALL_EIGHT, sent=ALL_EIGHT)
        app.open_send_tab()
        assert app.progress_lines()[-1] == unfinished_run("8/8")
        assert on_offer(app) == [RESUME]
        assert refused(app, app.click_resume, constants.TITLE_RESUME_FAILED) == NOT_IN_THE_LIST

    assert handed(outlook) == flow_emails(ALL_EIGHT)
    assert box.text == successfully_sent(8)
    assert said_about_saving(app) == []
    assert len(failed_saves(app)) == 1


@pins_today(gap="G71", closes_in="1.3", note="1.2 may cure it first")
@pytest.mark.parametrize("earlier", ["no earlier run", "an earlier finished run", "an earlier unfinished run"])
def test_today_g71_first_save_fails(earlier, app, outlook):
    """
    pins today's behaviour — G71; change only through the Brief.
    The very first save of a run fails, and it starts all the same: its progress is noted nowhere, or in the record of
    the run before, and Resume goes by that one.
    """
    app.ready_to_send()
    if earlier == "an earlier finished run":
        run_to_its_end(app, app.click_start)
        file_before = app.checkpoint()
    elif earlier == "an earlier unfinished run":
        app.tick([0, 1, 2, 3])
        app.open_send_tab()
        app.run_cancelled_after(1)
        app.tick_all()
        app.open_send_tab()
    sent_before = len(handed(outlook))

    app.fail_progress_saves(True, times=1)
    app.run_cancelled_after(2)

    assert handed(outlook)[sent_before:] == flow_emails([0, 1])
    assert len(failed_saves(app)) == 1
    if earlier == "no earlier run":
        assert record(app) is None
        assert refused(app, app.click_resume, constants.TITLE_RESUME_FAILED) == "No checkpoint found"
    elif earlier == "an earlier finished run":
        file_now = app.checkpoint()
        assert file_now["completed_indices"] == [0, 1]
        # The number of the run alone proves nothing: it counts in seconds, and two quick starts can share one
        for key in ("session_id", "started_at", "completed_at", "final_completed"):
            assert file_now[key] == file_before[key]
        assert file_now["final_completed"] == 8
        why_not = refused(app, app.click_resume, constants.TITLE_RESUME_FAILED)
        assert why_not == "No incomplete session to resume"
    else:
        assert record(app) == still_open(planned=[0, 1, 2, 3], sent=[0, 1])
        box = run_to_its_end(app, app.click_resume)
        assert box.text == successfully_sent(2)
        assert handed(outlook)[sent_before:] == flow_emails([0, 1, 2, 3])
        assert record(app) == closed(planned=[0, 1, 2, 3], sent=[0, 1, 2, 3])


@pins_today(gap="G143", closes_in="1.2", note="question 11")
def test_today_g143_unreadable_progress_file_is_passed_over(app, outlook, dialogs):
    """
    pins today's behaviour — G143; change only through the Brief.
    The progress file is cut short, as a power cut can leave it: the app behaves as if there had been no run, and Start
    sends to everyone once more.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    file = progress_file()
    file.write_text(file.read_text(encoding="utf-8")[:40], encoding="utf-8")
    boxes_before = len(dialogs.shown)

    app = app.restart("yes")
    app.open_send_tab()

    assert dialogs.titles()[boxes_before:] == [constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION]
    assert said_about_a_run(app) == []
    assert app.status_text() == "Ready: 8 emails to send"
    assert on_offer(app) == []
    errors = [line for line in app.app_log() if " - ERROR - " in line]
    assert errors != []
    assert [line for line in errors if " - ERROR - Error loading checkpoint: " not in line] == []

    run_to_its_end(app, app.click_start)

    assert dialogs.titles()[boxes_before + 1 :] == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert last_question_of_start(dialogs) == SURE_TO_SEND_ALL_EIGHT
    assert handed(outlook) == flow_emails([0, 1]) + flow_emails(ALL_EIGHT)
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


# =============================================================================
# G74: RESUME LEAVES OUT WHOEVER IS NOT TICKED, AND CLOSES THE RUN
# =============================================================================
@pins_today(gap="G74", closes_in="1.2")
@pytest.mark.parametrize("why", ["no longer ticked", "gone from the list"])
def test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run(why, app, office, outlook, dialogs):
    """
    pins today's behaviour — G74; change only through the Brief.
    Two of the waiting clients are not on the screen when Resume is clicked: they get nothing, and when they are back
    the run is not on offer any more. (From 1.1 on the question says how many are left out, but not who they are.)
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    if why == "no longer ticked":
        app.tick([0, 1, 2, 3, 4, 5])
        app.open_send_tab()
    else:
        save_the_list(office, FLOW_CLIENTS[:6])
        refresh(app)

    box = run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1]) + flow_emails([2, 3, 4, 5])
    assert box.text == successfully_sent(4)
    assert app.status_text() == "Complete: 4 sent, 0 failed"
    seen = app.progress_lines() + [shown.text for shown in dialogs.shown]
    assert [text for text in seen if "gopal" in text.lower() or "harsha" in text.lower()] == []
    assert record(app) == closed(planned=ALL_EIGHT, sent=[0, 1, 2, 3, 4, 5])

    if why == "no longer ticked":
        app.tick_all()
        app.open_send_tab()
    else:
        save_the_list(office, FLOW_CLIENTS)
        refresh(app)
    assert [email.row_index for email in app.emails()] == list(ALL_EIGHT)
    assert on_offer(app) == []
    assert [line for line in app.progress_lines() if "incomplete session" in line] == []


@pins_today(gap="G74", closes_in="1.2")
def test_today_g74_resume_with_nobody_waiting_ticked_refuses(app, outlook):
    """
    pins today's behaviour — G74; change only through the Brief.
    Only when none of the waiting clients is ticked does Resume refuse, and the run stays open; its reason speaks of the
    list, not of the ticks.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.tick([0, 1])
    app.open_send_tab()

    assert refused(app, app.click_resume, constants.TITLE_RESUME_FAILED) == NOT_IN_THE_LIST

    assert handed(outlook) == flow_emails([0, 1])
    assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1])


# =============================================================================
# G75: CLIENTS WHOSE EMAILS FAILED ARE SOON FORGOTTEN
# =============================================================================
@pins_today(gap="G75", closes_in="1.2")
def test_today_g75_failed_clients_forgotten_after_a_restart(app, dialogs):
    """
    pins today's behaviour — G75; change only through the Brief.
    After a restart nothing on the screen says that two emails have failed, although the saved record still names the
    two rows.
    """
    app.ready_to_send()
    app.run_with_failures()
    boxes_before = len(dialogs.shown)

    app = app.restart("yes")
    app.open_send_tab()

    assert dialogs.titles()[boxes_before:] == [constants.TITLE_RESTORE_PREVIOUS_SESSION_QUESTION]
    assert said_about_a_run(app) == []
    assert app.status_text() == "Ready: 8 emails to send"
    assert on_offer(app) == []
    assert record(app) == closed(planned=ALL_EIGHT, sent=[0, 2, 3, 5, 6, 7], failed=[1, 4])


@pins_today(gap="G75", closes_in="1.2")
def test_today_g75_failed_clients_forgotten_when_another_run_starts(app):
    """
    pins today's behaviour — G75; change only through the Brief.
    Another run of the same list takes the place of the record in which the two failed clients stood, and Retry does not
    come back.
    """
    not_failed = [0, 2, 3, 5, 6, 7]
    app.ready_to_send()
    app.run_with_failures()
    app.tick(not_failed)
    app.open_send_tab()
    assert on_offer(app) == [retry(2)]

    park = app.park_at_pause(1)
    app.click_start()
    assert on_offer(app) == []
    park.wait_until_reached()
    assert record(app) == still_open(planned=not_failed, sent=[0])
    park.release()
    app.wait_run_end()

    app.tick_all()
    app.open_send_tab()
    assert on_offer(app) == []
    assert record(app) == closed(planned=not_failed, sent=not_failed)


@pins_today(gap="G75", closes_in="1.2")
def test_today_g75_retry_of_some_failed_clients_forgets_the_others(app, outlook):
    """
    pins today's behaviour — G75; change only through the Brief.
    Of two failed clients only one is ticked: Retry says 2, sends to that one, and the other is forgotten.
    """
    app.ready_to_send()
    app.run_with_failures()
    outlook.accept_everything()
    app.tick([1])
    app.open_send_tab()
    assert on_offer(app) == [retry(2)]

    box = run_to_its_end(app, app.click_retry)

    assert handed(outlook) == flow_emails([0, 2, 3, 5, 6, 7]) + flow_emails([1])
    assert box.text == successfully_sent(1)
    assert record(app) == closed(planned=[1], sent=[1])
    app.tick_all()
    app.open_send_tab()
    assert on_offer(app) == []
    app = app.restart("yes")
    app.open_send_tab()
    assert on_offer(app) == []


# =============================================================================
# G76: WITH NOBODY LEFT WAITING, RESUME GIVES AN UNTRUE REASON
# =============================================================================
@pins_today(gap="G76", closes_in="1.2")
@pytest.mark.parametrize(
    "why",
    ["refused", pytest.param("blank addresses", marks=pins_today(gap="G6", closes_in="Change 7")), "exactly three"],
)
def test_today_g76_resume_with_only_failed_left_gives_untrue_reason(why, app, office, outlook):
    """
    pins today's behaviour — G76; change only through the Brief.
    (`blank addresses` pins G6 as well.) The last three emails of a run fail: it says `use Resume`, but Resume finds
    nobody, blames the list, and never goes away.
    """
    sent, failed = [0, 1, 2, 3, 4], [5, 6, 7]
    if why == "blank addresses":
        without_an_address = [client._replace(address=None) for client in FLOW_CLIENTS[5:]]
        save_the_list(office, [*FLOW_CLIENTS[:5], *without_an_address])
    app.ready_to_send()
    if why == "exactly three":
        sent, failed = [], [0, 1, 2]
        app.tick(failed)
        app.open_send_tab()
    if why == "blank addresses":
        run_to_its_end(app, app.click_start, constants.TITLE_SENDING_STOPPED)
        assert app.progress_lines().count("✗ Failed: Unknown - No recipients specified") == 3
    else:
        app.run_stopped_by_three_failures(failed)
    assert app.status_text() == f"Stopped: {len(sent)} sent, 3 failed"

    assert refused(app, app.click_resume, constants.TITLE_RESUME_FAILED) == NOT_IN_THE_LIST

    assert handed(outlook) == flow_emails(sent)
    assert on_offer(app) == [RESUME, retry(3)]
    app.open_send_tab()
    assert app.progress_lines()[-1] == unfinished_run(f"{len(sent)}/{len(sent + failed)}")
    assert on_offer(app) == [RESUME, retry(3)]
    assert record(app) == still_open(planned=sent + failed, sent=sent, failed=failed)


# =============================================================================
# G116 AND G129: THE WORDS AND NUMBERS AT THE END OF A RUN
# =============================================================================
@pins_today(gap="G116", closes_in="1.2")
@pytest.mark.parametrize("how", ["cancelled", "stopped"])
def test_today_g116_stopped_run_is_logged_as_completed(how, app):
    """
    pins today's behaviour — G116; change only through the Brief.
    Before it says that a run was cancelled or stopped, the progress list calls it completed, and it counts against the
    emails tried, not against the eight planned.
    """
    app.ready_to_send()
    if how == "cancelled":
        app.run_cancelled_after(2)
        completed, really, done = "✓ Completed: Email sending (2 successful)", "⚠ Operation cancelled by user", "2/2"
    else:
        app.run_stopped_by_three_failures()
        completed, really = "⚠ Completed: Email sending (2 successful, 3 failed)", f"✗ {STOPPED_BY_ITSELF}"
        done = "2/5"

    assert app.progress_lines()[-2:] == [completed, really]
    assert app.progress_summary() == f"Done: {done}"


@pins_today(gap="G116", closes_in="1.2")
@pytest.mark.parametrize("button", ["resume", "retry"])
def test_today_g116_resume_and_retry_lines_are_wiped(button, app, outlook):
    """
    pins today's behaviour — G116; change only through the Brief.
    Resume and Retry write how many emails they are about to send, and empty the list in the same moment: that line is
    gone, and so are the names of those who had failed.
    """
    app.ready_to_send()
    click = leave_somebody_waiting(app, button)
    if button == "resume":
        from_before, wiped = f"✓ Sent to: {ASHA.address}", "ℹ Resuming with 6 remaining"
    else:
        from_before = f"✗ Failed: {BHARAT.address} - Error: {constants.REFUSED_EMAIL}"
        wiped = "ℹ Retrying 2 failed recipient(s)…"
    assert from_before in app.progress_lines()

    hold = outlook.hold_send(1)
    click()
    hold.wait_until_reached()

    assert app.progress_history().count(wiped) == 1
    assert app.progress_lines() == ["ℹ Starting: Sending emails"]
    hold.release()
    app.wait_run_end()


@pins_today(gap="G129", closes_in="1.2")
def test_today_g129_end_message_and_retry_button_disagree(app, outlook):
    """
    pins today's behaviour — G129; change only through the Brief.
    After a Resume in which one more email fails, the box speaks of `Retry 1 Failed`, but the button also counts the
    three of before.
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures()
    outlook.accept_everything()
    outlook.refuse(GOPAL.address)

    box = run_to_its_end(app, app.click_resume, constants.TITLE_COMPLETE_WITH_ERRORS)

    assert handed(outlook) == flow_emails([0, 1]) + flow_emails([5, 7])
    assert box.text == with_errors(sent=2, failed=1)
    assert on_offer(app) == [retry(4)]
    assert record(app) == closed(planned=ALL_EIGHT, sent=[0, 1, 5, 7], failed=[2, 3, 4, 6])


# =============================================================================
# G145: WHAT ANOTHER START DOES TO A STOPPED RUN
# =============================================================================
@pytest.mark.parametrize(
    "what",
    [
        pytest.param("another list", marks=pins_today(gap="G145", closes_in="1.2")),
        pytest.param("a few clients", marks=pins_today(gap="G145", closes_in="1.2", note="new question")),
    ],
)
def test_today_g145_any_other_start_forgets_the_waiting_clients(what, app, outlook, dialogs):
    """
    pins today's behaviour — G145; change only through the Brief.
    Six clients are waiting; whatever is started in between takes the place of their record. Resume is gone, and Start
    sends to those who had their email once more.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    assert on_offer(app) == [RESUME]

    if what == "another list":
        app.ready_to_send("other")
    else:
        app.tick([7])
        app.open_send_tab()
    run_to_its_end(app, app.click_start)
    in_between = ALL_FIVE if what == "another list" else [7]
    assert record(app) == closed(planned=in_between, sent=in_between)

    if what == "another list":
        app.ready_to_send()
    else:
        app.tick_all()
        app.open_send_tab()
    assert on_offer(app) == []
    app = app.restart("yes")
    app.open_send_tab()
    assert on_offer(app) == []

    run_to_its_end(app, app.click_start)
    assert last_question_of_start(dialogs) == SURE_TO_SEND_ALL_EIGHT
    sent_in_between = other_emails(ALL_FIVE) if what == "another list" else flow_emails([7])
    assert handed(outlook) == flow_emails([0, 1]) + sent_in_between + flow_emails(ALL_EIGHT)


# =============================================================================
# WHAT IS RIGHT TODAY, AND THE FIRST REPAIR MUST NOT LOSE
# =============================================================================
@pytest.mark.parametrize("button", ["resume", "retry"])
def test_two_clients_with_one_address_each_get_their_own_email(button, app, office, outlook):
    """C3, Q23: whoever is told from others by the address alone would leave Eshan out, or send to Bharat twice."""
    click = leave_eshan_waiting(app, office, button)

    run_to_its_end(app, click)

    everybody = [flow_email(client) for client in FLOW_CLIENTS_WITH_A_SHARED_ADDRESS]
    assert sorted(handed(outlook)) == sorted(everybody)
    to_the_shared_address = [email for email in handed(outlook) if email.to == BHARAT.address]
    assert to_the_shared_address == [flow_email(BHARAT), flow_email(ESHAN_WITH_BHARATS_ADDRESS)]


def test_clients_ticked_after_the_stop_are_no_part_of_the_run(app, outlook):
    """R34: a run stays with the clients it was started for; two who are ticked only later get nothing from Resume."""
    app.ready_to_send()
    app.tick([0, 1, 2, 3, 4, 5])
    app.open_send_tab()
    app.run_cancelled_after(2)
    app.tick_all()
    app.open_send_tab()

    run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1]) + flow_emails([2, 3, 4, 5])
    assert record(app) == closed(planned=[0, 1, 2, 3, 4, 5], sent=[0, 1, 2, 3, 4, 5])


@pytest.mark.parametrize("meanwhile", ["another list", "new session"])
def test_waiting_clients_can_be_resumed_after_a_look_at_another_list(meanwhile, app, outlook):
    """C5 (not in the plan): a cancelled run stays resumable, whatever was on the screen before its list came back."""
    app.ready_to_send()
    app.run_cancelled_after(2)
    if meanwhile == "new session":
        app.new_session()
    else:
        app.ready_to_send("other")
    app.ready_to_send()
    assert on_offer(app) == [RESUME]

    run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1]) + flow_emails([2, 3, 4, 5, 6, 7])
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


def test_client_left_by_a_cancelled_retry_stays_on_offer(app, outlook):
    """
    C3, C5 (not in the plan): Retry is cancelled after the first of two clients; the other one is still on offer, by one
    of the two buttons (today Resume), and gets the email once.
    """
    app.ready_to_send()
    app.run_with_failures()
    outlook.accept_everything()
    park = app.park_at_pause(1)
    app.click_retry()
    park.wait_until_reached()
    app.click_cancel()
    park.release()
    app.wait_run_end(box=None)
    assert handed(outlook) == flow_emails([0, 2, 3, 5, 6, 7]) + flow_emails([1])

    offered = on_offer(app)
    assert len(offered) == 1
    run_to_its_end(app, app.click_resume if offered == [RESUME] else app.click_retry)

    assert handed(outlook) == flow_emails([0, 2, 3, 5, 6, 7]) + flow_emails([1]) + flow_emails([4])
    assert on_offer(app) == []


def test_only_who_failed_again_is_retried_a_second_time(app, outlook):
    """C3, R34 (not in the plan): of two failed clients one gets the email at the first Retry, the other at the next."""
    app.ready_to_send()
    app.run_with_failures()
    outlook.accept(BHARAT.address)
    run_to_its_end(app, app.click_retry, constants.TITLE_COMPLETE_WITH_ERRORS)
    assert on_offer(app) == [retry(1)]

    outlook.accept_everything()
    run_to_its_end(app, app.click_retry)

    assert handed(outlook) == flow_emails([0, 2, 3, 5, 6, 7]) + flow_emails([1]) + flow_emails([4])
    assert on_offer(app) == []


def test_second_stop_leaves_both_groups_on_offer(app, outlook):
    """
    R32, R33 (not in the plan; point 181 of 0.1): Resume is stopped as well, by three other clients. The list names
    these three, Retry counts all six, and Resume is still there for the two who were not tried.
    """
    app.ready_to_send()
    app.run_stopped_by_three_failures([0, 1, 2])
    refused_now = (DEEPAK, ESHAN, FARIDA)
    for client in refused_now:
        outlook.refuse(client.address)

    run_to_its_end(app, app.click_resume, constants.TITLE_SENDING_STOPPED)

    failures = [line for line in app.progress_lines() if line.startswith("✗ Failed: ")]
    made_up = constants.REFUSED_EMAIL
    assert failures[-3:] == [f"✗ Failed: {client.address} - Error: {made_up}" for client in refused_now]
    assert on_offer(app) == [RESUME, retry(6)]
    assert handed(outlook) == []
    assert record(app) == still_open(planned=ALL_EIGHT, sent=[], failed=[0, 1, 2, 3, 4, 5])


def first_email_as_a_test():
    """What Send Test Email First sends: the email of the first client, to the own mailbox and with [TEST] in front."""
    email = flow_email(ASHA)
    return email._replace(to=OFFICE_ADDRESS, subject=f"[TEST] {email.subject}")


def test_test_email_leaves_a_stopped_run_alone(app, outlook):
    """C14 (not in the plan): a test email between the stop and Resume is no part of the run, and no new one."""
    app.ready_to_send()
    app.run_cancelled_after(2)
    app.click_test_email()
    app.wait_test_email_end()
    assert record(app) == still_open(planned=ALL_EIGHT, sent=[0, 1])
    assert on_offer(app) == [RESUME]

    run_to_its_end(app, app.click_resume)

    assert handed(outlook) == flow_emails([0, 1]) + [first_email_as_a_test()] + flow_emails([2, 3, 4, 5, 6, 7])
    assert record(app) == closed(planned=ALL_EIGHT, sent=ALL_EIGHT)


def test_corrected_address_is_used_by_retry(app, office, outlook):
    """Question 8 of 1.2: an address is corrected in Excel, and Retry sends that client's email to the new one."""
    app.ready_to_send()
    app.run_with_failures([1])
    outlook.accept_everything()
    corrected = BHARAT._replace(address="bharat.new@example.com")
    save_the_list(office, [ASHA, corrected, CHANDRA, DEEPAK, ESHAN, FARIDA, GOPAL, HARSHA])
    refresh(app)
    assert on_offer(app) == [retry(1)]

    box = run_to_its_end(app, app.click_retry)

    assert handed(outlook) == flow_emails([0, 2, 3, 4, 5, 6, 7]) + [flow_email(corrected)]
    assert box.text == successfully_sent(1)
