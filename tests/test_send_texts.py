"""
FILE: tests/test_send_texts.py

PURPOSE: Holds, word for word, what the app says from version 1.9.0 on before, during and after a run: the questions,
         the boxes and the lines of ui/send_texts.py (plan of 1.1, Sections 7 and 8.2).

CONTAINS:
- texts — the file under test, loaded only when a check asks for it
- the eight checks of Section 10.2, in its order: the question before Resume, before Retry and before a run in Preview
  mode; every title and every message without a number; the words during a run and while the app is being closed; those
  about clients whose email failed; those of a run in Preview mode; the moment at which a run was started
- three checks the plan does not name: how the addresses stand in a question, the 30 seconds of closing, and the button
  that the box names when a run in Preview mode has stopped itself

DEPENDS ON:
- ui/send_texts.py, config.py → what is looked at
- tests/conftest.py           → the fence around every check

USED BY:
- pytest; in the locked order of 1.1 (its plan, Section 6) this file goes with config.py and ui/send_texts.py

HOW TO READ IT:
- Every text is typed here in full, as Section 7 of the plan has it, and never taken from the file under test. The
  author has approved these words (Decided 68): whoever wants another one asks first, and then changes it here as well.
- `addresses` holds one entry for each client, in the order of the list: the To line of that client's email. Two clients
  with one mailbox are two entries, a client with two addresses is one, and "" is a client without an address.

CHANGE LOG:
| Date       | Change  | Why                                                                                |
|------------|---------|------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1, step .2: the words are fixed before the code that says them is there |
| 02-01-2027 | Changed | Step .8: the words that steps .6 and .7 have added to Section 7.2. Message 17      |
|            |         | names a button now, so it has a check of its own and no longer stands in the table |
"""

# Group 1: Python standard library
from types import ModuleType

# Group 2: Third-party libraries
import pytest

ASHA, BHARAT, CHANDRA, DEEPAK = "asha@example.com", "bharat@example.com", "chandra@example.com", "deepak@example.com"
ESHAN, FARIDA, GOPAL, HARSHA = "eshan@example.com", "farida@example.com", "gopal@example.com", "harsha@example.com"
CHANDRA_WITH_TWO = "chandra@example.com; chandra.two@example.com"  # one client, whose email goes to two addresses

STARTED = "2026-12-28T22:08:41.123456"  # as the app saves the moment (data/checkpoint.py, start_session)


@pytest.fixture
def texts() -> ModuleType:
    """The file under test. Loaded here, not at the top: while it is missing, only the checks of this file are red."""
    from ui import send_texts

    return send_texts


# =============================================================================
# THE QUESTIONS BEFORE A RUN
# =============================================================================
@pytest.mark.parametrize(
    ("addresses", "waiting", "sent", "planned", "started_at", "question"),
    [
        pytest.param(
            [CHANDRA, DEEPAK, ESHAN, FARIDA, GOPAL, HARSHA], 6, 2, 8, STARTED,
            "Send 6 emails to the clients who are still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, deepak@example.com, eshan@example.com and 3 more",
            id="6 clients",
        ),
        pytest.param(
            [HARSHA], 1, 7, 8, STARTED,
            "Send 1 email to the client who is still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 7 of 8.\n"
            "Next: harsha@example.com",
            id="1 client",
        ),
        pytest.param(
            [CHANDRA, DEEPAK, ESHAN, FARIDA, GOPAL, HARSHA], 6, 2, 8, None,
            "Send 6 emails to the clients who are still waiting?\n\n"
            "Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, deepak@example.com, eshan@example.com and 3 more",
            id="start not known",
        ),
        pytest.param(
            [CHANDRA, DEEPAK, FARIDA, HARSHA], 6, 2, 8, STARTED,
            "Send 4 emails to the clients who are still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 2 of 8.\n"
            "Next: chandra@example.com, deepak@example.com, farida@example.com and 1 more\n\n"
            "Attention: 6 clients are still waiting, but only 4 of them are ticked in the list on the screen. "
            "The other 2 would get no email.",
            id="4 of 6 ticked",
        ),
        pytest.param(
            [GOPAL], 2, 6, 8, STARTED,
            "Send 1 email to the client who is still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 6 of 8.\n"
            "Next: gopal@example.com\n\n"
            "Attention: 2 clients are still waiting, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
            id="1 of 2 ticked",
        ),
        pytest.param(
            ["", FARIDA], 2, 6, 8, STARTED,
            "Send 2 emails to the clients who are still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 6 of 8.\n"
            "Next: (no address), farida@example.com",
            id="no address",
        ),
        # Four variants the plan's row does not name: one and several in one sentence; addresses that are no count of
        # clients; a moment that is there but cannot be read (its Section 9)
        pytest.param(
            [FARIDA, HARSHA], 3, 5, 8, STARTED,
            "Send 2 emails to the clients who are still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 5 of 8.\n"
            "Next: farida@example.com, harsha@example.com\n\n"
            "Attention: 3 clients are still waiting, but only 2 of them are ticked in the list on the screen. "
            "The other one would get no email.",
            id="2 of 3 ticked",
        ),
        pytest.param(
            [CHANDRA_WITH_TWO], 3, 5, 8, STARTED,
            "Send 1 email to the client who is still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 5 of 8.\n"
            "Next: chandra@example.com; chandra.two@example.com\n\n"
            "Attention: 3 clients are still waiting, but only 1 of them is ticked in the list on the screen. "
            "The other 2 would get no email.",
            id="1 of 3 ticked, with two addresses",
        ),
        pytest.param(
            [ASHA, ASHA], 2, 6, 8, STARTED,
            "Send 2 emails to the clients who are still waiting?\n\n"
            "This run was started on 28-12-2026 at 22:08. Sent so far: 6 of 8.\n"
            "Next: asha@example.com, asha@example.com",
            id="2 clients with one address",
        ),
        pytest.param(
            [CHANDRA, DEEPAK], 2, 6, 8, "last Monday",
            "Send 2 emails to the clients who are still waiting?\n\n"
            "Sent so far: 6 of 8.\n"
            "Next: chandra@example.com, deepak@example.com",
            id="start cannot be read",
        ),
    ],
)
def test_question_before_resume(
    addresses: list[str],
    waiting: int,
    sent: int,
    planned: int,
    started_at: str | None,
    question: str,
    texts: ModuleType,
) -> None:
    """C4 extended, 7.1 no. 1 and 2: how many emails, of which run, to whom next, and who would be left out."""
    asked = texts.ask_to_resume(
        addresses, waiting_count=waiting, sent_count=sent, planned_count=planned, started_at=started_at
    )
    assert asked == question


@pytest.mark.parametrize(
    ("addresses", "failed", "question"),
    [
        pytest.param(
            [BHARAT, ESHAN], 2,
            "Send 2 emails again, to the clients whose email failed?\n\n"
            "bharat@example.com, eshan@example.com",
            id="2 clients",
        ),
        pytest.param(
            [BHARAT], 1,
            "Send 1 email again, to the client whose email failed?\n\n"
            "bharat@example.com",
            id="1 client",
        ),
        pytest.param(
            [ASHA, BHARAT, CHANDRA, DEEPAK, ESHAN], 5,
            "Send 5 emails again, to the clients whose email failed?\n\n"
            "asha@example.com, bharat@example.com, chandra@example.com and 2 more",
            id="5 clients",
        ),
        pytest.param(
            [BHARAT], 2,
            "Send 1 email again, to the client whose email failed?\n\n"
            "bharat@example.com\n\n"
            "Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. "
            "The other one would get no email.",
            id="1 of 2 ticked",
        ),
        pytest.param(  # a variant the plan does not name: the same sentence for several
            [BHARAT, ESHAN], 5,
            "Send 2 emails again, to the clients whose email failed?\n\n"
            "bharat@example.com, eshan@example.com\n\n"
            "Attention: the emails of 5 clients failed, but only 2 of them are ticked in the list on the screen. "
            "The other 3 would get no email.",
            id="2 of 5 ticked",
        ),
    ],
)
def test_question_before_retry(addresses: list[str], failed: int, question: str, texts: ModuleType) -> None:
    """C4 extended, 7.1 no. 3: how many emails go once more, to whom, and who of the failed clients is left out."""
    assert texts.ask_to_retry(addresses, failed_count=failed) == question


@pytest.mark.parametrize(
    ("button", "count", "question"),
    [
        pytest.param(
            "start", 1,
            "Open 1 email in Outlook? Nothing is sent.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="start-1 email",
        ),
        pytest.param(
            "start", 8,
            "Open 8 emails in Outlook? Nothing is sent.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="start-8 emails",
        ),
        pytest.param(
            "resume", 1,
            "Open 1 email in Outlook, for the client who is still waiting? "
            "Nothing is sent, and this client stays waiting.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="resume-1 email",
        ),
        pytest.param(
            "resume", 8,
            "Open 8 emails in Outlook, for the clients who are still waiting? "
            "Nothing is sent, and they stay waiting.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="resume-8 emails",
        ),
        pytest.param(
            "retry", 1,
            "Open 1 email in Outlook, for the client whose email failed? "
            "Nothing is sent, and this client stays waiting.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="retry-1 email",
        ),
        pytest.param(
            "retry", 8,
            "Open 8 emails in Outlook, for the clients whose email failed? "
            "Nothing is sent, and they stay waiting.\n\n"
            "If you send some of them yourself from Outlook, this app does not note it.",
            id="retry-8 emails",
        ),
    ],
)
def test_question_before_a_preview_run(button: str, count: int, question: str, texts: ModuleType) -> None:
    """C16, 7.1 no. 4 and 5 (Q37): nothing is sent, and the app does not note what a person sends from Outlook."""
    if button == "start":
        assert texts.ask_to_open(count) == question
    else:
        whose = {"resume": texts.STILL_WAITING, "retry": texts.EMAIL_FAILED}[button]
        assert texts.ask_to_open(count, whose) == question


# =============================================================================
# TITLES, AND MESSAGES WITHOUT A NUMBER
# =============================================================================
TITLES = {
    "TITLE_CONFIRM_RESUME": "Confirm Resume",
    "TITLE_CONFIRM_RETRY": "Confirm Retry",
    "TITLE_PLEASE_WAIT": "Please Wait",
    "TITLE_NOT_STARTED": "Not Started",
    "TITLE_NOTHING_TO_RETRY": "Nothing to Retry",
    "TITLE_SENDING_IN_PROGRESS": "Sending in Progress",
    "TITLE_FAILED_EMAILS_LEFT": "Failed Emails Left",
    "TITLE_PREVIEW_FINISHED": "Preview Finished",
    "TITLE_PREVIEW_FINISHED_WITH_ERRORS": "Preview Finished with Errors",
    "TITLE_PREVIEW_STOPPED": "Preview Stopped",
}
MESSAGES = {
    "EXCEL_IS_BEING_READ": "The Excel file is still being read.",
    "EXCEL_IS_BEING_READ_MESSAGE": "The Excel file is still being read. Please try again in a moment.",
    "FOLDER_IS_BEING_READ": "The client folder is still being read.",
    "FOLDER_IS_BEING_READ_MESSAGE": (
        "The client folder is still being read. Please try again in a moment, so that no client's file is missing."
    ),
    "SESSION_NOT_SAVED": (
        "Nothing was sent. The app could not save your work (list, letter, files and ticks), so the run was not "
        "started.\n\n"
        "Please check that the disk is not full, then try again."
    ),
    "NOBODY_TICKED_TO_RETRY": (
        "None of the clients whose email failed is ticked in the list on the screen.\n\n"
        "If they are still in the list, tick them on the Recipients tab and click Retry again."
    ),
    "RUN_CANNOT_BE_READ": (
        "The saved progress of this run could not be read just now. Please try again in a moment."
    ),
    "PREVIEW_STOPPED_LINE": "Three emails in a row could not be opened, so the app stopped.",
    "NO_ADDRESS": "(no address)",
}


def test_messages_word_for_word(texts: ModuleType) -> None:
    """Section 7, 8.2: every title, and every message that holds no number, no address and no button."""
    expected = TITLES | MESSAGES
    assert {name: getattr(texts, name, "(there is no such name)") for name in expected} == expected


# =============================================================================
# THE WORDS DURING A RUN
# =============================================================================
@pytest.mark.parametrize(
    ("where", "is_preview", "said"),
    [
        pytest.param(
            "tab 1", False,
            ["Emails are going out. Another list can be opened when the run has ended."],
            id="tab 1-real",
        ),
        pytest.param(
            "tab 1", True,
            ["Emails are being opened in Outlook. Another list can be opened when the run has ended."],
            id="tab 1-preview",
        ),
        pytest.param(
            "other tabs", False,
            [
                "Emails are going out. Changes made here do not change this run. To correct it: Cancel on the Send "
                "tab, correct, then Resume Previous."
            ],
            id="other tabs-real",
        ),
        pytest.param(
            "other tabs", True,
            ["Emails are being opened in Outlook. Changes made here do not change this run."],
            id="other tabs-preview",
        ),
        pytest.param(
            "message", False,
            [
                "Emails are going out. Please wait until the run has ended, or click Cancel on the Send tab first.",
                "Emails are still being sent. Are you sure you want to exit?\n\n"
                "The email being sent now is finished first. You can continue with the other clients later: open the "
                "app again and click Resume Previous.",
                "Outlook has not finished the last email yet (to chandra@example.com). Close the app anyway?\n\n"
                "The app then cannot know whether this client got it.",
                "Outlook has not finished the last email yet (to (no address)). Close the app anyway?\n\n"
                "The app then cannot know whether this client got it.",
                "Finishing the email being sent, then the app closes…",
                "Cancelling — finishing the email currently being sent…",
            ],
            id="message-real",
        ),
        pytest.param(
            "message", True,
            [
                "Emails are being opened in Outlook. Please wait until the run has ended, or click Cancel on the Send "
                "tab first.",
                "Emails are still being opened in Outlook. Are you sure you want to exit?",
                "Outlook has not opened the last email yet (to chandra@example.com). Close the app anyway?",
                "Outlook has not opened the last email yet (to (no address)). Close the app anyway?",
                "Finishing the email being opened, then the app closes…",
                "Cancelling — finishing the email that is being opened…",
            ],
            id="message-preview",
        ),
    ],
)
def test_words_during_a_run(where: str, is_preview: bool, said: list[str], texts: ModuleType) -> None:
    """Q26, Q27, Q32, C16: why something has to wait, and what becomes of the email in hand. Only a real run sends."""
    if where == "message":
        assert said == [
            texts.wait_for_the_run(is_preview),
            texts.ask_to_close(is_preview),
            texts.ask_to_close_anyway(CHANDRA, is_preview),
            texts.ask_to_close_anyway("", is_preview),
            texts.describe_closing(is_preview),
            texts.describe_cancelling(is_preview),
        ]
    else:
        assert said == [texts.describe_running_run(is_excel_tab=where == "tab 1", is_preview=is_preview)]


# =============================================================================
# CLIENTS OF THE LAST RUN WHOSE EMAIL FAILED
# =============================================================================
@pytest.mark.parametrize(
    ("addresses", "question", "note"),
    [
        pytest.param(
            [BHARAT],
            "1 client of the last run has no email yet, because it failed:\n"
            "bharat@example.com\n\n"
            "If you open another list, the app can no longer offer them for Retry. Open it anyway?",
            "1 client of the last run has no email yet, because it failed:\n"
            "bharat@example.com\n\n"
            "If you go on, the app can no longer offer them for Retry.",
            id="1 client",
        ),
        pytest.param(
            [BHARAT, ESHAN],
            "2 clients of the last run have no email yet, because it failed:\n"
            "bharat@example.com, eshan@example.com\n\n"
            "If you open another list, the app can no longer offer them for Retry. Open it anyway?",
            "2 clients of the last run have no email yet, because it failed:\n"
            "bharat@example.com, eshan@example.com\n\n"
            "If you go on, the app can no longer offer them for Retry.",
            id="2 clients",
        ),
        pytest.param(
            [ASHA, BHARAT, CHANDRA, DEEPAK, ESHAN],
            "5 clients of the last run have no email yet, because it failed:\n"
            "asha@example.com, bharat@example.com, chandra@example.com and 2 more\n\n"
            "If you open another list, the app can no longer offer them for Retry. Open it anyway?",
            "5 clients of the last run have no email yet, because it failed:\n"
            "asha@example.com, bharat@example.com, chandra@example.com and 2 more\n\n"
            "If you go on, the app can no longer offer them for Retry.",
            id="5 clients",
        ),
    ],
)
def test_words_about_failed_clients(addresses: list[str], question: str, note: str, texts: ModuleType) -> None:
    """Q34, 7.1 no. 14: who has no email yet; as a question of its own, and as a note below the text of another one."""
    assert texts.ask_before_another_list(addresses) == question
    assert texts.note_failed_clients(addresses) == note


# =============================================================================
# A RUN IN PREVIEW MODE
# =============================================================================
@pytest.mark.parametrize(
    ("opened", "failed", "is_cancelled", "end"),
    [
        pytest.param(8, 0, False, "8 emails were opened in Outlook. Nothing was sent.", id="all opened"),
        pytest.param(1, 0, False, "1 email was opened in Outlook. Nothing was sent.", id="one opened"),
        pytest.param(
            6, 2, False,
            "6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.",
            id="with failures",
        ),
        pytest.param(
            3, 0, True,
            "3 emails were opened in Outlook, then the run was cancelled. Nothing was sent.",
            id="cancelled",
        ),
        pytest.param(
            2, 1, True,
            "2 emails were opened in Outlook, 1 could not be opened, then the run was cancelled. Nothing was sent.",
            id="cancelled with failures",
        ),
    ],
)
def test_words_of_a_preview_run(opened: int, failed: int, is_cancelled: bool, end: str, texts: ModuleType) -> None:
    """C16, 7.1 no. 15 and 16: what was opened is called opened, while the run goes and at its end, and never sent."""
    assert texts.describe_preview_end(opened, failed, is_cancelled) == end

    assert texts.describe_opened_email(ASHA) == "Opened in Outlook, not sent: asha@example.com"
    assert texts.describe_email_being_opened(ASHA, 1, 8) == "Opening the email to asha@example.com (1/8)…"
    assert texts.describe_opening(3, 8, "about 5s left") == "Opening: 3/8 — about 5s left"
    assert texts.describe_opening(3, 8, "") == "Opening: 3/8"


# =============================================================================
# THE MOMENT OF THE START
# =============================================================================
@pytest.mark.parametrize(
    "written",
    [
        pytest.param({STARTED: "28-12-2026 at 22:08", "2027-01-02T09:05:00": "02-01-2027 at 09:05"}, id="as saved"),
        pytest.param({None: ""}, id="none"),
        pytest.param({"": ""}, id="empty"),
        pytest.param({"last Monday": "", "2026-13-28T22:08:41": "", "28-12-2026": ""}, id="damaged"),
    ],
)
def test_start_is_written_as_people_do(written: dict[str | None, str], texts: ModuleType) -> None:
    """8.2, Section 9: day, month, year and time; a moment that is missing or cannot be read gives no text, no error."""
    assert {saved: texts.format_start(saved) for saved in written} == written


# =============================================================================
# CHECKS THE PLAN DOES NOT NAME
# =============================================================================
@pytest.mark.parametrize(
    ("addresses", "named"),
    [
        pytest.param([], "", id="nobody"),
        pytest.param([ASHA, "", ASHA], "asha@example.com, (no address), asha@example.com", id="three"),
        pytest.param(
            [ASHA, CHANDRA_WITH_TWO, DEEPAK, ESHAN],
            "asha@example.com, chandra@example.com; chandra.two@example.com, deepak@example.com and 1 more",
            id="four",
        ),
    ],
)
def test_addresses_are_named_client_by_client(addresses: list[str], named: str, texts: ModuleType) -> None:
    """8.2: the first three clients, then how many more. One that shares a mailbox counts, one with two counts once."""
    assert texts.name_addresses(addresses) == named


def test_closing_waits_thirty_seconds() -> None:
    """8.1, Q32: so long the app waits for the email in hand before it asks. All other checks go by the name alone."""
    import config

    assert config.CLOSE_WAIT_SECONDS == 30


@pytest.mark.parametrize(
    ("button", "said"),
    [
        pytest.param(
            "start",
            "Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. "
            "Nothing was sent.\n\n"
            "Please check Outlook, then click Start Sending again.",
            id="start",
        ),
        pytest.param(
            "resume",
            "Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. "
            "Nothing was sent.\n\n"
            "Please check Outlook, then click Resume Previous again.",
            id="resume",
        ),
        pytest.param(
            "retry",
            "Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. "
            "Nothing was sent.\n\n"
            "Please check Outlook, then click Retry again.",
            id="retry",
        ),
    ],
)
def test_stopped_preview_run_names_its_button(button: str, said: str, texts: ModuleType) -> None:
    """C16, 7.1 no. 17, 7.2: the button this run was begun with. Another one would open the emails of other clients."""
    begun_with = {"start": texts.BUTTON_START, "resume": texts.BUTTON_RESUME, "retry": texts.BUTTON_RETRY}[button]
    assert texts.describe_preview_stop(begun_with) == said
