"""
FILE: ui/send_texts.py

PURPOSE: The words about a run that came with version 1.9.0: questions, messages, progress lines, and the line above the
         tabs. The author approves them as a list; here they stand in one place, so that nobody has to search for one.

CONTAINS:
- TITLE_...                 — the titles of the boxes
- messages in capitals      — those without a number or an address; the names of the buttons
- ask_to_resume()           — the question before Resume Previous
- ask_to_retry()            — the question before Retry Failed
- ask_to_open()             — the question before any run in Preview mode
- wait_for_the_run()        — New Session, Load Profile or a dropped file during a run
- describe_running_run()    — the line above the tabs during a run
- ask_to_close()            — closing the app during a run
- ask_to_close_anyway()     — Outlook does not finish the last email
- describe_closing(), describe_cancelling() — what the app still does after a Yes to that, or after Cancel
- note_failed_clients()     — clients whose email failed, for the questions of New Session and Load Profile
- ask_before_another_list() — the same, before another list is opened
- describe_opened_email(), describe_email_being_opened(), describe_opening(), describe_preview_end(),
  describe_preview_stop()   — what a run in Preview mode says while it goes, and at its end
- name_addresses()          — "a, b, c and 3 more"
- keep_first_sentence()     — of a message about something that is still being read, for the status line
- format_start()            — "28-12-2026 at 22:08"

DEPENDS ON:
- config.py → ADDRESSES_NAMED

USED BY:
- ui/tab_send.py, ui/main_window.py, ui/tab_excel.py

CHANGE LOG:
| Date       | Change  | Why                                                                                 |
|------------|---------|-------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1: safe buttons. The words were approved by the author on 02-01-2027    |
"""

# Group 1: Python standard library
from datetime import datetime

# Group 3: This project's modules
import config

# =============================================================================
# THE TITLES OF THE BOXES
# =============================================================================
TITLE_CONFIRM_RESUME = "Confirm Resume"
TITLE_CONFIRM_RETRY = "Confirm Retry"
TITLE_PLEASE_WAIT = "Please Wait"
TITLE_NOT_STARTED = "Not Started"
TITLE_NOTHING_TO_RETRY = "Nothing to Retry"
TITLE_SENDING_IN_PROGRESS = "Sending in Progress"
TITLE_FAILED_EMAILS_LEFT = "Failed Emails Left"
TITLE_PREVIEW_FINISHED = "Preview Finished"
TITLE_PREVIEW_FINISHED_WITH_ERRORS = "Preview Finished with Errors"
TITLE_PREVIEW_STOPPED = "Preview Stopped"

# =============================================================================
# WHOSE EMAILS A QUESTION IS ABOUT
# =============================================================================
STILL_WAITING = "still waiting"  # Resume Previous
EMAIL_FAILED = "email failed"  # Retry Failed

# =============================================================================
# MESSAGES WITHOUT A NUMBER OR AN ADDRESS
# =============================================================================
EXCEL_IS_BEING_READ = "The Excel file is still being read."
EXCEL_IS_BEING_READ_MESSAGE = f"{EXCEL_IS_BEING_READ} Please try again in a moment."
FOLDER_IS_BEING_READ = "The client folder is still being read."
FOLDER_IS_BEING_READ_MESSAGE = f"{FOLDER_IS_BEING_READ} Please try again in a moment, so that no client's file is missing."

SESSION_NOT_SAVED = (
    "Nothing was sent. The app could not save your work (list, letter, files and ticks), so the run was not started.\n\n"
    "Please check that the disk is not full, then try again."
)
NOBODY_TICKED_TO_RETRY = (
    "None of the clients whose email failed is ticked in the list on the screen.\n\n"
    "If they are still in the list, tick them on the Recipients tab and click Retry again."
)
RUN_CANNOT_BE_READ = "The saved progress of this run could not be read just now. Please try again in a moment."
NOT_NOTED = "If you send some of them yourself from Outlook, this app does not note it."
PREVIEW_STOPPED_LINE = "Three emails in a row could not be opened, so the app stopped."
NO_ADDRESS = "(no address)"

# =============================================================================
# THE BUTTONS, AS A MESSAGE NAMES THEM
# =============================================================================
BUTTON_START = "Start Sending"
BUTTON_RESUME = "Resume Previous"
BUTTON_RETRY = "Retry"


# =============================================================================
# SMALL HELPERS
# =============================================================================
def name_addresses(addresses: list[str]) -> str:
    """
    WHAT: The first addresses one after the other, and how many more there are: "a@x.com, b@x.com, c@x.com and 3 more".
    CALLED BY: ask_to_resume(), ask_to_retry(), _name_failed_clients()
    EDGE CASES HANDLED: a client without an address → "(no address)"
    RETURNS: The line; "" when there is nobody.
    """
    named = [address or NO_ADDRESS for address in addresses[:config.ADDRESSES_NAMED]]
    more = len(addresses) - len(named)
    return ", ".join(named) + (f" and {more} more" if more else "")


def keep_first_sentence(message: str) -> str:
    """
    WHAT: "The client folder is still being read." of the message that a click on a send button brings.
    CALLED BY: ui/tab_send.py → _show_what_is_ready(), for the status line
    RETURNS: The sentence, with its full stop.
    """
    return message.split(". ")[0].rstrip(".") + "."


def format_start(started_at: str | None) -> str:
    """
    WHAT: The moment a run began as people write it: "28-12-2026 at 22:08".
    CALLED BY: ask_to_resume()
    EDGE CASES HANDLED: the saved run names no moment, or one nobody can read → ""
    RETURNS: The moment, or "".
    """
    try:
        return datetime.fromisoformat(started_at).strftime("%d-%m-%Y at %H:%M")
    except (TypeError, ValueError):
        return ""


def _say_who_is_not_ticked(whose: str, group_count: int, ticked_count: int) -> str:
    """
    WHAT: The warning that some clients of a stopped run are not ticked now: "" when all of them are.
    CALLED BY: ask_to_resume(), ask_to_retry()
    PARAMETERS: whose: the beginning of the sentence, "6 clients are still waiting"; group_count: how many they are;
                ticked_count: how many of them are ticked in the list on the screen.
    RETURNS: The warning, or "".
    """
    missing = group_count - ticked_count
    if missing <= 0:
        return ""
    verb = "is" if ticked_count == 1 else "are"
    others = "The other one" if missing == 1 else f"The other {missing}"
    return (
        f"Attention: {whose}, but only {ticked_count} of them {verb} ticked in the list on the screen. "
        f"{others} would get no email."
    )


def _join(*parts: str) -> str:
    """WHAT: The parts that are not empty, with a blank line between them. CALLED BY: the questions. RETURNS: str."""
    return "\n\n".join(part for part in parts if part)


# =============================================================================
# THE QUESTIONS BEFORE A RUN
# =============================================================================
def ask_to_resume(
    addresses: list[str], waiting_count: int, sent_count: int, planned_count: int, started_at: str | None
) -> str:
    """
    WHAT:
        The question before Resume Previous: how many emails go out, when the run was started, how far it got, and who
        comes next.

    WHY ADDED:
        Resume sent at once, without a question (G2). Until sub-phase 1.2 it still finds its clients by row number, so
        the first addresses are also the chance to see that a wrong list is on the screen (G1).

    CALLED BY:
        → ui/tab_send.py → _resume_sending()

    EDGE CASES HANDLED:
        - Some waiting clients are not ticked now → says so: they would be left out without a word (G74)
        - The moment of the start is not known → that sentence is left out

    PARAMETERS:
        addresses (list[str]): of the emails that would go out now, in their order.
        waiting_count (int): how many clients of the run have not been tried yet.
        sent_count (int), planned_count (int): how far the run got.
        started_at (str | None): as the saved run has it.

    RETURNS:
        str
    """
    count = len(addresses)
    question = (
        "Send 1 email to the client who is still waiting?" if count == 1
        else f"Send {count} emails to the clients who are still waiting?"
    )
    start = format_start(started_at)
    so_far = f"Sent so far: {sent_count} of {planned_count}."
    story = (f"This run was started on {start}. " if start else "") + so_far
    whose = f"{waiting_count} clients are still waiting"
    return _join(
        question, f"{story}\nNext: {name_addresses(addresses)}", _say_who_is_not_ticked(whose, waiting_count, count)
    )


def ask_to_retry(addresses: list[str], failed_count: int) -> str:
    """
    WHAT:
        The question before Retry Failed: how many emails go out again, and to whom.

    WHY ADDED:
        Retry sent at once, without a question (G2).

    CALLED BY:
        → ui/tab_send.py → _retry_failed()

    EDGE CASES HANDLED:
        - Some of the clients are not ticked now → says so

    PARAMETERS:
        addresses (list[str]): of the emails that would go out now.
        failed_count (int): how many clients' emails failed.

    RETURNS:
        str
    """
    count = len(addresses)
    question = (
        "Send 1 email again, to the client whose email failed?" if count == 1
        else f"Send {count} emails again, to the clients whose email failed?"
    )
    whose = f"the emails of {failed_count} clients failed"
    return _join(question, name_addresses(addresses), _say_who_is_not_ticked(whose, failed_count, count))


def ask_to_open(count: int, whose: str = "") -> str:
    """
    WHAT:
        The question before a run in Preview mode, for all three buttons.

    WHY ADDED:
        The app cannot notice what somebody sends by hand from Outlook's windows, and says so before (Q37).

    CALLED BY:
        → ui/tab_send.py → _start_sending(), _resume_sending(), _retry_failed()

    PARAMETERS:
        count (int): how many emails.
        whose (str): STILL_WAITING for Resume Previous, EMAIL_FAILED for Retry Failed, "" for Start Sending.

    RETURNS:
        str
    """
    emails = "1 email" if count == 1 else f"{count} emails"
    if not whose:
        return _join(f"Open {emails} in Outlook? Nothing is sent.", NOT_NOTED)
    clients = "the client" if count == 1 else "the clients"
    if whose == STILL_WAITING:
        clients += " who is still waiting" if count == 1 else " who are still waiting"
    else:
        clients += " whose email failed"
    they_stay = "this client stays waiting" if count == 1 else "they stay waiting"
    return _join(f"Open {emails} in Outlook, for {clients}? Nothing is sent, and {they_stay}.", NOT_NOTED)


# =============================================================================
# DURING A RUN
# =============================================================================
def _say_what_goes_on(is_preview: bool) -> str:
    """WHAT: The first sentence of every message during a run. CALLED BY: the three below. RETURNS: str."""
    return "Emails are being opened in Outlook." if is_preview else "Emails are going out."


def wait_for_the_run(is_preview: bool) -> str:
    """
    WHAT: Why New Session, Load Profile or a dropped file has to wait.
    CALLED BY: ui/main_window.py → _say_when_held_back(), _on_run_started()
    RETURNS: str
    """
    return (
        f"{_say_what_goes_on(is_preview)} Please wait until the run has ended, "
        "or click Cancel on the Send tab first."
    )


def describe_running_run(is_excel_tab: bool, is_preview: bool) -> str:
    """
    WHAT:
        The line above the tabs while a run is going: on tab 1, that another list has to wait; on tabs 2 to 5, that this
        run does not use what is changed there.

    WHY ADDED:
        The tabs took corrections without a word, and the clients still waiting got the old letter (G160).

    CALLED BY:
        → ui/main_window.py → _update_run_line()

    PARAMETERS:
        is_excel_tab (bool): whether tab 1 is in front.
        is_preview (bool): whether the run only opens its emails. Then there is nothing to resume.

    RETURNS:
        str
    """
    begin = _say_what_goes_on(is_preview)
    if is_excel_tab:
        return f"{begin} Another list can be opened when the run has ended."
    how_to_correct = "" if is_preview else " To correct it: Cancel on the Send tab, correct, then Resume Previous."
    return f"{begin} Changes made here do not change this run.{how_to_correct}"


def ask_to_close(is_preview: bool) -> str:
    """
    WHAT: The question when somebody closes the app during a run.
    CALLED BY: ui/main_window.py → closeEvent()
    RETURNS: str
    """
    if is_preview:
        return "Emails are still being opened in Outlook. Are you sure you want to exit?"
    return (
        "Emails are still being sent. Are you sure you want to exit?\n\n"
        "The email being sent now is finished first. You can continue with the other clients later: "
        "open the app again and click Resume Previous."
    )


def describe_closing(is_preview: bool) -> str:
    """
    WHAT: The line at the bottom while the app waits for the email in hand before it closes.
    CALLED BY: ui/main_window.py → _set_closing()
    RETURNS: str
    """
    return f"Finishing the email being {'opened' if is_preview else 'sent'}, then the app closes…"


def describe_cancelling(is_preview: bool) -> str:
    """
    WHAT: The progress line after a click on Cancel.
    CALLED BY: ui/tab_send.py → _cancel_sending()
    RETURNS: str
    """
    doing = "that is being opened" if is_preview else "currently being sent"
    return f"Cancelling — finishing the email {doing}…"


def ask_to_close_anyway(address: str, is_preview: bool) -> str:
    """
    WHAT: The question when Outlook has not finished the email in hand within config.CLOSE_WAIT_SECONDS.
    CALLED BY: ui/main_window.py → _ask_to_close_anyway()
    PARAMETERS: address (str): whose email it is. is_preview (bool): it is only being opened, so nothing can have gone.
    RETURNS: str
    """
    if is_preview:
        return f"Outlook has not opened the last email yet (to {address or NO_ADDRESS}). Close the app anyway?"
    return (
        f"Outlook has not finished the last email yet (to {address or NO_ADDRESS}). Close the app anyway?\n\n"
        "The app then cannot know whether this client got it."
    )


# =============================================================================
# CLIENTS WHOSE EMAIL FAILED, BEFORE THE CAMPAIGN CHANGES
# =============================================================================
def _name_failed_clients(addresses: list[str]) -> str:
    """WHAT: How many clients have no email yet, and who. CALLED BY: the two below. RETURNS: str."""
    count = len(addresses)
    who = "1 client of the last run has" if count == 1 else f"{count} clients of the last run have"
    return f"{who} no email yet, because it failed:\n{name_addresses(addresses)}"


def note_failed_clients(addresses: list[str]) -> str:
    """
    WHAT: What New Session and Load Profile add to their own question when such clients are left.
    CALLED BY: ui/main_window.py → _add_failed_clients()
    RETURNS: str
    """
    return _join(_name_failed_clients(addresses), "If you go on, the app can no longer offer them for Retry.")


def ask_before_another_list(addresses: list[str]) -> str:
    """
    WHAT:
        The question before another list is opened while clients of the last run have no email yet.

    WHY ADDED:
        Retry Failed has to go with its list: it finds its clients by row number (G47). Until sub-phase 1.2 they are
        noted nowhere else, so nobody may be lost without a word (Q34).

    CALLED BY:
        → ui/main_window.py → _may_leave_failed_clients()

    PARAMETERS:
        addresses (list[str]): of these clients.

    RETURNS:
        str
    """
    return _join(
        _name_failed_clients(addresses),
        "If you open another list, the app can no longer offer them for Retry. Open it anyway?",
    )


# =============================================================================
# A RUN IN PREVIEW MODE
# =============================================================================
def describe_opened_email(address: str) -> str:
    """WHAT: The progress line of one email. CALLED BY: ui/tab_send.py → _on_progress(). RETURNS: str."""
    return f"Opened in Outlook, not sent: {address}"


def describe_email_being_opened(address: str, current: int, total: int) -> str:
    """WHAT: The status line while one is being opened. CALLED BY: ui/tab_send.py → _on_sending(). RETURNS: str."""
    return f"Opening the email to {address} ({current}/{total})…"


def describe_opening(current: int, total: int, time_left: str) -> str:
    """
    WHAT: The status line between two emails: "Opening: 3/8 — about 5s left".
    CALLED BY: ui/tab_send.py → _on_progress()
    RETURNS: str
    """
    return f"Opening: {current}/{total}" + (f" — {time_left}" if time_left else "")


def describe_preview_end(opened_count: int, fail_count: int, is_cancelled: bool) -> str:
    """
    WHAT:
        How a run in Preview mode ended: the last progress line, the status line and the box say the same.

    WHY ADDED:
        It ended with "Successfully sent 8 emails!" although nothing had been sent (G73, C16).

    CALLED BY:
        → ui/tab_send.py → _finish_preview_run()

    PARAMETERS:
        opened_count (int), fail_count (int): how many emails Outlook has opened, and how many it has not.
        is_cancelled (bool): whether the run was cancelled, by Cancel or by closing the app.

    RETURNS:
        str
    """
    opened = "1 email was opened" if opened_count == 1 else f"{opened_count} emails were opened"
    failed = f", {fail_count} could not be opened" if fail_count else ""
    cancelled = ", then the run was cancelled" if is_cancelled else ""
    return f"{opened} in Outlook{failed}{cancelled}. Nothing was sent."


def describe_preview_stop(button: str) -> str:
    """
    WHAT:
        The box when a run in Preview mode has stopped after three emails that could not be opened.

    WHY ADDED:
        It named Start Sending for every run. Whoever had clicked Resume Previous or Retry and did as told opened the
        emails of everybody, also of the clients who have theirs already (Codex's review, point 7).

    CALLED BY:
        → ui/tab_send.py → _finish_preview_run()

    PARAMETERS:
        button (str): BUTTON_START, BUTTON_RESUME or BUTTON_RETRY: the one this run was begun with.

    RETURNS:
        str: with BUTTON_START word for word as the author approved it.
    """
    return (
        f"{PREVIEW_STOPPED_LINE} Perhaps Outlook is not available. Nothing was sent.\n\n"
        f"Please check Outlook, then click {button} again."
    )
