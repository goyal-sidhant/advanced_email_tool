"""
FILE: tests/test_breakit_0_1_client_mail.py

PURPOSE: Record which clients get which letters and files in version 1.8.0 when two campaigns overlap,
         a save fails, or the list, letter or files change.

CONTAINS:
- Resume in two windows, the last failed email and a corrected file on Retry
- A file replaced during sending, a saved tick outside the list and unchecked copies
- A letter left open in View HTML, and Preview while another list or a Refresh comes in

DEPENDS ON:
- tests/conftest.py and tests/support/ for the fenced window, made-up office and pretend Outlook

USED BY:
- pytest, sub-phase 0.1

CHANGE LOG:
| Date       | Change  | Why                                                 |
|------------|---------|-----------------------------------------------------|
| 28-12-2026 | Created | Record missed, repeated and misdirected client mail |
| 28-12-2026 | Changed | Settled by the test writer (step .8): none of them  |
|            |         | shows a new fault; two markers, three descriptions, |
|            |         | and one check reads the record, not the file (P30)  |
| 02-01-2027 | Changed | Sub-phase 1.1, step .2 (its plan, Section 11): G181 |
|            |         | closes, so two checks of the new rule stand in the  |
|            |         | place of the one that wrote the fault down          |
"""

import json
from pathlib import Path

import pytest

from support import constants
from support.app_harness import AppHarness

pins_today = pytest.mark.pins_today


@pins_today(gap="G24", closes_in="not decided", note="1.2 may cure it first")
@pins_today(gap="G145", closes_in="1.2")
@pins_today(gap="G1", closes_in="1.2")
def test_resume_uses_the_other_windows_progress_on_its_own_list(app, office, outlook, dialogs, monkeypatch):
    """
    pins today's behaviour — G24, G145, G1; change only through the Brief.
    Two stopped runs share a record. The first window sends to Bharat again, misses its last three clients
    and closes the second window's run without sending to its four waiting clients.
    """
    app.ready_to_send()
    app.run_cancelled_after(2)
    assert app.run_record()["sent"] == [0, 1]

    other = AppHarness.start(office, outlook, dialogs, monkeypatch)
    other.ready_to_send("other")
    other.run_cancelled_after(1)
    assert other.run_record()["sent"] == [0]
    assert app.buttons()["resume"]["shown"]

    app.click_resume()
    app.wait_run_end()

    first = [client["Email"] for client in office.flow_clients]
    assert outlook.sent_to() == first[:2] + ["indus@example.org"] + first[1:5]
    assert outlook.displayed_to() == []
    assert [item.subject for item in outlook.items[3:]] == [
        f"GST return for {client['Client Name']}" for client in office.flow_clients[1:5]
    ]
    saved = other.run_record()
    assert saved["planned"] == saved["sent"] == [0, 1, 2, 3, 4]
    assert not saved["open"]


@pins_today(gap="G71", closes_in="1.3", note="1.2 may cure it first")
@pins_today(gap="G75", closes_in="1.2")
def test_last_refusal_is_counted_but_lost_when_its_own_save_fails(app, office, outlook):
    """
    pins today's behaviour — G71, G75; change only through the Brief.
    The last client's email is refused, and the save that should note it fails. The run is closed all the same, and its
    record names nobody who failed. The one chance to retry disappears on restart.
    """
    app.ready_to_send()
    outlook.refuse("harsha@example.com")
    pause = app.park_at_pause(7)
    app.click_start()
    pause.wait_until_reached()
    try:
        app.fail_progress_saves(True, times=1)
    finally:
        pause.release()
        app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)

    assert sum(line.endswith(constants.LOG_OF_A_FAILED_SAVE + constants.REFUSED_SAVE) for line in app.app_log()) == 1
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients[:7]]
    assert outlook.items[-1].to == "harsha@example.com"
    assert outlook.items[-1].events[-1] == "send refused"
    assert app.buttons()["retry"] == {"shown": True, "enabled": True, "text": "↻ Retry 1 Failed"}
    saved = app.run_record()
    assert (saved["open"], saved["sent"], saved["failed"]) == (False, list(range(7)), [])

    app = app.restart("yes")
    app.open_send_tab()
    assert not app.buttons()["retry"]["shown"]
    assert not app.buttons()["resume"]["shown"]


def test_retry_takes_the_corrected_file_even_when_its_name_is_unchanged(app, office, outlook):
    """C31, Q24. A corrected return in a new folder reaches just the failed client, with the common notice."""
    name = "202_GSTR3B.pdf"
    corrected = office.write_files("corrected", [name])
    assert (corrected / name).read_bytes() != (office.flow_folder / name).read_bytes()
    app.ready_to_send()
    app.run_with_failures([1])
    failed = outlook.items[1]
    assert (failed.to, failed.events[-1]) == ("bharat@example.com", "send refused")
    assert [Path(file["path"]) for file in failed.attachments] == [office.notice_file, office.flow_folder / name]

    outlook.accept_everything()
    app.browse_folder(corrected)
    app.open_send_tab()
    app.click_retry()
    app.wait_run_end()

    everybody = [client["Email"] for client in office.flow_clients]
    assert outlook.sent_to() == everybody[:1] + everybody[2:] + ["bharat@example.com"]
    assert outlook.displayed_to() == []
    [retried] = outlook.items[8:]
    assert (retried.to, retried.send_count, retried.display_count) == ("bharat@example.com", 1, 0)
    assert [Path(file["path"]) for file in retried.attachments] == [office.notice_file, corrected / name]


def test_document_replaced_under_the_same_name_during_a_run(app, office, outlook, dialogs, monkeypatch):
    """
    C7. No fault: the app goes by the name of a file and never looks into it, whenever it was saved there. Outlook
    copies it when its email is put together, so what is saved under a client's name during a run still goes out in
    that run: a corrected document, or here, by mistake, Asha's to Bharat. Nothing says so.
    """
    asha = office.flow_folder / "201_GSTR3B.pdf"
    bharat = office.flow_folder / "202_GSTR3B.pdf"
    original = asha.read_bytes()
    assert bharat.read_bytes() != original

    # Keep the bytes the pretend Outlook actually took. Its public log keeps only names for ordinary files.
    attach = outlook._attach
    copies = []

    def keep_copy(item, path):
        attached = attach(item, path)
        copies.append((item.to, Path(path), attached.content))
        return attached

    monkeypatch.setattr(outlook, "_attach", keep_copy)
    app.ready_to_send()
    app.tick([0, 1])
    app.open_send_tab()
    pause = app.park_at_pause(1)
    before = len(dialogs.shown)
    app.click_start()
    pause.wait_until_reached()
    try:
        bharat.write_bytes(original)
    finally:
        pause.release()
        app.wait_run_end()

    assert outlook.sent_to() == ["asha@example.com", "bharat@example.com"]
    assert outlook.displayed_to() == []
    assert [copy for copy in copies if copy[1] != office.notice_file] == [
        ("asha@example.com", asha, original),
        ("bharat@example.com", bharat, original),
    ]
    assert [box.title for box in dialogs.shown[before:]] == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert app.progress_lines() == [
        "ℹ Starting: Sending emails",
        "✓ Sent to: asha@example.com",
        "✓ Sent to: bharat@example.com",
        "✓ Completed: Email sending (2 successful)",
    ]
    assert app.status_text() == "Complete: 2 sent, 0 failed"


@pins_today(gap="G82", closes_in="not decided")
def test_negative_row_in_a_damaged_session_sends_the_last_clients_email_twice(app, data_folder, outlook):
    """
    pins today's behaviour — G82; change only through the Brief.
    Not a new fault: a restore ticks the saved row numbers unchecked. One below 0, which the app itself never writes,
    counts from the end of the list: one box is ticked on the screen, and that client gets the same email twice.
    """
    app.ready_to_send()
    app.tick([7])
    assert app.close_normally()
    session = app.session()
    session["selected_recipients"] = [-1, 7]
    saved = data_folder / "sessions" / "current_session.json"
    saved.write_text(json.dumps(session), encoding="utf-8")

    app = app.restart("yes")
    assert app.ticked(on_screen=True) == [7]
    app.open_send_tab()
    assert app.status_text() == "Ready: 2 emails to send"
    app.click_start()
    app.wait_run_end()

    assert outlook.sent_to() == ["harsha@example.com"] * 2
    assert [(item.send_count, item.display_count) for item in outlook.items] == [(1, 0), (1, 0)]
    assert [item.subject for item in outlook.items] == ["GST return for Harsha Pharma"] * 2
    assert outlook.items[0].body_text == outlook.items[1].body_text
    assert [[file["name"] for file in item.attachments] for item in outlook.items] == [
        ["Office_Notice.pdf", "208_GSTR3B.pdf"]
    ] * 2


@pins_today(gap="G89", closes_in="Change 7")
def test_all_valid_even_when_copies_go_to_unchecked_names(app, office, outlook):
    """
    pins today's behaviour — G89; change only through the Brief.
    Validate Emails approves the row and all three names reach Outlook with the client's return.
    """
    headings = ["Client Code", "Email", "CC", "BCC"]
    row = [201, "asha@example.com", "Old Accountant", "Former Partner"]
    app.load_list(office.write_list("copies.xlsx", headings, [row]), {"cc": "CC", "bcc": "BCC"})
    app.compose("Return", "<p>Your return is attached.</p>", universal_bcc="Old Records")
    app.set_attachments(client_folder=office.flow_folder)
    assert app.validate_emails(constants.TITLE_VALIDATION_COMPLETE).text == "All 1 email addresses are valid!"
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    [item] = outlook.items
    assert outlook.sent_to() == ["asha@example.com"]
    assert (item.cc, item.bcc) == ("Old Accountant", "Former Partner; Old Records")
    assert [Path(file["path"]) for file in item.attachments] == [office.flow_folder / "201_GSTR3B.pdf"]


@pins_today(gap="G62", closes_in="not decided")
def test_hiding_html_after_load_profile_sends_the_previous_clients_letter(app, office, outlook):
    """
    pins today's behaviour — G62; change only through the Brief.
    Hide HTML puts Asha's private letter under the new profile's subject for Indus.
    """
    app.ready_to_send()
    app.tick([0])
    old_letter = "Asha Traders owes Rs. 7500."
    app.compose("Asha balance", f"<p>{old_letter}</p>")
    compose = app.window.tab_compose
    app.window.tab_widget.setCurrentWidget(compose)
    editor = compose.body_editor
    editor.source_toggle_btn.click()
    assert editor.source_view.isVisibleTo(compose)
    assert old_letter in editor.source_view.toPlainText()

    app.load_profile(office.other_profile)
    assert "Please send the audit papers" in editor.editor.toPlainText()
    editor.source_toggle_btn.click()
    assert not editor.source_view.isVisibleTo(compose)
    app.tick([0])
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    [item] = outlook.items
    assert outlook.sent_to() == ["indus@example.org"]
    assert (item.subject, item.body_text) == ("Audit papers for Indus Mills", old_letter)


def test_preview_shows_the_new_clients_after_a_profile_load(app, office):
    """
    G181, Q36. A profile is loaded while Preview is in front: the app goes to tab 1, and Preview, opened again, shows
    the new clients with their own letter, also after Refresh Preview.
    """
    app.ready_to_send()
    assert app.preview(0)["to"] == "asha@example.com"
    preview = app.window.tab_preview

    app.load_profile(office.other_profile)

    assert app.window.tab_widget.currentIndex() == 0
    new = ("indus@example.org", "Audit papers for Indus Mills")
    seen = app.preview(0)
    assert (seen["to"], seen["subject"]) == new
    preview.refresh_btn.click()
    assert (preview.to_display.text(), preview.subject_display.text()) == new


def test_refresh_that_ends_brings_an_open_preview_up_to_date(app, office):
    """
    G181, P58. Preview is opened while a Refresh is still reading. When that ends, it shows the corrected address,
    without being opened again. (Another list, or another client folder: tests/test_client_folder_reading.py.)
    """
    app.ready_to_send()
    office.edit_workbook(office.flow_list, lambda book: setattr(book.active["C2"], "value", "asha.new@example.com"))
    reading = app.hold_next_load()
    app.refresh_list(wait=False)
    reading.wait_until_reached()
    assert app.preview(0)["to"] == "asha@example.com"

    reading.release()
    app.wait_for_reads()

    # Read off the tab as it is: app.preview() would open it again, and that has always brought it up to date
    preview = app.window.tab_preview
    assert app.window.tab_widget.currentWidget() is preview
    assert preview.to_display.text() == "asha.new@example.com"
