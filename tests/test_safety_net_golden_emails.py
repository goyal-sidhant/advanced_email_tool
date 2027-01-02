"""
FILE: tests/test_safety_net_golden_emails.py

PURPOSE: Writes down, email by email, what the app hands to Outlook for the ten golden clients, and what becomes of the
         Universal BCC, of a picture in the letter and of Preview (plan of 0.1, Section 10.6; the approved T2).

CONTAINS:
- what one entry of the golden file holds (plan of 0.1, 9.3)
- the checks of Section 10.6, in its order

DEPENDS ON:
- tests/golden/emails.json → worked out by hand from Section 9.3 and the rules in words, before the app was asked (plan
                             of 0.1, Section 12); tests/support/golden_emails.py reads and compares it
- tests/conftest.py → the fixtures `app`, `office`, `outlook`, `dialogs`
- tests/support/    → the driver of the window, the pretend Outlook, the made-up office

USED BY:
- pytest

HOW TO READ IT:
- "Office ready" is app.ready_to_send(). A row is the place of a client in the list, counted from 0.
- `null` in the golden file stands for a field the app never set: NEVER_ASSIGNED of the pretend Outlook.
- The golden file is never written by a program of this project. When a decided change of the app alters an email, the
  test writer works the new text out by hand and changes the file; when nobody has decided it, the app is wrong. Up to
  sub-phase 1.1 it was called emails_v1_8_0.json: since then the Universal BCC of the campaign `and`, which is typed
  after the letter, counts as well, and nothing else in it has changed.
- The same campaign by Resume Previous and Retry Failed, and in Preview mode: tests/test_safe_buttons.py.

CHANGE LOG:
| Date       | Change  | Why                                                                   |
|------------|---------|-----------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part C: who gets which text and which files, today     |
| 02-01-2027 | Changed | Sub-phase 1.1 (C18, Q31): the Universal BCC counts as it stands in    |
|            |         | its box, so G61 and this half of G4 are closed: eight lines of the    |
|            |         | golden file, one check, five markers. What compares an email with the |
|            |         | file has moved to tests/support/golden_emails.py, for other checks    |
"""

# Group 1: Python standard library
import base64
import json
import re
import tempfile
from pathlib import Path

# Group 2: Third-party libraries
import pytest
from PyQt5.QtCore import QBuffer, QIODevice, Qt
from PyQt5.QtGui import QImage

# Group 3: This project's modules
from support import constants
from support.fake_outlook import NEVER_ASSIGNED, plain_text
from support.golden_emails import GOLDEN_FILE, HANDED, differences_from, golden_entries

pins_today = pytest.mark.pins_today

FIELDS = {"row", "outcome", "to", "cc", "bcc", "subject", "body_text", "everyone", "client_files"}

# Qt writes this line into every letter. Its curly brackets are no variable (R16)
STYLE_LINE_OF_THE_LETTER = "p, li { white-space: pre-wrap; }"

RECORDS = "records@example.com"
OLD_RECORDS = "old.records@example.com"
RECORDS_AND_AUDIT = "records@example.com; audit@example.com"

# The signs in front of the files in Preview
FOR_EVERYONE, OF_THE_CLIENT = "📎", "🔗"


# =============================================================================
# THE GOLDEN EMAILS
# =============================================================================
@pins_today(gap="G6", closes_in="Change 7")
@pins_today(gap="G9", closes_in="not decided")
@pins_today(gap="G11", closes_in="accepted")
@pins_today(gap="G31", closes_in="Change 5")
@pins_today(gap="G32", closes_in="Change 6")
@pins_today(gap="G33", closes_in="not decided")
@pins_today(gap="G52", closes_in="Change 5")
@pytest.mark.parametrize(
    "campaign",
    [
        "or",
        pytest.param("and", marks=pins_today(gap="G12", closes_in="not decided")),
    ],
)
def test_golden_emails(campaign, app, office, outlook):
    """
    Pins today's behaviour — G6, G9, G11, G31, G32, G33, G52, and in `and` also G12; change only through the Brief. A
    whole campaign of 9.3 through the real window: every client is handed exactly the email of the golden file, once,
    and nobody else gets one (C18, R2, R5, R6, R12, R16 to R20, R22 to R25).
    """
    entries = golden_entries(campaign)
    app.ready_to_send(f"golden {campaign}")
    # An email that was handed over does not say any more for which row it was
    assert [email.row_index for email in app.emails()] == [entry["row"] for entry in entries]
    assert any(line.endswith("Variable 'NoSuchColumn' not found in data") for line in app.app_log())

    app.click_start()
    box = app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)

    # Taken in their order, never looked up by the address: two of the clients share one
    handed = [entry for entry in entries if entry["outcome"] == HANDED]
    assert len(outlook.items) == len(handed)
    differences = [
        difference
        for entry, item in zip(handed, outlook.items, strict=True)
        for difference in differences_from(entry, item, office.golden_clients[entry["row"]])
    ]
    assert not differences, "\n".join(["What was handed over is not what the golden file says:", *differences])
    assert [item.to for item in outlook.items if STYLE_LINE_OF_THE_LETTER not in item.html_body] == []

    failed = [line for line in app.progress_lines() if line.startswith("✗")]
    assert failed == [f"✗ Failed: Unknown - {entry['outcome']}" for entry in entries if entry["outcome"] != HANDED]
    assert box.text.splitlines()[:2] == ["Sent: 9", "Failed: 1"]


def test_golden_file_is_complete(office):
    """P28: every client of 9.3 stands in both campaigns exactly once, with every field, and nobody else does."""
    golden = json.loads(GOLDEN_FILE.read_text(encoding="utf-8"))

    assert set(golden) == {"or", "and"}
    for campaign, entries in golden.items():
        assert [set(entry) for entry in entries] == [FIELDS] * len(entries), campaign
        assert [entry["row"] for entry in entries] == list(range(len(office.golden_clients))), campaign
        for entry, client in zip(entries, office.golden_clients, strict=True):
            where = f"{campaign}, {client['Client Name']}"
            assert (entry["outcome"] == HANDED) is bool(client["Email"]), where
            if entry["outcome"] == HANDED:
                assert f" for {client['Client Name']} - Rs. " in entry["subject"], where
                assert entry["client_files"] == sorted(entry["client_files"]), where
            else:
                assert [entry[field] for field in ("to", "cc", "bcc", "subject", "body_text")] == [None] * 5, where
                assert entry["everyone"] == entry["client_files"] == [], where


# =============================================================================
# THE UNIVERSAL BCC
# =============================================================================
@pytest.mark.parametrize(
    "in_the_box_before, typed_last",
    [
        pytest.param("", RECORDS, id="typed last"),
        pytest.param(OLD_RECORDS, "", id="emptied"),
        pytest.param(OLD_RECORDS, RECORDS, id="replaced"),
    ],
)
def test_universal_bcc_after_the_letter(in_the_box_before, typed_last, app, outlook):
    """
    C18, R6: every email the Send tab puts together carries the box as it stands, also when the letter was written
    before: an address typed last, none when the box was emptied, the new one alone when it was replaced. A later change
    of the letter brings no older address back. (Up to version 1.8.0: G4 and G61.)
    """
    app.ready_to_send()
    app.compose(subject="Return of {Client Name}", universal_bcc=in_the_box_before)
    app.compose(universal_bcc=typed_last)
    app.open_send_tab()
    assert [email.bcc for email in app.emails()] == [[typed_last] if typed_last else []] * 8
    app.click_start()
    app.wait_run_end()
    assert [item.bcc for item in outlook.items] == [typed_last or NEVER_ASSIGNED] * 8

    app.compose(subject="Return for {Client Name}")
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()
    assert [item.bcc for item in outlook.items[8:]] == [typed_last or NEVER_ASSIGNED] * 8


@pytest.mark.parametrize(
    "own_bcc, handed_as_bcc",
    [
        pytest.param(None, RECORDS_AND_AUDIT, id="none"),
        pytest.param(RECORDS, f"{RECORDS}; {RECORDS_AND_AUDIT}", id="one of them"),
        pytest.param(RECORDS_AND_AUDIT, f"{RECORDS_AND_AUDIT}; {RECORDS_AND_AUDIT}", id="both"),
    ],
)
def test_universal_bcc_with_two_addresses(own_bcc, handed_as_bcc, app, office, outlook):
    """R6: the box is taken as one text, so an address the client's own BCC has already is there a second time."""
    headings = ["Client Code", "Client Name", "Email", "BCC"]
    one_client = office.write_list("one.xlsx", headings, [[201, "Asha Traders", "asha@example.com", own_bcc]])
    app.load_list(one_client, {"bcc": "BCC"})
    app.compose("Reminder", "<p>Please reply.</p>", universal_bcc=RECORDS_AND_AUDIT)
    app.connect_outlook()
    app.open_send_tab()
    app.click_start()
    app.wait_run_end()

    assert [item.bcc for item in outlook.items] == [handed_as_bcc]


# =============================================================================
# PREVIEW
# =============================================================================
def as_preview_shows_them(names):
    """The lines of Preview's list for these files, without their sizes: the file for everyone comes first."""
    return [f"{OF_THE_CLIENT if place else FOR_EVERYONE} {name}" for place, name in enumerate(names)]


@pins_today(gap="G4", closes_in="Change 3")
@pytest.mark.parametrize("campaign", ["or", "and"])
def test_preview_shows_neither_cc_nor_bcc(campaign, app, outlook):
    """
    Pins today's behaviour — G4 (its half about Preview); change only through the Brief. Preview shows the To, subject,
    letter and files that are handed over later (R22 to R25), but none of the addresses that get a copy, on any part of
    the tab.
    """
    app.ready_to_send(f"golden {campaign}")
    seen = {row: app.preview(row) for row in app.ticked()}
    app.open_send_tab()
    to_be_handed = {}
    for email in app.emails():
        if not email.to:  # nothing will be handed over for this one, so here is what the Send tab holds
            names = app.file_names(email.row_index)
            to_be_handed[email.row_index] = "(no recipients)", email.subject, plain_text(email.body_html), names
    rows_with_an_address = [email.row_index for email in app.emails() if email.to]
    app.click_start()
    app.wait_run_end(constants.TITLE_COMPLETE_WITH_ERRORS)
    for row, item in zip(rows_with_an_address, outlook.items, strict=True):
        to_be_handed[row] = item.to, item.subject, item.body_text, [file["name"] for file in item.attachments]

    assert len(to_be_handed) == len(seen) == 10
    for row, (to, subject, body_text, names) in sorted(to_be_handed.items()):
        shown = seen[row]
        assert (shown["to"], shown["subject"], shown["body_text"]) == (to, subject, body_text), f"row {row}"
        assert [line.rpartition("  (")[0] for line in shown["files"]] == as_preview_shows_them(names), f"row {row}"

    lines = [line for item in outlook.items for line in (item.cc, item.bcc) if line is not NEVER_ASSIGNED]
    copies = {address.lower() for line in lines for address in line.split("; ")}
    assert copies == {"accounts@example.com", "farida.cc@example.com", "farida.two@example.com", RECORDS}
    every_text = [text.lower() for shown in seen.values() for text in shown["every_text"]]
    assert [text for text in every_text if any(address in text for address in copies)] == []


# =============================================================================
# A PICTURE IN THE LETTER
# =============================================================================
def small_picture():
    """The bytes of a picture file: a small blue square."""
    square = QImage(4, 4, QImage.Format_RGB32)
    square.fill(Qt.blue)
    buffer = QBuffer()
    buffer.open(QIODevice.WriteOnly)
    assert square.save(buffer, "PNG")
    return bytes(buffer.data())


@pytest.mark.parametrize(
    "what", ["goes out", pytest.param("refused", marks=pins_today(gap="G110", closes_in="decided"))]
)
def test_inline_picture(what, app, office, outlook, dialogs):
    """
    [Outlook] 1.4: a picture in the letter goes along as the first file, and the letter shows it from there. (`refused`
    pins today's behaviour — G110; change only through the Brief: every email goes out without its picture and counts
    as sent, and only the log says so.)
    """
    picture = small_picture()
    in_the_letter = f"data:image/png;base64,{base64.b64encode(picture).decode()}"
    app.ready_to_send()
    app.compose(body_html=f'<p>Dear {{Client Name}},</p><p><img src="{in_the_letter}" /></p>')
    app.open_send_tab()
    if what == "refused":
        outlook.refuse_attachment("*.png")  # its file has another name each time
    app.click_start()
    box = app.wait_run_end()

    assert box.text == "Successfully sent 8 emails!"
    assert outlook.sent_to() == [client["Email"] for client in office.flow_clients]
    assert dialogs.titles() == [constants.TITLE_CONFIRM_SEND, constants.TITLE_COMPLETE]
    assert [line for line in app.progress_lines() if line[0] not in "ℹ✓"] == []
    record = app.run_record()
    assert (record["sent"], record["failed"]) == (list(range(8)), [])
    for row, item in enumerate(outlook.items):
        first, *others = item.attachments
        assert [file["name"] for file in others] == [constants.NOTICE_FILE, f"{201 + row}_GSTR3B.pdf"]
        if what == "goes out":
            assert re.fullmatch("image_[0-9a-f]{8}", str(first["content_id"]))
            assert first["data"] == picture
            assert f'src="cid:{first["content_id"]}"' in item.html_body
            assert "data:image" not in item.html_body
        else:
            assert first["refused"]
            assert f'src="{in_the_letter}"' in item.html_body

    not_embedded = [line for line in app.app_log() if " - WARNING - Could not embed image: " in line]
    left_behind = [file.suffix for file in Path(tempfile.gettempdir()).iterdir()]
    assert (len(not_embedded), left_behind) == ((0, []) if what == "goes out" else (8, [".png"] * 8))
