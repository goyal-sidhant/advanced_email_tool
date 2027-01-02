"""
FILE: tests/support/golden_emails.py

PURPOSE: The golden file, which says email by email what Outlook must be handed for the ten golden clients; and every
         field in which an email that was handed over differs from it.

CONTAINS:
- GOLDEN_FILE, HANDED  — where the file lies, and what it says of a client who got the email
- golden_entries()     — the ten entries of one campaign
- differences_from()   — one entry beside one email of the pretend Outlook

DEPENDS ON:
- tests/golden/emails.json       → worked out by hand from the rules in words; no program of this project writes it
- tests/support/fake_outlook.py  → FakeMailItem, NEVER_ASSIGNED

USED BY:
- tests/test_safety_net_golden_emails.py → a whole campaign by Start Sending; the file itself
- tests/test_safe_buttons.py             → the same campaign by Resume and Retry, and in Preview mode

CHANGE LOG:
| Date       | Change  | Why                                                                                     |
|------------|---------|-----------------------------------------------------------------------------------------|
| 02-01-2027 | Created | Sub-phase 1.1: Resume, Retry and Preview mode are held against the golden file as well. |
|            |         | Until then both functions stood in tests/test_safety_net_golden_emails.py               |
"""

# Group 1: Python standard library
import json
from pathlib import Path
from typing import Any

# Group 3: This project's modules
from support.fake_outlook import NEVER_ASSIGNED, FakeMailItem

GOLDEN_FILE = Path(__file__).resolve().parents[1] / "golden" / "emails.json"
HANDED = "handed"  # the `outcome` of a client who got the email; otherwise the reason of the app stands there


def golden_entries(campaign: str) -> list[dict[str, Any]]:
    """
    WHAT: What the golden file says of one campaign: one entry for each client, in the order of the list.
    CALLED BY: the tests
    PARAMETERS: campaign (str): "or" or "and" (plan of 0.1, 9.3).
    RETURNS: The place in this list is the row of the client.
    """
    return json.loads(GOLDEN_FILE.read_text(encoding="utf-8"))[campaign]


def differences_from(
    entry: dict[str, Any], item: FakeMailItem, client: dict[str, Any], sent: int = 1, displayed: int = 0
) -> list[str]:
    """
    WHAT:
        Every field in which the email that was handed over is not what the golden file says.

    WHY ADDED:
        A check that stops at the first difference shows one client and one field; all of them together show at once
        whether a rule has changed or one email alone.

    CALLED BY:
        → the tests

    EDGE CASES HANDLED:
        - `null` in the file → the app must never have set that field: an empty text is a difference too
        - The files for everyone come first and in their order; the client's own files are sorted, because the app does
          not sort them itself

    PARAMETERS:
        entry (dict): what the file says of this client.
        item (FakeMailItem): the email as the pretend Outlook was handed it.
        client (dict): the client of that row, for the name in the report.
        sent, displayed (int): how often it must have been sent and shown; in Preview mode 0 and 1.

    RETURNS:
        list[str]: one line for each field, with both values; nothing when they agree.
    """
    names = [file["name"] for file in item.attachments]
    how_many = len(entry["everyone"])
    handed = {
        "to": item.to,
        "cc": item.cc,
        "bcc": item.bcc,
        "subject": item.subject,
        "body_text": item.body_text,
        "everyone": names[:how_many],
        "client_files": sorted(names[how_many:]),
        "times sent": item.send_count,
        "times displayed": item.display_count,
    }
    stored = {"times sent": sent, "times displayed": displayed} | {
        field: NEVER_ASSIGNED if value is None else value for field, value in entry.items()
    }
    return [
        f"row {entry['row']} ({client['Client Name']}), {field}: stored {stored[field]!r}, handed {value!r}"
        for field, value in handed.items()
        if value != stored[field]
    ]
