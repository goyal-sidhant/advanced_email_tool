"""
FILE: Phase 0.1 golden re-count script.py

PURPOSE: Works out, from the rules in words alone, what every one of the ten clients of the golden
         list must be handed in both campaigns, and writes it down as JSON.

WHAT IT IS NOT: It does not open, run or copy the program. Every step quotes the rule it follows, so
         that a reader who does not program can hold the step against the rule.

THE TEXTS BEHIND IT (nothing else was read for it):
- Plan  = "1 The made-up office (plan of 0.1, Section 9).md": the clients, the files, the letter, the
          two campaigns and the form of the answer (all in Section 9.3)
- P12   = "2 Choice P12 of that plan.md": how the letter is turned into the text a reader sees
- Brief = "3 The Brief.md": the rules as they are today, and the gaps (G4 and others)
- Audit = "4 The rules R1 to R46 in words (audit, Section 5).md": the same rules, more fully
Where the Brief describes both today's rule and a change that is decided but not yet built, this
script follows today's rule: the golden file holds the emails of version 1.8.0.

HOW TO RUN IT: in the folder this file lies in, type
    py -3.14 -B "Phase 0.1 golden re-count script.py"
It prints every value with the reason for it, and writes "Phase 0.1 golden re-count answer.json"
beside itself. A value marked OPEN is one that no rule in words settles; the same values are listed
in "Phase 0.1 golden re-count open values.md".

CONTAINS (in the order in which the work is done):
- read_clients()          Step 1: who is a client, and which number each one has
- find_cell()             Step 2: the cell of the To, CC or BCC column
- split_addresses()       Step 2: one cell cut into its addresses
- add_universal_bcc()     Step 2: the office's own copy
- join_addresses()        Step 2: the addresses put into one text
- write_value()           Step 3: how a number, a date or an empty cell is written
- fill_in()               Step 3: the client's values put into the subject and into the letter
- read_like_a_reader()    Step 4: the letter as a reader sees it
- get_identifiers()       Step 5: the texts a client's files are looked for by
- find_client_files()     Step 5: the client's own files
- work_out_entry()        Step 6: one client, all nine fields
- work_out_campaign()     Step 6: one campaign, all ten clients
- get_open_reason()       says which values no rule in words settles
- get_reason()            says for every value which rule it rests on
- write_answer()          Step 7: the JSON file
- main()                  runs the steps in this order

DEPENDS ON:
- PyQt5 -> QApplication, QTextDocument (for Step 4 only, as P12 lays down)

USED BY:
- Nobody. Its answer is compared with the golden file of sub-phase 0.1.

CHANGE LOG:
| Date       | Change  | Why                                                                         |
|------------|---------|-----------------------------------------------------------------------------|
| 27-12-2026 | Created | A second count of the golden emails, made separately from the first (0.1)   |
"""

import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path

# This line must stand before Qt is loaded: it keeps every window off the PC's screen.
os.environ["QT_QPA_PLATFORM"] = "offscreen"

from PyQt5.QtGui import QTextDocument
from PyQt5.QtWidgets import QApplication

ANSWER_FILE = Path(__file__).resolve().parent / "Phase 0.1 golden re-count answer.json"


# =====================================================================================================
# THE MADE-UP OFFICE - typed in from Plan 9.3, sign by sign
# =====================================================================================================

EMPTY = None  # a cell with nothing in it (a dash in the table of the plan)

HEADINGS = ("Client Code", "Client Name", "Email", "CC", "BCC",
            "Return Type", "Amount", "Rate", "Due Date", "Remark")

# One block for one row of the sheet, in the order of the headings. A number stands without quotation
# marks because it is a number in the workbook; a text stands in quotation marks; a date is written
# as year, month, day.
SHEET_ROWS = (
    (101, "Asha Traders", "asha@example.com", EMPTY, EMPTY,
     "GSTR3B", 150000, 0.18, datetime(2026, 4, 20), "first reminder"),

    (1010, "Bharat & Sons <Exports>", "bharat@example.com", "accounts@example.com", EMPTY,
     "GSTR3B", 1234.56, 0.05, datetime(2026, 4, 20), EMPTY),

    (202, "Chandra Motors", "chandra@example.com ; chandra.two@example.com;", EMPTY, "records@example.com",
     "GSTR1", 0, 0.12, datetime(2026, 4, 20), EMPTY),

    (303, "Deepak Textiles", "deepak@example.com, deepak.two@example.com", EMPTY, "Records@example.com",
     "GSTR3B", 99.5, 0.28, datetime(2026, 4, 20), EMPTY),

    # Excel's row 6: wholly blank on purpose
    (EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY, EMPTY),

    (404, "Eshan Foods", EMPTY, EMPTY, EMPTY,
     "GSTR3B", 10, 0.18, datetime(2026, 4, 20), EMPTY),

    (505, "Farida Exports", "farida@example.com", "farida.cc@example.com; farida.two@example.com", EMPTY,
     EMPTY, 20, 0.18, datetime(2026, 4, 20), EMPTY),

    ("abc77", "Gopal Agencies", "gopal@example.com", EMPTY, EMPTY,
     "GSTR1", 30, 0.18, datetime(2026, 4, 20), EMPTY),

    (606, "Harsha Pharma", "harsha@example.com", EMPTY, EMPTY,
     "GSTR3B", 40, 0.18, datetime(2026, 4, 20), EMPTY),

    (EMPTY, "Isha Stores", "isha@example.com", EMPTY, EMPTY,
     "GSTR1", 50, 0.18, datetime(2026, 4, 20), EMPTY),

    (707, "Jaya Mills", "asha@example.com", EMPTY, EMPTY,
     "GSTR3B", 60, 0.18, datetime(2026, 4, 20), EMPTY),
)

# The client folder golden_files/: first the subfolder ("" = none, the file lies directly in the
# folder), then the file's own name.
CLIENT_FOLDER_FILES = (
    ("", "101_GSTR3B.pdf"),
    ("", "1010_GSTR3B.pdf"),
    ("", "202_GSTR1.pdf"),
    ("", "303_GSTR3B.pdf"),
    ("", "404_GSTR3B.pdf"),
    ("", "505_GSTR3B.pdf"),
    ("", "505_GSTR1.pdf"),
    ("", "ABC77_GSTR1.PDF"),
    ("", "707_GSTR3B.pdf"),
    ("", "Challan_20261010.pdf"),
    ("old", "101_GSTR3B_2025.pdf"),
    ("303", "GSTR3B_summary.pdf"),
)

FILES_FOR_EVERYONE = ("Golden_Notice.pdf",)
UNIVERSAL_BCC = "records@example.com"

SUBJECT = "{Return Type} for {Client Name} - Rs. {Amount}"

# One line in the plan; cut into its three paragraphs here only to make it easier to read.
LETTER = (
    "<p>Dear {Client Name},</p>"
    "<p>Amount {Amount}, rate {Rate}, due {Due Date}. Code {Client Code}.</p>"
    "<p>[{client name}] [{ Client Name }] [{Remark}] [{NoSuchColumn}]</p>"
)

TYPED_BEFORE_THE_LETTER = "typed before the letter"
TYPED_AFTER_THE_LETTER = "typed after the letter has been taken over"

# Plan 9.3, "Two campaigns". Both: To = Email, CC = CC, BCC = BCC, both switches on, everyone ticked.
CAMPAIGNS = {
    "or": {
        "Identifier 1": "Client Code",
        "Identifier 2": None,
        "Match logic": "OR",
        "Subfolders ticked": False,
        "Universal BCC": TYPED_BEFORE_THE_LETTER,
    },
    "and": {
        "Identifier 1": "Client Code",
        "Identifier 2": "Return Type",
        "Match logic": "AND",
        "Subfolders ticked": True,
        "Universal BCC": TYPED_AFTER_THE_LETTER,
    },
}


# =====================================================================================================
# THE FIXED WORDS OF THE RULES
# =====================================================================================================

ADDRESS_SEPARATOR = ";"           # R2: ";" only
ADDRESS_JOINER = "; "             # Plan 9.3: "a semicolon and one space"
MISSING_TEXT = "{MISSING}"        # R18
HANDED = "handed"                 # Plan 9.3
NO_ADDRESS_REASON = "No recipients specified"  # Brief, Change 7, "Old rules"

# R16: "{", then any text that holds none of the signs { } : ; and then "}".
VARIABLE_PATTERN = re.compile(r"\{([^{}:;]+)\}")


# =====================================================================================================
# STEP 1 - WHO IS A CLIENT, AND WHICH NUMBER EACH ONE HAS
# =====================================================================================================

def read_clients() -> list:
    """
    WHAT:
        Goes down the rows of the sheet and makes the list of clients. The first client gets the
        number 0, the next one 1, and so on.

    RULE:
        R12 (Audit): 'A row whose read cells are all empty is skipped; other empty cells become ""'.
        Plan 9.3: the blank row between Deepak and Eshan is skipped, "so Eshan is row 4 as the app
        counts".

    WHY ADDED:
        Every later step goes by these clients and their numbers.

    CALLED BY:
        -> main()

    CALLS:
        Nothing of this file.

    EDGE CASES HANDLED:
        - The wholly blank row -> left out, and it uses up no number
        - A single empty cell -> the empty text ""
        - The amount 0 -> stays the number 0: only a cell with nothing in it is empty

    ASSUMPTIONS:
        None.

    PARAMETERS:
        None.

    RETURNS:
        list: one dict for each client, {heading: what stands in the cell}
    """
    clients = []
    for sheet_row in SHEET_ROWS:
        if all(cell is EMPTY for cell in sheet_row):
            continue
        cells = ["" if cell is EMPTY else cell for cell in sheet_row]
        clients.append(dict(zip(HEADINGS, cells)))
    return clients


# =====================================================================================================
# STEP 2 - THE ADDRESSES: TO, CC AND BCC
# =====================================================================================================

def find_cell(client: dict, column_name: str) -> object:
    """
    WHAT: Gives what stands in the client's To, CC or BCC column.
    RULE: R5 (Audit): 'The To, CC and BCC columns are looked up ignoring case'.
    CALLED BY: work_out_entry(), get_reason()
    RETURNS: What stands in the cell; "" when the cell is empty.
    """
    for heading, cell in client.items():
        if heading.lower() == column_name.lower():
            return cell
    return ""


def split_addresses(address_cell: str) -> list:
    """
    WHAT:
        Cuts one address cell into its addresses. Nothing is checked and nothing is thrown out.

    RULE:
        R2 (Audit): 'Several addresses in one cell are separated by ";" only; ... empty parts are
        ignored'. A comma therefore separates nothing. The Brief says so too (Change 7, old rules):
        '"a@x.com, b@x.com" (a comma instead of ";") goes to Outlook as one address'.
        R4 (Audit): 'Invalid or blank addresses are shown, never blocked'.
        The spaces around an address are no part of it: R1 looks at an address 'after trimming
        spaces', and Plan 9.3 puts exactly 'a semicolon and one space' between two addresses.

    WHY ADDED:
        Chandra has two addresses with ";" and one ";" too many; Deepak has two with ",".

    CALLED BY:
        -> work_out_entry(), get_reason()

    CALLS:
        Nothing of this file.

    EDGE CASES HANDLED:
        - 'chandra@example.com ; chandra.two@example.com;' -> two addresses, no third empty one
        - 'deepak@example.com, deepak.two@example.com' -> ONE address, comma and space kept
        - An empty cell -> no address

    ASSUMPTIONS:
        None.

    PARAMETERS:
        address_cell (str): the cell, exactly as typed

    RETURNS:
        list: the addresses, in the order of the cell
    """
    parts = [part.strip() for part in address_cell.split(ADDRESS_SEPARATOR)]
    return [part for part in parts if part]


def add_universal_bcc(own_addresses: list, campaign: dict) -> list:
    """
    WHAT:
        Puts the office's own copy (the Universal BCC) behind the client's own BCC addresses.

    RULE:
        R6 (Audit): 'Universal BCC is added to every email unless the same text is already in that
        row's BCC list (exact-case comparison)'.
        R6 (Brief), gap G4: 'an address typed in the box after the subject and body is ignored'.
        Plan 9.3: 'a client's own BCC comes before the Universal BCC'.

    WHY ADDED:
        The two campaigns differ here: typed in time in "or", typed too late in "and".

    CALLED BY:
        -> work_out_entry()

    CALLS:
        Nothing of this file.

    EDGE CASES HANDLED:
        - Typed after the letter was taken over -> ignored; the client's own BCC stays
        - Chandra already has records@example.com -> not added a second time
        - Deepak has Records@example.com, with a capital -> not the same text, so it is added

    ASSUMPTIONS:
        ASSUMPTION(27-12-2026): the "and" campaign starts with an empty Universal BCC box; nothing
        is left in it from the "or" campaign. The plan describes each campaign on its own.

    PARAMETERS:
        own_addresses (list): the addresses of the client's own BCC cell
        campaign (dict): one of the two campaigns

    RETURNS:
        list: all BCC addresses of the email, in their order
    """
    if campaign["Universal BCC"] == TYPED_AFTER_THE_LETTER:
        return own_addresses
    if UNIVERSAL_BCC in own_addresses:
        return own_addresses
    return own_addresses + [UNIVERSAL_BCC]


def join_addresses(addresses: list) -> str | None:
    """
    WHAT: Puts the addresses into one text; None (in the JSON file: null) when there is no address.
    RULE: Plan 9.3: 'Several addresses are joined with "; " (a semicolon and one space) ... null when
          the app never set the field'.
    OPEN: No rule in words says that the app leaves CC or BCC alone when there is nothing to put in.
          It could as well set an empty text "". Taken here: left alone, null.
    CALLED BY: work_out_entry()
    RETURNS: The text, or None.
    """
    return ADDRESS_JOINER.join(addresses) if addresses else None


# =====================================================================================================
# STEP 3 - THE CLIENT'S VALUES PUT INTO THE SUBJECT AND INTO THE LETTER
# =====================================================================================================

def write_value(cell: object) -> str:
    """
    WHAT: Writes what is STORED in a cell, not what Excel shows: 150000 and not 150,000.00; 0.18 and
          not 18%; 2026-04-20 00:00:00 and not 20-04-2026.
    RULE: R17 (Audit): 'Values are inserted with Python's str(): numbers lose Excel's formatting
          (150000, 0.18), dates show as YYYY-MM-DD HH:MM:SS, empty cells as nothing'.
    CALLED BY: fill_in(), get_identifiers()
    RETURNS: The text; "" for an empty cell.
    """
    if isinstance(cell, datetime):
        return cell.strftime("%Y-%m-%d %H:%M:%S")
    return str(cell)


def fill_in(text_with_variables: str, client: dict) -> str:
    """
    WHAT:
        Replaces every {variable} of the subject or of the letter by the client's value.

    RULE:
        R16 (Audit): 'A variable is { + any text without { } : ; + }; text that starts or ends with
        a space is not a variable'. So { Client Name } stays exactly as typed.
        R5 (Audit): 'the template variables are case-sensitive'. So {client name} does not find the
        column Client Name.
        R18 (Audit): 'An unknown variable is replaced by the literal text {MISSING}'.
        R19 (Audit): 'Values are not HTML-escaped when put into the body'. So the name
        Bharat & Sons <Exports> goes into the letter with its signs just as they are.
        R20 (Audit): 'The same subject/body template applies to every recipient'.

    WHY ADDED:
        The subject and the letter are the same for all; only the values differ.

    CALLED BY:
        -> work_out_entry()

    CALLS:
        -> write_value()

    EDGE CASES HANDLED:
        - A column whose cell is empty -> nothing is put in; the text around it stays, also a space
          at the very beginning of the subject (Farida has no Return Type)
        - A name in brackets that is no heading -> {MISSING}
        - A name in brackets with a space at either end -> left as typed

    ASSUMPTIONS:
        None.

    PARAMETERS:
        text_with_variables (str): the subject, or the letter
        client (dict): the client's cells

    RETURNS:
        str: the text with the client's values in it; nothing trimmed or tidied (Plan 9.3)
    """
    # Cutting at every {...} gives in turn: ordinary text, a name, ordinary text, a name, ...
    filled_pieces = []
    for position, piece in enumerate(VARIABLE_PATTERN.split(text_with_variables)):
        is_name_in_brackets = position % 2 == 1
        if not is_name_in_brackets:
            filled_pieces.append(piece)
        elif piece.startswith(" ") or piece.endswith(" "):
            filled_pieces.append("{" + piece + "}")           # R16: not a variable
        elif piece in client:
            filled_pieces.append(write_value(client[piece]))  # R5: only the exact heading counts
        else:
            filled_pieces.append(MISSING_TEXT)                # R18
    return "".join(filled_pieces)


# =====================================================================================================
# STEP 4 - THE LETTER AS A READER SEES IT
# =====================================================================================================

def read_like_a_reader(letter_with_values: str) -> str:
    """
    WHAT: Turns the finished letter from HTML into the text a reader sees.
    RULE: P12: 'the HTML is put into Qt's own document and its plain text taken
          (QTextDocument.setHtml(), then toPlainText())'. Plan 9.3: what is put in is 'the letter
          above with the client's values put in'.
    NOTE: This one step is worked out by Qt, not by a rule in words. In HTML a word between < and >
          is an instruction, not text, so a reader does not see the <Exports> of Bharat's name.
    CALLED BY: work_out_entry()
    RETURNS: The text; every paragraph on a line of its own.
    """
    document = QTextDocument()
    document.setHtml(letter_with_values)
    return document.toPlainText()


# =====================================================================================================
# STEP 5 - THE CLIENT'S OWN FILES
# =====================================================================================================

def get_identifiers(client: dict, campaign: dict) -> list:
    """
    WHAT: Gives the texts by which this client's files are looked for: the client code and, where the
          campaign has an Identifier 2, the Return Type.
    RULE: R22 (Audit): 'the identifier text (trimmed)'. An empty cell is no identifier: Plan 9.4 (a),
          'OR, both codes', gives client 203, who has no Return Type, only his own file.
    CALLED BY: find_client_files(), get_open_reason(), get_reason()
    RETURNS: Two texts, one, or none.
    """
    chosen_columns = [campaign["Identifier 1"], campaign["Identifier 2"]]
    identifiers = [write_value(client[column]).strip() for column in chosen_columns if column is not None]
    return [identifier for identifier in identifiers if identifier]


def find_client_files(client: dict, campaign: dict) -> list:
    """
    WHAT:
        Goes through the client folder and picks out the files that belong to this client.

    RULE:
        R24 (Audit): 'Subfolders are scanned only when "Include subfolders" is ticked'; all file
        types count.
        R22 (Audit): 'A file matches an identifier if the identifier text (trimmed) appears ANYWHERE
        in the file name, ignoring case; the folder name does not count'.
        R23 (Audit): 'OR (default): files matching either identifier, each file once; AND: files
        whose name contains both - only when the row has both identifiers, otherwise the one present
        is used alone'.
        C7 (Brief): 'Nothing else is attached'.

    WHY ADDED:
        Who gets which document is what this app is about.

    CALLED BY:
        -> work_out_entry()

    CALLS:
        -> get_identifiers()

    EDGE CASES HANDLED:
        - 101 also stands in 1010_GSTR3B.pdf and in Challan_20261010.pdf (2026-101-0) -> taken
        - 202 also stands in Challan_20261010.pdf (202-61010) -> taken
        - 303/GSTR3B_summary.pdf: 303 is only the folder -> not taken for client 303
        - abc77 and ABC77_GSTR1.PDF -> taken, because capitals do not matter
        - AND, but only one of the two is there (Farida, Isha) -> that one alone decides
        - No identifier at all (Isha in the "or" campaign) -> no file. OPEN: no rule in words speaks
          of a client with no identifier at all

    ASSUMPTIONS:
        ASSUMPTION(27-12-2026): "ticked" in the plan means that the folder was read with the tick
        in place (the Brief names a gap G17: the tick needs a Rescan).

    PARAMETERS:
        client (dict): the client's cells
        campaign (dict): one of the two campaigns

    RETURNS:
        list: file names without folders, in the order of Python's sorted() (Plan 9.3)
    """
    identifiers = get_identifiers(client, campaign)
    if not identifiers:
        return []

    own_files = []
    for subfolder, file_name in CLIENT_FOLDER_FILES:
        if subfolder and not campaign["Subfolders ticked"]:
            continue
        stands_in_name = [identifier.lower() in file_name.lower() for identifier in identifiers]
        if campaign["Match logic"] == "AND":
            belongs_to_client = all(stands_in_name)
        else:
            belongs_to_client = any(stands_in_name)
        if belongs_to_client:
            own_files.append(file_name)
    return sorted(own_files)


# =====================================================================================================
# STEP 6 - ONE CLIENT, ONE CAMPAIGN
# =====================================================================================================

def work_out_entry(client_number: int, client: dict, campaign: dict) -> dict:
    """
    WHAT:
        Puts together the nine fields of one client's entry.

    RULE:
        A blank To address: the Brief (Change 7, old rules) says 'in a run, each blank one fails
        ("No recipients specified")'. Plan 9.3 says of a client who got no email: 'to to body_text
        are null and the two lists are empty'.
        Everybody else is handed an email: R4 blocks no address, no rule holds an email back because
        a client has no file of his own (Harsha) or shares an address with another (Jaya and Asha),
        and one failure does not stop the run (R32: three in a row).
        R25 (Audit): 'Static attachments come first, then matched files'. Both switches are on, so
        everybody who gets an email gets the file for everyone.

    WHY ADDED:
        This is the form the golden file has.

    CALLED BY:
        -> work_out_campaign()

    CALLS:
        -> find_cell(), split_addresses(), add_universal_bcc(), join_addresses(), fill_in(),
           read_like_a_reader(), find_client_files()

    EDGE CASES HANDLED:
        - No To address (Eshan) -> the reason, five times null, two empty lists

    ASSUMPTIONS:
        None.

    PARAMETERS:
        client_number (int): the client's number, from 0
        client (dict): the client's cells
        campaign (dict): one of the two campaigns

    RETURNS:
        dict: row, outcome, to, cc, bcc, subject, body_text, everyone, client_files
    """
    to_addresses = split_addresses(find_cell(client, "Email"))
    if not to_addresses:
        return {
            "row": client_number,
            "outcome": NO_ADDRESS_REASON,
            "to": None,
            "cc": None,
            "bcc": None,
            "subject": None,
            "body_text": None,
            "everyone": [],
            "client_files": [],
        }

    cc_addresses = split_addresses(find_cell(client, "CC"))
    bcc_addresses = add_universal_bcc(split_addresses(find_cell(client, "BCC")), campaign)
    return {
        "row": client_number,
        "outcome": HANDED,
        "to": join_addresses(to_addresses),
        "cc": join_addresses(cc_addresses),
        "bcc": join_addresses(bcc_addresses),
        "subject": fill_in(SUBJECT, client),
        "body_text": read_like_a_reader(fill_in(LETTER, client)),
        "everyone": list(FILES_FOR_EVERYONE),
        "client_files": find_client_files(client, campaign),
    }


def work_out_campaign(campaign_name: str, clients: list) -> list:
    """
    WHAT: Works out one campaign, client by client in the order of the list, and prints every value
          with its reason.
    RULE: Plan 9.3: 'a list of ten entries, one for each client, in the order of the list'.
    CALLED BY: main()
    RETURNS: The entries of the campaign.
    """
    campaign = CAMPAIGNS[campaign_name]
    settings = "; ".join(f"{name}: {setting}" for name, setting in campaign.items())
    print(f'\n===== Campaign "{campaign_name}" ({settings})')
    entries = []
    for client_number, client in enumerate(clients):
        entry = work_out_entry(client_number, client, campaign)
        entries.append(entry)
        print(f"\n  Client {client_number}, {client['Client Name']}")
        for field_name, value in entry.items():
            print(f"    {field_name:<13}{json.dumps(value)}")
            print(f"    {'':<13}  <- {get_reason(field_name, entry, client, campaign)}")
    return entries


# =====================================================================================================
# THE REASONS - printed beside every value, for the check by hand
# =====================================================================================================

def get_open_reason(field_name: str, entry: dict, client: dict, campaign: dict) -> str:
    """
    WHAT: Says why no rule in words settles a value.
    CALLED BY: get_reason(), main()
    RETURNS: The reason; "" when a rule does settle the value.
    """
    if entry["outcome"] != HANDED:
        return ""  # Plan 9.3 lays down every field of a client who got no email
    if field_name == "cc" and entry["cc"] is None:
        return "the CC cell is empty; no rule says whether CC is then left alone (null) or set to an empty text"
    if field_name == "bcc" and entry["bcc"] is None:
        return ("the Universal BCC is ignored (G4) and the client has no BCC of his own; "
                "no rule says whether BCC is then left alone (null) or set to an empty text")
    if field_name == "client_files" and not get_identifiers(client, campaign):
        return "the client has no identifier at all; the rules speak only of a row that has one or both"
    return ""


def get_reason(field_name: str, entry: dict, client: dict, campaign: dict) -> str:
    """
    WHAT:
        Says for one value, in words, which rule it rests on.

    WHY ADDED:
        So that the answer can be checked by hand, client by client.

    CALLED BY:
        -> work_out_campaign()

    CALLS:
        -> get_open_reason(), find_cell(), split_addresses(), get_identifiers()

    EDGE CASES HANDLED:
        - A value that no rule settles -> begins with OPEN
        - A client who got no email -> one reason for all the empty fields

    ASSUMPTIONS:
        None.

    PARAMETERS:
        field_name (str): one of the nine fields
        entry (dict): the client's entry
        client (dict): the client's cells
        campaign (dict): one of the two campaigns

    RETURNS:
        str: the reason
    """
    open_reason = get_open_reason(field_name, entry, client, campaign)
    if open_reason:
        return f"OPEN: {open_reason}"
    if field_name == "row":
        return "R12: counted from 0; the wholly blank row has no number"
    if entry["outcome"] != HANDED:
        if field_name == "outcome":
            return "the Email cell is blank; Brief, Change 7, old rules: 'each blank one fails'"
        return "Plan 9.3: null, or an empty list, for a client who got no email"

    own_bcc = split_addresses(find_cell(client, "BCC"))
    if campaign["Universal BCC"] == TYPED_AFTER_THE_LETTER:
        bcc_reason = "G4: the Universal BCC was typed too late and is ignored; the client's own BCC stays"
    elif UNIVERSAL_BCC in own_bcc:
        bcc_reason = "R6: the client's own BCC is the same text already, so it is not added again"
    elif own_bcc:
        bcc_reason = "R6: the client's own BCC is not the same text (a capital counts), so it is added behind it"
    else:
        bcc_reason = "R6: the client has no BCC of his own; the Universal BCC is added"

    place = "all files, subfolders too" if campaign["Subfolders ticked"] else "the folder without its subfolders"
    identifiers = get_identifiers(client, campaign)
    wanted = " and ".join(repr(identifier) for identifier in identifiers)
    if campaign["Match logic"] == "AND" and len(identifiers) == 1:
        wanted += " (R23: only one of the two identifiers is there, so it decides alone)"
    reasons = {
        "outcome": "there is a To address; R4 blocks none, and no other rule holds this email back",
        "to": f"R2: cut at ';' only, which gives {len(split_addresses(find_cell(client, 'Email')))} address(es)",
        "cc": f"R2: cut at ';' only, which gives {len(split_addresses(find_cell(client, 'CC')))} address(es)",
        "bcc": bcc_reason,
        "subject": "R16, R5, R17: the stored values put in, nothing trimmed or tidied",
        "body_text": "R16, R5, R17, R18, R19: the values put in; P12: read through Qt's own document",
        "everyone": "R25: the file for everyone comes first; the switch is on",
        "client_files": f"R22, R23, R24: names that hold {wanted}; looked through: {place}",
    }
    return reasons[field_name]


# =====================================================================================================
# STEP 7 - THE ANSWER WRITTEN DOWN
# =====================================================================================================

def write_answer(answer: dict) -> dict:
    """
    WHAT: Writes the answer beside this script, in the form of the golden file and with nothing else
          in it.
    RULE: Plan 9.3: 'one object with two keys, or and and. Each holds a list of ten entries'.
    CALLED BY: main()
    RETURNS: {"success": bool, "error": str or None, "data": the file's full path or None}
    """
    answer_text = json.dumps(answer, ensure_ascii=False, indent=2) + "\n"
    try:
        ANSWER_FILE.write_text(answer_text, encoding="utf-8", newline="\n")
        return {"success": True, "error": None, "data": str(ANSWER_FILE)}
    except OSError as error:
        return {"success": False, "error": f"The answer could not be written to {ANSWER_FILE}: {error}", "data": None}


def main() -> None:
    """
    WHAT: Runs the steps, prints which values are open, and writes the answer.
    CALLED BY: Python, when this file is started
    RETURNS: Nothing.
    """
    application = QApplication(["golden re-count"])  # Qt wants this before its first document (P12)
    clients = read_clients()
    answer = {campaign_name: work_out_campaign(campaign_name, clients) for campaign_name in CAMPAIGNS}

    print("\n===== Values that no rule in words settles")
    open_count = 0
    for campaign_name, entries in answer.items():
        for client, entry in zip(clients, entries):
            for field_name in entry:
                if get_open_reason(field_name, entry, client, CAMPAIGNS[campaign_name]):
                    open_count += 1
                    print(f"  {campaign_name:<4} client {entry['row']}  {field_name:<13}{json.dumps(entry[field_name])}")
    print(f"  {open_count} in all")

    written = write_answer(answer)
    if not written["success"]:
        sys.exit(written["error"])
    print(f"\nWritten: {written['data']}")
    print(", ".join(f'{len(entries)} entries in "{name}"' for name, entries in answer.items()))
    application.quit()


if __name__ == "__main__":
    main()
