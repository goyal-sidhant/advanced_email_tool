"""
FILE: tests/support/constants.py

PURPOSE: Every fixed value that the test helpers and the tests share (Standard 6).

CONTAINS:
- time limits            — WAIT_SECONDS, HOLD_SECONDS, and those of the fence and of a small copy
- exit codes             — what a run says when it ends
- T7                     — its switch, its file and the sentence it is skipped with
- markers                — their names, and what `closes_in` may say (plan of 0.1, P22)
- the fence              — the app's seven data names, its logger, the ways to reach Outlook and to start
                           a program, the refusals, and what a report or a dying run says
- the small copy         — which parts of the project it holds, what is written into it, and which settings
                           of the PC are kept from it
- TITLE_...              — the title of every box and file window of the app, as version 1.8.0 shows it
- what later parts add   — at the end, each part under a heading of its own. Part B: the calls the pretend
                           Outlook takes and what it says, its mailboxes, the names of the made-up files,
                           the usual columns, the menu entries, and what the driver of the window says.
                           Sub-phase 1.1: the titles of its new boxes

DEPENDS ON:
- nothing

USED BY:
- tests/conftest.py, the other files of tests/support/ and the test files

RULES FOR THIS FILE:
- Locked, because later parts import them (plan of 0.1, 8.1): WAIT_SECONDS, HOLD_SECONDS, T7_SWITCH,
  T7_FILE_NAME, T7_SKIP_REASON and every TITLE_... None of these is renamed; a later part adds its own at
  the end. All other names here belong to the fence and to the helpers, and may change with them.
- When a later version of the app rewords a title, the value changes here and the name stays.
- The name of a title follows one rule: TITLE_, the title in capitals, "_" for whatever stands
  between two words, and _QUESTION for a question mark. Only one is named by its occasion, at the end:
  TITLE_COMPLETE_IN_PREVIEW_MODE, which has been `Preview Finished` since 1.1 and keeps its name.

CHANGE LOG:
| Date       | Change  | Why                                  |
|------------|---------|--------------------------------------|
| 26-12-2026 | Created | Sub-phase 0.1, part A (the fence)    |
| 27-12-2026 | Changed | What five checkers found (16.4)      |
| 27-12-2026 | Changed | What three more found (16.4)         |
| 27-12-2026 | Changed | What the last two found (16.4)       |
| 27-12-2026 | Changed | The file conftest.py at the top goes |
|            |         | along into a small copy (16.5);      |
|            |         | three values more (16.6)             |
| 27-12-2026 | Changed | Part B: the names of the pretend     |
|            |         | Outlook, the made-up office and the  |
|            |         | driver, under a heading at the end   |
| 28-12-2026 | Changed | What three checkers of these found   |
|            |         | (16.8): five names more, and the     |
|            |         | head names part B                    |
| 28-12-2026 | Changed | Four values more (points 134, 137    |
|            |         | and 138)                             |
| 28-12-2026 | Changed | What Codex found (step .7): what two |
|            |         | more refusals say                    |
| 02-01-2027 | Changed | Sub-phase 1.1: seven titles more,    |
|            |         | another one for the end of a Preview |
|            |         | run, the app's kinds of workers, and |
|            |         | RELEASED_SOON_SECONDS                |
"""

# =============================================================================
# TIME LIMITS, IN SECONDS
# =============================================================================
WAIT_SECONDS = 5  # a test waits this long for something, and the fence for a worker left at work; then it is red
MOMENT_SECONDS = 0.5  # a worker may need this much longer than its test; for more, the test should have waited
HOLD_SECONDS = 30  # a worker thread stands this long at a hold; then it goes on by itself (part B)
SMALL_COPY_SECONDS = 60  # a program in a small copy of the project may run this long; then it is ended
LOOK_AGAIN_SECONDS = 0.05  # so often is looked whether it, or a worker, has ended; Ctrl+C is heard between two looks
SECOND_LIMIT_SECONDS = 10  # so much later comes Python's own time limit, for a run that the fence itself cannot end

# How often the window is asked to handle what is waiting, at the end of a test. One round is enough for
# a result that is already there; the others are for what the handling of it sets off.
SETTLE_ROUNDS = 3

# So many looks in a row must find no worker at work before the fence believes it. The end of one worker may start the
# next, and one that needs less than a millisecond can come and go between two looks
LOOKS_IN_VAIN = 3

# =============================================================================
# EXIT CODES OF A RUN, AND OF THE PRACTICE WINDOW (part E)
# =============================================================================
EXIT_GREEN = 0
EXIT_FAILED = 1  # a check is red, or a test ran into the time limit of pytest.ini
EXIT_STOPPED = 2  # the person has stopped the run by a Ctrl+C, or a test by pytest.exit()
EXIT_REFUSED = 4  # the run did not start: F1, F13 or a wrong marker

# =============================================================================
# T7, THE ONE CHECK THAT OPENS AN EMAIL IN THE REAL OUTLOOK
# =============================================================================
T7_SWITCH = "AET_REAL_OUTLOOK_SMOKE"  # the environment variable that `Run T7.bat` sets
T7_SWITCHED_ON = "1"  # any other value counts as off, which is the safe side
T7_FILE_NAME = "test_office_pc_smoke.py"
T7_SKIP_REASON = (
    "T7 opens one email in the real Outlook. Start it with tests\\manual\\Run T7.bat"
)

# =============================================================================
# MARKERS (their descriptions stand in pytest.ini)
# =============================================================================
MARKER_PINS_TODAY = "pins_today"
MARKER_OFFICE_PC = "office_pc"

PIN_NAMES = ("gap", "closes_in", "note")  # what a pins_today marker may hold; the first two are a must
PIN_GAP_PATTERN = r"G\d+"  # one gap for each marker, such as G2
# What closes a fault (P22): a sub-phase such as 1.1, a change of the Brief such as Change 7, or a word
PIN_CLOSES_IN_PATTERN = r"\d+\.\d+|Change \d+|decided|not decided|accepted"

# =============================================================================
# THE FENCE
# =============================================================================
# The names in config.py that say where the app keeps its data, and where each one lies inside the
# data folder ("" is the folder itself)
DATA_NAMES = {
    "USER_DATA_DIR": "",
    "TEMPLATES_DIR": "templates",
    "SESSIONS_DIR": "sessions",
    "LOGS_DIR": "logs",
    "RECIPIENT_LISTS_DIR": "recipient_lists",
    "CHECKPOINTS_DIR": "checkpoints",
    "PREFERENCES_FILE": "preferences.json",
}
SHIPPED_DATA_FOLDER_NAME = ".app_data"  # beside config.py; tests never use this name for a folder of theirs
APP_LOGGER_NAME = "AdvancedEmailTool"

SECOND_WORKING_COPY = "C:\\Apps-dev\\advanced_email_tool"
# For a test run and for the practice window; true in the author's project folder, and in the second working copy
# itself when a run, or the app, has left a data folder there
DATA_FOLDER_REFUSAL = (
    "Not started: the data folder {folder} lies beside the code and may hold the office's real data. "
    f"Use the second working copy, {SECOND_WORKING_COPY}; there too such a folder must be gone first."
)
DATA_FOLDER_HAS_APPEARED = (
    "The app's own data folder has appeared, so something has got past the data fence: {folder}. "
    "Look what is in it and delete it: the next run would be refused beside it"
)

OUTLOOK_PROGRAM = "Outlook.Application"
WAY_ENSURE_DISPATCH = "EnsureDispatch"  # the app's first way to connect to Outlook
WAY_DISPATCH = "Dispatch"  # its second way, tried when the first one fails
OUTLOOK_MODULES = ("pythoncom", "win32com", "win32com.client")

# The app gives another message when Outlook's error holds certain words, such as "not registered" or "server
# unavailable" (core/outlook_sender.py:27-36 and :135-138). No refusal of the fence may hold one, or a check
# would see that other message; tests/test_safety_net_fence.py asks the app itself.
OUTLOOK_REFUSAL = "Outlook is shut out of this run, and the test has put no pretend one in its place"
REAL_OUTLOOK_REFUSAL = f"The real Outlook is for T7 alone, and its switch {T7_SWITCH} is off"
T7_SWITCH_REFUSAL = (
    f"Not started: the switch {T7_SWITCH} is on, and with it only tests/{T7_FILE_NAME} may run. "
    "Name that file and nothing else, or take the switch away."
)
PROGRAM_REFUSAL = "No test starts another program: {command}"
FENCE_LOADED_AGAIN = "The fence is loaded once in a run: loaded again, it would forget what it keeps away"
ON_SCREEN_REFUSAL = (
    "Not started: this program has a Qt application of its own already, drawn by `{platform}`. The tests would show "
    "their windows there and wipe the clipboard. Start them on their own: py -3.14 -B -m pytest"
)

BEFORE_THIS_TEST = "Before this test began: "  # stands in front of what no test, or an earlier one, has caused
BODY_NEVER_RAN = "Not by this test, whose body never ran: "  # in front of what is found around such a test

# The report of a test file that does so (tests/conftest.py, pytest_make_collect_report)
MADE_WHILE_LOADED = (
    "This file makes a Qt application or a window while it is loaded. The run has its application already: a test asks "
    "for the fixture `qapp`. A window belongs into a test: made here, it saves into a folder that no test looks at"
)

# What a run says when it ends in its middle, where pytest itself does not get to speak any more
RUN_ENDED_BY_SYS_EXIT = "This run was ended by sys.exit(), in the window's own code or in a worker thread"
RUN_ENDED_BY_QT = "This run was ended by Qt: {message}"
RUN_ENDED_BY_THE_TIME_LIMIT = "Timeout: this run was ended by its time limit, after {seconds:g} seconds"
RUN_ENDED_BY_A_SECOND_APPLICATION = "This run cannot go on: a second Qt application was made, as main.main() does"
RUN_ENDED_WHERE = "It happened in: {test}"

# What Python reports when it is about to start a program (its "audit events"), each with the place of the
# command among the details that come with it. All other ways go through one of these: os.popen and asyncio
# through subprocess, os.spawnl and os.execl through their kin. multiprocessing is reported as
# _winapi.CreateProcess alone; of its details only the name of the program can be used, because the command
# line arrives garbled there (tried with Python 3.14.10).
EVENTS_THAT_START_A_PROGRAM = {
    "subprocess.Popen": 1,
    "_winapi.CreateProcess": 0,
    "os.system": 0,
    "os.startfile": 0,
    "os.spawn": 2,
    "os.exec": 1,
}

# =============================================================================
# THE SMALL COPY OF THE PROJECT (tests/support/small_copy.py)
# =============================================================================
# What it holds of the project. Named one by one, so that a data folder can never come along.
SMALL_COPY_APP_PARTS = ("config.py", "main.py", "requirements.txt", "core", "data", "resources", "ui", "utils")
SMALL_COPY_TEST_PARTS = ("pytest.ini", "conftest.py", "tests/conftest.py", "tests/support", "tests/manual")
COMPILED_FOLDER_NAME = "__pycache__"

# The second lock on Outlook (plan of 0.1, P35): two files that Python finds before the PC's own pywin32. They lie
# at the top of the copy, and once more in a folder that every program of the copy has on its import path: for a
# program started by its path, such as tests/manual/practice_window.py, the top of the copy is not there
BLOCKED_MODULE_FILES = ("pythoncom.py", "win32com/__init__.py")
BLOCKED_MODULE_MESSAGE = "Outlook is blocked in this copy of the project"
BLOCKED_MODULE_TEXT = f'raise ImportError("{BLOCKED_MODULE_MESSAGE}")\n'

# Settings of the PC that no program in a copy may see, beside all that begin with PYTEST_: another temporary
# folder; no look into the program's own folder; colours in what is printed, which the checks compare
KEPT_FROM_A_SMALL_COPY = (T7_SWITCH, "TMPDIR", "PYTHONSAFEPATH", "PY_COLORS", "FORCE_COLOR")

# The one file of a made-up data folder beside the code
MADE_UP_DATA_FILE = f"{SHIPPED_DATA_FOLDER_NAME}/preferences.json"
MADE_UP_DATA_TEXT = '{"theme": "dark"}'

# =============================================================================
# THE TITLES OF THE APP'S BOXES AND FILE WINDOWS
# =============================================================================
# --- Start of the program (main.py) ---
TITLE_MISSING_DEPENDENCIES = "Missing Dependencies"
TITLE_STARTUP_ERROR = "Startup Error"

# --- Main window: the menus File, Profile and Help, the restore and the close ---
TITLE_RESTORE_PREVIOUS_SESSION_QUESTION = "Restore Previous Session?"
TITLE_NEW_SESSION_QUESTION = "New Session?"
TITLE_WARNING = "Warning"
TITLE_SENDING_IN_PROGRESS = "Sending in Progress"
TITLE_ABOUT_ADVANCED_EMAIL_TOOL = "About Advanced Email Tool"
TITLE_ABOUT_PROFILES = "About Profiles"
TITLE_SAVE_PROFILE = "Save Profile"  # file window
TITLE_PROFILE_SAVED = "Profile Saved"
TITLE_SAVE_ERROR = "Save Error"
TITLE_LOAD_PROFILE = "Load Profile"  # file window
TITLE_LOAD_PROFILE_QUESTION = "Load Profile?"
TITLE_PROFILE_LOADED = "Profile Loaded"
TITLE_INVALID_PROFILE = "Invalid Profile"
TITLE_LOAD_ERROR = "Load Error"
TITLE_EXCEL_FILE_NOT_FOUND = "Excel File Not Found"
TITLE_SOME_ATTACHMENTS_MISSING = "Some Attachments Missing"
TITLE_ATTACHMENT_FOLDER_NOT_FOUND = "Attachment Folder Not Found"

# --- Used on several tabs ---
TITLE_ERROR = "Error"
TITLE_OVERWRITE_QUESTION = "Overwrite?"

# --- Excel tab ---
TITLE_SELECT_EXCEL_FILE = "Select Excel File"  # file window
TITLE_ERROR_LOADING_FILE = "Error Loading File"
TITLE_VALIDATION_ERROR = "Validation Error"
TITLE_VALIDATION_COMPLETE = "Validation Complete"
TITLE_EMAIL_VALIDATION_ISSUES = "Email Validation Issues"
TITLE_SAVE_EXCEL_TEMPLATE = "Save Excel Template"  # file window
TITLE_TEMPLATE_EXPORTED = "Template Exported"
TITLE_EXPORT_ERROR = "Export Error"

# --- Compose tab and its letter box ---
TITLE_SAVE_TEMPLATE = "Save Template"  # input box
TITLE_DELETE_TEMPLATE_QUESTION = "Delete Template?"
TITLE_IMPORT_FILE = "Import File"  # file window
TITLE_IMPORT_CONTENT = "Import Content"
TITLE_IMPORT_ERROR = "Import Error"
TITLE_UNSUPPORTED = "Unsupported"
TITLE_LIMITED_SUPPORT = "Limited Support"
TITLE_TEXT_COLOR = "Text Color"  # colour chooser
TITLE_HIGHLIGHT_COLOR = "Highlight Color"  # colour chooser
TITLE_NO_TABLE_FOUND = "No Table Found"
TITLE_SELECT_IMAGE = "Select Image"  # file window
TITLE_NO_IMAGE = "No Image"
TITLE_IMAGE_ERROR = "Image Error"

# --- Attachments tab ---
TITLE_SELECT_FILES_TO_ADD = "Select Files to Add"  # file window
TITLE_SELECT_ATTACHMENTS_FOLDER = "Select Attachments Folder"  # folder window
TITLE_SCAN_ERROR = "Scan Error"
TITLE_ALL_MATCHED = "All Matched"
TITLE_UNMATCHED_IDENTIFIERS = "Unmatched Identifiers"
TITLE_SAVE_MATCH_REPORT = "Save Match Report"  # file window
TITLE_REPORT_GENERATED = "Report Generated"
TITLE_REPORT_NOT_SAVED = "Report Not Saved"

# --- Recipients tab ---
TITLE_SAVE_RECIPIENT_LIST = "Save Recipient List"  # input box
TITLE_DELETE_LIST_QUESTION = "Delete List?"
TITLE_PARTIAL_LOAD = "Partial Load"

# --- Send tab: before and during a run ---
TITLE_NEW_OUTLOOK_DETECTED = "New Outlook Detected"
TITLE_RECIPIENTS_WITHOUT_ATTACHMENTS = "Recipients Without Attachments"
TITLE_SEND_TEST_EMAIL = "Send Test Email"
TITLE_TEST_SENT = "Test Sent"
TITLE_TEST_FAILED = "Test Failed"
TITLE_CONFIRM_SEND = "Confirm Send"
TITLE_CONFIRM_DISPLAY = "Confirm Display"
TITLE_RESUME_FAILED = "Resume Failed"
TITLE_NOTHING_TO_RETRY = "Nothing to Retry"

# --- Send tab: the boxes at the end of a run ---
TITLE_COMPLETE = "Complete"
TITLE_COMPLETE_WITH_ERRORS = "Complete with Errors"
TITLE_SENDING_STOPPED = "Sending Stopped"
TITLE_SEND_ERROR = "Send Error"

# =============================================================================
# ADDED BY LATER PARTS (each part under a heading of its own)
# =============================================================================
# --- Part B: the pretend Outlook, the made-up office and the driver of the window ---
DRIVER_LOOK_AGAIN_SECONDS = 0.005  # so often a wait of the driver asks again; between two looks the window works
# The workers of a window that has ended get so long to come to their end. Not WAIT_SECONDS: a check that shortens that
# one, to see a wait in vain, must not be red because a worker of its own window needs a moment longer
WINDOW_ENDS_SECONDS = 5
READINGS_IN_A_ROW = 10  # when the end of each reading starts the next one, the driver gives up after so many

# What the fence says about a hold that nobody has released (tests/conftest.py)
HOLD_RAN_OUT = "Nobody has released this hold in time, so the worker went on by itself: {hold}"

# The calls the app makes to Outlook today; the pretend one takes no other (core/outlook_sender.py:304-364, :392)
OUTLOOK_NAMESPACE = "MAPI"
KIND_OF_AN_EMAIL = 0  # the one number for CreateItem()
CALL_THAT_SETS_THE_MAILBOX = (64209, 0, 8, 0)  # the numbers in front of the mailbox in Invoke()
TAG_OF_A_PICTURE = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"  # the content id of an attached file
MADE_UP_ACCOUNT_TYPE = 1  # a number the app only keeps

# What the pretend Outlook says. None of these holds a word by which the app chooses another message (F4, above).
# The two in the words of the real one: what it answers a worker thread that has not called CoInitialize(), and what
# becomes of an email that has been sent
COM_NOT_INITIALISED = "CoInitialize has not been called."
EMAIL_HAS_GONE = "The item has been moved or deleted."
REFUSED_EMAIL = "made-up refusal"
REFUSED_CONNECTION = "made-up connection refusal"
REFUSED_MAILBOX = "made-up mailbox refusal"
REFUSED_FILE = "made-up refusal of a file"
NO_SUCH_MAILBOX = "The pretend Outlook has no mailbox in this place"
WRONG_CALL = "The pretend Outlook knows no such call: {call}"
WRONG_THREAD = "The pretend Outlook was asked in another thread than the one that connected"
CUT_OFF = "The window that asks the pretend Outlook has ended"
DROPPED = "The test has ended while this email was in hand"

# The mailboxes of the pretend Outlook, each as name and address
OFFICE_MAILBOX = ("Office", "office@example.com")  # the only one, unless a check says otherwise
SECOND_MAILBOX = ("Second", "second@example.com")  # behind it, where a check needs two

# The made-up office (plan of 0.1, Section 9): the names of its files and folders, all in one folder of the test
FLOW_LIST = "clients_flow.xlsx"
OTHER_LIST = "clients_other.xlsx"
GOLDEN_LIST = "clients_golden.xlsx"
FLOW_FOLDER = "flow_files"
OTHER_FOLDER = "other_files"
GOLDEN_FOLDER = "golden_files"
NOTICE_FILE = "Office_Notice.pdf"
OTHER_NOTICE = "Audit_Checklist.pdf"
GOLDEN_NOTICE = "Golden_Notice.pdf"
OTHER_PROFILE = "audit.json"
REWRITTEN = "_rewritten"  # behind the name of a workbook whose first sheet was changed by hand
FIRST_SHEET_IN_A_WORKBOOK = "xl/worksheets/sheet1.xml"

# The column choices of the Excel tab, by the app's own keys: what holds when a check says nothing else
USUAL_COLUMNS = {
    "to": "Email",
    "cc": None,
    "bcc": None,
    "identifier": "Client Code",
    "identifier2": None,
    "identifier_logic": "OR",
}
NO_COLUMN = "-- None --"  # the first entry of the column boxes, but not of that of To

# The entries of the window's menus that the driver chooses, without the sign & and the picture in front
MENU_NEW_SESSION = "New Session"
MENU_SAVE_SESSION = "Save Session"
MENU_LOAD_PROFILE = "Load Profile..."
MENU_SAVE_PROFILE = "Save Profile..."

# The save of the progress file that a test lets fail, and what the app writes into its log about any such failure
REFUSED_SAVE = "made-up refusal of the progress file"
LOG_OF_A_FAILED_SAVE = "Error saving checkpoint: "

# The line beside the mailbox while the window connects: by it the driver knows that the window has not heard the end
ONLINE_LINE_WHILE_CONNECTING = "⏳ Connecting to Outlook…"

# What the driver says at the end of a test
NOBODY_WAITED = "Nobody has waited for the end of {what}, so what would still have come of it is chance: {name}"
SENDS_FOR_NOTHING = "The app still says that it is sending, although the test has waited for the end of every run"

# The box at the end of a Preview run in which every email was opened. Up to version 1.8.0 it bore the title of a real
# run's, TITLE_COMPLETE. A check waits for it by wait_run_end(TITLE_COMPLETE_IN_PREVIEW_MODE). Its two sisters, for a
# run with failures and for one that has stopped itself, stand below under sub-phase 1.1
TITLE_COMPLETE_IN_PREVIEW_MODE = "Preview Finished"

# --- Part E, tests/test_safety_net_tools.py: T7 and the practice window ---
T7_ADDRESS = "nobody@example.com"  # no mail can reach it, also when somebody clicks Send in Outlook's own window (P29)
T7_SUBJECT = "TEST - please close without sending"
T7_ATTACHED_FILE = "T7 made-up file.txt"
T7_NEVER_SENDS = "T7 never sends an email, it only opens one"  # as OUTLOOK_REFUSAL: without a word the app looks for

PRACTICE_FOLDER_NAME = "Advanced Email Tool practice"  # in Python's temporary folder; it stays between two starts
PRACTICE_DATA_FOLDER = "data"
PRACTICE_OFFICE_FOLDER = "office"
PRACTICE_KEPT_FILE = "for_the_next_start.json"  # what the switches window keeps, beside the two folders
PRACTICE_CHECK = "--check"  # builds both windows without showing them, prints one line and ends
PRACTICE_LOOK_AGAIN_MILLISECONDS = 200  # so often the switches window looks what the pretend Outlook has taken
PRACTICE_TITLE = "PRACTICE - nothing is sent - Advanced Email Tool v"  # the app's version stands behind it
TITLE_PRACTICE_SWITCHES = "Practice switches"  # the small second window
TITLE_PRACTICE_WINDOW = "Practice window"  # the box that says why it does not start

# --- Sub-phase 1.1, safe buttons: the titles of its plan, Section 7, and one time limit more ---
TITLE_CONFIRM_RESUME = "Confirm Resume"  # the driver announces these two, in click_resume() and click_retry()
TITLE_CONFIRM_RETRY = "Confirm Retry"
TITLE_PLEASE_WAIT = "Please Wait"  # a send button was clicked while the list, or the client folder, is being read
TITLE_NOT_STARTED = "Not Started"  # the session could not be saved at the start of a run
TITLE_FAILED_EMAILS_LEFT = "Failed Emails Left"  # message 14; announced by the steps that open another list
TITLE_PREVIEW_FINISHED_WITH_ERRORS = "Preview Finished with Errors"
TITLE_PREVIEW_STOPPED = "Preview Stopped"

# The app's five kinds of workers, by the words of AppHarness.hold_after_result(): the module and the class of each
WORKERS_OF_THE_APP = {
    "run": ("ui.tab_send", "SendWorker"),
    "test email": ("ui.tab_send", "TestSendWorker"),
    "connection": ("ui.tab_send", "OutlookInitWorker"),
    "workbook": ("ui.tab_excel", "ExcelLoadWorker"),
    "folder": ("ui.tab_attachments", "ScanWorker"),
}

# After Hold.release_soon() a worker still stands this long at the hold once it has got there. Long enough to see that
# the app goes on without it; an app that waits for it, as it should, is never red because of this number
RELEASED_SOON_SECONDS = 0.3
