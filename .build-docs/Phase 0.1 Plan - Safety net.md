# Phase 0.1 Plan — The safety net

> **What this file is.** The plan of sub-phase 0.1 of the Build Plan (`BUILD_PLAN.md`, Section 3):
> what is written, by whom, in which order, and how we know it is right. The test writer writes the
> tests from this file and from the Brief, so it is long and exact on purpose (Build Loop rule 4).
>
> **Status: DRAFT (21-11-2026) — being written; not yet checked by Codex; not yet "approved for
> tests".**
>
> **For the author, in five lines.** Nothing in the app changes in 0.1. We add automatic checks that
> write down how version 1.8.0 behaves today, faults included, on made-up clients. We add a fence so
> that running the checks can never touch the office's real data or the real Outlook. We add a
> practice window in which you can click through every story with nothing sent. Sections 1 to 3 and
> 13 to 15 are written for you; Sections 4 to 12 are the working detail for the test writer.

---

## 1. Proof of reading

Read to the last line by the coder before writing this plan (21-11-2026):

| Document | What was taken from it |
|---|---|
| `CLAUDE.md` | The Build Loop (roles, rules 1 to 9, the nine steps), Standards 1 to 14, *This is an existing app* |
| `REBUILD_BRIEF_advanced_email_tool.md` | Rules R1 to R42 as kept, Changes 1 to 12, contracts C1 to C33, Section 6 (edge cases, known gaps), Section 10 (Q1 to Q25, BH1 to BH29) |
| `DECISIONS_LOG.md` | Session 0: the approved safety-net tests T1 to T7 (lines 304-345), the office-PC checks; Session 1: Decided 37 to 43, Assumptions Q to Z, the consistency check; Session 2: Decided 44 to 47, P1, P2 |
| `RESUME_CONTEXT.md` | Where we are, the exact next action, lessons 1 to 17 (above all 10, 13, 14, 15, 17) |
| `BUILD_PLAN.md` | The block of 0.1 with its "For its plan" note and its step table; Sections 4, 6, 8 and 9 |
| `BUG_HUNT_advanced_email_tool.md` | Section 4: the weak-test notes T1, T2 and T3 |
| `.build-docs/context/` | Holds only `.gitkeep`: there are no reference notes yet |

Read-only fact-gatherers (seven Claude Fable 5.2 sub-agents, 21-11-2026) then read the code and the
82 existing tests in the second working copy. Their sheets are part of this plan and are cited
below by short name:

| Short name | File | Re-checked by a second reader? |
|---|---|---|
| **[Send]** | `Phase 0.1 facts - Send tab.md` | yes |
| **[19]** | `Phase 0.1 facts - The 19 defects today.md` | yes |
| **[Data]** | `Phase 0.1 facts - Saved data and paths.md` | yes |
| **[Outlook]** | `Phase 0.1 facts - Outlook and emails.md` | no |
| **[Tests]** | `Phase 0.1 facts - Existing tests.md` | no |
| **[Tabs]** | `Phase 0.1 facts - Other tabs and T1 to T7.md` | no |
| **[Window]** | `Phase 0.1 facts - Driving the window.md` | no |

Three rules for using the sheets:

1. Where a sheet has a section "Re-check by a second reader", that section wins over the sheet.
2. Where a sheet and the code differ, the code is right, and the test writer notes the difference
   in `Phase 0.1 test disputes.md` (it is a fault in the sheet, not a dispute with the coder).
3. The coder read these parts first-hand: [Data] 1 to 3, 7, 8, its traps and its re-check;
   [Tests] 1, 2, 4, 5.2 (tests 5 to 8), 5.3, 6, 7, 8 and its traps; [Window] 4 to 7 and its traps;
   [Outlook] 3, 6 and its traps; [19] 1.6, 1.7, 3, its traps and the "Wrong" list of its re-check;
   [Send] the "Wrong" list of its re-check; [Tabs] 1.2 and 6. The rest was read by the drafters of
   Section 10, each of whom read its sheets in full.

Checked on this PC on 21-11-2026 (outside the project folder): Python 3.14.10 (`py -3.14`),
pytest 9.1.1, PyQt5 5.15.11, openpyxl 3.1.5, pywin32 312, and the add-on pytest-qt 4.5.0 (see P7).

---

## 2. What 0.1 is, in plain words

- **What you get.** A set of automatic checks ("tests": small programs that click through the app
  and compare what happens with what is written down). They describe version 1.8.0 exactly as it
  is, on a made-up office: who gets which email with which files, what each button on the Send tab
  does, and each of the 19 faults of the first repair as it behaves today. When a later sub-phase
  repairs a fault, the check for that fault is replaced by name, on purpose, and every other check
  must still pass.
- **The fence.** Today, running the tests creates a data folder beside the code, writes into the
  same log the office uses and reads the real saved lists (weak-test note T1). After 0.1 every test
  run uses a temporary data folder, the real Outlook cannot be reached, and a message box that
  nobody answered fails its test instead of freezing the run. This is proved by a check of its own.
- **The practice window.** The real window, joined to a pretend Outlook and a temporary data folder,
  for your sittings.
- **What 0.1 is NOT.**
  - No file of the app is changed: nothing under `core/`, `data/`, `ui/`, `utils/`, and not
    `config.py` or `main.py`. A check that turns out red (failing) on today's app is never "fixed"
    by changing the app here.
  - No fault is repaired, not even a newly found one: a new fault gets a new G number and comes to
    you.
  - Nothing is released to the office, and the version stays 1.8.0.
  - No new screen of the app. The practice window is a test tool, never released.

---

## 3. Prerequisites, your answers, and what is still open

**Answered by you on 21-11-2026 (Decisions Log, Session 2):**

| No. | Question | Your answer |
|---|---|---|
| Decided 44 | Where is the work done? | In a second working copy at `C:\Apps-dev\advanced_email_tool`, outside OneDrive, with no data folder |
| Decided 45 | Who runs T7 on this PC? | You, at the close of 0.1. Nobody and nothing else |
| Decided 46 | T7 and the tests on one office PC? | Yes, once, before the first release (after 1.1) |
| Decided 47 | The practice window? | Yes |

**No business question is open for 0.1.** Nothing in this plan changes what the app does with
client work.

**Things only a run can settle** ("spikes": small trials made by the test writer at the start of
the part that needs them; each result is written at the end of this plan):

| Spike | Question | Why it matters | Part |
|---|---|---|---|
| SP1 | Does `-p no:pytest-qt` in `pytest.ini` really switch the add-on off (the `plugins:` line of a run no longer names it)? | P7 | A |
| SP2 | With the add-on off and the fence's own hook in place, does an error raised inside a button's code fail that one test, and not end the whole run? | P6, P7 | A |
| SP3 | Is the plain text of an email's body the same on every run on this PC when the window is built off-screen? | P12, the golden emails | C |
| SP4 | In which order does Windows list `101_…` and `1010_…` in the client folder? | The order of attachments in the golden emails ([Outlook] trap 12) | C |
| SP5 | Does a whole number such as 101 written by openpyxl read back as `101` (not `101.0`)? | [Outlook] trap 16 | B |

---

## 4. What 0.1 relies on

- **The approved safety-net tests T1 to T7** (Decisions Log, Session 0, lines 304-345; quoted word
  for word in [Tabs] 1.1). 0.1 writes all seven.
- **The Build Plan's block of 0.1**, which adds: the fence; one marked check for today's behaviour
  of each of the 19 defects; the two timing tests made steady; "Cancel during the pause" and "a
  save cut off half-way" made able to fail; the practice window.
- **Contracts C1 to C14 of the Brief**, as the app keeps them today (with the notes the Brief
  already carries on C3, C4, C7 and C12). 0.1 gives each one a check, or names the existing test
  that is its check (Section 10, T1).
- **The contracts decided but not built (C4 extended, C15 to C33)** are NOT tested in 0.1. For
  each of the 19 defects, 0.1 writes down today's behaviour; the sub-phase that builds the contract
  replaces that check.
- **Rules R1 to R42 of the Brief** as they stand today, ⚠ gaps included.
- **Weak-test notes T1, T2, T3** of the bug hunt.

---

## 5. Technical choices (P-flags)

Choices the coder made without asking. They stand unless you object. P1 and P2 are in the Decisions
Log (Session 2); the numbers go on from there.

| No. | Choice | Why |
|---|---|---|
| **P3** | The fence is one small module, `tests/support/fence.py`, used by `tests/conftest.py` (the file pytest reads before any test) and by the practice window | One fence, proved once, used in both places. The practice window runs outside pytest, so a fence that lived only in `conftest.py` would not protect it ([Data] trap 6) |
| **P4** | A test run refuses to start in a folder that holds the app's data folder (`.app_data` beside the code), and says where to run instead | Belt and braces. The second working copy and Codex's clean copies have none; the project folder inside OneDrive has the real one. With the fence in place a run there would be harmless, but nobody should have to rely on that |
| **P5** | Outlook is shut out for the whole run by stand-in modules: the names `pythoncom`, `win32com` and `win32com.client` are taken, before any app code is loaded, by harmless look-alikes. A look-alike hands out a pretend Outlook only when the test has installed one; otherwise it notes the attempt and refuses. A noted attempt fails the test afterwards | The app loads those three names only inside functions ([Data] 1.4, [Outlook] 1.1), so this is early enough and nothing of the app is patched. A refusal alone would be swallowed by the app as an ordinary failed email ([Data] trap 8), so every attempt is recorded |
| **P6** | Message boxes and file choosers: a guard sits on Qt's own entry points. It records every box (kind, title, text) and gives the answer the test supplied. A box nobody answered gets a safe answer (No, Cancel, nothing chosen) and fails the test afterwards. It never raises an error from inside the window's own code | Off-screen, an unanswered box blocks for ever ([Tests] 6). An error raised inside a button's code can end the whole run instead of failing one test ([Window] trap 2) |
| **P7** | The add-on pytest-qt is switched off for every run, through `pytest.ini`. The fence itself does the two things the add-on did for these tests: it lets the window handle what is still waiting before a test ends, while the test's stand-ins are still in place; and it catches an error raised inside the window's code and fails that test | The add-on is on this PC but not on the office PCs, and the tests behaved differently with and without it (weak-test note T3). Switched off everywhere, a run means the same on every PC |
| **P8** | No test waits in real time for the pause between emails. The pause is replaced at its one narrow place, the function `OutlookSender._interruptible_sleep`, and a run can be held at a chosen email. `time.sleep` is never replaced | The Send tab's delay cannot go below 1 second, so eight emails would take 7 seconds or more ([19] 1.6). Replacing `time.sleep` would also change the tests' own waiting ([Window] trap 11) |
| **P9** | A test that runs longer than 300 seconds ends the whole run with a list of what every thread was doing (Python's own `faulthandler`; no extra package) | A stuck test must never look like a pass ([Tests] 6: nothing sets a time limit today) |
| **P10** | A test run writes nothing into the folder it runs in: pytest's cache is switched off in `pytest.ini`, and the documented command uses `-B` (no compiled files). The proof of "nothing written" leaves `__pycache__` folders out | [Tests] trap 7 |
| **P11** | `pytest.ini` and `requirements-dev.txt` are added by the coder **before** step .2, not at step .3 as the Build Plan's table said. Their content is fixed word for word in Section 6.2 | Every check is then written and proved under the settings it will always run with (a point from the check of the Build Plan). The Build Plan's table is corrected |
| **P12** | The golden emails compare the body as plain text (what a reader sees), not as HTML | The body from the window is Qt's own HTML page, whose exact text depends on fonts and on the Qt version ([Outlook] trap 11, [Window] 7). The approved T2 says "body text" |
| **P13** | A check that writes down a known fault carries the marker `pins_today(gap, closes_in)` and begins its description with the approved words "pins today's behaviour — G#; change only through the Brief" | So that 1.1 to 1.3 can each list, by name, the checks they replace (`py -3.14 -B -m pytest -m pins_today --collect-only`) |
| **P14** | Test code follows the coding standards as far as they fit: every new file has the file header (Standard 3); helpers in `tests/support/` have the full function description (Standard 4), type hints and constants in `tests/support/constants.py`; a test function has a short description (what it writes down, and which rule, contract or gap). The 82 existing tests are not reformatted | Standards 1 to 9 were written for app code; a test's name and its three or four lines are its documentation |
| **P15** | Step .2 is split into five parts, A to E, with a commit and a stop after each (Build Loop rule 8). Section 13 has the list | The Build Plan calls 0.1 large |
| **P16** | The 19 marked checks live in a file of their own, `tests/test_safety_net_record_of_a_run.py`. T6 (`tests/test_safety_net_send_flow.py`) keeps the two pins that are not among the 19 (G6, G7) and the Send tab's sound behaviour | The approved T6 named six gaps; four of them (G1, G2, G3, G5) are among the 19. One file per later sub-phase's work list is easier to follow |
| **P17** | Four weak existing tests are corrected in place by the test writer, each with the smallest change that keeps its purpose: the reconnect test and the test-email test (note T3), "Cancel during the pause" and "a save cut off half-way" (note T2). The other six weak tests are carried forward (Build Plan, Section 8) and listed in Section 10 | The Build Plan's block of 0.1 |
| **P18** | T7 is switched on by one environment variable, `AET_REAL_OUTLOOK_SMOKE=1`, set only by the small file you double-click (`tests/manual/Run T7.bat`). With it set, only T7 is collected and the Outlook stand-ins are not installed; the data fence stays on. Without it, T7 is skipped and says why | [Data] trap 7: the switch must lift only the Outlook block, never the data fence |
| **P19** | Evidence files: `Phase 0.1 shown able to fail.md` (each check and the one small break that turns it red), `Phase 0.1 golden re-count.md` with `Phase 0.1 golden re-count script.py` (the independent second working-out), `Phase 0.1 fence proof.md` (the runs of the exit gate) | CLAUDE.md, *Files the loop produces* |
| **P20** | Two corrections that would be red on today's app are not made: the "empty session" test and the step-tick test (both because of G115: an empty body is never seen as empty). They stay as they are and are listed as carried forward | A check in 0.1 must pass on today's app ([Tests] 5.2, tests 5 and 6) |

---

## 6. Files, who writes each, and the locked order

### 6.1 Who may write what

- **The coder** writes only `pytest.ini`, `requirements-dev.txt` and the documents in `.build-docs/`.
- **The test writer** (always a separate sub-agent that starts with a clean slate; Fable 5.2)
  writes everything under `tests/`: the fence, the helpers, the tests, the practice window, and the
  four corrections of P17.
- **Codex** adds its break-it tests as new files only (step .5).
- No file of the app is changed by anyone.

### 6.2 The two files of the coder (word for word)

`pytest.ini`, at the top of the project:

~~~ini
[pytest]
pythonpath = .
testpaths = tests
addopts = --strict-markers -p no:cacheprovider -p no:pytest-qt
markers =
    pins_today(gap, closes_in): writes down a known fault exactly as version 1.8.0 behaves today; change only through the Brief
    office_pc: touches the real Outlook; runs only when the author switches it on (T7)
~~~

`requirements-dev.txt`, at the top of the project:

~~~text
# The test tool for Advanced Email Tool. Needed only where the tests are run:
# the development PC, and the one office PC used for office-PC check 1 and T7.
# The app itself never needs it.
# Install with:  py -3.14 -m pip install -r requirements-dev.txt
-r requirements.txt
pytest==9.1.1
~~~

The documented command for every run, from the top of the second working copy:
`py -3.14 -B -m pytest`

### 6.3 The locked order (`file ← test file`)

Each part ends with: every check of that part green on today's app, the 82 existing tests still
green, a commit, and a stop for your "next". A later part may use what an earlier part wrote, never
the other way round.

| Part | Files written (in this order) | Their checks |
|---|---|---|
| **A. The fence** | `tests/support/__init__.py`, `tests/support/constants.py`, `tests/support/fence.py`, `tests/support/dialog_guard.py`, `tests/conftest.py` (changed) | `tests/test_safety_net_fence.py`; the reconnect test and the test-email test corrected (P17) |
| **B. The pretend Outlook, the made-up office, the driver, and the send flow** | `tests/support/fake_outlook.py`, `tests/support/dummy_office.py`, `tests/support/app_harness.py` | `tests/test_safety_net_support.py`, `tests/test_safety_net_send_flow.py` (T6), `tests/test_safety_net_record_of_a_run.py` (the 19); "Cancel during the pause" corrected (P17) |
| **C. The emails themselves** | `tests/golden/emails_v1_8_0.json` | `tests/test_safety_net_golden_emails.py` (T2), `tests/test_safety_net_contracts.py` (T1); "a save cut off half-way" corrected (P17) |
| **D. Excel, matching, saved state** | — | `tests/test_safety_net_excel_reading.py` (T3), `tests/test_safety_net_matching.py` (T4), `tests/test_safety_net_state.py` (T5) |
| **E. Your two tools** | `tests/manual/practice_window.py`, `tests/manual/Practice Window.bat`, `tests/manual/Run T7.bat` | `tests/test_office_pc_smoke.py` (T7); a check that the practice window starts fenced |

Names to avoid under `tests/`: git ignores any folder named `sessions`, `checkpoints`, `logs`,
`recipient_lists`, `lib`, `build` or `dist`, and any file ending `.log`, `.tmp` or `.bak`, wherever
it is ([Data] re-check, E). A made-up data file with such a name would silently never be committed.

---

## 7. The fence

"The fence" is everything that keeps a test run away from real data, the real Outlook and a frozen
screen. Each requirement below has a check in `tests/test_safety_net_fence.py` (Section 10, A).
The recipe, with the names that must be set and the order, is in [Data] 8.1 and 8.2, as corrected by
its re-check ("Wrong" 1 and 2; "Missing" A). The requirements:

| No. | Requirement | Notes for the test writer |
|---|---|---|
| **F1** | **Refuse to start beside a real data folder** (P4). If the folder that `config` names as the data folder at load time exists, the run ends at once with a plain message that names the second working copy | The check uses a made-up copy of `config`'s folder layout in a temporary place; it never looks at a real folder |
| **F2** | **All seven data names point at a temporary folder before any app object can be built**: `config.USER_DATA_DIR`, `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR`, `PREFERENCES_FILE`, as `pathlib.Path`. Set by plain assignment when `tests/conftest.py` is loaded, so that undoing a later patch can never bring the real path back | [Data] 1.1 to 1.3, 8.2 steps 4 to 6, trap 4 |
| **F3** | **Each test has a data folder of its own**, empty at its start, and the app's log starts afresh in it. The folder is NOT inside the test's own `tmp_path` | Existing tests look at the top of their `tmp_path` ([Data] re-check, A). Order of the reset: [Data] 3.4. The log's file must be closed before the folder is removed |
| **F4** | **The real Outlook cannot be reached** (P5). `pythoncom.CoInitialize()` is allowed and does nothing (the app calls it even when nothing else is reached: [Data] re-check, "Wrong" 2). `EnsureDispatch` and `Dispatch` hand out the test's pretend Outlook, or note a breach and refuse. The refusal's words must not contain `not registered`, `cannot start`, `rpc server`, `server unavailable`, `operation aborted`, `invalid class string`, `unknown recipient` or `address is not valid` | Those words change which message the app shows ([Data] re-check, E). The `win32com` look-alike must itself carry `client` ([Data] re-check, trap 10) |
| **F5** | **`detect_new_outlook` never runs for real** (it starts the program `tasklist` and reads the Windows registry). A recording stand-in that answers "no" takes its place under both of its names, `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook`, for the whole run | [Data] 1.4; [Tests] trap 5. Existing tests that patch both names keep working |
| **F6** | **No other program is started**: a call to start `explorer` or `tasklist` is noted and refused; any other use of `subprocess` passes through untouched | [Data] 7; [Data] re-check, trap 12 |
| **F7** | **A box nobody answered fails its test and never blocks** (P6). Entry points covered: `QMessageBox.information`, `.warning`, `.critical`, `.question`, `.about`; `QFileDialog.getOpenFileName`, `.getOpenFileNames`, `.getExistingDirectory`, `.getSaveFileName`; `QColorDialog.getColor`; `QDialog.exec_`; `QMenu.exec_`. The guard sits underneath the stand-ins the existing tests install, so theirs still win | [Tests] 7.2, traps 9 to 13; [Window] 2 (the complete list of call sites). Return shapes: [Tests] trap 13. Never replace the `QMessageBox` class itself ([Tests] trap 12) |
| **F8** | **An error raised inside the window's own code fails that test, and the run goes on** (P7): during each test the fence holds Python's "uncaught error" hooks (`sys.excepthook`, `threading.excepthook`), records what arrives and fails the test afterwards | [Window] trap 2; spike SP2 |
| **F9** | **Before a test ends, the window handles what is still waiting**, while the test's own stand-ins and the guard are still in place; only then are the records of F4 to F8 checked | [Tests] 5.3 (b) and 7.3: this is what makes the late "Test Sent" box meet a stand-in |
| **F10** | **Temporary files of the app land in the test's own folder** (`tempfile.tempdir`), and the theme manager kept by the app is reset for each test | [Data] 7 (the inline-picture file), 8.1 C |
| **F11** | **A test that runs longer than 300 seconds ends the run** with a list of what every thread was doing (P9) | — |
| **F12** | **A run writes nothing into the folder it runs in** (P10) | — |
| **F13** | **T7's switch lifts only the Outlook block** (P18): with `AET_REAL_OUTLOOK_SMOKE=1` only `tests/test_office_pc_smoke.py` is collected, F4 is not installed, and F1 to F3 and F5 to F12 stay | — |
| **F14** | **The 82 existing tests still pass, unchanged** except the four of P17 | [Tests] 7: by reading, none has to break, on the conditions of its 7.2 |

**The proof** (the "decoy" check, [Data] 8.4 as corrected by its re-check "Wrong" 1 and "Missing"
C): a made-up data folder with known contents stands in for "the real folder"; the fence is applied;
every way the app writes or reads its data is exercised through the real classes and the real
window; afterwards the decoy is the same, byte for byte and file for file, and nothing from it has
appeared in the window. The same check is then repeated with a deliberately incomplete fence (only
the first of the seven names moved) and must show the decoy changed: a proof that cannot fail proves
nothing.

---

## 8. The helpers under `tests/support/`: their public names

These names are locked, because later parts (written by other clean-slate test writers), Codex's
break-it tests, the tests of sub-phases 1.1 to 1.3 and the practice window all use them. The test
writer may add optional parameters and private helpers. A name here may be changed or removed only
by a ruling written at the end of this plan.

### 8.1 `tests/support/constants.py`

Every fixed value the helpers and tests share: the time limits (5 seconds for a wait, 300 seconds
for F11), the name of T7's switch, the marker names, the names of the made-up files. No test file
holds a bare number or a repeated text that belongs here (Standard 6).

### 8.2 `tests/support/fence.py`

| Name | What it does |
|---|---|
| `refuse_if_real_data_folder_exists() -> None` | F1 |
| `point_data_folder_at(folder: Path) -> None` | Sets the seven `config` names (F2). Creates nothing |
| `reset_app_logger() -> None` | Removes and closes the handlers of the app's logger, then clears its kept copy, in that order ([Data] 3.4) |
| `install_outlook_stand_ins() -> OutlookGate` | F4. Safe to call twice |
| `OutlookGate.use(pretend) -> None`, `OutlookGate.clear() -> None` | Which pretend Outlook is handed out now, or none |
| `OutlookGate.breaches -> list[str]` | Every attempt to reach Outlook with no pretend installed |
| `OutlookBlockedError` | What a refusal raises; a plain `Exception`, so the app's own `except Exception` catches it |
| `install_detect_new_outlook_stand_in() -> list[str]` | F5; returns the list its calls are noted in |
| `fingerprint(folder: Path) -> dict[str, tuple[int, str]]` | For the decoy proof: for every file, its size and a SHA-256 of its bytes, keyed by its path inside the folder |
| `apply_practice_fence(folder: Path) -> OutlookGate` | What the practice window calls first: F2, the logger, F4 and F5 in one call (P3) |

### 8.3 `tests/support/dialog_guard.py`

| Name | What it does |
|---|---|
| `DialogGuard.answer(title: str, reply, times: int = 1) -> None` | The next box with this exact title gets this reply (`"yes"`, `"no"`, `"ok"`, or for an input box the text) |
| `DialogGuard.answer_file(title: str, paths: list[Path]) -> None` | The next file chooser with this title returns these paths |
| `DialogGuard.shown -> list[ShownDialog]` | Every box so far, in order: `kind`, `title`, `text`, `reply`, `was_answered` |
| `DialogGuard.titles() -> list[str]` | The titles alone, in order |
| `DialogGuard.unanswered() -> list[ShownDialog]` | What F7 fails a test for |

### 8.4 `tests/support/fake_outlook.py` — the pretend Outlook

It offers everything the app's own send code touches, so that code runs unchanged ([Outlook] 3.2),
and records what [Outlook] 3.3 lists.

| Name | What it does |
|---|---|
| `FakeOutlook(accounts=[("Office", "office@example.com")], offline=False)` | A pretend Outlook with these mailboxes |
| `FakeOutlook.items -> list[FakeMailItem]` | One per email the app created, in order |
| `FakeMailItem` fields | `to`, `cc`, `bcc` (each the exact text, or the marker `NEVER_ASSIGNED`), `subject`, `html_body`, `attachments` (each: path as passed, file name, whether refused, and for an inline picture its bytes and file ending), `account` (the mailbox the email was sent from, or `None` if the app never set one), `send_count`, `display_count`, `events` (every step in order), `thread_name` |
| `FakeOutlook.sent_to() -> list[str]`, `.displayed_to() -> list[str]` | The `to` of every item sent (or displayed) once or more, in order |
| `FakeOutlook.send_count(to: str) -> int` | How many times this address was sent to |
| `FakeOutlook.refuse(to: str, error: str = "made-up refusal", times: int \| None = None) -> None` | `Send()` and `Display()` raise for this address (`times=None`: always) |
| `FakeOutlook.refuse_attachment(file_name: str) -> None` | `Attachments.Add` raises for a file with this name |
| `FakeOutlook.refuse_connection(error: str = "made-up connection refusal") -> None`, `.allow_connection() -> None` | The connection itself fails, or works again |
| `FakeOutlook.refuse_account() -> None` | Setting the mailbox fails (today: only a warning in the log, G7) |
| `FakeOutlook.hold_send(n: int) -> Hold` | The n-th `Send()` waits until `Hold.release()`; `Hold.reached` tells when it got there |

### 8.5 `tests/support/dummy_office.py` — the made-up office

| Name | What it does |
|---|---|
| `DummyOffice.build(folder: Path) -> DummyOffice` | Writes every made-up file of Section 9 into `folder` and returns their places |
| fields | `flow_list`, `other_list`, `golden_list` (workbooks); `flow_folder`, `golden_folder` (client folders); `notice_file` (the one file for everyone); `flow_clients`, `other_clients`, `golden_clients` (the rows, as the tests need them); `flow_subject`, `flow_body`, `golden_subject`, `golden_body`, `golden_bcc` |
| `python -m support.dummy_office <folder>` (run from `tests/`) | Writes the same files into a folder you name, for the office-PC checks |

### 8.6 `tests/support/app_harness.py` — the driver of the real window

It drives the real `MainWindow` by the window's own methods and widgets ([Window] 5), never by
private shortcuts that skip the code a click would run, except where this table says so.

| Name | What it does |
|---|---|
| `AppHarness.start(office, outlook, dialogs, show=False) -> AppHarness` | Builds the window in the fenced data folder with the pretend Outlook installed |
| `.window`, `.send_tab`, `.outlook`, `.dialogs`, `.office` | The real window, its Send tab, and the three helpers |
| `.load_list(workbook: Path, mapping: dict \| None = None)` | Loads the workbook as Browse does after its box, waits for the load, then sets the column choices explicitly (auto-detection is not relied on: [Window] trap 17) |
| `.compose(subject: str, body_html: str, universal_bcc: str = "")` | Sets the BCC first, then the subject and body, and waits until the window has taken them ([Window] 5, step 3) |
| `.set_attachments(everyone: list[Path] = [], client_folder: Path \| None = None, recursive: bool = False)` | Waits for the folder scan to end |
| `.tick(rows: list[int])`, `.tick_all()` | Which clients are ticked |
| `.open_send_tab()` | Makes the Send tab build its emails; if it is already in front, leaves it and comes back ([Window] trap 14) |
| `.connect_outlook()` | The connection as the app makes it at start-up, then waits until Start Sending can be clicked |
| `.ready_to_send(which: str = "flow") -> AppHarness` | All of the above for the flow list (or `"other"`, `"golden"`): eight clients ticked, emails ready, Outlook connected |
| `.click_start(answer: str = "yes")`, `.click_resume()`, `.click_retry()`, `.click_cancel()`, `.click_test_email(answer: str = "yes")` | Real clicks. Each first checks that the button is shown and can be clicked, and fails the test with a plain message if not ([19] traps) |
| `.park_at_pause(k: int) -> Hold` | The run stops in the pause after email k (P8); `Hold.reached`, `Hold.release()` |
| `.wait_run_end()` | Until the run has ended, its thread has ended and the window has handled the end ([19] 1.6, point 6) |
| `.status_text() -> str` | The Send tab's status line |
| `.progress_lines() -> list[str]` | The lines of the progress list, without the clock at the front |
| `.buttons() -> dict[str, dict]` | For Start, Cancel, Resume, Retry and Test: `shown`, `enabled`, `text` |
| `.checkpoint() -> dict \| None` | The saved progress file, read only while no run is writing it ([19] traps) |
| `.session() -> dict \| None` | The saved session file |
| `.app_log() -> list[str]` | The lines of the app's log of this test |
| `.close_normally() -> bool` | `close()`, then waits for every thread and lets the window handle the rest ([Window] 4.1 a) |
| `.restart() -> AppHarness` | Closes normally, then a new window on the same data folder, started as `main.py` starts it ([Window] 4.1 b) |
| `.kill_and_restart() -> AppHarness` | The app "dies": no close, the disk as it was at that moment, then a new window ([Window] 4.1 c; [19] 1.6, point 3) |
| `.run_cancelled_after(k: int = 2)`, `.run_stopped_by_three_failures(rows=(2, 3, 4))`, `.run_with_failures(rows=(1, 4))` | The three standard starts of [19] 1.7 (S-CANCEL2, S-STOP3, S-ERRORS2) |
| `.fail_progress_saves(on: bool)` | A save of the progress file fails while this is on; every other save works ([Window] 6.5; [19] 1.6, point 4) |

At the end of each test the harness waits for every thread of every window it built and stops their
auto-save timers, before the fence checks its records ([Window] 4.1).

---

## 9. The made-up office (test data)

Made-up clients only: `example.com`, `example.org` and `example.net` addresses (reserved for
examples, so no real mailbox can ever be reached), made-up names, made-up client codes. Every file
is built by `tests/support/dummy_office.py` in a temporary folder. Nothing here comes from a real
client file, and no real data is needed for 0.1.

### 9.1 The flow list (for the Send tab's stories)

`clients_flow.xlsx`, one sheet `Clients` (first and in view), headings in row 1, eight rows, client
codes written as whole numbers:

| Row (as the app counts, from 0) | Client Code | Client Name | Email |
|---|---|---|---|
| 0 | 201 | Asha Traders | asha@example.com |
| 1 | 202 | Bharat Steels | bharat@example.com |
| 2 | 203 | Chandra Motors | chandra@example.com |
| 3 | 204 | Deepak Textiles | deepak@example.com |
| 4 | 205 | Eshan Foods | eshan@example.com |
| 5 | 206 | Farida Exports | farida@example.com |
| 6 | 207 | Gopal Agencies | gopal@example.com |
| 7 | 208 | Harsha Pharma | harsha@example.com |

- Column choices: To = `Email`, Identifier 1 = `Client Code`, nothing else, OR.
- Client folder `flow_files/`: `201_GSTR3B.pdf` to `208_GSTR3B.pdf` (eight small files; no code
  appears in another client's file name).
- The one file for everyone: `Office_Notice.pdf`.
- Subject: `GST return for {Client Name}`.
- Body: `<p>Dear {Client Name},</p><p>Your return is attached. Client code: {Client Code}.</p>`
- Mailbox of the pretend Outlook: `Office` / `office@example.com`.

### 9.2 The other list (for "another list is loaded")

`clients_other.xlsx`, same sheet name and headings, eight rows with client codes 301 to 308, names
of eight other made-up firms, and addresses at `example.org`. Row 0 of this list is a different
client from row 0 of the flow list, which is what G1, G47 and G48 turn on.

### 9.3 The golden list (for the emails themselves)

Designed in Section 10, C, so that each rule of how an email is put together is settled by at least
one client ([Outlook] 6 lists 34 such cases; the approved T2 names the ones that must be there:
codes `101` and `1010`, the amounts 150000 and 1234.56, a date, a percentage, a blank address, a
";" pair and a "," pair, a template with one variable in the wrong capitals, a Universal BCC and
one file for everyone).

### 9.4 Small workbooks for T3

Each check of T3 builds the small workbook it needs (headings below row 1, a repeated heading, an
empty heading, a second sheet in view, and so on). They are described with their checks in Section
10, D.

---

## 10. The checks, file by file

*(Being drafted: one table per test file, each check with its name, what is done and what must be
seen, the rule, contract or gap it writes down, and the one small break that must turn it red.)*

---

## 11. Each check is shown able to fail

A check that cannot fail protects nothing (weak-test note T2: eight of the 82 are like that today).
So "red for the right reason", which cannot apply when the code already exists, is replaced by this
rule:

1. Every new check passes on today's app.
2. For every new check the test writer names one small change to the app that must turn it red
   (for example: "make Resume ask first" for the check of G2). The change is made in a throwaway
   copy of the project, never in the working copy; the check is run there and seen red; the copy is
   thrown away.
3. The result is one line in `Phase 0.1 shown able to fail.md`: the check, the change, the file and
   line changed, what the check then said. One change may serve several checks, but each of these
   has a line of its own: every check of the fence, every one of the 19 marked checks, and every
   check of a contract.
4. A check that cannot be made to fail is rewritten or dropped, and the table says which.

---

## 12. The gate: the expected emails are worked out twice

0.1 has no real-data gate (no real client file is used). In its place, at step .3:

1. **First working-out (part C, the test writer).** From the made-up office of Section 9 and the
   rules ([Outlook] 4; the Brief, R1 to R27), the test writer works out by its own means what each
   golden client's email must be, stores it in `tests/golden/emails_v1_8_0.json`, and only then
   runs the app and compares. Every difference is looked into: a slip in the working-out is
   corrected; a behaviour of the app that no rule describes is written down as today's behaviour,
   and if it is a fault it gets a new G number for you.
2. **Second working-out (step .3, a second clean-slate sub-agent).** It is given Section 9, the
   Brief and [Outlook] 4, and nothing else: not the app's code, not `tests/golden/`, not the app's
   output. It writes its own script, `Phase 0.1 golden re-count script.py`, which builds its own
   answer.
3. **The coder only runs the comparison** of the two answers and the app's output, and writes
   `Phase 0.1 golden re-count.md`: what was compared, every difference, and how each was settled
   (a fault in the second working-out is corrected by its writer; a fault in the golden file goes
   to the test writer; a fault in the app goes to you with a new number; a wrong number is never
   frozen).
4. The golden check then runs in the suite like every other check.

---

## 13. How the nine steps run in 0.1

| Step | What happens | Done when |
|---|---|---|
| **.1 Plan + plan check** | This plan. Codex checks it, read-only. The coder verifies each point, fixes or rebuts it, and adds the answers table at the end | Status "approved for tests"; commit; you say "next" |
| **before .2** | The coder adds `pytest.ini` and `requirements-dev.txt` (Section 6.2) and runs the 82 tests under them | 82 passed; commit |
| **.2 Tests first, part A** | The test writer writes the fence and its checks, makes spikes SP1 and SP2, corrects the two tests of note T3 | Section 6.3, part A; each new check shown able to fail; commit; stop |
| **.2 part B** | The pretend Outlook, the made-up office, the driver; T6; the 19 marked checks; spike SP5; "Cancel during the pause" corrected | the same, for part B; stop |
| **.2 part C** | The golden emails (first working-out); T1; spikes SP3 and SP4; "a save cut off half-way" corrected | the same, for part C; stop |
| **.2 part D** | T3, T4, T5 | the same, for part D; stop |
| **.2 part E** | T7, the practice window and its two small start files | the same, for part E; then a coverage pass over all parts: every row of Section 10 has its check, no check is doubled, the files agree with each other; stop |
| **.3 Code (here: the gate)** | No app file is changed. The second working-out of the golden emails (Section 12). The whole suite is run three times in a row in a clean copy, and once more in a copy that holds a decoy data folder | Section 12 settled; the runs agree; `Phase 0.1 fence proof.md` written; commit; stop |
| **.4 Disputes** | Only if a check and today's app, or a check and the Brief, disagree. The test writer corrects the check, or re-marks it as a check of today's behaviour under a new G number that comes to you. The app is never repaired here | Every dispute ruled; suite green |
| **.5 Break-it tests** | Codex looks for behaviour of today that no check writes down, and for ways past the fence, and adds checks (new files only, `tests/test_breakit_0_1_*.py`). The coder runs them and sorts every failure: Codex expected the wrong thing of today's app (the test writer corrects or re-marks the check), or a fault nobody had listed (a new G number for you; the test writer marks the check as today's behaviour) | New checks added; failures sorted; commit; stop |
| **.6 Review** | Codex reviews all the test code: holes in the fence, checks that cannot fail, timing, any way to the real Outlook. You are asked whether you want the second, adversarial review | Review saved word for word; commit; stop |
| **.7 Answers, .8 Settle** | As in CLAUDE.md. Everything reviewed in 0.1 is test code, so each fix is made by the test writer | Every finding fixed, rebutted or handed on |
| **.9 Close** | Your sitting: you run T7 (`tests/manual/Run T7.bat`) and try the practice window. Then the gate check with evidence, and the records are brought up to date | Section 14 |

---

## 14. Exit gate

0.1 is closed when all of these hold, each with its evidence named in the close report:

1. The whole suite is green three times in a row in a clean copy, run with `py -3.14 -B -m pytest`,
   and the exact count is recorded (82 existing tests, fewer none, plus the new checks).
2. The decoy proof of the fence is green, and its "incomplete fence" half is red as designed.
3. After those runs the copy holds no `.app_data` folder, no `.pytest_cache` and no file that was
   not there before, `__pycache__` aside.
4. `Phase 0.1 shown able to fail.md` has a line for every new check, and for each of the four
   corrected tests.
5. `Phase 0.1 golden re-count.md` shows the two workings-out and the app's output agreeing, with
   every difference settled.
6. Each of the 19 defects has its marked check, and the list
   `py -3.14 -B -m pytest -m pins_today --collect-only` is saved in the close report, sorted by the
   sub-phase that will replace each check.
7. Every contract C1 to C14 has its check, new or named (Section 10, T1).
8. No file of the app differs from version 1.8.0 (`git diff f5b9511 -- core data ui utils config.py
   main.py` is empty).
9. You have run T7 on this PC and seen one made-up email open in Outlook, unsent; and you have
   tried the practice window.
10. Nothing was released, and the version is still 1.8.0.

---

## 15. Open flags and what is carried forward

- **Carried into the plan of 1.1 (P2):** from 1.1 on, moving the project folder forward after every
  commit would bring app code that is not yet reviewed into a folder beside the real data and the
  real Outlook. The plan of 1.1 settles this before any app file changes.
- **Carried forward, not repaired in 0.1 (P17, P20):** the six other weak tests (the Test Matching
  test, the step-tick test, the "empty session" test, the column-mapping test, the "controls
  disabled while loading" test, and the OR half of the mapping test), to be repaired before or with
  Changes 4, 9 and 11 (Build Plan, Section 8).
- **Office-PC check 1** (Decided 46) is run after 1.1 is closed, not inside 0.1. What that PC needs
  is given to you word for word then.

---

## 16. Records added while the work is done

*(Filled in as the steps run: the results of spikes SP1 to SP5; technical choices made while the
tests were written, word for word; rulings that change a locked name of Section 8; Codex's plan
check and the coder's answers table.)*
