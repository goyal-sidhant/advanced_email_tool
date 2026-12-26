# Phase 0.1 Plan — The safety net

> **What this file is.** The plan of sub-phase 0.1 of the Build Plan (`BUILD_PLAN.md`, Section 3):
> what is written, by whom, in which order, and how we know it is right. The test writer writes the
> tests from this file and from the Brief, so it is long and exact on purpose (Build Loop rule 4).
>
> **Status: DRAFT (26-12-2026) — complete; every check tried on version 1.8.0 and corrected (16.2); not yet
> checked by Codex; not yet "approved for tests".**
>
> **For the author, in five lines.** Nothing in the app changes in 0.1. We add automatic checks that
> write down how version 1.8.0 behaves today, faults included, on made-up clients. We add a fence so
> that running the checks can never touch the office's real data or the real Outlook. We add a
> practice window in which you can click through every story with nothing sent. Sections 1 to 3 and
> 13 to 15 are written for you; Sections 4 to 12 are the working detail for the test writer.

---

## 1. Proof of reading

Read to the last line by the coder before writing this plan (21-11-2026), and once more on 26-12-2026
before finishing it:

| Document | What was taken from it |
|---|---|
| `CLAUDE.md` | The Build Loop (roles, rules 1 to 9, the nine steps), Standards 1 to 14, *This is an existing app* |
| `REBUILD_BRIEF_advanced_email_tool.md` | Rules R1 to R42 as kept, Changes 1 to 12, contracts C1 to C33, Section 6 (edge cases, known gaps), Section 10 (Q1 to Q25, BH1 to BH29) |
| `DECISIONS_LOG.md` | Session 0: the approved safety-net tests T1 to T7 (lines 304-345), the office-PC checks; Session 1: Decided 37 to 43, Assumptions Q to Z, the consistency check; Session 2: Decided 44 to 48, P1, P2 |
| `RESUME_CONTEXT.md` | Where we are, the exact next action, lessons 1 to 17 (above all 10, 13, 14, 15, 17) |
| `BUILD_PLAN.md` | The block of 0.1 with its "For its plan" note and its step table; Sections 4, 6, 8 and 9 |
| `BUG_HUNT_advanced_email_tool.md` | Section 4: the weak-test notes T1, T2 and T3; the index of G44 to G143 |
| `PROJECT_AUDIT_advanced_email_tool.md` | Section 5 (the rules R1 to R46) and Section 7 (the gaps G1 to G43) |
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
| **[Check]** | `Phase 0.1 facts - Check of 26-12-2026.md` (eight Claude Opus 5.6 sub-agents): the new points G144 to G198, and in its Section 2 the points for this plan | each point by an independent checker |

Three rules for using the sheets:

1. Where a sheet has a section "Re-check by a second reader", that section wins over the sheet.
2. Where a sheet and the code differ, the code is right, and the test writer notes the difference
   in `Phase 0.1 test disputes.md` (it is a fault in the sheet, not a dispute with the coder).
3. The coder read all eight sheets to the last line on 26-12-2026 and wrote Section 10 from them.

Checked on this PC on 21-11-2026 and again on 26-12-2026 (outside the project folder): Python 3.14.10 (`py -3.14`),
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
  nobody answered fails its test instead of freezing or ending the run. This is proved by a check of its
  own.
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

**Two more faults join the 19** (your "go ahead" of 26-12-2026, to finishing this plan with the new
findings in it), because they sit in the same code as the first repair:

- **G145:** after a stopped run, sending anything else (another list, a few clients, only a Preview-mode
  look) makes the app forget the clients still waiting.
- **G146:** a run that was only a Preview-mode look sends real emails when it is continued after the app was
  closed and opened again.

0.1 writes down how both behave today. G146 and the Preview-mode case of G145 close with 1.1, the
other-list case with 1.2 (Build Plan, Assumptions X and W); what should happen to a few clients of the
same list is one more question for you at step .1 of 1.2.

**The eleven points of the check for this plan** ([Check] 2.2), and where each is settled (for the test
writer; nothing for you to decide):

| Point | Settled in |
|---|---|
| 1. The first run of the 82 tests leaves a data folder behind | Section 13, "before .2": that run is made in a throwaway copy |
| 2. A run beside a decoy data folder ends at once | Section 13, .3, and Section 14, point 2 |
| 3. The second working-out had no list, and a sheet that describes the code | Section 12, point 2 |
| 4. "Plain text" needs a method | P12 |
| 5. What a marker says when no sub-phase closes the fault | P13, P22 |
| 6. The other list had eight clients too | 9.2 |
| 7. C11 and C12 had no test that can fail | 10.7, 10.12 |
| 8. The proof that no app file changed left two things out | Section 14, point 8 |
| 9. From which folder T7 is started | 10.11 |
| 10. Who read the sheets | Section 1, rule 3 |
| 11. The checks to add | 10.4 (G162 stands in 10.9), 10.5, 10.8, 10.9 |

**Things only a run can settle** ("spikes": small trials made by the test writer at the start of
the part that needs them; each result is written at the end of this plan). The first answers, from
throwaway copies on 26-12-2026, are in Section 16 (again for the test writer; nothing for you to decide):

| Spike | Question | Why it matters | Part |
|---|---|---|---|
| SP1 | Does `--disable-plugin-autoload` in `pytest.ini` really switch every add-on off (a run has no line `plugins:` any more)? | P7 | A |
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
- **Contracts C1 to C14 of the Brief**, as the app keeps them today (with the notes the Brief already
  carries on several of them). 0.1 gives each one a check, or names the existing test that is its check
  (10.12).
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
| **P6** | Message boxes and file choosers: a guard sits on Qt's own entry points. It records every box (kind, title, text) and gives the answer the test supplied. A box nobody answered gets a safe answer (No, Cancel, nothing chosen) and fails the test afterwards. It never raises an error from inside the window's own code | Off-screen, an unanswered menu or a dialog of the app's own blocks for ever, and a message box ends the whole run at once (tried on this PC). An error raised inside a button's code can end the whole run instead of failing one test ([Window] trap 2) |
| **P7** | Every add-on of pytest is switched off for every run, pytest-qt among them, through `pytest.ini`. The fence itself does the two things pytest-qt did for these tests: it lets the window handle what is still waiting before a test ends, while the test's stand-ins are still in place; and it catches an error raised inside the window's code and fails that test | pytest-qt is on this PC but not on the office PCs, and the tests behaved differently with and without it (weak-test note T3). Other add-ons differ from PC to PC as well. With all of them off, a run means the same on every PC |
| **P8** | No test waits in real time for the pause between emails. The pause is replaced at its one narrow place, the function `OutlookSender._interruptible_sleep`, and a run can be held at a chosen email. `time.sleep` is never replaced, except in the two checks that are about the pause itself (the corrected test of 10.13 and `test_pause_lasts_as_long_as_the_delay_says`): they have no window and wait for nothing | The Send tab's delay cannot go below 1 second, so eight emails would take 7 seconds or more ([19] 1.6). Replacing `time.sleep` would also change the tests' own waiting ([Window] trap 11) |
| **P9** | A test that runs longer than 300 seconds ends the whole run with a list of what every thread was doing: two settings that pytest 9 has itself (`faulthandler_timeout`, `faulthandler_exit_on_timeout`), in `pytest.ini`, and one small hook that sets the limit again once a test has failed (F11); no extra package | A stuck test must never look like a pass ([Tests] 6: nothing sets a time limit today). Tried: the run ends by itself |
| **P10** | A test run writes nothing into the folder it runs in: pytest's cache is switched off in `pytest.ini`, and the documented command uses `-B` (no compiled files). The proof of "nothing written" leaves `__pycache__` folders out | [Tests] trap 7 |
| **P11** | `pytest.ini` and `requirements-dev.txt` are added by the coder **before** step .2, not at step .3 as the Build Plan's table said. Their content is fixed word for word in Section 6.2 | Every check is then written and proved under the settings it will always run with (a point from the check of the Build Plan). The Build Plan's table is corrected |
| **P12** | The golden emails compare the body as plain text (what a reader sees), not as HTML | The body from the window is Qt's own HTML page, whose exact text depends on fonts and on the Qt version ([Outlook] trap 11, [Window] 7). The approved T2 says "body text". **The method is fixed:** the HTML is put into Qt's own document and its plain text taken (`QTextDocument.setHtml()`, then `toPlainText()`). Not the app's own converter: it puts the line `p, li { white-space: pre-wrap; }` in front of every letter (tried). The method stands once, as `plain_text()` (8.4) |
| **P13** | A check that writes down a known fault carries the marker `pins_today(gap=…, closes_in=…)`, one marker for each gap (P22 says what `closes_in` may hold), and begins its description with the approved words "pins today's behaviour — G#; change only through the Brief". This also holds for a check that meets a known fault in passing, as part of a larger end state | So that 1.1 to 1.3 can each list, by name, the checks they replace: `py -3.14 -B -m pytest --collect-only -q -m "pins_today(closes_in='1.1')"`. All of them, with their gaps, sorted by what closes them: P34 |
| **P14** | Test code follows the coding standards as far as they fit: every new file has the file header (Standard 3); helpers in `tests/support/` have the full function description (Standard 4), type hints and constants in `tests/support/constants.py`; a test function has a short description (what it writes down, and which rule, contract or gap). The 82 existing tests are not reformatted. The names of Section 8 read as what a test asks for (`sent_to()`, `ticked()`, `Hold.reached`), without a verb or an `is_`: a deliberate exception to Standard 2, for test helpers only. App modules are imported inside fixtures and tests, never at the top of a test file (CLAUDE.md, step .2). An assumption made in a test is marked `# ASSUMPTION(date)`, told in the report and entered in the Decisions Log (Standard 11) | Standards 1 to 9 were written for app code; a test's name and its three or four lines are its documentation |
| **P15** | Step .2 is split into five parts, A to E, with a commit and a stop after each (Build Loop rule 8). Section 13 has the list | The Build Plan calls 0.1 large |
| **P16** | The marked checks of the first repair (the 19, with G145 and G146) live in a file of their own, `tests/test_safety_net_record_of_a_run.py`. T6 (`tests/test_safety_net_send_flow.py`) keeps the Send tab's sound behaviour and the pins that are not among these (G6 and G7 from the approved T6; G8, G10, G40, G41, G103, G104, G112 and G160) | The approved T6 named six gaps; four of them (G1, G2, G3, G5) are among the 19. One file per later sub-phase's work list is easier to follow |
| **P17** | Four weak existing tests are corrected in place by the test writer, each with the smallest change that keeps its purpose: the reconnect test and the test-email test (note T3), "Cancel during the pause" and "a save cut off half-way" (note T2). The other six weak tests are carried forward (Build Plan, Section 8) and listed in Section 15 | The Build Plan's block of 0.1 |
| **P18** | T7 is switched on by one environment variable, `AET_REAL_OUTLOOK_SMOKE=1`, set only by the small file you double-click (`tests/manual/Run T7.bat`), and by two checks of the fence (10.2) in small copies that do not hold T7 and in which Outlook is blocked a second way (P35). With it set, only T7 runs, any other test file is refused, and the Outlook stand-ins are not installed; the data fence stays on. Without it, T7 is skipped and says why | [Data] trap 7: the switch must lift only the Outlook block, never the data fence |
| **P19** | Evidence files: `Phase 0.1 shown able to fail.md` (each check and the one small break that turns it red), `Phase 0.1 golden re-count.md` with `Phase 0.1 golden re-count script.py` (the independent second working-out), `Phase 0.1 fence proof.md` (the runs of the exit gate) | CLAUDE.md, *Files the loop produces* |
| **P20** | Two corrections that would be red on today's app are not made: the "empty session" test and the step-tick test (both because of G115: an empty body is never seen as empty). They stay as they are and are listed as carried forward | A check in 0.1 must pass on today's app ([Tests] 5.2, tests 5 and 6) |
| **P21** | Checks of the fence that have to see a whole run stop, fail or stay clean start one in a **small copy** of the project, as a program of its own (8.8). The checks that provoke a fault share one such run | A run cannot watch itself end. One shared run keeps this part to about half a minute |
| **P22** | `closes_in` holds one of: a sub-phase (`"1.1"`), a sub-phase's open question (`"1.1 (question 2)"`), a question that still has to be added to a sub-phase (`"1.2 (new question)"`), a change of the Brief that is decided but in no plan (`"Change 7"`), `"decided"` (your answer BH… says how, not when), `"not decided"`, `"accepted"` (you accepted it: G11, G20) | T2 to T6 also write down faults that no sub-phase closes yet ([Check] 2.2, point 5). Sorted by this word, the list is also the work list of the later repairs |
| **P23** | A box that a test announced and that never came fails the test too | Otherwise a test whose box has vanished would still pass |
| **P24** | The off-screen windows use the PC's own letters (`QT_QPA_FONTDIR` = the Windows fonts folder, set only if nobody has set it) | Without it Qt warns on every run and draws with no letters at all |
| **P25** | pytest is made to choose its own temporary folder at the start of the run, before F10 moves Python's | Otherwise every test's `tmp_path` lands inside the first test's folder (tried) |
| **P26** | The pretend Outlook refuses a file that is not there, as the real one does | Otherwise a check could pass with a client's file missing |
| **P27** | Before Codex saw this plan, every row of Section 10 was tried on version 1.8.0 by sub-agents with throwaway helpers: green as written, red with its break. What did not hold was corrected here (16.2). The throwaway helpers and trials are not kept in the project and not shown to the test writer | A wrong expectation is cheaper to find now than in five parts of step .2; the tests themselves stay the test writer's own work |
| **P28** | The golden emails are compared as handed to the pretend Outlook at the end of a whole run, not as held by the Send tab; the golden file has the form fixed in 9.3 | It is what a client would receive. The approved T2 asks for "through the main window" |
| **P29** | T7's email is addressed to `nobody@example.com`, a reserved address no mail can reach | Even a click on Send by mistake reaches nobody |
| **P30** | The checks read what the app has saved about a run through one method of the driver, `.run_record()`. Only the full run, the three standard starts and one case of G71 look into the progress file itself | From 1.2 on a run is saved in another file. Without this, every check of 10.5 would turn red in 1.2, also those that close in 1.3 (tried with rough versions of 1.1 and 1.2) |
| **P31** | After Load Profile the driver lets the client folder be read before the workbook arrives; the checks of G50 hold both and fix the order themselves | Today chance decides which of the two ends first, and with it which clients get their own files (tried: 43 of 60 times some had none) |
| **P32** | An email in hand when the app is closed or dies counts as taken by Outlook | Nobody can know whether it went. The checks write down the case in which a client gets the email twice, which question 9 of 1.2 is about |
| **P33** | The pretend Outlook accepts only the calls the app makes today; anything else raises | With a lenient one, a wrong number for the mailbox went unnoticed (tried) |
| **P34** | `tests/conftest.py` prints, in a run with `--collect-only`, one line for each marker, sorted: `closes in …`, gap, check. A marker without both names ends the run with an error | pytest's own list shows neither the gap nor what closes it, so the work lists of the later repairs could not be read from it |
| **P35** | Every small copy, and every throwaway copy in which a check is shown able to fail, holds at its top the two files that block Outlook a second way (`pythoncom.py` and `win32com/__init__.py`, each raising ImportError: RESUME_CONTEXT, lesson 14) | Some breaks take a part of the fence away, and two checks set T7's switch. The real Outlook is within reach on this PC |

---

## 6. Files, who writes each, and the locked order

### 6.1 Where the work is done, and who may write what

- **Where:** the second working copy, `C:\Apps-dev\advanced_email_tool`, is a second working folder of this
  same repository (P1), on the branch `record-of-a-run`, without `.app_data`. The coder, the test writer and
  every commit of 0.1 work there; afterwards your usual project folder is brought to the same commit (P2).
- **The coder** writes only `pytest.ini`, `requirements-dev.txt` and the other documents in `.build-docs/`.
- **The test writer** (always a separate sub-agent that starts with a clean slate; Opus 5.6)
  writes everything under `tests/`: the fence, the helpers, the tests, the practice window, and the
  four corrections of P17; and in `.build-docs/` `Phase 0.1 shown able to fail.md`, `Phase 0.1 test
  disputes.md` and its own entries in Section 16 of this plan.
- **The second working-out** (step .3; another sub-agent with a clean slate; Opus 5.6) writes only `Phase
  0.1 golden re-count script.py` and its answer file, in `.build-docs/`.
- **Codex** adds its break-it tests as new files only (step .5).
- No file of the app is changed by anyone.

### 6.2 The two files of the coder (word for word)

`pytest.ini`, at the top of the project:

~~~ini
[pytest]
pythonpath = .
testpaths = tests
addopts = --strict-markers -p no:cacheprovider --disable-plugin-autoload
faulthandler_timeout = 300
faulthandler_exit_on_timeout = true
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
the other way round. Part A has no pretend Outlook, no made-up office and no driver yet: where one of its
checks needs them (a loaded list, one email that goes out, a test email), the check brings its own few
lines, a workbook of two rows and a small stand-in handed to `gate.use()`. These lines stay in that test
file; later parts do not use them.

| Part | Files written (in this order) | Their checks |
|---|---|---|
| **A. The fence** | `tests/support/__init__.py`, `tests/support/constants.py`, `tests/support/fence.py`, `tests/support/dialog_guard.py`, `tests/support/small_copy.py`, `tests/conftest.py` (changed) | `tests/test_safety_net_fence.py`; the reconnect test and the test-email test corrected (P17) |
| **B. The pretend Outlook, the made-up office, the driver, and the send flow** | `tests/support/hold.py`, `tests/support/fake_outlook.py`, `tests/support/dummy_office.py`, `tests/support/app_harness.py`, the fixtures `outlook`, `office` and `app` in `tests/conftest.py` | `tests/test_safety_net_support.py`, `tests/test_safety_net_send_flow.py` (T6), `tests/test_safety_net_record_of_a_run.py` (the first repair's own faults: the 19, G145 and G146); "Cancel during the pause" corrected (P17) |
| **C. The emails themselves** | `tests/golden/emails_v1_8_0.json` | `tests/test_safety_net_golden_emails.py` (T2), `tests/test_safety_net_contracts.py` (T1); "a save cut off half-way" corrected (P17) |
| **D. Excel, matching, saved state** | — | `tests/test_safety_net_excel_reading.py` (T3), `tests/test_safety_net_matching.py` (T4), `tests/test_safety_net_state.py` (T5) |
| **E. Your two tools** | `tests/manual/practice_window.py`, `tests/manual/Practice Window.bat`, `tests/manual/Run T7.bat` | `tests/test_office_pc_smoke.py` (T7); `tests/test_safety_net_tools.py` |

Names to avoid under `tests/`: git ignores any folder named `sessions`, `checkpoints`, `logs`,
`recipient_lists`, `lib`, `build` or `dist`, and any file ending `.log`, `.tmp` or `.bak`, wherever
it is ([Data] re-check, E). A made-up data file with such a name would silently never be committed.

---

## 7. The fence

"The fence" is everything that keeps a test run away from real data, the real Outlook and a frozen
screen. Each requirement below has a check in `tests/test_safety_net_fence.py` (10.2); F14 is shown by the
suite itself. The recipe, with the names that must be set and the order, is in [Data] 8.1 and 8.2, as
corrected by its re-check ("Wrong" 1 and 2; "Missing" A), except for its step 8: the folders stand where
F3 says, not under `tmp_path`, and none is called `.app_data`. The requirements:

| No. | Requirement | Notes for the test writer |
|---|---|---|
| **F1** | **Refuse to start beside a real data folder** (P4). If the folder that `config` names as the data folder at load time exists, the run ends at once, with exit code 4 and one plain line that names that folder and the second working copy | The check uses a small copy (8.8); it never looks at a real folder. The original value of `config.USER_DATA_DIR` is kept before anything is moved. The refusal is raised in the hook `pytest_configure` as `pytest.UsageError`, not while `conftest.py` is being loaded: only then is it one plain line (tried). Exit code 4 alone is no proof, because any mistake in `conftest.py` gives it too: the check looks for the text |
| **F2** | **All seven data names point at a temporary folder before any app object can be built**: `config.USER_DATA_DIR`, `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR`, `PREFERENCES_FILE`, as `pathlib.Path`. Set by plain assignment when `tests/conftest.py` is loaded, so that undoing a later patch can never bring the real path back | [Data] 1.1 to 1.3, 8.2 steps 4 to 6, trap 4 |
| **F3** | **Each test has a folder of its own** ("the test's own folder"), in the temporary folder of the run (`run_folder`, 8.7), outside its `tmp_path` and outside the project, with two subfolders: `data`, its data folder, which exists and is empty at its start and in which the app's log starts afresh, and `temp` (F10) | Existing tests look at the top of their `tmp_path` ([Data] re-check, A). In a data folder that does not exist, a preference is lost without a word (tried). Order of the reset: [Data] 3.4. The log's file must be closed before the folder is removed |
| **F4** | **The real Outlook cannot be reached** (P5). `pythoncom.CoInitialize()` is allowed and does nothing (the app calls it even when nothing else is reached: [Data] re-check, "Wrong" 2). `EnsureDispatch` and `Dispatch` hand out the test's pretend Outlook, or note a breach and refuse. The refusal's words must not contain `not registered`, `cannot start`, `rpc server`, `server unavailable`, `operation aborted`, `invalid class string`, `unknown recipient` or `address is not valid` | Those words change which message the app shows ([Data] re-check, E). The `win32com` look-alike must itself carry `client` ([Data] re-check, trap 10) |
| **F5** | **`detect_new_outlook` never runs for real** (it starts the program `tasklist` and reads the Windows registry). A recording stand-in that answers "no" takes its place under both of its names, `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook`, for the whole run | [Data] 1.4; [Tests] trap 5. Existing tests that patch both names keep working |
| **F6** | **No other program is started**: a call to start `explorer` or `tasklist` is noted, refused with an `OSError`, and fails its test (the app may swallow the refusal, as with Outlook); any other use of `subprocess` passes through untouched | [Data] 7; [Data] re-check, trap 12 |
| **F7** | **A box nobody answered fails its test and never blocks** (P6). Entry points covered: `QMessageBox.information`, `.warning`, `.critical`, `.question`, `.about`; `QFileDialog.getOpenFileName`, `.getOpenFileNames`, `.getExistingDirectory`, `.getSaveFileName`; `QColorDialog.getColor`; `QDialog.exec_` and `QDialog.exec`; `QMenu.exec_` and `QMenu.exec` (PyQt5 has both spellings). The guard sits underneath the stand-ins the existing tests install, so theirs still win. The safe answer is Cancel where the box offers it, else No, else OK. A reply the box does not offer counts as no answer. An answer that was announced and never used fails the test too (P23) | One guard is put in place for the whole run by plain assignment when `conftest.py` is loaded, the guard of each test on top of it: a test that undoes its patches still has one (like F2; tried). [Tests] 7.2, traps 9 to 13; [Window] 2 (the complete list of call sites). Return shapes: [Tests] trap 13. Never replace the `QMessageBox` class itself ([Tests] trap 12). The menu of the picture button (`rich_text_editor.py:227`) is opened by Qt itself and is not covered: no check clicks that button; the two actions in its menu are called directly |
| **F8** | **An error raised inside the window's own code fails that test, and the run goes on** (P7): during each test the fence holds Python's "uncaught error" hooks (`sys.excepthook`, `threading.excepthook`), records what arrives and fails the test afterwards | [Window] trap 2; spike SP2 |
| **F9** | **Before a test ends, the window handles what is still waiting**, while the test's own stand-ins and the guard are still in place; only then are the records looked at. A test fails for a breach (F4), a refused program (F6), a box nobody answered or an announced box that never came (F7, P23), and an error of F8; a call of F5 is only noted. A check that causes a breach or a refused program on purpose empties the record itself, with `gate.take_breaches()` or `programs.clear()` | [Tests] 5.3 (b) and 7.3: this is what makes the late "Test Sent" box meet a stand-in. The look comes straight after the test's body, in the hook `pytest_runtest_call` of `conftest.py`, so that pytest reports the test as failed (at the end of a fixture it counts the test twice: tried), and once more at the very end, for what came while the fixtures were put away. When the body has already failed, announced boxes that never came are not reported on top |
| **F10** | **Temporary files of the app land in the folder `temp` of F3** (`tempfile.tempdir`), never in `tmp_path`; and the theme manager kept by the app and the style sheet of the shared application are reset for each test | [Data] 7 (the inline-picture file), 8.1 C. pytest must have chosen its own temporary folder before (P25). `conftest.py` also sets the PC's own letters before Qt is loaded (P24) |
| **F11** | **A test that runs longer than 300 seconds ends the run** with a list of what every thread was doing (P9) | Two lines of `pytest.ini` (6.2) and one hook: pytest takes the limit off once a test has failed (tried), so `conftest.py` sets it again in `pytest_exception_interact` for the rest of that test (`faulthandler.dump_traceback_later`, writing to a copy of the error output made in `pytest_configure`) |
| **F12** | **A run writes nothing into the folder it runs in** (P10) | An empty folder leaves no trace in a fingerprint: `.app_data` and `.pytest_cache` are looked for by name |
| **F13** | **T7's switch lifts only the Outlook block** (P18): with `AET_REAL_OUTLOOK_SMOKE=1` only `tests/test_office_pc_smoke.py` is collected, F4 is not installed, and F1 to F3 and F5 to F12 stay. Any other test file is refused with exit code 4, also one that is named on the command line | pytest does not ask its "ignore" rules about a file that is named (tried: it ran, with Outlook not shut out), so the refusal stands in the hook `pytest_collection_modifyitems` |
| **F14** | **The 82 existing tests still pass, unchanged** except the four of P17 | [Tests] 7: by reading, none has to break, on the conditions of its 7.2 |

**The proof** (the "decoy" check, [Data] 8.4 as corrected by its re-check "Wrong" 1 and "Missing"
C): a made-up data folder with known contents stands in for "the real folder" (put there by the check's
own assignments to the seven names and to the app's log, never with the functions of `fence.py`: a hole in
them would move the made-up folder too, and the proof could not fail); the fence is applied; every way the
app writes or reads its data is exercised through the real classes and the real window; afterwards the
decoy is the same, byte for byte and file for file, and nothing from it has appeared in the window. The
same check is then repeated with a deliberately incomplete fence (only the first of the seven names moved)
and must show the decoy changed: a proof that cannot fail proves nothing.

---

## 8. The helpers under `tests/support/`: their public names

These names are locked, because later parts (written by other clean-slate test writers), Codex's
break-it tests, the tests of sub-phases 1.1 to 1.3 and the practice window all use them. The test
writer may add optional parameters and private helpers. A name here may be changed or removed only
by a ruling written at the end of this plan. The tests import them as `support.<module>` (`tests/` is on
the import path).

### 8.1 `tests/support/constants.py`

Every fixed value the helpers and tests share: the time limits (5 seconds for a wait, 30 seconds for a
hold; the 300 seconds of F11 stand in `pytest.ini`), the name of T7's switch, the marker names, the names
of the made-up files, the titles of the questions and of the boxes at the end of a run (1.2 rewords one of
them). No test file holds a bare number or a repeated text that belongs here (Standard 6). These names are
locked too, because later parts import them: `WAIT_SECONDS` (5), `HOLD_SECONDS` (30), `T7_SWITCH`,
`T7_FILE_NAME`, `T7_SKIP_REASON`, and `TITLE_…` for the title of each box. A later part adds its own names at
the end; none is renamed.

### 8.2 `tests/support/fence.py`

| Name | What it does |
|---|---|
| `refuse_if_real_data_folder_exists() -> None` | F1: raises `RealDataFolderError` with the message for the reader. `conftest.py` calls it in its hook `pytest_configure` and passes the message on as `pytest.UsageError` (exit code 4) |
| `point_data_folder_at(folder: Path) -> None` | Sets the seven `config` names (F2). Creates nothing |
| `reset_app_logger() -> None` | Removes and closes the handlers of the app's logger, then clears its kept copy, in that order ([Data] 3.4) |
| `install_outlook_stand_ins() -> OutlookGate` | F4. Safe to call twice: it gives back the same gate |
| `OutlookGate.use(pretend) -> None`, `OutlookGate.clear() -> None` | Which pretend Outlook is handed out now, or none. A pretend is anything with a method `connect(how: str)`: the gate calls it at every attempt to connect, with the word `EnsureDispatch` or `Dispatch`, and hands the app what it gives back; an error it raises goes to the app. A pretend without `connect` is handed out itself |
| `OutlookGate.breaches -> list[str]` | Every attempt to reach Outlook with no pretend installed, as `EnsureDispatch(Outlook.Application)` |
| `OutlookGate.take_breaches() -> list[str]` | The same, and empties the list. Only a check that provokes a breach on purpose uses it |
| `OutlookBlockedError` | What a refusal raises; a plain `Exception`, so the app's own `except Exception` catches it |
| `install_detect_new_outlook_stand_in() -> list[str]` | F5; returns the list its calls are noted in, each as the module that asked (`core.outlook_sender` or `ui.tab_send`). A call is only noted; it never fails a test. It always answers no. A test that needs a yes puts its own function in the place of `ui.tab_send.detect_new_outlook` with `monkeypatch` |
| `install_program_guard() -> list[str]` | F6; puts a sub-class in the place of `subprocess.Popen` (`subprocess.run` and the others go through it). Returns the list the refused commands are noted in, each as one text (`tasklist`, `explorer /select,"C:/x"`) |
| `fingerprint(folder: Path) -> dict[str, tuple[int, str]]` | For the decoy proof and C2: for every file, its size and a SHA-256 of its bytes, keyed by its path inside the folder. An empty folder leaves no trace in it: where a folder must not appear, the check looks for it by name |
| `apply_practice_fence(folder: Path) -> OutlookGate` | What the practice window calls first of all: F1, F2, the logger, F4 and F5 in one call (P3). `folder` is the data folder itself. It creates nothing |

### 8.3 `tests/support/dialog_guard.py`

| Name | What it does |
|---|---|
| `DialogGuard.install(monkeypatch) -> None` | Puts the guard on the entry points of F7. `conftest.py` calls it once for the whole run when it is loaded (with a small object whose `setattr` is plain assignment), and once more for each test with the test's `monkeypatch` |
| `DialogGuard.answer(title: str, reply, times: int = 1) -> None` | The next box with this exact title gets this reply (`"yes"`, `"no"`, `"cancel"`, `"ok"`, or for an input box the text, confirmed with OK). A reply the box does not offer counts as no answer: the box gets the safe answer and the test fails |
| `DialogGuard.answer_file(title: str, paths: list[Path]) -> None` | The next file, folder or save window with this title returns these paths (the last two take one), written with `/` as Qt's own windows give them. An empty list is a click on Cancel: the window counts as answered and nothing is chosen |
| `DialogGuard.answer_menu(entry: str) -> None` | The next pop-up menu that has this entry: the entry is chosen by its own `trigger()`, as a click would. The menu is noted with kind `menu`, an empty title and its entries as text |
| `DialogGuard.shown -> list[ShownDialog]` | Every box so far, in order: `kind` (`information`, `warning`, `critical`, `question`, `about`, `open file`, `open files`, `folder`, `save file`, `colour`, `dialog`, `menu`), `title`, `text`, `reply`, `was_answered`. For a file or folder window `text` is the place it opens in, exactly as the app hands it over. It is a copy, so that no check can empty it and hide a box nobody answered: for the boxes from some moment on, a check notes `len(guard.shown)` there |
| `DialogGuard.titles() -> list[str]` | The titles alone, in order |
| `DialogGuard.unanswered() -> list[ShownDialog]` | What F7 fails a test for |
| `DialogGuard.take_unanswered() -> list[ShownDialog]` | The same, and forgives them. Only the fence's own checks use it |
| `DialogGuard.unused_answers() -> list[str]` | The titles and menu entries announced that never came: these fail the test too (P23) |

### 8.4 `tests/support/hold.py` and `tests/support/fake_outlook.py`

**`Hold`** is one point at which a worker thread waits until the test lets it go on.

| Name | What it does |
|---|---|
| `Hold.stop_here() -> None` | Called in the worker thread: notes that it got here, then waits. After 30 seconds it goes on by itself, and the end of the test then fails the test and names this hold. Reached in the window's own thread it does not wait, because the test itself would stand still; `wait_until_reached()` then fails and says so |
| `Hold.reached -> bool` | Whether it has got there |
| `Hold.wait_until_reached() -> None` | Called by the test: lets the window work meanwhile, fails after 5 seconds, and then lets the window handle what is still queued, so that the last email's lines are on the screen ([19] re-check M1) |
| `Hold.release() -> None` | The worker goes on. Released before anybody got here, it stops nobody |

**The pretend Outlook** offers everything the app's own send code touches, so that code runs unchanged
([Outlook] 3.2), and records what [Outlook] 3.3 lists. It accepts only the calls the app makes today:
`CreateItem(0)`, for the mailbox `_oleobj_.Invoke(64209, 0, 8, 0, account)`, and no other name on an email.
Anything else raises, so that a wrong call cannot pass for a right one (tried: with a lenient one, a
wrong number for the mailbox went unnoticed).

| Name | What it does |
|---|---|
| `FakeOutlook(accounts: list \| None = None, offline: bool = False)` | A pretend Outlook with these mailboxes, each a pair of name and address; left out: `("Office", "office@example.com")` alone. It keeps a list of its own. `accounts` and `offline` may be changed later |
| `FakeOutlook.connect(how: str)` | Called by the gate at every attempt to connect: waits if a hold is set, then gives back the pretend application or raises the refusal. The app connects afresh for every email ([Outlook] 1.1), so this is called many times in a run |
| `FakeOutlook.connection_threads -> list[int]` | The thread of every attempt to connect, in order (C11) |
| `FakeOutlook.items -> list[FakeMailItem]` | One per email the app created, in order |
| `FakeMailItem` fields | `to`, `cc`, `bcc` (each the exact text, or `NEVER_ASSIGNED`, an object of `support.fake_outlook` that is compared with `is`), `subject`, `html_body`, `body_text` (the letter as a reader sees it, by `plain_text()`, worked out when it is read, never in the worker's thread), `attachments` (a list of dictionaries with the keys `path` as passed, `name`, `refused`, and `content_id` and `data`, the file's bytes, only for a picture of the letter, otherwise `None`), `account` (the address of the mailbox the email was sent from, or `None` if the app never set one or the setting was refused), `send_count`, `display_count` (a refused or still held one counts in neither), `handed_at` (the time of the last one that worked, or `None`), `events` (one word for each step, in order: `account`, `to`, `cc`, `bcc`, `subject`, `html_body`, `file`, `content_id`, `send`, `display`; a refused step has ` refused` behind it, as in `file refused`), `thread_id` (`threading.get_ident()` of the thread that created it) |
| `FakeOutlook.sent_to() -> list[str]`, `.displayed_to() -> list[str]` | The `to` of every item, once for each time it was really sent (or displayed), in the order in which the items were created |
| `FakeOutlook.send_count(to: str) -> int` | How many times the email with exactly this To line was sent |
| `FakeOutlook.refuse(to: str, error: str = "made-up refusal", times: int \| None = None) -> None`, `.accept(to: str) -> None` | `Send()` and `Display()` raise for the email with exactly this To line (`times=None`: always); `accept` ends that one refusal |
| `FakeOutlook.refuse_attachment(name: str) -> None` | `Attachments.Add` raises for a file with this name, capitals ignored; `*` stands for any text, so `"*.png"` refuses a picture of the letter, whose file has a random name each time. It also raises for a file that is not there, as the real Outlook does (P26); nothing ends that but the file itself |
| `FakeOutlook.refuse_connection(error: str = "made-up connection refusal") -> None`, `.allow_connection() -> None` | Both ways to connect (`EnsureDispatch` and `Dispatch`) fail, or work again. During a run this makes every further email fail, because the app connects afresh for each |
| `FakeOutlook.refuse_account(error: str = "made-up mailbox refusal") -> None` | Setting the mailbox raises this text (today: only a warning in the log, G7) |
| `FakeOutlook.accept_everything() -> None` | Ends every refusal above, the connection's too; a file that is not there stays refused |
| `FakeOutlook.hold_send(n: int) -> Hold` | The n-th `Send()` or `Display()` from now waits, whichever run or test email it belongs to; refused ones are counted, emails that never get as far (no address, a file that cannot be attached) are not. While it waits, the email counts as not handed; after `release()` it goes out |
| `FakeOutlook.hold_connection() -> Hold` | The next attempt to connect waits: that of a window that is connecting or, during a run, that of the next email |
| `FakeOutlook.release_holds() -> None` | Lets go every worker it holds or was told to hold. The driver calls it at the end of a test and at a kill |
| `plain_text(html: str) -> str` | A letter as a reader sees it, by the method of P12. Used by `body_text`, `.set_up()`, the golden file and every check that compares a saved letter |

The refusal texts must not contain a word that changes the app's own message ([19] re-check M6; F4).

### 8.5 `tests/support/dummy_office.py` — the made-up office

| Name | What it does |
|---|---|
| `DummyOffice.build(folder: Path, keep: bool = False) -> DummyOffice` | Writes every made-up file of Section 9 into `folder` and returns their places; with `keep=True` a file that is already there stays as it is (the practice window uses this) |
| fields | `folder`; `flow_list`, `other_list`, `golden_list` (workbooks); `flow_folder`, `other_folder`, `golden_folder` (client folders); `notice_file`, `other_notice`, `golden_notice` (the file for everyone of each); `other_profile` (a profile file for the other list's campaign); `flow_clients`, `other_clients`, `golden_clients` (one dict for each client, keyed by heading, in the order of the list and without the blank row, an empty cell as `""`: exactly what `tab_excel.get_data()` holds once the list is loaded, so the place in this list is the row number); for each of the three `…_subject` and `…_body`; `golden_bcc` |
| `DummyOffice.write_list(name: str, headings: list, rows: list, sheet: str = "Clients") -> Path` | One more small workbook in the office's folder; `name` with its ending. The headings stand in row 1, the rows below; `None` in the place of a row leaves it blank, `None` in the place of a value leaves the cell empty. With the name of a list that exists it replaces that workbook, as when the office saves it again |
| `DummyOffice.edit_workbook(workbook: Path, change) -> Path` | What a person does in Excel: opens the workbook with openpyxl, hands it to `change(book)` and saves it in its place. For a second sheet, the sheet in view, merged cells, a cell format, a hidden row or column, and for a change saved while the app has the list |
| `DummyOffice.rewrite_sheet(workbook: Path, change) -> Path` | A copy of the workbook, beside it, with `_rewritten` added to its name, whose first sheet's XML went through `change(xml: str) -> str`: for what openpyxl cannot write (9.4). It fails the test when `change` gives the text back unchanged |
| `DummyOffice.write_files(folder_name: str, names: list[str]) -> Path` | One more client folder with small files of these names (`/` in a name makes a subfolder). No file is empty (a check that needs 0 bytes empties its file itself), and no check assumes a size: it reads the size from the disk |
| `DummyOffice.write_profile(name: str, workbook: Path \| None = None, mapping: dict \| None = None, subject: str = "", body: str = "", universal_bcc: str = "", everyone: list[Path] = [], client_folder: Path \| None = None, recursive: bool = False, enable_static: bool = True, enable_dynamic: bool = True, account: str = "") -> Path` | A profile file in the app's layout ([Data] 4.6), with every key. `mapping` is meant as in `.load_list`; a path or text left out is written as the app writes an empty one |
| `python -m support.dummy_office <folder>` (run from `tests/`) | Writes the same files into a folder you name, for the office-PC checks |

### 8.6 `tests/support/app_harness.py` — the driver of the real window

It drives the real `MainWindow` by the window's own methods and widgets ([Window] 5), never by
private shortcuts that skip the code a click would run, except where this table says so. A name that
announces a box says so, and the test does not announce it a second time. Every path the driver hands to
the app is written with `/`, as Qt gives it; the files the app finds in a client folder come back with `\`
([Outlook] trap 13). A second driver may be started in the same test on the same data folder. Widgets
that no sheet names: on the Excel tab `start_row_spin` and `start_col_spin`; on the Attachments tab
`scan_btn` (Rescan), `recursive_check` (Include subfolders), `folder_input`, `enable_static_check`,
`enable_dynamic_check`. The menu entries have no names and are found by their text. Whether something is
shown is asked with `isHidden()`, because the window itself may not be shown.

**Starting, and getting ready**

| Name | What it does |
|---|---|
| `AppHarness.start(office, outlook, dialogs, monkeypatch, show: bool = False) -> AppHarness` | Builds the window in the fenced data folder with the pretend Outlook in the gate, as `MainWindow()` alone does: not connected, no restore question. The driver's own stand-ins (the pause, the save of the progress file, the reading of a workbook and of a folder) are put in place through the test's `monkeypatch`, so that they and the test's own are undone in the reverse order |
| `.window`, `.send_tab`, `.outlook`, `.dialogs`, `.office` | The real window, its Send tab, and the three helpers |
| `.load_list(workbook: Path, mapping: dict \| None = None, wait: bool = True)` | Loads the workbook as Browse does after its box (also while another load is going, like a file dropped on the tab), waits for the load, then sets the column choices with the app's `set_column_mapping` and checks that the boxes show them (auto-detection is not relied on: [Window] trap 17). `mapping` names only what differs from To = `Email`, Identifier 1 = `Client Code`, nothing else, OR, under the app's keys `to`, `cc`, `bcc`, `identifier`, `identifier2`, `identifier_logic`. Where the app's own guess, the capitals of a heading or the restoring itself matter, a check uses `.browse_list` and `.choose_columns`. `wait=False` only asks for the load and leaves the columns to the app's guess |
| `.compose(subject: str \| None = None, body_html: str \| None = None, universal_bcc: str \| None = None)` | Sets the parts given, the BCC first, and leaves a part that is `None` alone; then waits until the window has taken the letter over ([Window] 5, step 3). A BCC given alone is only typed into its box: nothing takes it over (G4) |
| `.set_attachments(everyone: list[Path] = [], client_folder: Path \| None = None, recursive: bool = False, wait: bool = True)` | The files for everyone become exactly these (`[]`: none; when there were none either, nothing is touched, because the app would send a signal that no click sends). A client folder that is left out stays as it is. Waits until the reading of the folder has ended, whatever the tab then says, unless `wait=False` |
| `.tick(rows: list[int])`, `.tick_all()`, `.ticked() -> list[int]` | `tick`: afterwards exactly these rows are ticked (`[]`: nobody); it clicks the table's own boxes, only those that have to change, and fails the test if it cannot (a search hides rows). After a load everyone is ticked |
| `.open_send_tab()` | Makes the Send tab build its emails; if it is already in front, leaves it and comes back ([Window] trap 14) |
| `.connect_outlook(succeeds: bool = True)` | The connection as the app makes it at start-up, by the Send tab's own `start_outlook_init()` alone (the restore question belongs to `.restart`). Waits until the attempt and its thread have ended, or until it stands at a hold; then Start Sending must be clickable, or with `succeeds=False` (refused or held) must not be |
| `.wait_connection_end()` | Until the attempt to connect has ended, well or badly, its thread included: for after a `release()` |
| `.refresh_mailboxes()` | A click on the Refresh beside "Send from"; if that starts a new attempt to connect, waits for it in the same way as `.connect_outlook` |
| `.choose_mailbox(address: str)` | Picks this mailbox in "Send from"; fails the test if it is not offered |
| `.ready_to_send(which: str = "flow") -> AppHarness` | All of the above for the flow list, for `"other"`, or for one campaign of 9.3, `"golden or"` or `"golden and"` (with its columns, logic and subfolder tick, and the Universal BCC typed before the letter or after it was taken over): everyone ticked, emails ready, Outlook connected (a window that is connected already is left so), the Send tab in front |

**The Send tab**

| Name | What it does |
|---|---|
| `.click_start(answer: str \| None = "yes")`, `.click_resume()`, `.click_retry()`, `.click_cancel()`, `.click_test_email(answer: str \| None = "yes")` | Real clicks. Each first looks whether the button is shown and can be clicked, and if not fails the test with an `AssertionError` that names the button ([19] traps); only then does it announce its question, and click. `answer=None`: no question is expected (nobody ticked, no mailbox). Every test clicks Resume and Retry through these two: when 1.1 makes the app ask first, the answer is announced here, and the checks that only use the buttons need no change |
| `.set_preview_mode(on: bool)` | The tick box |
| `.park_at_pause(k: int) -> Hold` | The run stops in the pause after its k-th email, sent or failed (P8); after the last email there is no pause. Meant is this window's run that is going at the call, its pauses counted from its launch; if none is going, the next run this window launches. It may be called for several pauses of one run. Each waits once, so a second run, of this window or another, goes through |
| `.pauses(worker=None) -> list[int]` | The length in seconds of every pause the newest run (or the one given) has asked for, in order. Nobody waits for them (P8): the driver puts its own function in the place of `OutlookSender._interruptible_sleep`, on the class and as a `staticmethod` ([19] re-check M2) |
| `.worker` | The worker of the newest run; a check that starts a second run keeps the first one from here for `.wait_run_end` ([19] re-check M4). The driver itself keeps every worker it has started, so that none is thrown away while it runs |
| `.wait_run_end(box: str \| None = "Complete", worker=None) -> ShownDialog \| None` | Until that run (the newest, or the one given) has ended, its thread has ended and the window has handled the end. It waits for the thread, not for `is_sending()`, which the end of a second run switches off for both. `box` is the title of the end box that must come; it is announced here, and returned. `None`: nothing is announced here, because no box comes (after Cancel) or because the test announced it before the click. Called straight after the click or `release()` that lets the run end. Fails with a plain message when no run was started, when another box comes instead (both titles are named), or when none comes within 5 seconds |
| `.wait_test_email_end(box: str \| None = "Test Sent") -> ShownDialog \| None` | The same for the test email: until its thread has ended, the window has handled the end and the button can be clicked again |
| `.run_record() -> dict \| None` | What the app has saved about the newest run: `open` (it can still be continued), `planned`, `sent` and `failed` as lists of row numbers, and `account` (the mailbox noted for it); `None` if nothing is saved. It is the one place that knows how a run is saved: from 1.2 on the progress stands in another file, and then this method changes, not the checks (P30). Like `.checkpoint()`, it fails the test if a run is going that does not stand at a hold |
| `.emails() -> list` | The emails the Send tab holds now |
| `.file_names(row: int) -> list[str]` | The names of the files in the email the Send tab holds for this row (found by its row number, not by its position), in the email's order |
| `.status_text() -> str`, `.online_text() -> str` | The Send tab's status line; the line that says whether Outlook is connected |
| `.before_sending() -> list[str]` | The three lines of the Pre-Send Summary: recipients, with attachments, without attachments |
| `.progress_lines() -> list[str]` | The lines of the progress list, without the clock at the front |
| `.progress_history() -> list[str]` | Every line ever written there since the driver was started, also those the app has wiped since, in the same form |
| `.progress_summary() -> str` | The small text of the progress list's own line (`Done: 8/8`) |
| `.buttons() -> dict[str, dict]` | The keys are `start`, `cancel`, `resume`, `retry`, `test`, and for the three boxes of [Send] 3 `mailbox`, `delay`, `preview`. Each holds `shown`, `enabled` and `text` (for `preview`: `ticked` or `unticked`) |
| `.checkpoint() -> dict \| None` | The saved progress file, `None` if there is none. Fails the test if a run is going that does not stand at a hold, because reading the file while it is being written can make a save fail ([19] traps) |
| `.session() -> dict \| None` | The saved session file |
| `.app_log() -> list[str]` | The lines of the app's log of this test as they stand in the file, with time, name and level in front, so a check compares the end of a line; a restart goes on in the same log |

**The other tabs and the menu.** Each of these waits until no workbook and no client folder is being read
any more, the reading threads themselves have ended and the window has taken the results in; a reading
that stands at a hold of the test is waited for only until it has got there. Waiting for the rows alone is
not enough: while the first thread is still ending, the app drops the next request without a word (tried).
Every one that starts a reading has `wait: bool = True`; `wait=False` does not wait at all.

| Name | What it does |
|---|---|
| `.wait_for_reads()` | The same waiting on its own, for after a `release()`. Without it most breaks about a folder reading go unseen (tried) |
| `.wait_for_list(workbook: Path)` | Until this list stands in the window, whatever the client folder is doing |
| `.browse_list(workbook: Path, wait=True)`, `.browse_folder(folder: Path, wait=True)` | The click on Browse… with its file window answered |
| `.refresh_list(wait=True)`, `.apply_start(row: int, column: int = 1, wait=True)` | The Excel tab |
| `.choose_sheet(name: str, wait=True)` | The Worksheet box. Fails the test when the sheet is not offered, or is the one already shown: choosing it again does nothing in the app |
| `.choose_columns(**choices)`, `.columns() -> dict` | Picks headings in the column boxes themselves, as a person does: this exact heading, capitals included (keys as in `.load_list`; `None` is `-- None --`), and OR or AND by its button; fails the test when a heading is not offered. The six choices as they stand now |
| `.validate_emails(box: str) -> ShownDialog` | A click on Validate Emails; `box` is the title of the box that must come; it is announced, and returned |
| `.rescan(wait=True)` | The Rescan button |
| `.switch_files(everyone: bool = True, client_files: bool = True)` | The two tick boxes at the top of the Attachments tab |
| `.test_matching(text: str) -> tuple[str, list[str]]`, `.match_report(path: Path)` | Types a text into Test Matching and clicks Test: the title and the lines of its list. Generate Report into this file, with its boxes announced |
| `.save_ticked_as(name: str)`, `.load_saved_list(name: str)` | Save Selection… on the Recipients tab with this name; choosing that list and Load. A box that must come (`Partial Load`) is announced by the test |
| `.preview(row: int) -> dict` | Opens the Preview tab, chooses the client of this row and returns what the tab shows: `to`, `subject`, `body_text`, `files` (the lines of the list) and `every_text` (every text on the tab) |
| `.new_session(answer: str = "yes")`, `.save_session()` | The File menu |
| `.load_profile(path: Path, answer: str \| None = "yes", wait=True)`, `.save_profile(path: Path)` | The Profile menu. Load announces the file window, `Load Profile?` with this answer and, for `"yes"`, `Profile Loaded`; `answer=None` announces neither question, for a file that is no profile. Every other box is announced by the test beforehand. With `wait=True` the driver holds the workbook back until the folder has been read: the app reads both at once, and which ends first decides today whether the clients get their own files (G50; tried: 2 to 5 of 5 clients had theirs, by chance). The checks of that fault use `wait=False` with the two holds below. Save announces `Profile Saved` |
| `.fire_auto_save()` | Makes the window's own three-minute timer fire now, through the timer's own signal (`auto_save_manager._timer.timeout.emit()`), never by calling the function behind it: otherwise a timer that is joined to nothing would go unnoticed |
| `.hold_next_load() -> Hold`, `.hold_next_scan(after_files: int = 0) -> Hold` | The next reading of a workbook waits before anything of it is read, whichever way it was asked for. The next reading of a client folder waits when that many files have been taken in (at the end, if the folder has fewer): it has begun, so the app has already emptied its old list and answers. The place to do it is the name `core.attachment_matcher.scan_directory`, which hands out the files one by one. Only that one reading waits |
| `.bottom_line() -> str` | The line at the bottom of the window as it stands now (most of these texts vanish after 4 seconds) |
| `.set_up() -> dict` | Everything a person has set up, read from the window itself: list and rows, the six column choices, subject, letter (`plain_text()`), Universal BCC, files for everyone, the Folder box, subfolder tick, both switches, ticks |
| `.threads(work: str) -> list[int]` | In which thread each `"workbook"` and each `"folder"` was read, each `"connection"` made and each `"email"` put together, in order (C11) |

**Ends and stories**

| Name | What it does |
|---|---|
| `.close_normally(answer: str = "yes") -> bool` | `close()`; during a run its question `Sending in Progress` is announced with this answer. `False` if the window stayed. Otherwise the program is over ([Window] 4.1 a): the timers are stopped, a run or reading still going is cut off, every thread is waited for, and the window handles the rest. A check of what closing does to a run (G10) calls `.window.close()` itself |
| `.restart(restore: str \| None = "yes") -> AppHarness` | Closes normally, then a new driver with a new window on the same data folder, started as `main.py` starts it ([Window] 4.1 b): shown, then `start_background_init()`. `restore` announces the answer to the restore question, which on version 1.8.0 comes after every normal close, even of an untouched app (G115); `None` when it must not come. Any other box of a restore is announced by the test beforehand. Comes back when the question is answered, every reading has ended (or stands at a hold), the saved choices are applied, and the attempt to connect has ended or stands at a hold. A hold nobody has reached yet stays in force for the new window |
| `.kill_and_restart(restore: str \| None = None) -> AppHarness` | The app "dies": no close and no question. From that moment the old window's threads write and show nothing any more (cut off from the window, their files turned away from the data folder), and they are waited for. The saved files stay byte for byte as they were, the log aside. Then a new window, as in `.restart` ([Window] 4.1 c; [19] 1.6, point 3) |
| `.run_cancelled_after(k: int = 2)`, `.run_stopped_by_three_failures(rows=(2, 3, 4))`, `.run_with_failures(rows=(1, 4))` | The three standard starts of [19] 1.7 (S-CANCEL2, S-STOP3, S-ERRORS2). `rows` are row numbers of the list. The refusals stay until `outlook.accept_everything()`. The first also works with Preview mode on, and with clients that are refused |
| `.fail_progress_saves(on: bool, times: int \| None = None)` | A save of the progress file fails while this is on, for every window of the test; every other save works ([Window] 6.5; [19] 1.6, point 4). With `times=1` only the next one fails, which is the one the click on Start makes. The switch itself is a small class in the same file, `ProgressSaveSwitch` (`.fails`, `.put_back()`), which the practice window uses as well, because it has no driver |
| `.finish() -> None` | The end of the test, as described below. The `app` fixture calls it; it may be called earlier or twice. Finishes every driver of this test, the newest first |

**An email in hand when the app ends.** An email held inside `Send()` when the window is closed or "dies"
counts as taken by Outlook: the pretend Outlook notes it as sent, while the saved files do not know it.
Nothing after it is handed over. At the end of a test (`.finish()`) it is not handed.

**The end of a test** (`.finish()`). For every window it built, the newest first, the driver stops the
auto-save timer and the window's small timers; cancels every run still going and cuts every worker off
from its window, so that nothing it still does can open a box; only then lets every held worker go, its
own holds and those of the pretend Outlook, also a worker that only now comes to its hold; and waits for
every thread. All this happens before the fence checks its records ([Window] 4.1). The order matters: a run
let go first can reach its end before it is cancelled, and its box `Complete` would then fail the test (tried:
on a busy PC ten times out of ten).

### 8.7 The fixtures of `tests/conftest.py`

`qapp` and `wait_until` stay as they are. New, and locked like the names above:

| Fixture | What a test gets |
|---|---|
| the fence itself | Runs for every test without being asked for: F2 to F10 (of F4: the stand-ins stand for the whole run, and their breaches are looked at after each test) |
| `run_folder` | The temporary folder of the whole run. The folder used between two tests and every test's own folder (F3) lie in it |
| `data_folder` | This test's own data folder. It exists and is empty when the test starts; its subfolders are made by the app |
| `dialogs` | The `DialogGuard` of this test |
| `gate`, `programs`, `new_outlook_calls` | The `OutlookGate`, and the lists of F6 and F5 (emptied for each test) |
| `outlook` | A new `FakeOutlook`, already in the gate; at the end of the test its holds are let go (`release_holds()`) and it is taken out |
| `office` | A new `DummyOffice` in the folder `office` of the test's `tmp_path` |
| `app` | A started `AppHarness` with the three above and the test's own `monkeypatch`; `.finish()` at the end of the test |

`conftest.py` also holds these hooks of pytest: `pytest_configure` (F1; the copy of the error output for F11),
`pytest_collection_modifyitems` (F13; a marker without `gap` and `closes_in` ends the run: P34),
`pytest_report_collectionfinish` (the list of P34), `pytest_runtest_call` (F9) and `pytest_exception_interact`
(F11).

### 8.8 `tests/support/small_copy.py`

| Name | What it does |
|---|---|
| `SmallCopy.make(folder: Path, inner_tests: dict[str, str], with_data_folder: bool = False) -> SmallCopy` | A copy of the app's own files, `pytest.ini`, `tests/conftest.py`, `tests/support/` and, once it exists, `tests/manual/` in a temporary folder, with only these files added to its `tests/` (the name and the text). At its top it also writes the two small files of P35, so that nothing started there reaches the real Outlook, whatever a switch or a break does |
| `SmallCopy.folder`, `SmallCopy.temp_folder` | Where the copy is; and a folder beside it that is `TEMP` and `TMP` for every program started in the copy |
| `SmallCopy.run(*options: str, switches: dict[str, str] \| None = None, time_limit: float = 60) -> CopyRun` | A whole test run in it, as a program of its own, without T7's switch and without the PC's own `PYTEST_…` settings unless `switches` gives them. A program still running after `time_limit` is ended, and its `exit_code` is `None` |
| `SmallCopy.run_program(*arguments: str, switches: dict[str, str] \| None = None, time_limit: float = 60) -> CopyRun` | The same for another program: Python with these arguments (`tests/manual/practice_window.py --check`); `outcomes` stays empty |
| `CopyRun` fields | `exit_code` (`None`: ended by the time limit), `output`, `outcomes` (by the name of the inner test, without its file: `.word`, which is `"passed"`, `"failed"` or `"skipped"`, and `.message`; an error before or after the test's body counts as failed; empty when the run died), `new_files` (what the run left in the copy, `__pycache__` aside) |

---

## 9. The made-up office (test data)

Made-up clients only: `example.com`, `example.org` and `example.net` addresses (reserved for
examples, so no real mailbox can ever be reached), made-up names, made-up client codes. One
exception: the misspelt `asha@gmial.com` in `test_validate_emails_button` (10.8), which rule R3 needs;
that check never opens the Send tab, so the address is only looked at, never handed over. Every file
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
- Subject and letter, each on one line, to be copied exactly:

~~~text
GST return for {Client Name}
<p>Dear {Client Name},</p><p>Your return is attached. Client code: {Client Code}.</p>
~~~

- Mailbox of the pretend Outlook: `Office` / `office@example.com`.

### 9.2 The other list (for "another list is loaded")

`clients_other.xlsx`, same sheet name and headings, **five** rows, so that a wrong number in a question
can be seen (8 against 5: G48):

| Row | Client Code | Client Name | Email |
|---|---|---|---|
| 0 | 301 | Indus Mills | indus@example.org |
| 1 | 302 | Jaya Prints | jaya@example.org |
| 2 | 303 | Kiran Tools | kiran@example.org |
| 3 | 304 | Lotus Papers | lotus@example.org |
| 4 | 305 | Mohan Cables | mohan@example.org |

- Client folder `other_files/`: `301_Audit.pdf` to `305_Audit.pdf`. File for everyone:
  `Audit_Checklist.pdf`.
- Subject and letter, each on one line:

~~~text
Audit papers for {Client Name}
<p>Dear {Client Name},</p><p>Please send the audit papers. Client code: {Client Code}.</p>
~~~

- `audit.json`: a profile of the app's own layout that names all of this, with no Universal BCC.

### 9.3 The golden list (for the emails themselves)

`clients_golden.xlsx`, one sheet `Clients`, headings in row 1. "–" is an empty cell. One row of the sheet
is wholly blank on purpose: Excel's row 6, between Deepak and Eshan. The app skips it, so Eshan is
row 4 as the app counts:

| Row (as the app counts) | Client Code | Client Name | Email | CC | BCC | Return Type | Amount | Rate | Due Date | Remark | What it settles |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 0 | 101 | Asha Traders | asha@example.com | – | – | GSTR3B | 150000 | 0.18 | 20-04-2026 | first reminder | A plain client; a code that may stand inside other names (R22, G11); numbers and dates (R17, G32) |
| 1 | 1010 | Bharat & Sons <Exports> | bharat@example.com | accounts@example.com | – | GSTR3B | 1234.56 | 0.05 | 20-04-2026 | – | The longer code; CC; a name with signs that mean something in a letter's code (R19, G33); an empty cell |
| 2 | 202 | Chandra Motors | chandra@example.com ; chandra.two@example.com; | – | records@example.com | GSTR1 | 0 | 0.12 | 20-04-2026 | – | Two addresses with ";" (R2); a BCC that is already the Universal BCC (R6); the number 0 |
| 3 | 303 | Deepak Textiles | deepak@example.com, deepak.two@example.com | – | Records@example.com | GSTR3B | 99.5 | 0.28 | 20-04-2026 | – | Two addresses with "," (R2); a BCC that differs from the Universal BCC only in a capital (R6) |
| 4 | 404 | Eshan Foods | – | – | – | GSTR3B | 10 | 0.18 | 20-04-2026 | – | No address; the first client after the blank row (R12) |
| 5 | 505 | Farida Exports | farida@example.com | farida.cc@example.com; farida.two@example.com | – | – | 20 | 0.18 | 20-04-2026 | – | Two CC addresses; no Return Type (R23, G12) |
| 6 | abc77 (text) | Gopal Agencies | gopal@example.com | – | – | GSTR1 | 30 | 0.18 | 20-04-2026 | – | Small letters in the code, capitals in the file name (R22) |
| 7 | 606 | Harsha Pharma | harsha@example.com | – | – | GSTR3B | 40 | 0.18 | 20-04-2026 | – | No file in the folder |
| 8 | – | Isha Stores | isha@example.com | – | – | GSTR1 | 50 | 0.18 | 20-04-2026 | – | No code (R23, G12) |
| 9 | 707 | Jaya Mills | asha@example.com | – | – | GSTR3B | 60 | 0.18 | 20-04-2026 | – | The same address as row 0 (G9) |

The dates are real Excel dates; every number is written as a number, 101 as a whole number. Three
columns carry the cell formats staff use: `Amount` `#,##0.00`, `Rate` `0%`, `Due Date` `DD-MM-YYYY`. So Excel
shows 150,000.00, 18% and 20-04-2026, while the emails say what is stored (R17, G32).

- **Client folder** `golden_files/`: `101_GSTR3B.pdf`, `1010_GSTR3B.pdf`, `202_GSTR1.pdf`,
  `303_GSTR3B.pdf`, `404_GSTR3B.pdf`, `505_GSTR3B.pdf`, `505_GSTR1.pdf`, `ABC77_GSTR1.PDF`,
  `707_GSTR3B.pdf`, `Challan_20261010.pdf`, `old/101_GSTR3B_2025.pdf`, `303/GSTR3B_summary.pdf` (a file in
  a folder named after a code, whose own name holds only the Return Type).
- **File for everyone:** `Golden_Notice.pdf`. **Universal BCC:** `records@example.com`.
- **Subject and letter** (R16, R5, R18, G31), each on one line, to be copied exactly:

~~~text
{Return Type} for {Client Name} - Rs. {Amount}
<p>Dear {Client Name},</p><p>Amount {Amount}, rate {Rate}, due {Due Date}. Code {Client Code}.</p><p>[{client name}] [{ Client Name }] [{Remark}] [{NoSuchColumn}]</p>
~~~

- **Two campaigns** on this list, each with To = `Email`, CC = `CC`, BCC = `BCC`, Identifier 1 =
  `Client Code`, both switches on, everyone ticked:

| Campaign | Identifier 2 | Match logic | Subfolders | Universal BCC |
|---|---|---|---|---|
| `or` | none | OR | not ticked | typed before the letter |
| `and` | `Return Type` | AND | ticked | typed after the letter has been taken over (G4) |

**The golden file** `tests/golden/emails_v1_8_0.json` (P28) is one object with two keys, `or` and `and`. Each
holds a list of ten entries, one for each client, in the order of the list. An entry has exactly these
fields:

| Field | What stands in it |
|---|---|
| `row` | The position in the list, 0 to 9 |
| `outcome` | `"handed"`, or the reason the app gives for a client who got no email |
| `to`, `cc`, `bcc` | The exact text handed over. Several addresses are joined with `; ` (a semicolon and one space); a client's own BCC comes before the Universal BCC. `null` when the app never set the field |
| `subject` | The exact text, nothing trimmed or tidied |
| `body_text` | The letter as a reader sees it (P12): the letter above with the client's values put in, given as HTML to Qt's own document (`QTextDocument.setHtml()`), and its `toPlainText()` |
| `everyone` | The names of the files for everyone, in order; they are the first attachments |
| `client_files` | The names of the client's own files, without folders, in the order of Python's `sorted()`, because the app does not sort them itself |

For a client who got no email, `to` to `body_text` are `null` and the two lists are empty.

### 9.4 Small lists for single checks

Each check builds the small workbook or folder its row in Section 10 describes, with `write_list`,
`edit_workbook`, `rewrite_sheet` and `write_files` (8.5). Three are used more than once:

**(a) Three clients for C7.** Headings `Client Code`, `Return Type`, `Client Name`, `Email`; clients 201
/ GSTR3B, 202 / GSTR1, 203 / no Return Type; folder with `201_GSTR3B.pdf`, `201_GSTR1.pdf`,
`202_GSTR1.pdf`, `203_GSTR3B.pdf`; the notice `Office_Notice.pdf`. What each must get:

| Choice | 201 | 202 | 203 |
|---|---|---|---|
| OR, Client Code only | notice, 201_GSTR3B, 201_GSTR1 | notice, 202_GSTR1 | notice, 203_GSTR3B |
| OR, both codes | notice, 201_GSTR3B, 201_GSTR1, 203_GSTR3B | notice, 202_GSTR1, 201_GSTR1 | notice, 203_GSTR3B |
| AND, both codes | notice, 201_GSTR3B | notice, 202_GSTR1 | notice, 203_GSTR3B |
| OR, Client Code only, files for everyone off | 201_GSTR3B, 201_GSTR1 | 202_GSTR1 | 203_GSTR3B |
| OR, Client Code only, client files off (files for everyone on) | notice | notice | notice |
| OR, Client Code only, both off | nothing | nothing | nothing |

The notice always comes first; the client's own files are compared sorted, because the app does not
sort them.

**(b) Two sheets.** `two_sheets.xlsx`: the sheets `Clients`, first and in view, and `Second`, both with the
headings `Client Code`, `Client Name`, `Accounts Email`, `Email`, `Return Type` in row 1 (so that the app
guesses To = `Accounts Email`, which is wrong on purpose). `Clients`: 201 Asha Traders, 202 Bharat
Steels, 203 Chandra Motors with their addresses of 9.1. `Second`: 301 Indus Mills, 302 Jaya Prints with
their addresses of 9.2. `Accounts Email` is `accounts.201@example.net` and so on; `Return Type` is `GSTR1`
everywhere. And `months.xlsx`: `Jan` (201 Asha Traders) and behind it `Feb` (301 Indus Mills), headings
`Client Code`, `Client Name`, `Email`, saved with `Feb` in view.

**(c) Headings below the first row.** `lower.xlsx`, sheet `Clients`: A1 holds the title `Reminders 2026`,
row 2 is empty, row 3 holds `Client Code`, `Client Name`, `Email` from column B on (A3 is empty), below them
stand clients 201 to 203, with the remark `call first` in column A of each. A second sheet, `Second`, is
laid out the same way, with the title `Reminders 2027` and clients 301 and 302.

What `write_list` cannot do (a second sheet, the sheet in view, merged cells, a cell format, a hidden row
or column, a later change) is done with `edit_workbook`. Two things openpyxl cannot write at all are made
with `rewrite_sheet`: a formula with its saved result (`<c r="D2"
t="str"><f>TEXT(A2,"000")</f><v>001</v></c>`) and a wrong used-range note (`<dimension ref="A1:C4"/>`). The
old text is found by a pattern, never letter by letter: openpyxl writes `<v></v>` and `"A1:C9"/>` where the
package `lxml` is installed, and `<v />` and `"A1:C9" />` where it is not. An error cell needs nothing:
openpyxl itself marks a cell that holds the text `#N/A` as an error.

---

## 10. The checks, file by file

### 10.1 How to read the tables

- **One row is one check**, and its name is fixed. `[a, b]` after a name lists its variants (one
  pytest parameter each). The test writer may add checks. None is dropped, renamed or weakened
  without a ruling written at the end of this plan.
- **Office ready** means `app.ready_to_send()`: the flow list loaded and mapped, all eight clients
  ticked, the letter written, the notice for everyone and the client folder in place, Outlook
  connected, the Send tab in front.
- **S-CANCEL2, S-STOP3, S-ERRORS2** are the three standard starts of [19] 1.7 (`run_cancelled_after(2)`,
  `run_stopped_by_three_failures()`, `run_with_failures()`). Their full end state is checked once, in
  10.4; every other check only uses them.
- **Restart with Yes** or **with No** means `restart()`: the window is closed normally, a new one is
  started on the same data folder, and `Restore Previous Session?` is answered so. Where a row gives no
  answer, it is No. **Send tab** as a step means `open_send_tab()`.
- **Row** is the position in the loaded list, counted from 0. **Handed** means handed to the pretend
  Outlook with `Send()`; **displayed** means `Display()`.
- **Record** means what the app has saved about the run, read through `app.run_record()` (8.6): open (it
  can be continued) or closed; planned, sent and failed as row numbers. Only the full run and the three
  standard starts in 10.4, and the second case of `test_today_g71_first_save_fails`, look into the
  progress file itself; every other row that speaks of "the file" or `sending_account` reads the record.
  So 1.2, which saves a run in another file, changes one method and these few checks, not every check.
- **No question** means: no box opens between the click and the first email.
- **Kept, put back, reset.** Where a row says that a choice is kept or put back, the check first sets it to
  something the app would not choose by itself. Where it says that something is back at the app's guess,
  the check first sets it to something else and looks that it stood there. Otherwise the check could not
  fail (tried: that is how seven checks of this plan's first draft were blind).
- **Texts.** A text in the tables is exact. Where a row points to a sheet ("[Send] 2.5, no. 9"), the
  text there is meant. Special characters (`—`, `…`, `✓`, `⚠`, `↻`) are copied from the app's source,
  never typed anew. Where `…` stands at the beginning or the end of a text and the sheet shows no such
  character there, it stands for words left out: the check then compares the whole text as the sheet
  gives it. Lines of the progress list are compared without the clock in front.
- **Boxes.** Every box that must come is announced to the guard (F7), and one that was announced and
  never came fails its test (P23). So "box X" in a row means: exactly this box, and no other. The titles
  of the boxes at the end of a run stand in `constants.py`, because 1.2 rewords one of them.
- **Writes down** names the rule (R), the contract (C), the gap (G), the feature of the audit's Section 3
  (always written "feature F17") or the office's decision the check describes. F with a number alone is
  always a requirement of the fence (Section 7).
- **Pins.** A row with **pin** carries the marker `pins_today(gap="G2", closes_in="1.1")`, always written with
  both names; what `closes_in` may say is in P22. One marker holds one gap: a check that writes down
  several carries one marker for each. Where only some variants are a pin, or each pins another gap or
  closes at another time, the marker stands on the variant (`pytest.param(…, marks=…)`). Where only a part
  of one check is a pin, the whole check carries it.
- **The break** is the one small change, made in a throwaway copy, that must turn the check red
  (Section 11). Line numbers are those of version 1.8.0. The matching rules stand twice in
  `core/email_builder.py`: lines 265 to 287 for the email, 421 to 450 for Preview; a break named in the
  first place is made there only. Every row and its break were tried on version 1.8.0 on 26-12-2026
  (16.2).

### 10.2 Part A: `tests/test_safety_net_fence.py`

A check of the fence often needs a whole run of its own, because it has to see that run stop, fail or
stay clean. Such a check starts one in a **small copy** (8.8). The rows marked *misbehaving* share one
such run: its inner tests each do one thing wrong, and the checks read what became of each. Two checks
need the PC's temporary folder to lie outside the project, as it does on every ordinary PC.

| Check | What is done | What must be seen | Writes down | The break (in the fence) |
|---|---|---|---|---|
| `test_run_refuses_to_start_beside_a_data_folder` | A run in a small copy that holds a made-up `.app_data` with one file | Exit code 4; the output holds the refusal, which names the folder and tells the reader to use the second working copy; no inner test ran; the made-up folder has the same fingerprint | F1 | Take the call of `refuse_if_real_data_folder_exists()` out of `conftest.py` |
| `test_run_leaves_nothing_in_its_folder` | A run in a small copy without that folder; the inner test builds the main window, saves a session and sends one email through the Send tab, to a few lines of pretend Outlook written in the inner test itself (the pretend Outlook of 8.4 comes only in part B) | Exit code 0 and the inner test passed; the files of the copy are the same before and after, `__pycache__` aside; there is no folder `.app_data` and no folder `.pytest_cache` (looked for by name: an empty folder leaves no trace in a fingerprint) | F2, F12 | Leave `LOGS_DIR` out of `point_data_folder_at`; and, separately, take `-p no:cacheprovider` out of `pytest.ini` |
| `test_every_saved_file_lies_in_the_tests_own_folder` | Build the main window; save a session, a saved list, a template, a preference; send one email through the Send tab to the same small pretend Outlook as above | The seven names of F2 are `Path`s, `USER_DATA_DIR` is `data_folder` and the other six lie inside it; so do the five copied paths ([Data] 8.4, step 5); `data_folder` holds exactly the session, the list, the template, `preferences.json`, the progress file and `logs/app.log`; there is no `.app_data` beside `config.py`; `data_folder` is not inside `tmp_path` and not inside the project | F2, F3 | Leave `TEMPLATES_DIR` out. This break leaves a data folder in the throwaway copy: delete it before the next run there, which F1 would refuse |
| `test_between_tests_the_names_never_point_beside_the_code` | As the last thing this test does: undo every patch of it by hand (`monkeypatch.undo()`), then read the seven names | All lie in `run_folder` (8.7), none in the project folder | F2 | Set the names only in the per-test fixture, through `monkeypatch`, not at load |
| `test_each_test_starts_with_an_empty_data_folder[first, second]` | The same body twice: look into the data folder, then write a session, a progress file, a list, a template, a preference and one marker line in the log | Both times no file is there at the start, and at the end the log holds the marker once | F3 | Use one data folder for the whole run |
| `test_outlook_is_refused_and_noted_without_a_pretend` | `OutlookSender().initialize()` with nothing in the gate; then `pythoncom.CoInitialize()` alone | `(False, "Failed to connect to Outlook: " + the refusal)`; the refusal changes none of the app's other messages: `friendly_send_error(refusal)` is `"Error: " + refusal`; `gate.take_breaches()` returns `EnsureDispatch(Outlook.Application)` and then `Dispatch(Outlook.Application)`, nothing else; `CoInitialize` adds nothing | F4 | Let `Dispatch` refuse without noting it; and, separately, put `server unavailable` into the refusal |
| `test_swallowed_outlook_attempt_fails_its_test` | *Misbehaving*: an inner test calls `initialize()` and ignores the result | That inner test is reported as failed, and the report names `EnsureDispatch` | F4 | Do not look at the breaches after a test |
| `test_swallowed_program_start_fails_its_test` | *Misbehaving*: an inner test starts `tasklist` and catches the `OSError` itself | That inner test is reported as failed, naming `tasklist` | F6 | Do not look at the refused programs after a test |
| `test_unanswered_question_gets_no_and_fails_its_test` | *Misbehaving*: a small list is loaded; the menu entry File › New Session is triggered and nobody answers; the inner test then prints how many rows are loaded | That inner test is reported as failed, naming `New Session?`; the printed line in the output of the run still gives the full number of rows (the answer was No); the inner tests after it ran | F7 | Answer Yes when nobody answers |
| `test_unanswered_file_chooser_fails_its_test` | *Misbehaving*: Browse… on the Excel tab | Failed, naming `Select Excel File`; nothing was loaded | F7 | Do not note file choosers |
| `test_box_that_never_came_fails_its_test` | *Misbehaving*: an inner test announces `Complete` and ends | Failed, naming `Complete` | P23 | Do not look at the unused answers |
| `test_error_inside_a_button_fails_only_its_test` | *Misbehaving*: a click on a button whose handler raises a made-up error | Failed, naming the error; the inner tests after it ran | F8 | Do not hold `sys.excepthook` (the whole run then dies: spike SP2) |
| `test_error_in_a_worker_thread_fails_only_its_test` | *Misbehaving*: a `QThread` and a plain Python thread that each raise | Failed, naming both errors; the inner tests after it ran | F8 | Do not hold `threading.excepthook` |
| `test_late_result_meets_the_tests_own_stand_in` | *Misbehaving*: an inner test puts its own function in the place of `ui.tab_send.show_info`, sends the test email, waits for the worker's thread and ends before the window has handled the result. The tab it uses comes from a fixture or is kept in a list of the file: as a mere local variable it goes away with the test, and the late result with it | That inner test passed; the next inner test finds that the function was called exactly once, with `Test Sent`, and sees no box itself | F9 | Do not let the window work before the test's stand-ins are taken away |
| `test_run_goes_on_after_every_misbehaving_test` | *Misbehaving*: the last inner test is harmless | It passed, and every inner test has a result | F4 to F9 | As for the button |
| `test_other_programs_are_refused_and_noted` | `subprocess.run(["tasklist"])`, `subprocess.Popen('explorer /select,"C:/x"')`, and a harmless program (`sys.executable -c "print(1)"`, its output caught). At its end the check empties the list itself (`programs.clear()`), because a refused program that is still noted fails its test | The first two raise `OSError`, and `programs` is exactly `tasklist` and `explorer /select,"C:/x"`, each once; the third runs and gives `1` | F6 | Let `tasklist` through. Not `explorer`: that break would open a real Explorer window on the PC |
| `test_new_outlook_check_never_runs_for_real` | `start_outlook_init()` with nothing in the gate; wait for the label and for the end of the thread; at the end take the two breaches with `gate.take_breaches()`, otherwise F4 fails this check | `online_label` is `⚠ Outlook not available — click Refresh to retry`; `new_outlook_calls` holds exactly one call, from `ui.tab_send`; `programs` is empty; no box | F5 | Replace the name only in `core.outlook_sender` (the real function then runs; F6 refuses its `tasklist`) |
| `test_every_way_to_open_a_box_is_guarded[information, warning, critical, question, about, getOpenFileName, getOpenFileNames, getExistingDirectory, getSaveFileName, getColor, QDialog.exec_, QDialog.exec, QMenu.exec_, QMenu.exec]` | Each entry point of F7 is called once with ordinary arguments, unanswered | It returns at once with the safe answer in the right shape ([Tests] trap 13): OK for the three boxes with one button, No for a Yes/No question, nothing for About, `("", "")`, `([], "")`, `""` and `("", "")` for the four choosers, a colour that is not valid, `QDialog.Rejected`, nothing for a menu; it is noted once with kind, title and text (a colour chooser has no text); `take_unanswered()` returns it | F7 | Do not note menus. (Leaving the guard off `QMenu.exec_` altogether opens a real menu, which blocks: run that break only with `-o faulthandler_timeout=8`) |
| `test_answers_go_to_the_box_with_that_title` | Announced: A gets Yes, A gets No, B gets Cancel. Then B, A, A and A again are opened, each a question with Yes, No and Cancel | The replies are Cancel, Yes, No; the last A gets the safe answer and is noted as unanswered | F7 | Hand out answers in order, whatever the title |
| `test_a_reply_the_box_does_not_offer_is_no_answer` | `ok` is announced for `Confirm Send`; then a Yes/No question with that title is opened | The answer is No, and the box is noted as unanswered | F7 | Take any announced reply (the app then takes `ok` as No, and a check that expects "nothing handed" passes for the wrong reason) |
| `test_a_test_that_undoes_its_patches_still_has_a_guard` | `monkeypatch.undo()`, then a Yes/No question | It gets No and is noted by the guard of the whole run | F7 | Do not install the guard of the whole run (the message box then ends the whole run) |
| `test_temporary_files_and_theme_do_not_leak[first, second]` | The same body twice: write a temporary file, register a theme manager and apply its light theme | At the start there is no theme manager, no style sheet on the shared application and no temporary file; `tempfile.gettempdir()` lies in the test's own folder (F3); `tmp_path` does not lie in `run_folder` (8.7) | F10, P25 | Do not reset the theme manager; separately, leave the style sheet in place; separately, do not let pytest choose its own folder first (P25) |
| `test_stuck_test_ends_the_run_with_a_list_of_threads` | A run in a small copy with `-o faulthandler_timeout=2`, whose second inner test sleeps 60 seconds | The run ends by itself within 20 seconds with an exit code that is not 0; after the word `Timeout` the output names the inner test's file (its name stands in the progress lines anyway, so before that word it proves nothing) | F11 | Take `faulthandler_exit_on_timeout` out of `pytest.ini` |
| `test_stuck_end_after_a_failure_ends_the_run_too` | A run in a small copy with `-o faulthandler_timeout=2`; the inner test fails, and the end of its fixture then sleeps 60 seconds | The run ends by itself within 20 seconds with an exit code that is not 0, and after the word `Timeout` the output names the inner test's file | F11 | Take the hook `pytest_exception_interact` out |
| `test_t7_switch_lifts_only_the_outlook_block[on, off]` | A run in a small copy with two inner files: a made-up `tests/test_office_pc_smoke.py` that only writes down what is in place, and a harmless second one; once with the switch on, once with it off. Nothing calls Outlook: whether the look-alikes are there is looked up in `sys.modules` | On: only the T7 file is collected and the Outlook look-alikes are not in place; the data names, the box guard, F5, F6 and the time limit are. Off: both files are collected and the look-alikes are in place too | F13 | Lift the data fence together with the Outlook block |
| `test_with_t7s_switch_on_no_other_file_runs` | A run in a small copy with the switch on and another test file named on the command line (`pytest tests/test_other.py`) | Exit code 4 and a message that names the switch `AET_REAL_OUTLOOK_SMOKE`; no inner test ran | F13 | Leave the refusal out of the hook `pytest_collection_modifyitems` (the inner test then runs with Outlook not shut out) |
| `test_decoy_data_folder_stays_untouched` | The proof of Section 7. The check itself puts a made-up data folder in the place of the real one: with seven assignments of its own to `config`, and by letting the app's log open `logs/app.log` there; never with the functions of `fence.py` (with them, a hole in `point_data_folder_at` moves the decoy too and the check stays green: tried). Then the fence is applied (`reset_app_logger()`, `point_data_folder_at(data_folder)`), and every way of saving and reading is used through the real classes and the real window ([Data] 8.4, corrected by its re-check "Wrong" 1 and "Missing" C) | The decoy has the same fingerprint; straight after the window is built nothing of the decoy shows in it (no `DECOY TEMPLATE`, no `DECOY LIST (…)`, no saved session, no unfinished run, no saved window size) | F2, F3; T1 of the bug hunt's notes | In `point_data_folder_at` move only `USER_DATA_DIR`; and, separately, leave the log's handlers open in `reset_app_logger()` |
| `test_fence_with_a_hole_is_caught` | The same, but of the seven names the check moves only `config.USER_DATA_DIR` | The decoy has changed: straight after the window is built its `logs/app.log`, and in the end also the progress file, the session file and `preferences.json` | F2 | Move all seven names: this check must then fail |
| `test_list_of_marked_checks_says_what_closes_them` | A run in a small copy with three marked inner tests (closes in `1.2`, `1.1`, `Change 7`) and `-m pins_today --collect-only`; a second one with a marker that has no `closes_in` | Three lines in the output, sorted by what closes them, each `closes in <closes_in> \| <gap> \| <check>`; the second run ends with an error that names the test | P13, P22 | Leave the lines out |

**Two existing tests are corrected in part A** (note T3; P17): see 10.13.

### 10.3 Part B: `tests/test_safety_net_support.py` (the helpers prove themselves)

| Check | What is done | What must be seen | The break (in the helper) |
|---|---|---|---|
| `test_pretend_outlook_notes_everything_in_order` | Through the app's own `OutlookSender`, connected, the second of two mailboxes chosen: one email with two To addresses, CC, BCC and two files; one without CC and BCC, sent from a thread of its own; one only displayed; one with a small picture in the letter and one file | Four items, one for each, every field as handed; `body_text` is the letter without any code; `account` is `second@example.com`. The `events` are `account, to, cc, bcc, subject, html_body, file, file, send`; then `account, to, subject, html_body, send`; then the same ending in `display`; then `account, to, subject, file, content_id, html_body, file, send`. For the second, `cc` and `bcc` are `NEVER_ASSIGNED` and `thread_id` is the other thread's. The picture's `content_id` and `data` are noted. `sent_to()` names the first, second and fourth, `displayed_to()` the third | Return the same item from every `CreateItem`; and, separately, note always the window's own thread |
| `test_pretend_outlook_refuses_what_it_is_told_to[address, once, file, missing file, mailbox, connection]` | Each `refuse…` of 8.4, for the address on displaying as well as on sending; an attachment path that does not exist | The refusal reaches the app: `(False, "Error: made-up refusal")`; `(False, "Not sent - could not attach: two.pdf (file may be open, moved, or renamed)")`; the warning `Could not set sender account: made-up mailbox refusal` in the log, with the email sent and `account` `None`; `(False, "Failed to connect to Outlook: made-up connection refusal")` for a new connection and `(False, "Error: made-up connection refusal")` for an email of a sender already connected. A refused email counts neither in `sent_to()` nor in `displayed_to()`; "once" refuses only once; `accept_everything()` ends all of them except the missing file, which is refused until it is there | Ignore `times`; for each other variant, let that one refusal do nothing |
| `test_pretend_outlook_holds_until_released[send, connection]` | Office ready, `hold_send(2)`, Start, Yes, another tab opened meanwhile; on a new window `hold_connection()` and `connect_outlook(succeeds=False)`, another tab opened meanwhile | While held: exactly one email is handed and the status says `Sending to bharat@example.com (2/8)…`; or `⏳ Connecting to Outlook…`, no mailbox to choose and Start off. After `release()`: all eight are handed, once each; or `✓ Online` and Start on | Release at once |
| `test_made_up_office_is_what_the_plan_says` | Build it; read the workbooks back with openpyxl and compare them with tables that stand in the test itself, typed a second time from 9.1 to 9.3 and never taken from `dummy_office`; load each list with Browse… | Exactly the tables of Section 9, the blank row of the golden list in sheet row 6; `flow_clients`, `other_clients` and `golden_clients` are the rows as the app then holds them; the three folders hold exactly the files named there, and the three notices exist; codes are whole numbers where Section 9 says so; every address ends in `example.com`, `example.org` or `example.net`; no code of the flow list occurs in another flow client's file name | Give two flow clients the same code; and, separately, mistype one amount of the golden list |
| `test_driver_reaches_office_ready[at once, slow workbook, slow folder]` | `app.ready_to_send()`; in the second and third variant the test first makes the reading of the workbook (`ExcelHandler.load_file`), or of the folder (`core.attachment_matcher.scan_directory`), take about half a second | Rows 0 to 7 ticked; `Ready: 8 emails to send`; Start can be clicked; every email holds the notice and its own file; no box | Do not wait for the folder (red in the third variant; without something slow it was not seen once in 15 tries) |
| `test_driver_refuses_a_click_a_person_could_not_make` | `click_resume()` while the button is hidden, `click_start()` before Outlook is connected | An `AssertionError` that names the button; nothing happened in the app | Click without looking |
| `test_driver_parks_at_a_pause` | `park_at_pause(3)`, Start, Yes; while the run waits: the Send tab again, Resume, `wait_run_end()`; then `release()` and `wait_run_end(worker=…)` for the first run | Three emails handed, the third noted in the progress file and shown in the list; the run waits. The second run does not park: it hands rows 3 to 7 and ends with `Successfully sent 5 emails!` while the first still waits. After `release()` the first hands the same five again and ends with its own box, `Successfully sent 8 emails!`. `pauses()` holds seven pauses for the first run and four for the second | Park at every pause; and, separately, let the park hold for every later run too |
| `test_restart_and_kill_differ[parked, an email in hand]` | Office ready, nothing saved; a run that has sent two emails and stands at `park_at_pause(2)`, or at `hold_send(3)`: `kill_and_restart()`; then the same again in the new window, and `restart(restore="no")` | After the kill every saved file is byte for byte as at that moment (the log aside), there is no session, no box came, and the dead run's thread has ended. After the restart the session is saved, and the boxes that came are `Sending in Progress` and `Restore Previous Session?`. Each time the progress file says [0, 1]. Parked: exactly two emails were handed. An email in hand: three, because Outlook has taken the one in hand (8.6), and nothing after it | Close the window normally in `kill_and_restart`; and, separately, let the dead run go on writing into the data folder (red in the second variant) |
| `test_only_progress_saves_fail_when_told` | S-CANCEL2; `fail_progress_saves(True)`; Resume to the end, File › Save Session, a saved list and a preference; then `fail_progress_saves(False)` and a whole run | The progress file stays exactly as S-CANCEL2 left it, and the log holds seven lines `Error saving checkpoint: …`; the other three are saved; the last run is noted again, `completed` with [0..7] | Let every save fail; and, separately, let none fail |
| `test_driver_leaves_no_thread_and_no_timer_behind` | Two windows: in the first a parked run; in the second a workbook has just been asked for whose reading takes half a second; then `app.finish()`, which is what the end of a test calls | Both threads have ended and both auto-save timers are stopped; no email was handed after the park | Do not wait for the threads |
| `test_drivers_stand_ins_end_with_the_test[first, second]` | The same body twice, without the fixture `app`: look at the four places of the app the driver replaces; then start a driver by hand with this test's `monkeypatch`, and finish it | At the start of both all four are the app's own: the pause (a static method), the save of the progress file, the reading of a workbook and of a folder; while the driver runs none of them is | Put the pause in place by plain assignment instead of `monkeypatch` (red in the second turn; put back wrongly, four of the 82 existing tests failed later in the same run) |
| `test_readings_wait_at_their_hold[workbook, folder before its first file, folder after three files]` | Office ready; `hold_next_load()` and Browse… to the other list; or `hold_next_scan()`, or `hold_next_scan(after_files=3)`, then Rescan and the Send tab again; then `release()` and `wait_for_reads()`; then the same kind of reading once more without a hold | While held: the window still has the eight flow clients; or the folder line says `Scanning...` and the emails hold no client file, or only those of 201 to 203. After the release the reading has ended (the five clients of the other list; `Found 8 files (…)`). The reading after it does not wait | Do not wait at the hold (first variant); wait at the first file whatever `after_files` says (third variant) |
| `test_profile_brings_the_folder_before_the_workbook` | Office ready; the reading of a folder made slow (0.06 seconds for each file); `load_profile(other_profile)`; the Send tab again | Each of the five clients of the other list has its notice and its own file | Do not hold the workbook back in `load_profile` |
| `test_end_of_a_test_is_silent[last pause, last send, test email, connection, folder]` | A run parked at its last pause; a run held in its last send; a test email held in its send; a connection just asked for with `hold_connection()` set; a Rescan just asked for with `hold_next_scan(3)` set. Nothing is released; `app.finish()` follows | It ends at once: no email is handed and no box opens after that moment, and no thread of the window is left | Leave the workers joined to their window when letting them go (red in the first three variants); and, separately, let go only those that already stand at their hold (`finish()` then waits 5 seconds in vain) |

### 10.4 Part B: `tests/test_safety_net_send_flow.py` (T6)

Only the full run and the three standard starts compare the progress file key by key; 1.2 replaces
these four. Every other row reads the record (10.1).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_full_run_from_start_to_complete` | Office ready; Start, Yes, to the end | Each of the eight handed once, in the order of the list, from `office@example.com`, with the notice first and then the own file; the progress list is `ℹ Starting: Sending emails`, eight `✓ Sent to: …`, `✓ Completed: Email sending (8 successful)`; `Done: 8/8`; status `Complete: 8 sent, 0 failed`; box `Complete` / `Successfully sent 8 emails!`; the progress file as [Data] 5.5 (f) with `sending_account` `office@example.com`; seven pauses of 1 second asked for | R25, R30, C3 | `core/outlook_sender.py:478`: leave out the last email |
| `test_standard_start_cancelled` | S-CANCEL2 | Its whole end state in [19] 1.7: handed, progress list, `Done: 2/2`, status, buttons, only the box `Confirm Send`, the file | R31, R33, C5; **pin** G116, 1.2 (met in passing: the line `✓ Completed: …`) | `ui/tab_send.py:748`: do not show Resume |
| `test_standard_start_stopped` | S-STOP3 | Its whole end state in [19] 1.7, with the box `Sending Stopped` and the full stop text | R32, R33, C6; **pin** G116, 1.2 (met in passing) | `core/outlook_sender.py:438`: 4 instead of 3 |
| `test_standard_start_with_errors` | S-ERRORS2 | Its whole end state in [19] 1.7, with the box `Complete with Errors` | R33 | `ui/tab_send.py:773`: do not show Retry |
| `test_buttons_in_every_state[built, connecting, refused, ready, running, cancelling, cancelled, cancelled with a failure, stopped, complete, with errors, after preview mode, worker error]` | Each moment of [Send] 3 is reached once: 1, 1a, 1b, 2, 3, 3a, 4 (once with nobody refused, once with row 1 refused), 5, 6, 7, 8 and 8a. For "connecting" and "refused" the attempt to connect is held, and for "refused" then refused; for "worker error" `send_emails_batch` is made to raise | Every cell of that row of the table, from `.buttons()`: shown, can be clicked, caption or content. The first three moments have the same cells, so the line beside the mailbox is compared too: `Not connected`, `⏳ Connecting to Outlook…`, `⚠ Outlook not available — click Refresh to retry`, and `✓ Online` in all the others. Cancelled with a failure: Resume and `↻ Retry 1 Failed` are both shown. After preview mode: the tick is still there | [Send] 3; `running` and `cancelling` **pin** G40, 1.1 (question 2) (met in passing: the test button can be clicked) | `ui/tab_send.py:624`: leave Cancel off during a run |
| `test_run_continued_after_a_restart` | S-CANCEL2; restart with Restore = Yes; open the Send tab; Resume | Resume is shown with the line `⚠ Found incomplete session: 2/8 sent`; rows 2 to 7 are handed once each; the file ends `completed` with [0..7] | R33, R34, C3 | `ui/tab_send.py:464`: do not look for an unfinished run |
| `test_pre_send_summary[all, some without]` | All: office ready. Some without: first the files of 207 and 208 are deleted; only then the flow list is loaded, the letter written and the client folder read, with no file for everyone; Outlook connected; Send tab | All: `Recipients: 8`, `With attachments: 8`, `✓ All have attachments`, no red line. Some without: `Recipients: 8`, `With attachments: 6`, `⚠ 2 without attachments`, the red line `2 recipient(s) have no attachments`, and View List opens [Send] 2.5, no. 2, with `1. gopal@example.com` and `2. harsha@example.com` | feature F17 | `ui/tab_send.py:482`: count every email |
| `test_notice_for_everyone_hides_missing_client_files` | As "some without" above, but with the notice as the file for everyone | The emails of 207 and 208 hold the notice alone, yet the tab says `With attachments: 8` and `✓ All have attachments` and shows no red line | **pin** G41, not decided | `ui/tab_send.py:482`: count only emails with a client file |
| `test_chosen_mailbox_is_used` | Two mailboxes; the second is chosen; Start, Yes | The box lists `office@example.com (Office)` and `second@example.com (Second)`; every item was sent from the second; `sending_account` in the file is the second | R36 | `ui/tab_send.py:605`: do not select the mailbox |
| `test_refused_mailbox_sends_from_the_default_one` | One client ticked, Send tab; `refuse_account()`; Start, Yes | The email is handed with no mailbox set (`account` is `None`) and counts as sent: `✓ Sent to: asha@example.com`, `Complete: 1 sent, 0 failed`, box `Complete` / `Successfully sent 1 emails!`; the file still names `office@example.com`. The only trace is one line in the log that ends in `Could not set sender account: made-up mailbox refusal`, the refusal's own words | **pin** G7, Change 8 | `core/outlook_sender.py:318`: return a failure |
| `test_no_mailbox_found` | The pretend Outlook has no mailbox (`outlook.accounts = []` before the connection); Send Test Email First (`answer=None`: no question will come); then Start, Yes | The box shows `No accounts found`. The test email ends at once in the box `Error` / `No Outlook account selected.`, with nothing created in Outlook. Start can be clicked and all eight emails are handed with no mailbox set; `sending_account` is empty; the log holds no `Could not set sender account` (the step is left out, not refused) | R36 | `ui/tab_send.py:391`: leave Start off when there is no mailbox |
| `test_mailbox_is_taken_by_its_place_in_outlooks_list` | Two mailboxes, the second chosen; then a third one is put on top of the pretend Outlook's list, with no Refresh; Start, Yes | The box and `sending_account` in the file still say `second@example.com`, but all eight go from `office@example.com`, which now stands in second place; no word | **pin** G104, Change 8 | `core/outlook_sender.py:315`: look the mailbox up by its address |
| `test_resume_after_a_restart_goes_from_the_first_mailbox` | Two mailboxes, the second chosen; S-CANCEL2; restart with Yes; Send tab; Resume | The box shows `office@example.com (Office)` again; rows 0 and 1 went from the second mailbox, rows 2 to 7 go from the first, with no question and no word; `sending_account` in the file is still the second | **pin** G7, Change 8 (question 13 of 1.2 would make the app say it) | `ui/tab_send.py:691`: take the mailbox named in the file |
| `test_three_blank_addresses_stop_the_run` | A list of eight whose rows 2, 3 and 4 have no address; Start, Yes | The question says 8; rows 0 and 1 handed, no item for the blank ones; three lines `✗ Failed: Unknown - No recipients specified`; box `Sending Stopped`; rows 5 to 7 not tried | **pin** G6, Change 7 | `core/outlook_sender.py:505`: do not count a blank address |
| `test_nobody_ticked_starts_nothing` | S-CANCEL2; nobody ticked; Send tab; Start; Send Test Email First (`answer=None` both times) | `Recipients: 0`, `Ready: 0 emails to send`; no question; box `Error` / `No emails to send.`, then box `Error` / `No emails to test.`; nothing is created in Outlook, and the file of the stopped run stays as it was | feature F17, feature F18 | `ui/tab_send.py:584`: do not look whether the list is empty |
| `test_preview_mode_only_displays` | Preview mode ticked; Start, Yes | Question `Confirm Display` / `Are you sure you want to display 8 emails?`; eight displayed, none handed | R35 | `core/outlook_sender.py:359`: send although Preview mode is on |
| `test_delay_box_reaches_the_run` | The box as built; then 5 | 1 at the start, range 1 to 30, suffix ` seconds`; with 5 each of the seven pauses asks for 5 | R30 | `ui/tab_send.py:644`: always hand over 1 |
| `test_pause_lasts_as_long_as_the_delay_says` | `OutlookSender._interruptible_sleep(5, …)` itself, without a window, with `time.sleep` replaced by a recorder and no Cancel | No piece is longer than 0.1 seconds, and together they are 5 seconds | R30 | `core/outlook_sender.py:536`: a tenth of the time |
| `test_cancel_during_the_last_email_counts_as_complete` | Two clients; hold the second send; Cancel; release | Both handed; status `Complete: 2 sent, 0 failed`; box `Complete`; the file is `completed` | [Send] 4.6 | `core/outlook_sender.py:525`: look at Cancel once more after the loop |
| `test_cancel_while_an_email_is_going_out` | Office ready; hold the third send; Start, Yes; Cancel; release; then Resume | While it is held the status line says `Sending to chandra@example.com (3/8)…`. After the release that email still goes out and is noted: rows 0 to 2 handed once, `✓ Sent to: chandra@example.com` below `⚠ Cancelling — finishing the email currently being sent…`, status `Cancelled: 3 sent, 0 failed`, the file says [0, 1, 2] and `in_progress`, no box. Resume then hands rows 3 to 7: each of the eight once | R31, C3, C5 | `ui/tab_send.py:70`: note nothing once Cancel has been clicked |
| `test_email_in_hand_when_the_app_dies_goes_out_twice` | Office ready; File › Save Session; hold the third send; Start, Yes; kill while it is held, Restore = Yes; Send tab; Resume | Outlook has taken the email in hand, so row 2 has been handed, but the file of that moment says [0, 1]. Resume asks nothing, says nothing about that client and hands rows 2 to 7: row 2 gets the email a second time; box `Successfully sent 6 emails!` | **pin** G10 (its second half; the first limit of C30), 1.2 (question 9) | `ui/tab_send.py:77`: note the client before the email goes out |
| `test_letter_changed_after_start[during the run, before resume]` | During the run: park at pause 2. Before resume: S-CANCEL2. Then another subject, another letter and another file for everyone; Send tab; release, or Resume | The Send tab holds the new emails at once. During the run: rows 2 to 7 still get the old subject, letter and file, without a word. Before resume: rows 0 and 1 had the old ones, rows 2 to 7 get the new ones, and nothing says that they differ | First **pin** G160, 1.1 (question 1); second Change 1 (h), Q24 (no pin: the missing word comes with 1.3) | First `ui/tab_send.py:457`: write the new emails into the list the run is using; second `:678`: take the emails of the stopped run |
| `test_connection_states[refused then connected, offline, start was on]` | (1) Nothing connected yet; the attempt to connect is held, then refused; when it has ended, `allow_connection()` and the Refresh beside "Send from". (2) The pretend Outlook is offline from the start; connect. (3) S-CANCEL2; restart with the connection refused, Restore = Yes; Send tab; Resume, which ends in the box `Sending Stopped` and leaves Start on; then the Refresh beside "Send from", held, then refused again | (1) `Not connected`; then `⏳ Connecting to Outlook…`; then `⚠ Outlook not available — click Refresh to retry` with the line `✗ Outlook not available: Failed to connect to Outlook: made-up connection refusal`; Start off all the time. After the Refresh `✓ Online`, the line `✓ Outlook connected`, Start on. (2) `⚠ Outlook is in offline mode`, Start on. (3) Start, which was on, goes off as soon as the app connects again and stays off after the refusal | feature F16 | `ui/tab_send.py:391`: do not switch Start on; for (3) `:379`: do not switch Start off |
| `test_online_line_is_never_brought_up_to_date` | Connected and online; then the pretend Outlook goes offline; the Refresh beside "Send from"; leave and open the tab; a run of one | The line still says `✓ Online` each time, and the run ends with `Successfully sent 1 emails!` like any other. At the end the app's own `is_online()`, asked directly, answers `Outlook is in offline mode`: the pretend Outlook really was offline | **pin** G8, not decided | `ui/tab_send.py:419`: check again on Refresh |
| `test_new_outlook_is_explained` | The test puts a function that answers `True` in the place of `ui.tab_send.detect_new_outlook` (the fence's stand-in always answers no); the connection is refused | Box [Send] 2.5, no. 1, once and word for word | R38 | `ui/tab_send.py:399`: no box |
| `test_error_outside_an_email_frees_the_buttons` | `send_emails_batch` is made to raise | Box `Send Error` with the text; status `Error occurred`; Start on, Cancel off; the file stays `in_progress`; `send_completed` did not come | [Send] 4.5 | `ui/tab_send.py:807`: leave Start off |
| `test_test_email_during_a_run` | Park a run at pause 2; Send Test Email First, Yes; wait for its end; release | The button can be clicked. While the run is parked the test email goes out to `office@example.com` and the box `Test Sent` comes; the status line then says `Ready: 8 emails to send` although the run is going. After the release the run ends as usual: each of the eight once, box `Complete`, `Complete: 8 sent, 0 failed`, the file `completed` with [0..7] | **pin** G40, 1.1 (question 2) | `ui/tab_send.py:623`: switch the button off as well |
| `test_test_email_that_does_not_go_out[no, refused]` | Office ready; Send Test Email First, answered No; or answered Yes with the own mailbox's address refused | No: nothing is created in Outlook, no new line, the button can be clicked. Refused: the line `✗ Test email failed: Error: made-up refusal`, box `Test Failed` / `Could not send test email:` with `Error: made-up refusal` below it, status `Ready: 8 emails to send`, the button can be clicked again, no progress file | C14, feature F18 | First `ui/tab_send.py:550`: go on whatever the answer; second `:578`: leave out what follows a refusal |
| `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | Two mailboxes, the second chosen; park at pause 2; Refresh beside "Send from"; release | Rows 0 and 1 went from the second mailbox, the rest from the first | **pin** G103, 1.1 (question 2) | `ui/tab_send.py:412`: do nothing during a run |
| `test_refresh_between_runs_goes_back_to_the_first_mailbox` | Two mailboxes, the second chosen with `.choose_mailbox()`, no run going; the Refresh beside "Send from"; Start, Yes | The box shows the first mailbox again, with no box and no new line; all eight go from the first | **pin** G103 (its second half), Change 8 | `ui/tab_send.py:419`: choose the same mailbox again after the refill |
| `test_closing_during_a_run[no, yes]` | Park a run at pause 2, with no session saved so far; the test announces the answer and closes the window with its own `close()` (not `.close_normally()`, which ends the run); then release | The question `Sending in Progress` with the text of [Send] 2.5. No: `close()` answers False, no session is written, the auto-save timer goes on. Yes: `close()` answers True, the session is saved, the timer stands still. In both cases the run is still going right after the click, neither cancelled nor waited for; after the release each of the eight has been handed once and the box `Complete` comes. (In the real app the program ends at Yes with the run still going; what becomes of that run no check can show) | **pin** G10, 1.1 (question 4) | `ui/main_window.py:664`: do not ask |
| `test_log_lines_of_a_run` | S-ERRORS2 with rows 1 and 4 | The log holds, once each, a line that ends in: `Send session started: …`, `Checkpoint: sent #1 to asha@example.com`, `Checkpoint: failed #2 (bharat@example.com): Error: made-up refusal`, `Batch complete: 6 sent, 2 failed, cancelled=False`, `Session complete: 6/8 sent, 2 failed`; no line holds the subject | feature F24; **pin** G112, Change 9 (only its half about the subject) | `data/checkpoint.py:137`: leave out the reason |

### 10.5 Part B: `tests/test_safety_net_record_of_a_run.py` (the first repair's own faults)

The 19 faults of the Build Plan, Section 2.2, and the two that the check of 26-12-2026 found in the
same code (G145, G146). Every row is a **pin**, except those whose fourth column says "No pin": sound
behaviour of today that the first repair must not lose. Where that column gives several values, they
belong to the variants in their order. The routes and the exact texts are in [19], Section 2, as
corrected by its re-check ("Wrong" W1 to W7, "Missing" M1 to M10); those of G145 and G146 in [Check],
Section 6. [19] reckons with another list of eight clients, ours has five (9.2): for G1, G47 and G48 the
numbers in the row count.

Two rules keep every later sub-phase to its own checks (tried with rough versions of 1.1 and 1.2):

1. **What the app has saved about the run** is compared in every row that names a **Record**, through
   `app.run_record()`.
2. **"No question"** is asserted only where the row says so. From 1.1 on Resume and Retry ask first; then
   only the driver's `click_resume()` and `click_retry()` change, and the checks 1.1 replaces.

| Check | Route | What decides it | Closes in | The break |
|---|---|---|---|---|
| `test_today_g1_resume_sends_to_same_row_numbers_of_another_list` | S-CANCEL2; `ready_to_send("other")`; Resume | Rows 2 to 4 of the other list are handed, with its letter, its notice and their own file; rows 2 to 7 of the flow list get nothing; box `Complete` / `Successfully sent 3 emails!`. Record: closed, planned 0 to 7, sent 0 to 4, failed none | 1.2 | `ui/tab_send.py:609` and `:677`: note each planned client's address at Start, and refuse when the address at a waiting row is another one (the file holds no address, so one place is not enough) |
| `test_today_g1_rows_moved_in_the_same_list[resume, retry]` | S-CANCEL2; or S-ERRORS2 and accept everything. The same workbook is saved again with one new client in its first row (`write_list` under the same name); Refresh; Send tab; Resume, or Retry | Resume: the clients who were rows 1 to 6 are handed, so Bharat (row 1) a second time and Harsha (row 7) never; `Successfully sent 6 emails!`. Record: closed, planned and sent 0 to 7. Retry: Asha and Deepak (rows 0 and 3) get a second email, the two who had failed get nothing; `Successfully sent 2 emails!`. Record: closed, planned and sent 1 and 4 | 1.2 | `ui/tab_send.py:609`, `:677` and `:780`: note each planned client's address at Start, and refuse when the address at such a row is another one (a repair that only compares the name of the workbook leaves this check green) |
| `test_today_g2_resume_sends_without_asking` | S-CANCEL2; Resume | No question; rows 2 to 7 handed once each; `Successfully sent 6 emails!`. Record: closed, planned and sent 0 to 7 | 1.1 | Ask before `ui/tab_send.py:696` |
| `test_today_g2_retry_sends_without_asking` | S-ERRORS2; accept everything; Retry | No question; rows 1 and 4 handed once each; `Successfully sent 2 emails!`. Record: a new one, closed, planned and sent 1 and 4 | 1.1 | Ask before `ui/tab_send.py:792` (at `:800` a No would come too late: the old record has been replaced by then) |
| `test_today_g3_preview_run_counts_as_sent_and_resume_skips_them` | Preview mode on; `run_cancelled_after(2)`; Preview mode off; Resume | Rows 0 and 1 were displayed and are never handed; rows 2 to 7 are handed; `Successfully sent 6 emails!`. Record: after the cancel open, sent 0 and 1; at the end closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:70`: record nothing in Preview mode |
| `test_today_g3_preview_mode_ticked_while_continuing_a_real_run[resume, retry]` | S-CANCEL2; or S-ERRORS2 and accept everything. Preview mode on; Resume, or Retry; then the Send tab again | Rows 2 to 7 (second: 1 and 4) are only displayed, none is handed; yet `Successfully sent 6 emails!` (`2`), the record is closed with them as sent, and neither button is left: these clients never get their email | 1.1 | `ui/tab_send.py:70`: record nothing in Preview mode |
| `test_today_g5_start_after_cancel_sends_everyone_again` | S-CANCEL2; Start, Yes | Only the question `Confirm Send` / `Are you sure you want to send 8 emails?`, which says nothing of the unfinished run; rows 0 and 1 have now been handed twice, the others once; `Successfully sent 8 emails!`. Record: a new one, closed, planned and sent 0 to 7 | 1.2 | `ui/tab_send.py:584`: stop, with a box, when a run is unfinished |
| `test_today_g43_resume_during_a_run_sends_waiting_clients_twice` | Start, park at pause 2; keep `app.worker` as the first run; leave the Send tab and come back; Resume, wait for its end; release the first run, wait for its end | During the first run the tab says `Ready: 8 emails to send` and `⚠ Found incomplete session: 2/8 sent`, and Resume can be clicked. 14 emails are handed: rows 0 and 1 once, 2 to 7 twice; two boxes `Complete`: `Successfully sent 6 emails!`, then `… 8 emails!`. Record: closed, planned and sent 0 to 7 (what the first run sent later is not noted) | 1.1 | `ui/tab_send.py:667`: do nothing during a run |
| `test_today_g43_cancel_reaches_only_the_newer_of_two_runs` | As in the row above, but the second run is parked at its pause 1; Cancel; release it; then release the first run | `Cancelled: 1 sent, 0 failed`; yet the first run goes on to its end and hands rows 2 to 7, row 2 for the second time; box `Complete` | 1.1 | `ui/tab_send.py:667`: do nothing during a run |
| `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[same sitting, after a restart, after Cancel]` | S-STOP3; accept everything; (second: restart, Restore = Yes; Send tab); Resume. Third: row 1 refused, `run_cancelled_after(3)`, accept everything, Resume | Rows 5 to 7 handed, 2 to 4 never; `Successfully sent 3 emails!` (third: rows 3 to 7 handed, row 1 never, `5 emails!`); Retry and Resume are both hidden. Record: closed, planned 0 to 7, sent 0, 1, 5, 6, 7, failed 2 to 4 (third: sent 0 and 2 to 7, failed 1) | 1.2 | `ui/tab_send.py:768`: offer Retry for every failed client of the record, not only for those of this run (BH2). `data/checkpoint.py:290` turns it red too, but is not the repair that was decided |
| `test_today_g45_retry_drops_clients_not_yet_tried[stopped, cancelled]` | S-STOP3; accept everything; Retry. Second: row 1 refused, `run_cancelled_after(3)`, accept everything, Retry. Then the Send tab again; restart, Restore = Yes; Send tab | Rows 2 to 4 handed, 5 to 7 never; `Successfully sent 3 emails!` (second: row 1 handed, 3 to 7 never, `1 emails!`). Record: a new one, closed, planned and sent 2 to 4 (second: 1): the waiting clients stand nowhere any more. Neither button is left, also after the restart | 1.2 | `ui/tab_send.py:791` and `:730`: Retry goes on with the record of the run, and a run is closed only when nobody waits |
| `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume` | S-STOP3; Retry while the refusals stay; accept everything; Resume | Box `Sending Stopped`; both buttons shown, `↻ Retry 3 Failed`; Resume ends in `Resume Failed` with the "not in the current email list" text and hands nothing: rows 5 to 7 are lost. Record: open, planned and failed 2 to 4, sent none | 1.2 | `ui/tab_send.py:791` and `:730`: Retry goes on with the record of the run, and a run is closed only when nobody waits |
| `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | S-CANCEL2; `refuse_connection()`; restart, Restore = Yes; Send tab; Resume three times | At first Start cannot be clicked, Resume can. The first click marks rows 2 to 4 as failed (`✗ Failed: … - Outlook not initialized`), the second rows 5 to 7, each with the box `Sending Stopped` and with nothing created in Outlook. After each, Start can be clicked although the line still says `⚠ Outlook not available — click Refresh to retry`, and Retry reads `↻ Retry 3 Failed`, then `6`. The third click ends in `Resume Failed` ("not in the current email list"). Record: open, planned 0 to 7, sent 0 and 1, failed 2 to 7 | 1.1 | `ui/tab_send.py:667`: do nothing while Outlook is not connected |
| `test_today_g46_clients_marked_early_are_never_sent` | As above, with one early click; then `allow_connection()` and `connect_outlook()`; Resume | Rows 5 to 7 handed, 2 to 4 never; `Successfully sent 3 emails!`; neither button is left. Record: closed, planned 0 to 7, sent 0, 1, 5, 6, 7, failed 2 to 4 | 1.1 | `ui/tab_send.py:667`: do nothing while Outlook is not connected |
| `test_today_g46_start_becomes_clickable_during_a_run` | S-CANCEL2; `hold_connection()`; restart, Restore = Yes; Send tab; Resume, park at pause 1; let the connection come; Start, Yes, to its end; release the first run | Start cannot be clicked until the connection comes; then it can, while the run is still going. Start asks for 8, and a second run hands all eight on top of the first; then the first goes on with rows 3 to 7. In all, rows 0, 1 and 3 to 7 have been handed twice, row 2 once. Boxes `Complete`, then `Complete with Errors` (row 2 of the first run: `Outlook not initialized`). Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:391`: not during a run |
| `test_today_g47_leftover_retry_button_sends_new_lists_rows[new session, another file, profile, another sheet]` | S-ERRORS2; then one of: File › New Session, Browse to the other list, its letter typed and its files chosen; only Browse to the other list; `load_profile(other_profile)`; another sheet of the same workbook, which holds the other list's clients. Send tab; Retry | `↻ Retry 2 Failed` and the old progress lines are still there; no question; rows 1 and 4 of the other list (Jaya, Mohan) are handed; `Successfully sent 2 emails!`. First and third: with the other list's letter, its notice and their own file. Second and fourth: with the flow letter (`GST return for Jaya Prints`), `Office_Notice.pdf` and no file of their own. Record: a new one, closed, planned and sent 1 and 4 | 1.1; 1.1; 1.1; 1.1 (question 8) | `ui/main_window.py:333`: hide Retry and empty the progress list when another list arrives |
| `test_today_g47_leftover_retry_button_without_such_rows` | S-ERRORS2; Browse to the other list; only row 0 ticked; Send tab; Retry | Box `Nothing to Retry` / `No failed recipients found.`; nothing is handed; the button is hidden. Record: unchanged: closed, planned 0 to 7, sent 0, 2, 3, 5, 6, 7, failed 1 and 4 | 1.1 | `ui/tab_send.py:784`: leave the button |
| `test_today_g48_start_after_load_profile_sends_previous_campaign` | Office ready; Load Profile (`other_profile`) with the Send tab in front; Start, Yes | The Send tab is still in front and says `Recipients: 8` while five clients are ticked; the question says 8; the eight flow clients get the flow letter and files; nobody of the other list gets anything. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:584`: put the emails together afresh at the click (`ui/main_window.py:348`, rebuild the tab when a list arrives, turns it red too) |
| `test_today_g48_send_tab_opened_while_a_list_is_loading[Start during the load, Start after it]` | Office ready; hold the next load; `browse_list(other_list, wait=False)`; leave the Send tab and come back. First: Start, Yes, to the end, then release the load. Second: release the load, wait for the reads, then Start, Yes | The tab keeps the eight flow emails, also when the other list (five clients, all ticked) is there; the question says 8; the eight flow clients get the flow letter and files; nobody of the other list gets anything. Record: closed, planned and sent 0 to 7 | 1.1 | First: `ui/tab_send.py:584`: do nothing while a workbook is loading. Second: `ui/tab_send.py:584`: put the emails together afresh at the click |
| `test_today_g48_corrected_letter_of_a_profile_is_not_used[resume, retry, test email]` | S-CANCEL2; or S-ERRORS2 and accept everything; or Office ready. With the Send tab in front Load Profile: the same list and files, subject `Corrected return for {Client Name}`. Then Resume, Retry, or Send Test Email First (Yes) | The Compose tab holds the corrected subject, but rows 2 to 7 (second: 1 and 4) get `GST return for …`; the test email, to the own mailbox, has the subject `[TEST] GST return for Asha Traders` | 1.1 | `ui/tab_send.py:667`, `:777` and `:521`: put the emails together afresh at each of these clicks (a repair of Start alone leaves this check green) |
| `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | Office ready with no saved session; a run, parked at pause 2, then to the end | No session file straight after the click, none at the park (also after the auto-save was fired there), none after `Complete`; File › Save Session afterwards writes one with rows 0 to 7 | 1.1 | `ui/main_window.py:322`: save when a run starts; and, separately, only when it ends |
| `test_today_g70_after_a_crash_an_older_campaign_continues` | Office ready; subject `OLD return for {Client Name}`, rows 0 to 5 ticked, File › Save Session; then subject `NEW return for {Client Name}`, all eight ticked, Send tab; Start, park at pause 2; kill; Restore = Yes; Send tab; Resume | Rows 0 and 1 got the subject NEW; rows 2 to 5 are handed with the subject OLD, `Successfully sent 4 emails!`; 6 and 7 get nothing. Record: closed, planned 0 to 7, sent 0 to 5 | 1.1 | `ui/main_window.py:322`: save when a run starts |
| `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | Route A: Start, parked at pause 2 and again at pause 4; saves fail from pause 2; Cancel at pause 4; saves work again; Resume | Four emails were handed; no box beside `Confirm Send`, and no progress line speaks of the save; the only trace is `Error saving checkpoint: …` in the app's log (two lines). Record: open, sent 0 and 1. Resume hands rows 2 to 7, so 2 and 3 a second time. Record: closed, planned and sent 0 to 7 | 1.3 | `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so (`:167` alone leaves this check green: `:157` catches the error again) |
| `test_today_g71_failed_saves_to_the_end_offer_the_run_again` | Route B: saves fail from pause 2 to the end; saves work again; Send tab again; Resume | `Successfully sent 8 emails!` and no word about the save (only `Error saving checkpoint: …` in the log, seven lines). Record: open, sent 0 and 1; so Resume is offered, and hands rows 2 to 7 a second time. Record: closed, planned and sent 0 to 7 | 1.3 | `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so (`:167` alone leaves this check green: `:157` catches the error again) |
| `test_today_g71_first_save_fails[no earlier run, an earlier finished run, an earlier unfinished run]` | Routes C1, C2, C3. The earlier run: none; a full run of the eight; a run of rows 0 to 3 cancelled after 1 (then everyone ticked, Send tab again). Then `fail_progress_saves(True, times=1)`, `run_cancelled_after(2)`, Resume | Rows 0 and 1 are handed; one line `Error saving checkpoint: …` in the log. C1: nothing is saved at all; `Resume Failed` / `No checkpoint found`. C2: the new rows stand in the old, finished file: `completed_indices` [0, 1], but the old `session_id`, `completed_at` and `final_completed` 8; `Resume Failed` / `No incomplete session to resume`. C3: record open, planned 0 to 3, sent 0 and 1; Resume hands rows 2 and 3 only, `Successfully sent 2 emails!`, and closes it; 4 to 7 never | 1.3 (1.2 may cure them first: its record is written whole at each save) | `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so (`:167` alone leaves this check green: `:157` catches the error again) |
| `test_today_g73_preview_run_is_reported_as_sent` | Preview mode on; Start, Yes, to the end | Question `Confirm Display`; eight are displayed, none handed; yet the list says `ℹ Starting: Displaying emails`, eight times `✓ Sent to: …`, `✓ Completed: Email sending (8 successful)`, with `Done: 8/8`; status `Complete: 8 sent, 0 failed`; box `Successfully sent 8 emails!`; and the app's log holds `Checkpoint: sent #1 to asha@example.com` and so on for each of the eight, `Batch complete: 8 sent, 0 failed, cancelled=False` and `Session complete: 8/8 sent, 0 failed`. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:709`: other word in Preview mode; and, separately, `core/outlook_sender.py:526`: other word in the log |
| `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run[no longer ticked, gone from the list]` | S-CANCEL2; rows 6 and 7 unticked, or the workbook saved again without its last two clients and Refresh; Send tab again; Resume; then rows 6 and 7 ticked again, or put back into the workbook and Refresh; Send tab again | Rows 2 to 5 handed; `Successfully sent 4 emails!`; nothing says that 6 and 7 are left. Record: closed, planned 0 to 7, sent 0 to 5, failed none. With 6 and 7 back, neither button is shown and no line `Found incomplete session` comes | 1.2 | `ui/tab_send.py:730`: close only when everyone planned is done |
| `test_today_g74_resume_with_nobody_waiting_ticked_refuses` | S-CANCEL2; only rows 0 and 1 ticked; Send tab again; Resume | Box `Resume Failed` with the "not in the current email list" text; nothing is handed. Record: open, planned 0 to 7, sent 0 and 1 | 1.2 | `ui/tab_send.py:680`: do not refuse |
| `test_today_g75_failed_clients_forgotten_after_a_restart` | S-ERRORS2; restart, Restore = Yes; Send tab | `Ready: 8 emails to send`; no Retry, no Resume: nothing on the screen says that two clients failed. The record still knows it: closed, sent 0, 2, 3, 5, 6, 7, failed 1 and 4 | 1.2 | `ui/tab_send.py:464`: offer Retry from the file |
| `test_today_g75_failed_clients_forgotten_when_another_run_starts` | S-ERRORS2; untick rows 1 and 4; Send tab again; Start, Yes, park at pause 1; release, to the end; tick everyone; Send tab again | Before the click Retry is shown; at the click it is hidden, and at the park the record is a new one: open, planned 0, 2, 3, 5, 6, 7, sent 0, failed none. At the end box `Complete`, and neither button comes back: the two failed clients stand nowhere | 1.2 | `data/checkpoint.py:85`: keep the failed rows |
| `test_today_g76_resume_with_only_failed_left_gives_untrue_reason[refused, blank addresses, exactly three]` | Rows 5 to 7 refused; or the flow list written again without an address in rows 5 to 7; or only rows 0 to 2 ticked (Send tab again) and all three refused. Start, Yes; then Resume; then the Send tab again | Box `Sending Stopped`; status `Stopped: 5 sent, 3 failed` (third: `Stopped: 0 sent, 3 failed`; second: three lines `✗ Failed: Unknown - No recipients specified`). Resume ends in `Resume Failed` ("not in the current email list"), nothing is handed, and both buttons stay, Retry with `↻ Retry 3 Failed`. The tab opened again adds `⚠ Found incomplete session: 5/8 sent` (third: `0/3 sent`). Record: open, sent 0 to 4, failed 5 to 7 (third: planned and failed 0 to 2, sent none) | 1.2 | `core/outlook_sender.py:511`: no stop at the last email |
| `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[failed client unticked, ticks unchanged, nobody ticked]` | Row 0 refused; Start, park at pause 1; then rows 1 to 7 ticked, or nothing changed, or nobody ticked; Send tab again; release | During the run: `Ready: 7 emails to send` (8; 0), `Recipients: 7` (8; 0), Resume on offer, `⚠ Found incomplete session: 0/8 sent`. The run goes on with its own eight: rows 1 to 7 are handed. Box `Complete with Errors` / `Sent: 7`, `Failed: 1`, `Use 'Retry 1 Failed' …`; but that button is missing (first and third) or shown (second). Record: closed, planned 0 to 7, sent 1 to 7, failed 0 | 1.1 | `ui/main_window.py:444`: do not rebuild during a run |
| `test_today_g116_stopped_run_is_logged_as_completed[cancelled, stopped]` | S-CANCEL2; S-STOP3 | The last two lines are `✓ Completed: Email sending (2 successful)` and `⚠ Operation cancelled by user`, with `Done: 2/2`; or `⚠ Completed: Email sending (2 successful, 3 failed)` and `✗ ` + the stop text, with `Done: 2/5` | 1.2 | `ui/tab_send.py:743`: write `Completed` only when the run reached its end (`ui/components/progress_log.py:268` changes only the line of a run without failures and leaves "stopped" green) |
| `test_today_g116_resume_and_retry_lines_are_wiped[resume, retry]` | S-CANCEL2 and Resume; S-ERRORS2, accept everything and Retry | `progress_history()` holds `ℹ Resuming with 6 remaining` (`ℹ Retrying 2 failed recipient(s)…`) once; straight after the click `progress_lines()` holds only `ℹ Starting: Sending emails`: the earlier lines are gone as well, with the names of the clients that failed | 1.2 | `ui/tab_send.py:631`: do not clear |
| `test_today_g129_end_message_and_retry_button_disagree` | S-STOP3; accept everything, then refuse row 6 again; Resume | Rows 5 and 7 are handed; box `Complete with Errors` / `Sent: 2`, `Failed: 1`, `Use 'Retry 1 Failed' …`, but the button says `↻ Retry 4 Failed`. Record: closed, planned 0 to 7, sent 0, 1, 5, 7, failed 2, 3, 4, 6 | 1.2 | `ui/tab_send.py:763`: let the box name the number on the button (`:770`, count this run's failures only, turns it red too, but would forget the earlier ones) |
| `test_today_g145_any_other_start_forgets_the_waiting_clients[another list, a few clients, preview mode]` | S-CANCEL2; then a full run of the other list, or of row 7 alone, or of row 7 alone with Preview mode on; then (Preview mode off) the flow list with everyone ticked, Send tab; restart, Restore = Yes; Send tab; Start, Yes, to the end | After the run in between the record is another one: closed, planned and sent 0 to 4 (second and third: row 7, in the third only displayed). Resume and Retry are gone, before and after the restart. Start asks `Are you sure you want to send 8 emails?` and hands all eight: rows 0 and 1 for the second time, in the second case row 7 too | 1.2; 1.2 (new question); 1.1 | `data/checkpoint.py:81`: do not replace an unfinished record; for the third, also `ui/tab_send.py:609`: a Preview run opens no record |
| `test_today_g145_preview_look_after_a_stop_makes_resume_send_twice` | `run_cancelled_after(4)`; Preview mode on, `run_cancelled_after(1)` (a look at the first email, with everyone ticked); Preview mode off; Resume | The look has replaced the record; Resume hands rows 1 to 7, so 1 to 3 for the second time; `Successfully sent 7 emails!`. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:609`: a Preview run opens no record |
| `test_today_g146_preview_run_continued_after_a_restart_really_sends` | Preview mode on; `run_cancelled_after(2)`; restart, Restore = Yes; Send tab; Resume | The box "Preview mode" is unticked; no question; rows 2 to 7 are really handed, `Successfully sent 6 emails!`; rows 0 and 1 were only displayed and get nothing. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:70`: record nothing in Preview mode |
| `test_preview_run_continued_in_the_same_sitting_only_displays` | The same without the restart | Rows 2 to 7 are displayed, none handed. Record: closed, planned and sent 0 to 7. The counterpart of the row above, and a **pin** like it (gap G146): 1.1 leaves nothing of a Preview run to resume, so it replaces this check too | 1.1 | `ui/tab_send.py:618`: always send |
| `test_two_clients_with_one_address_each_get_their_own_email[resume, retry]` | The flow list with row 4 at the address of row 1. S-CANCEL2 and Resume; or the file of row 4 refused (`refuse_attachment("205_GSTR3B.pdf")`), Start, Yes, accept everything, Retry | Each of the eight gets the own letter with the own file exactly once; the shared address gets two different emails | No pin; C3, Q23: every later version must keep it | `ui/tab_send.py:678` and `:780`: find the clients by their address alone |
| `test_clients_ticked_after_the_stop_are_no_part_of_the_run` | Rows 0 to 5 ticked, Send tab again; S-CANCEL2; everyone ticked, Send tab again; Resume | Rows 2 to 5 are handed, 6 and 7 are not. Record: closed, planned and sent 0 to 5 | No pin; R34: 1.2 keeps it and only names the two (its question 4) | `ui/tab_send.py:678`: take every ticked client not yet sent |
| `test_failed_clients_can_be_retried_after_a_look_at_another_list` | S-ERRORS2; accept everything; `ready_to_send("other")`; `ready_to_send()`; Retry | `↻ Retry 2 Failed` is still there; rows 1 and 4 get their own email | No pin; [Check] 2.3, point 12: 1.1 as planned turns it red, to be asked at its step .1 | `ui/main_window.py:333`: hide Retry when another list arrives |

**One existing test is corrected in part B**, "Cancel during the pause" (note T2; P17): see 10.13.

### 10.6 Part C: `tests/test_safety_net_golden_emails.py` (T2)

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_golden_emails[or, and]` | One campaign of 9.3 (`ready_to_send("golden or")`, `ready_to_send("golden and")`), through the real window; Start, Yes, to the end | Before Start the Send tab holds one email for each entry of `tests/golden/emails_v1_8_0.json`, in its order and with its `row` (a handed email no longer says which row it was for). What was then handed is, client by client and field by field, what the file says; the client without an address has no item and stands in the list as `✗ Failed: Unknown - No recipients specified`; box `Complete with Errors` with `Sent: 9` and `Failed: 1`. In every `html_body` the letter's own style line `p, li { white-space: pre-wrap; }` is unchanged: its curly brackets are no variable. A failure names every difference: client, field, stored, handed | R2, R5, R6, R12, R16 to R20, R22 to R25; **pin**, one marker for each gap: G4 (Change 3), G6 (Change 7), G9 and G12 (not decided), G11 (accepted), G31 and G52 (Change 5; of G52 only a space inside the brackets), G32 (Change 6), G33 (not decided) | `core/template_engine.py:85`: write whole numbers with commas. For the files: `core/attachment_matcher.py:133`: match only at the start of the name. For the style line: `core/template_engine.py:28` and `:37` together: take every text in curly brackets for a variable (two guards protect it) |
| `test_golden_file_is_complete` | Read the golden file and 9.3 | Every client of both campaigns has exactly one entry with every field of 9.3, and no other entry is there | P28 | Take one client out of the file |
| `test_universal_bcc_after_the_letter[typed last, emptied, replaced]` | Office ready (the flow list: no client has a BCC of its own). The letter is taken over with the Universal BCC box empty, or with `old.records@example.com` in it; only then is `records@example.com` typed, the box emptied, or the old address replaced by the new one (`.compose(universal_bcc=…)` alone). Send tab; Start, Yes, to the end. Then one more change of the subject, the Send tab again and a second run | First run: typed last, no email has a BCC; emptied and replaced, all eight still go to `old.records@example.com`, and the new address gets nothing. Second run: every email carries exactly what stands in the box | **pin** G4 and G61, Change 3 | `ui/main_window.py:449`: read the box when the emails are put together |
| `test_universal_bcc_with_two_addresses[none, one of them, both]` | A list of one client whose own BCC cell is empty, holds `records@example.com`, or holds `records@example.com; audit@example.com`; in the Universal BCC box stands `records@example.com; audit@example.com`; Start, Yes, to the end | The box is taken as one text. Handed as BCC: `records@example.com; audit@example.com`; `records@example.com; records@example.com; audit@example.com`; `records@example.com; audit@example.com; records@example.com; audit@example.com` | R6; [Outlook] 6, no. 13 | `core/email_builder.py:241`: add only the first address of the box |
| `test_preview_shows_neither_cc_nor_bcc[or, and]` | One campaign of 9.3; Preview on each of the ten clients, one after the other; then Start, Yes, to the end | For every client Preview shows the To, subject and letter that are handed later, and the same files in the same order (`📎` before the file for everyone, `🔗` before each of the client's own); for the client without an address it shows `(no recipients)`. The CC and BCC addresses that are handed stand nowhere on the tab (among them Bharat's CC `accounts@example.com`). Preview works the files out by a copy of the rules of its own, which no other check looks at | R22 to R25 as Preview shows them; **pin** G4, Change 3 | `ui/tab_preview.py:372`: fill the CC line as well (line 444 only empties it when nobody is ticked). For the files: `core/email_builder.py:437`: treat AND as OR in Preview's copy |
| `test_inline_picture[goes out, refused]` | Office ready; a small picture made by the test stands in the letter; Send tab; Start, Yes; then the same with the picture refused (`refuse_attachment("*.png")`: its file has a random name) | Goes out: in each of the eight emails it is the first attachment, with a content id of `image_` and eight characters; the letter shows it through `cid:` and that id, and holds no `data:image` any more; its bytes are those of the picture; no `.png` is left in the temporary folder. Refused: all eight emails are handed all the same, with the notice and the client's own file, and count as sent; the letter still holds the picture as `data:image/png;base64,` text; only the log says so, one line that begins with `Could not embed image: ` for each email; one `.png` for each email stays in the temporary folder | [Outlook] 1.4; second half **pin** G110, decided | `core/outlook_sender.py:413`: do not attach the picture. For the pin: `core/outlook_sender.py:432`: raise the error again instead of noting it |

### 10.7 Part C: `tests/test_safety_net_contracts.py` (T1)

Contracts whose check stands elsewhere are listed in 10.12.

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_c1_file_that_cannot_be_attached_holds_the_email_back` | Office ready; `refuse_attachment("203_GSTR3B.pdf")`; Start, Yes; then accept everything and Retry | Row 2 is not handed; its line is `✗ Failed: chandra@example.com - Not sent - could not attach: 203_GSTR3B.pdf (file may be open, moved, or renamed)`; the other seven are; box `Complete with Errors`; `↻ Retry 1 Failed`; after Retry, box `Complete`, each of the eight has been handed once | C1, R27 | `core/outlook_sender.py:351`: send without the file |
| `test_c2_workbook_and_client_files_stay_byte_for_byte` | The fingerprint of the office's folder; then, through the window: Browse to the flow list; while it is loaded, put a byte-for-byte copy of the workbook in its place (`os.replace`); Refresh, read the folder, Rescan, a full run, Test Matching, a match report saved outside the office's folder, New Session, close. Meanwhile `os.remove`, `os.unlink` and `os.replace` are noted and carried out | The same fingerprint: nothing changed, added or deleted; the replacing succeeds (Windows refuses it while anybody holds the workbook open); eight emails were handed. Every file the app deleted or replaced lies in `data_folder` or in the test's own temporary folder (F3; both places are noted before the patches are undone, and something must have been noted) | C2, R9 | `core/excel_handler.py:53`: add a byte to the workbook when opening it. For "not locked", the same line: let openpyxl open the file itself. For the deletions: `core/outlook_sender.py:359`: make and delete a file beside the code |
| `test_c3_each_client_once_over_cancel_resume_and_retry` | Office ready; Start, cancel after 2; then rows 3 and 6 are refused; Resume, and cancel again after 2 more (rows 2 and 3); Resume to the end; accept everything; Retry | After the second cancel rows 0, 1 and 2 have been handed once each and nobody else; after the second Resume, box `Complete with Errors`, all but rows 3 and 6, once each; `↻ Retry 2 Failed`; after Retry, box `Complete`, each of the eight has been handed exactly once | C3 ("even after several interruptions"), as far as today's app keeps it ([19] G44, G45 are the rest) | `data/checkpoint.py:292`: give back every planned row. And `data/checkpoint.py:313`: start the list of the sent ones afresh at a Resume (with one interruption only, nobody would notice) |
| `test_c4_start_asks_and_no_changes_nothing[send, display]` | Office ready; Preview mode off, on; Start, No | Box `Confirm Send` / `Are you sure you want to send 8 emails?`, or `Confirm Display` / `Are you sure you want to display 8 emails?`; no progress file (it would be written at the click itself), nothing created in Outlook, status, list, buttons and ticks as before | C4, R29 | `ui/tab_send.py:599`: go on whatever the answer |
| `test_c7_attachments_are_exactly_these[or one code, or two codes, and, everyone off, client files off, both off]` | The three-client list and folder of 9.4 (a); the choices as named; Send tab | In the emails the Send tab holds, each client has exactly the files 9.4 (a) names: the notice first, then the client's own files, compared sorted because the app does not sort them | C7, R23, R25 | `core/email_builder.py:265`: do not look at the second switch (last two variants). For the others, in the same file: line 270: take no first code (the first four); line 281: treat AND as OR (`and`); line 261: do not look at the first switch (`everyone off`, `both off`) |
| `test_c8_save_cut_off_half_way_keeps_the_last_good_file[session, progress, saved list, preferences]` | Each with the app's own class or function: save a good state; then a second save breaks off in the middle of the write. For this one save the `open` that `utils/file_utils.py` uses is replaced by one whose file takes the first 40 characters and then raises `OSError`; no app file is changed | The file is byte for byte as before, and read afresh it gives the earlier state, whole. The broken save answers `False` (session), `(False, "Error saving list: …")` (saved list) or nothing (progress, preferences); the log has a line that begins with `Error saving session: `, `Error saving checkpoint: ` or `Error saving list: `, and nothing at all for the preferences; a `.tmp` with the first 40 characters stays behind | C8, R41 | `utils/file_utils.py:26`: `tmp_path = path`, so that it writes straight into the file (with line 27 alone the good save fails too: red for the wrong reason) |
| `test_c9_saved_list_follows_clients_and_names_the_missing_one` | The flow list; rows 0, 2 and 5 are saved as a list through the Recipients tab; in the workbook the rows are put in reverse order and the client of row 5 (Farida, 206) is taken out; Refresh (everyone is ticked again, G19); load the saved list | Exactly Chandra and Asha are ticked, now rows 4 and 6; box `Partial Load` / `1 saved recipient(s) are not in the current Excel data and were skipped:`, an empty line, `• farida@example.com` | C9 | `ui/tab_recipients.py:161`: no box. For the ticks: `data/recipient_lists.py:166`: go by the old row numbers |
| `test_c10_every_address_is_checked_and_no_row_is_dropped` | 150 clients; row 149 has the address `wrong@example`, row 120 none | `⚠ 1 invalid email(s)`, `Showing first 100 of 150 rows`, 150 rows on the Recipients tab, all ticked | C10, R4, R15 | `ui/tab_excel.py:615`: check only the rows shown |
| `test_c11_slow_work_runs_off_the_windows_thread[workbook, folder, connection, test email, run]` | Each is done once through the window; the driver's `.threads()` says in which thread. For the test email and the run the end box is announced before the click, so that the check also ends properly when the work is done inside the click | Never the window's own thread. For the connection this is said of the first one only, the connecting itself: straight after it the window asks Outlook in its own thread whether it is online (G124, see 10.14) | C11 | `start()` becomes `run()`: `ui/tab_excel.py:411`, `ui/tab_attachments.py:300`, `ui/tab_send.py:383`, `:567`, `:651`; each turns its own variant red |
| `test_c12_whole_mapping_comes_back[session, profile, profile with OR]` | A list with seven headings, so that every choice differs from the app's own guess. To, CC, BCC, Identifier 1 and 2 and AND are chosen in the drop-downs themselves (not through `load_list`, which uses the function that also restores). Session: File › Save Session, restart with Yes. Profile: Save Profile, change all six in the drop-downs, Load Profile, Yes. Profile with OR: the same, with OR saved and AND in place when the profile is loaded | All six come back each time | C12 | `ui/tab_excel.py:741`: leave out CC. For OR: `ui/tab_excel.py:750`: do not set it (a session cannot show this: a new window starts with OR) |
| `test_c13_mapping_change_keeps_hand_picked_ticks` | Rows 0 and 2 ticked; another CC column chosen in the drop-down | Rows 0 and 2 are ticked | C13 | `ui/main_window.py:388`: do not keep the ticks |
| `test_c14_test_email_goes_to_the_own_mailbox_only[normal, preview mode ticked]` | Two mailboxes, the second chosen; golden list, campaign `or`, with row 0 unticked, so that the first email is Bharat's, who has a CC and gets the Universal BCC; Send Test Email First, Yes | Box `Send Test Email` with the text of [Send] 2.5, no. 5, naming the second mailbox and `[TEST] ` + the first email's subject; one email to the second mailbox's address, from it, with that subject, CC and BCC never set, with all the files of that first email; no progress file; box `Test Sent`. With Preview mode ticked it is really handed all the same (no rule describes this; [Send] 4.9) | C14, R7 | `ui/tab_send.py:557`: leave the CC in; and, separately, `:558`: leave the BCC in |

**One existing test is corrected in part C**, "a save cut off half-way" (note T2; P17): see 10.13.

### 10.8 Part D: `tests/test_safety_net_excel_reading.py` (T3)

The small workbooks are those of 9.4 (b) and (c); every other list is described in its row.

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_list_chosen_with_browse[workbook, macro workbook]` | Browse… to the flow list; the same with a copy of it named `CLIENTS.XLSM` | The file's name, `8 rows`, `✓ All 8 emails valid`, the line at the bottom `Loaded 8 rows from Excel`; headings and rows as in 9.1, also in the table on the tab; everyone is ticked; the folder is remembered as `last_dir/excel` | feature F1, feature F3, feature F22, R8 | `ui/tab_excel.py:480`: other text. For the macro workbook `core/excel_handler.py:101`: take `.xlsm` out |
| `test_apply_reads_from_the_chosen_row_and_column` | Browse… to the list of 9.4 (c); Apply with 3 and 2 | The three headings and the three clients under them, nothing from column A or from rows 1 and 2; `Reloaded starting from row 3, column 2` | R10 | `core/excel_handler.py:150`: take no notice of the chosen row (`header_row_idx = 0`) |
| `test_only_apply_and_refresh_use_the_boxes[another sheet, restore, profile]` | The list of 9.4 (c), Apply with 3 and 2, `Client Name` chosen as Identifier 2. Then: the sheet `Second` is chosen; or the session is saved and the app restarted with Yes; or a profile is saved and loaded again | Row 1 is read as the headings: the title, `Column_2`, `Column_3`, `Column_4`; the real headings stand there as the first client; the column choices are gone (To is the title's column, all others `-- None --`). No box speaks of it. The boxes still say 3 and 2 after the change of sheet and after the profile, 1 and 1 after the restart | **pin** G23, Change 11; the limit of C12 | `core/excel_handler.py:150`: take the first row with more than one filled cell as the headings (turns all three red) |
| `test_sheet_chosen_by_hand_is_forgotten[restore, profile]` | `two_sheets.xlsx` of 9.4 (b): the sheet `Second` is chosen, To = `Email`, CC = `Accounts Email`, Identifier 2 = `Return Type`, AND, and only its second client (Jaya Prints) is ticked. Then the session is saved and the app restarted with Yes; or a profile is saved and loaded again. Send tab | The clients of `Clients`, the sheet in view in Excel, are listed instead, the Worksheet box says `Clients`, and the column choices are put back on them. Restart: row 1 is ticked, which is now Bharat Steels, and the one email goes to `bharat@example.com`; nobody of `Second` gets any. Profile: all three clients of `Clients` are ticked. No box says that this is another sheet | **pin** G23, Change 11 | `core/excel_handler.py:114`: read the last sheet instead of the one in view |
| `test_boxes_keep_the_last_workbooks_numbers[another file, new session first]` | The list of 9.4 (c), Apply with 3 and 2; in the second variant File › New Session, Yes; Browse… to the flow list; Refresh | After Browse eight clients, and the boxes still say 3 and 2. After Refresh six: the headings are now `Bharat Steels` and `bharat@example.com`, the first two clients are gone, and the only word is `Refreshed — 6 rows reloaded from file` | **pin** G49, Change 11 | `ui/tab_excel.py:440`: set the boxes back to 1 |
| `test_start_past_the_end_gives_an_empty_list[row, column]` | Browse… to the flow list; Apply with 50 and 1; or with 1 and 9 | `0 rows`, no columns, nobody on the Recipients tab, no error box; the line at the bottom says `Reloaded starting from row 50, column 1`, or `… row 1, column 9` | R10 | `core/excel_handler.py:226`: answer with an error when no column is left (`if not self.columns: return False, …`) |
| `test_heading_cells[empty, zero, number, space, date]` | The sheet has a remark in column A and, from column B on, `Client Code`, `Email`, the heading in question, `Client Name`; Browse…, then Apply with 1 and 2 | The heading becomes: for an empty cell and for the number 0 `Column_3` (counted from column B, the first one read, not from A); for the number 2026 `2026`; for a space a space; for the date 01-04-2026 `2026-04-01 00:00:00`. The client's value stands under it | R11 | `core/excel_handler.py:162`: count from 0 |
| `test_repeated_heading_keeps_the_right_hand_value` | Two columns `Amount`: 100 and 900 for the first client, 200 and an empty cell for the second; `{Amount}` in the subject | `Amount` is offered twice in the column boxes; the rows and the subjects hold the right-hand value only: 900, and for the second client nothing (the 200 is lost); no message | **pin** G26, Change 10 | `core/excel_handler.py:177`: keep the first |
| `test_headings_that_differ_only_in_capitals` | Headings `Client Code`, `Email`, `EMAIL`, the client with `left@example.com` and `right@example.com`; Browse…, the column boxes left as the app sets them; Preview; Start, Yes, to the end; then Refresh. (`load_list` cannot be used here: it finds `EMAIL` under `Email`, as the app does) | The app sets To = `EMAIL` by itself. Preview shows `right@example.com`, the email is handed to `left@example.com`. After Refresh To says `Email`; no message | **pin** G67, Change 10 | `core/email_builder.py:221`: take the chosen heading exactly |
| `test_blank_rows_are_skipped_and_blank_cells_stay_blank` | Two clients with a wholly blank row between them, then a third client without an address, the last cell of its row | Three clients at positions 0 to 2, all ticked; every row has all three headings, and the missing address is an empty text | R12 | `core/excel_handler.py:170`: keep blank rows. For the second half `:143`: ignore the used-range note (`reset_dimensions()`) |
| `test_row_with_only_a_space_counts_as_a_client` | A last row that holds one space | It is loaded, ticked and counted | **pin** G159, not decided | `core/excel_handler.py:170`: look at the trimmed text |
| `test_formula[never calculated, saved value]` | `=TEXT(A2,"000")` without, and with, the result Excel saves | An empty text; `001` | First **pin** G27, not decided; second R9 | `core/excel_handler.py:58`: read the formula itself |
| `test_wrong_used_range_note_drops_rows` | The flow list whose own note says `A1:C4` | `3 rows`, no warning | **pin** G25, not decided | `core/excel_handler.py:143`: ignore the note (`reset_dimensions()`) |
| `test_short_row_without_a_used_range_note_says_missing` | A list with a last column `Remark`, empty for the second of its two clients; the used-range note taken out (`rewrite_sheet`); `{Remark}` in the subject and the letter; Start, Yes, to the end. Once more with the note left in | Without the note the second client's subject and letter say `{MISSING}`; the only boxes are `Confirm Send` and `Complete`. With the note they are simply empty there | **pin** G68, Change 5 | `core/excel_handler.py:174`: fill a short row up with empty cells |
| `test_sheet_in_view_is_read_but_the_first_is_shown[refresh, apply]` | `months.xlsx` of 9.4 (b), saved with its second sheet, `Feb`, in view; Browse…; then Refresh, or Apply with 1 and 1 | The Worksheet box says `Jan` while February's client is listed. Refresh, and Apply as well, brings January's client; the box still says `Jan`; no message | **pin** G42, Change 12 | `ui/tab_excel.py:454`: show the sheet that was read |
| `test_another_sheet_or_apply_resets_columns_and_ticks[sheet and back, apply]` | `two_sheets.xlsx` of 9.4 (b); by hand To = `Email` (the app had guessed `Accounts Email`), CC = `Accounts Email`, Identifier 2 = `Return Type`, AND; rows 0 and 2 ticked. Then the sheet `Second` and back to `Clients`; or Apply with 1 and 1 | In between, the two clients of `Second`. At the end To is back at the wrong guess `Accounts Email`, CC and Identifier 2 are at `-- None --`, AND is still chosen, everyone is ticked; no message | **pin** G54 (Change 11), G58 (Change 2) | For G54 `ui/tab_excel.py:483`: put the columns back, but only when a list was there before (otherwise the first load changes too). For G58 `ui/tab_excel.py:475` and `:489`: remember the ticks of every list read and put them back |
| `test_sheet_names_ignore_capitals` | `load_file(path, "CLIENTS")` on the reader itself | The sheet `Clients` is read; an unknown name gives `Sheet '…' not found` | R13 | `core/excel_handler.py:65`: compare exactly |
| `test_file_that_cannot_be_loaded[old format, gone, damaged, locked]` | The flow list is loaded. Then: Browse… to a file `clients.xls`; or the flow list itself is renamed and Refresh is clicked; or Browse… to a file `damaged.xlsx` that is no workbook; or to a workbook that another program holds open for itself alone (the test opens it with Windows' own `CreateFileW` and no sharing) | Box `Error Loading File` with `File must be .xlsx or .xlsm format`; `File not found: ` and the full path; `Error loading file: File is not a zip file`; `Permission denied - file may be open in another program`. The eight clients stay on the tab, all ticked, under the old file's name; only the text `8 rows` is gone | R8; the third variant **pin** G130, not decided | `ui/tab_excel.py:418`: empty the tab when a load fails (all four red). For the first text also `core/excel_handler.py:101`: let `.xls` through |
| `test_failed_load_empties_the_reader_but_not_the_tab` | A list of eight clients, the last with the address `harsha.example.com` (no @); Validate Emails; Browse… to a damaged file; Validate Emails again | First the box `Email Validation Issues` with `Row 9: harsha.example.com: Missing @ symbol`. After the failed load the eight clients are still on the tab, but the button now says `Validation Complete` / `All 8 email addresses are valid!` | **pin** G29, not decided | `core/excel_handler.py:92`: do not empty the reader first |
| `test_error_cell_is_taken_as_text` | A client whose column `Balance` holds the saved error `#N/A`; `{Balance}` in the subject and in the letter; Start, Yes, to the end | Subject and letter say `#N/A`; the only boxes are `Confirm Send` and `Complete`, and the app's log holds no warning | **pin** G147, not decided | `core/excel_handler.py:177`: turn it into an empty text |
| `test_merged_cells_count_only_for_their_first_row` | Code and name merged over two clients | The second client has neither, and gets no client file | **pin** G148, not decided | `core/excel_handler.py:177`: give the value of the row above |
| `test_codes_shown_with_zeros_lose_them` | Codes 1 and 2 as numbers with the cell format `000`, and a third client with the text `003`; `{Client Code}` in the subject | The table on the tab and the subjects say `1`, `2` and `003` | **pin** G144, not decided | `core/excel_handler.py:177`: fill up with zeros |
| `test_list_asked_for_during_a_load_is_dropped` | Hold the load of the flow list; ask for the other list as a file dropped on the tab does (`load_list(…, wait=False)`; Browse… is greyed out meanwhile); release | While the load is held: `Loading clients_flow.xlsx…`, and Browse… cannot be clicked. Afterwards the flow list is there with `8 rows`; the other never came; no message | **pin** G66, not decided | `ui/tab_excel.py:398`: wait and load it afterwards |
| `test_profile_loaded_during_a_load_mixes_two_campaigns` | Office ready; hold the next load and click Refresh; Load Profile (`other_profile`), Yes; release; Send tab | Box `Profile Loaded` / `Profile loaded successfully!`, although the profile's workbook was never read. The eight flow clients stand there with the other campaign's letter (`Audit papers for Asha Traders`) and its file for everyone (`Audit_Checklist.pdf`), without any file of their own | **pin** G66, not decided | `ui/tab_excel.py:398`: wait and load it afterwards |
| `test_new_session_during_a_load_brings_the_list_back` | Hold the load of the flow list; File › New Session, Yes; release | Straight after New Session: `No file selected`, nobody ticked. Once the load has ended, `clients_flow.xlsx` is back with all eight clients ticked; no message | **pin** G98, not decided | `ui/tab_excel.py:795` and `:415`: forget a list that arrives after New Session |
| `test_columns_are_guessed_by_these_words[plain, email before to, cc first, paid, no address]` | Browse… to a list with the headings `Client Code, Email`; `To Address, Client Code, Email`; `CC Email, Client Mail`; `Paid, Client Code, Email`; `Name, Code, Phone` | To and Identifier 1 are: `Email`, `Client Code`; `Email`, `Client Code`; `CC Email`, `Client Mail`; `Email`, `Paid`; `Name` (simply the first column), `Code`. CC, BCC and Identifier 2 stay at `-- None --` | R14; the last three **pin** G28, not decided | `ui/tab_excel.py:511`: do not guess (all five red). For the order of the words `:525`: `'to'` before `'email'` (turns the second red) |
| `test_change_saved_in_excel_counts_only_after_refresh` | The flow list, with `Client Name` chosen as Identifier 2 (a choice the app would not make by itself); Asha's address is changed in the workbook and saved; Send tab; then Refresh and the Send tab again | Before Refresh the email still goes to the old address, without a word; after it to the new one; Identifier 2 is still `Client Name` | feature F1; the whole check is marked **pin** G152, not decided | `ui/tab_excel.py:702`: do not put the columns back. For the first half `ui/main_window.py:477`: read the workbook afresh when the Send tab opens |
| `test_renamed_heading_is_swapped_for_the_guess_at_refresh` | To = `Client Mail`, chosen by hand; in the workbook it becomes `Mail of client`, beside `CC Email`; Refresh | To is now `CC Email`; no message | **pin** G81, Change 11 | `ui/tab_excel.py:730`: say so and leave To empty |
| `test_rows_and_columns_hidden_in_excel_are_loaded[row, column]` | The row of the second client is hidden in Excel; or the column `Old Email`, left of `Email`, is hidden | Row: both clients are loaded and ticked. Column: the app sets To = `Old Email`. No message | Row: **pin** G84, decided. Column: **pin** G149, not decided | Row: `core/excel_handler.py:57` and `:143`: open the workbook in the ordinary way (`read_only=False`) and leave hidden rows out (the read-only way does not know which rows are hidden). Column: `ui/tab_excel.py:527`: look at the headings from right to left |
| `test_validate_emails_button` | Addresses: blank, `ashaexample.com`, `a@@example.com`, `a@example`, `a@example.com, b@example.com`, `asha@gmial.com`, and one that is right | The label counts only the wrong ones that are not blank; the button's box lists every blank and wrong one and `Did you mean asha@gmail.com?`, each with its Excel row ([Tabs] 2.6) | R1 to R4 | `core/excel_handler.py:424`: leave out the blank ones |

### 10.9 Part D: `tests/test_safety_net_matching.py` (T4)

The small lists and folders are described in the rows and made with `write_list` and `write_files` (8.5).
Unless a row says otherwise: the headings are `Client Code`, `Client Name`, `Email`; the column choices are
those of 9.1; everyone is ticked; there is no file for everyone; subfolders are not ticked. "Gets" means:
what stands in the email the Send tab holds (`.file_names(row)`). Names of client files are compared as
sorted lists, because the app does not sort them, and never as sets, because a name that stands there
twice must be seen. A check that releases a held reading waits with `.wait_for_reads()` before it opens the
Send tab again; without that wait its break mostly goes unseen (tried).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_code_anywhere_in_the_name_ignoring_capitals` | Two clients: the code `101` as a number, and the code `abc77` as text with a space before and behind it. Files `101_a.pdf`, `X101.PDF`, `Challan_20261010.pdf`, `ABC77_b.PDF`, `77.pdf` | 101 gets the first three, abc77 only `ABC77_b.PDF` | R22; **pin** G11, accepted | `core/attachment_matcher.py:133`: match only when no letter or digit stands beside the code; and, separately, compare capitals too |
| `test_folder_names_never_count` | One client with the code 101. The only file is `101/summary.pdf`; "Include subfolders" is ticked | The tab says `Found 1 files (…)`, so the file was read; yet client 101 gets no file | R22 | `core/attachment_matcher.py:133`: look at the whole path |
| `test_subfolders_only_when_ticked[off, on]` | The folder of the first row of this table, with `old/101_old.pdf` added to its five files. Off: Browse… to it as the app starts. On: first a click on "Include subfolders", then Browse… | At the start the box is not ticked. Off: `Found 5 files (…)`, and client 101 gets the three files of the first row. On: `Found 6 files (…)`, and client 101 gets `101_old.pdf` as well | R24 | `utils/file_utils.py:294`: always go into subfolders (turns "off" red); never go into them (turns "on" red) |
| `test_subfolder_tick_counts_only_after_rescan` | The folder of the row above, read with "Include subfolders" ticked. Then a real click on the box (`click()`, not `setChecked()`); wait until no folder is being read (today nothing is read here; without this wait the break mostly goes unseen); Send tab. Then Rescan, and the Send tab again | After the click the box is empty, but the tab still says `Found 6 files (…)` and client 101 still gets `101_old.pdf`. After Rescan it says `Found 5 files (…)` and client 101 no longer gets it | **pin** G17, not decided | `ui/tab_attachments.py:159`: read the folder again at a click on the box (the signal `clicked`) |
| `test_file_added_after_the_read_needs_a_rescan` | The flow list and the flow folder, read; then `201_late.pdf` is put into the folder; Send tab. Then Rescan, and the Send tab again | Before Rescan client 201 gets only `201_GSTR3B.pdf`, without a word; after it both files | feature F11, R24 | `core/attachment_matcher.py:124`: read the folder again before each answer |
| `test_and_with_one_code_empty_uses_the_other_alone[second empty, first empty]` | Identifier 2 = `Return Type`, AND. Three clients: 201 / GSTR3B; 203 / no Return Type; no code / GSTR1. Folder: `201_GSTR3B.pdf`, `201_GSTR1.pdf`, `202_GSTR1.pdf`, `203_GSTR3B.pdf`, `203_GSTR1.pdf` | In both variants client 201 gets only `201_GSTR3B.pdf`. This proves that AND is in force: with OR the other two clients would get the same files as here. Second empty: client 203 gets both files with 203. First empty: the client without a code gets `201_GSTR1.pdf`, `202_GSTR1.pdf` and `203_GSTR1.pdf`, all of them other clients' files | **pin** G12, not decided | `core/email_builder.py:281`: with AND, both codes or no file |
| `test_statistics_count_each_code_alone` | Identifier 2 = `Return Type`, AND. Clients 101 / GST and 202 / GST; files `101_GST.pdf` and `202_ITR.pdf` | The match line reads `<b>3/3</b> identifiers matched (100%) ✓`: it counts the three codes 101, GST and 202, not the two clients. Client 101 gets `101_GST.pdf`; client 202 gets no file | **pin** G15, not decided | `ui/main_window.py:374`: hand over only the codes of Identifier 1 (the line then reads `2/2`) |
| `test_match_line_and_its_list[all, two missing]` | The flow list and the flow folder. For "two missing" the files of 207 and 208 are deleted before the folder is read | All: `<b>8/8</b> identifiers matched (100%) ✓`, and no red line. Two missing: the line begins `<b>6/8</b> identifiers matched (75%)` and ends in `2 unmatched</span>` ([Tabs] 3.3); the red line `2 identifier(s) have NO matching files`; its button View List opens the box `Unmatched Identifiers`, which names 207 and 208 | feature F11 | `ui/tab_attachments.py:342`: other condition (`> 2` turns "two missing" red, `>= 0` turns "all" red) |
| `test_without_a_code_column_nobody_gets_a_client_file` | Office ready; Identifier 1 set to `-- None --`; Send tab again | Every email holds the notice alone; the match line still says `<b>8/8</b> identifiers matched (100%) ✓` and the Send tab `✓ All have attachments` | **pin** G118, not decided | `ui/main_window.py:366`: always tell the tab which codes there are |
| `test_answers_given_during_a_rescan_are_kept` | The flow list and the flow folder, read once; no file for everyone. Then Rescan, held before its first file; open the Send tab; release; wait until the folder has been read to its end; open the Send tab again. Then one more Rescan, and the Send tab once more | The tab says `Found 8 files (…)`, but the match line says `0/8 … (0%)` and no client gets a file. After the second Rescan every client gets its own file | **pin** G14, not decided | `core/attachment_matcher.py:94`: forget the answers at the end of the read |
| `test_emails_put_together_during_a_folder_read` | The flow list; Outlook connected; the notice added as the file for everyone. Then the flow folder, its first read held after three files; open the Send tab; Start, Yes, while the read still waits | The tab says `✓ All have attachments`, and the run ends with the box `Complete`. But only the clients whose file had been read by then (the first three files of the folder, here those of 201 to 203) are handed the notice and their own file; 204 to 208 are handed the notice alone | **pin** G65, 1.1 (question 3) | `ui/tab_send.py:582`: do not start during a read |
| `test_emails_stay_without_files_after_the_folder_has_been_read` | As the row above, but release before Start: wait until the folder has been read, open the Send tab again, Start, Yes | The Attachments tab says `Found 8 files (…)` beside `3/8 … (38%)`. Opening the Send tab again does not help: 204 to 208 are handed the notice alone, under `✓ All have attachments` | **pin** G65 together with G14, not decided | `core/attachment_matcher.py:94`: forget the answers at the end of the read (the break of the row above leaves this check green) |
| `test_resume_during_a_folder_read_sends_without_the_files` | S-CANCEL2; hold the next folder reading before its first file; restart with Yes; Send tab; Resume | No question. Rows 2 to 7 are handed the notice alone, under `✓ All have attachments`; box `Complete` | **pin** G65, 1.1 (question 3) | `ui/tab_send.py:668`: do not resume during a read |
| `test_profile_after_an_earlier_folder_leaves_clients_without_files[before the first file, after three files]` | The flow folder read; hold the next load and the next folder reading (`after_files` 0 or 3); Load Profile (`other_profile`, `wait=False`); wait until the folder reading stands at its hold, and only then release the load; wait until the list is there (`.wait_for_list()`); release the folder reading; wait; Send tab | No client of the other list has a file of its own; or only 301, 302 and 303 have. The folder was read to its end (`Found 5 files (…)`), and the tab says `✓ All have attachments` both times. In real use chance decides which of the two happens | **pin** G50, not decided | `core/attachment_matcher.py:59`: set the number of files back to 0 |
| `test_folder_chosen_during_a_read_is_never_read` | Hold the read of the flow folder; Browse… to the other folder; release | The box shows the other folder, the files in use are those of the flow folder | **pin** G63, not decided | `ui/tab_attachments.py:284`: read it afterwards |
| `test_same_folder_chosen_again_during_a_read_loses_its_first_files` | The flow list; the first read of the flow folder held after three files; Browse… to the same folder again; release; wait until the read has ended; Send tab | `Found 5 files (…)`: the three files read before the second choice are lost. 201 to 203 get no file, 204 to 208 get theirs | **pin** G63, not decided | `ui/tab_attachments.py:284`: read it afterwards |
| `test_new_session_during_a_folder_read_keeps_its_files` | The flow list; the read of the flow folder held before its first file; New Session, Yes; release; wait until the read has ended; the flow list again; Send tab. Then Rescan, and the Send tab again | The Folder box is empty, yet the line under it says `Found 8 files (…)` and every client gets its file from the old folder. Rescan only says `No directory set. Use 'Rescan' to refresh.`, and the clients still get the files | **pin** G64, not decided | `ui/tab_attachments.py:302`: when no folder is set any more, ignore the read and empty the matcher's list as well (ignoring it in the window alone changes nothing for the clients) |
| `test_folder_that_cannot_be_opened_keeps_the_old_files` | The flow list and the flow folder, read; no file for everyone. Then Browse… to a folder that does not exist; Send tab | Box `Error` / `Cannot access directory: Path does not exist`. The Folder box shows the new name and Rescan cannot be clicked, but the line still says `Found 8 files (…)` and every client gets its file from the old folder | **pin** G97, not decided (Change 4 covers only a folder that comes from a profile) | `ui/tab_attachments.py:266`: set the name only when it worked |
| `test_folder_that_disappears_reads_as_empty` | The flow list, the notice and the flow folder, read. The folder is deleted; Rescan; Send tab | `Found 0 files (0 B). Use 'Rescan' to refresh.` and no box; every client gets the notice alone | **pin** G16, not decided | `utils/file_utils.py:320`: raise the error (not line 317, which is for a folder that Windows refuses) |
| `test_folder_read_that_breaks_off_looks_complete[closed subfolder, connection lost]` | The notice is the file for everyone. Closed subfolder: clients 201 to 203, subfolders ticked, `open/201_a.pdf`, `open/202_a.pdf`, `closed/201_b.pdf`, `closed/203_b.pdf`; the test makes Windows refuse the folder `closed` (its own function in the place of `os.scandir`, for that folder only). Connection lost: the flow list and the flow folder; the listing ends with an error after three files (the same way). Send tab | No box, no warning in the log, and `✓ All have attachments`. Closed subfolder: `Found 2 files (…)`; 201 goes without `201_b.pdf`, 203 gets the notice alone. Connection lost: `Found 3 files (…)`; 204 to 208 get the notice alone | **pin** G69, decided | `utils/file_utils.py:296`: let `os.walk` report a folder it cannot open (closed subfolder); `:322`: raise the error (connection lost) |
| `test_filler_in_the_code_cell_brings_other_clients_files[-, NA, 0, .]` | One client with the filler as its code; files `201_GSTR-3B_Final.pdf` to `203_…` | That client gets all three files; the match line counts the filler as matched | **pin** G59, decided | `core/email_builder.py:271`: skip fillers |
| `test_code_shown_with_zeros_brings_other_clients_files` | Three clients whose codes are the numbers 1, 2 and 3 (not text) in cells with the format `000` (set with `edit_workbook`), so that Excel shows 001 to 003. Files `001_GSTR3B.pdf` to `003_GSTR3B.pdf` | The first two clients get only their own file. The third gets all three files, because every name holds a 3 | **pin** G144, not decided | `core/excel_handler.py:177`: fill up with zeros |
| `test_two_codes_in_one_cell_find_nothing[semicolon, slash]` | One client whose code cell holds `201; 202`, or `GST/101`. The folder holds `201_a.pdf`, `202_a.pdf` and `GST-101_a.pdf`, so there is something to find | The client gets no file. The red line is there, and its View List names the text of the cell as it stands | **pin** G179, not decided | `core/email_builder.py:270`: split the cell at the semicolon and at the slash |
| `test_every_kind_of_file_is_taken[lock file, empty file, shortcut, copy, old version in a subfolder]` | One client, 201. Beside `201_a.pdf` the folder holds one more file: `~$201_a.xlsx`; or `201_b.pdf` of 0 bytes (the test empties it itself); or `201_a.pdf - Shortcut.lnk`; or `201_a (1).pdf`; or, with subfolders ticked, `old/201_a.pdf` | Client 201 gets both files each time, in the last variant two files of the same name. Nothing is said: no box, the match line `<b>1/1</b> identifiers matched (100%) ✓`, and `✓ All have attachments` on the Send tab | **pin**, one for each variant in this order: G86, G155, G178, G154, G154; all not decided | `utils/file_utils.py:336`: leave out such names (lock file, shortcut, copy); line 312: leave out a file of 0 bytes; `core/attachment_matcher.py:91`: keep one file of each name (the last variant). Not line 300: it is used only with subfolders |
| `test_file_in_both_halves_is_attached_twice` | The flow list and the flow folder; the folder's own `201_GSTR3B.pdf` is also added as the file for everyone | Client 201 has `201_GSTR3B.pdf` twice and nothing else; every other client has it once, first, and then its own file | **pin** G177, not decided | `core/email_builder.py:287`: add a file only once. The two halves write the same path with different slashes, so the break compares `os.path.normcase(os.path.abspath(path))`; compared as they stand, nothing changes |
| `test_file_for_everyone_that_is_gone_still_counts` | The notice is renamed after it was added; Send tab; Start, Yes | `✓ All have attachments`; three failures `Not sent - could not attach: Office_Notice.pdf …`, then `Sending Stopped`, whose text blames Outlook | **pin** G162, not decided | `ui/tab_send.py:482`: look whether the files exist |
| `test_test_matching_box[nothing typed, no folder, match, no match]` | Each case twice: by the Test button and by the Enter key. Before each of the two, the list is emptied and its title put back to `Matched Files`; otherwise the second way finds the first one's answer and cannot fail | The title, in the order of the variants: `Enter an identifier to test`; `Scan a folder first (Browse… above)`; `Matched Files for: 201`; `No files match "999"`. Only for the match the list has a line: the file's name, two spaces, and its size on the disk in brackets, as `201_GSTR3B.pdf (… B)` | feature F11 | `ui/tab_attachments.py:390`: other text; and, separately, line 227: Enter is not joined to the test |
| `test_remove_on_test_matching_changes_nothing` | Client 101; the folder holds `101_a.pdf` and `1010_a.pdf`, which is not his. Type 101, Test; select `1010_a.pdf` in the list; right-click, Remove; Send tab | The list goes from `2 files` to `1 file`, so it looks done. The email still holds both files | **pin** G60, not decided | `ui/tab_attachments.py:237`: tell the matcher when the list changes |
| `test_file_dropped_on_test_matching_goes_to_nobody` | As the row above, but in the place of Remove the notice is dropped on the list (a drop event made by the test, handed to the list's own `dropEvent`) | The list goes from `2 files` to `3 files`; the email still holds only the two files found | **pin** G60, not decided | `ui/tab_attachments.py:237`: tell the matcher when the list changes |
| `test_match_report[saved, cannot be saved]` | The flow list; the flow folder without the files of 207 and 208; Generate Report into a temporary folder; or over an older report that another program holds open for itself alone (as in `test_file_that_cannot_be_loaded`) | Saved: box `Report Generated` with the path; the sheets `Summary`, `Match Details` and `Unmatched` with the numbers and names of [Tabs] 3.4: 6 files, 8 codes, 6 with and 2 without a file, `75.0%`; one line for each code; 207 and 208 as unmatched. Sizes are compared with the files on the disk; of `Generated At` only that it is a date. Cannot be saved: box `Report Not Saved` with its text | feature F11 | `core/attachment_matcher.py:456`: leave out the sheet `Unmatched`; `:397`: take no notice of a save that failed |
| `test_size_warnings[approaching, over]` | The limit is lowered for the check: `config.MAX_ATTACHMENT_SIZE_BYTES` = 1000 (this name alone; the text goes on saying 25MB, which comes from another name). Two files for everyone; their sum counts | Approaching: 800 bytes together give no warning; 801 bytes give `⚠ Static attachments (801 B) approaching 25MB limit`. Over: 1000 bytes still give `⚠ Static attachments (1000 B) approaching 25MB limit`; 1001 bytes give `⚠ Static attachments (1001 B) exceed 25MB limit!` | R26 | `ui/tab_attachments.py:469`: other condition ("over"); line 474: other share ("approaching") |

### 10.10 Part D: `tests/test_safety_net_state.py` (T5)

**Full set-up** means: Outlook connected; the golden list with To = `Email`, CC = `CC`, BCC = `BCC`, Identifier
1 = `Return Type`, Identifier 2 = `Client Code`, AND; the golden letter, its Universal BCC typed first; the
golden notice; the golden client folder with "Include subfolders" ticked; everyone ticked but rows 1 and 3.
Apart from To, a window chooses none of this by itself, so a part that is not saved or not brought back
is noticed. **The whole set-up** means what `.set_up()` gives (8.6).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_session_file_holds_exactly_this[files for everyone off, client files off]` | The full set-up; the switch named by the variant is taken off; File › Save Session | The session file holds the twelve keys of [Data] 4.1 and `_metadata`, and no other key, so none for sheet, row or column. The workbook, the notice and the folder stand there as full paths written with `/`; the six column choices, the subject and the Universal BCC are as set; `body_template` is the letter (compared as plain text, P12); `attachment_recursive` is true; in the first variant `enable_static_attachments` is false and `enable_dynamic_attachments` true, in the second the other way round; `selected_recipients` holds every row but 1 and 3; `selected_account` is `office@example.com`; `_metadata` holds only `saved_at` (less than a minute old) and `version` `1.8.0`. The line at the bottom says `Session saved` | feature F20 | `ui/main_window.py:505`: other key. For the switches and the subfolder tick: `ui/main_window.py:502` to `:504`: always save what a new window has |
| `test_restore_brings_back_the_whole_set_up[files for everyone off, client files off]` | The full set-up, the switch named by the variant taken off; open the Send tab and note its eight emails; restart with Yes; open the Send tab again | No box but the restore question. The whole set-up is as before. The Send tab holds the same eight emails, client by client: To, CC, BCC, subject, letter, file names (sorted) | feature F20, C12 | `ui/main_window.py:531`: leave out the BCC. Each of these must turn it red too: the columns (554), the first switch (547), the second switch (548), the subfolder tick (542) |
| `test_restore_question_always_says_custom_and_zero` | A session with six clients ticked; restart | `📁 File: clients_flow.xlsx`, `📝 Template: Custom`, `👥 Recipients: 0 selected`, `🕐 Last saved: 0 minute(s) ago` | **pin** G21, not decided | `data/session_manager.py:149`: read the right key |
| `test_restore_ticks_by_row_number` | Rows 0 and 2 ticked (Asha, Chandra); while the app still shows the old list, a new client is put on top in the workbook; restart with Yes; Send tab | Rows 0 and 2 are ticked, and the two emails are for the new client and for Bharat, who was row 1; there is none for Asha and none for Chandra. No box says so | **pin** G20, accepted | Two places, because the session holds no addresses: `ui/main_window.py:505`: save the addresses of the ticked rows as well; `:559`: tick the rows that hold them |
| `test_restore_forgets_the_mailbox[session, profile]` | Two mailboxes, the second chosen. Session: restart with Yes. Profile: Save Profile, choose the first mailbox, Load Profile, Yes. Then the Send tab; Start, Yes, to the end | The session file (`selected_account`), or the profile (`send`, `selected_account`), names the second mailbox; "Send from" shows `office@example.com (Office)`, and all eight emails are sent from that first mailbox. No box says so | **pin** G7: `session` Change 8, `profile` Change 4 | Session: `ui/tab_send.py:433`: once the box is filled, choose the mailbox the session names (at `ui/main_window.py:549` the box is still empty: a break there changes nothing). Profile: `ui/main_window.py:896`: choose the mailbox the profile names |
| `test_session_with_nobody_ticked_comes_back_with_everybody` | Nobody ticked; restart with Yes | All eight are ticked | **pin** G83, not decided | `ui/main_window.py:558`: also for an empty list |
| `test_answer_no_leaves_the_file_until_the_next_save[closing, automatic save]` | Restart with No; then close the window, or fire the auto-save | After No nothing is brought back, and the file still holds the list, the subject and the ticks; after the close, or after the auto-save, it holds the empty set-up: no list, subject, files, folder or ticks | **pin** G93, decided | `ui/main_window.py:678`: do not save an empty set-up. For the second variant `data/session_manager.py:340`: the same |
| `test_workbook_gone_at_restore_drops_columns_and_ticks[gone, cannot be opened]` | Flow campaign with choices made by hand: CC = `Client Name`, Identifier 2 = `Client Name`, AND, only rows 0 and 2 ticked. The workbook is renamed; in the second variant a damaged file is put in its place; restart with Yes; then Browse… to the renamed workbook; then fire the auto-save | Gone: box `Excel File Not Found` with the text of [Data] 6.3. Cannot be opened: box `Error Loading File` / `Error loading file: File is not a zip file`. Subject, letter, notice and folder are back, there is no list, nobody is ticked, and the line at the bottom says `Session restored`. After Browse the columns are the app's guess (To = `Email`, Identifier 1 = `Client Code`, nothing else, OR) and all eight are ticked, without a word. The auto-save writes this over the saved choices | **pin** G53, Change 11 | `ui/main_window.py:514`: keep the saved choices and apply them to the next list that arrives |
| `test_client_folder_gone_at_restore_is_not_mentioned` | The folder is renamed; restart with Yes; Send tab; then fire the auto-save | The restore question is the only box. The eight clients and the notice are back, the Folder box is empty; every one of the eight emails holds the notice alone, and the tab says `✓ All have attachments`. After the auto-save the session file has forgotten the folder | **pin** G90, not decided | `ui/main_window.py:540`: say so |
| `test_empty_app_is_offered_for_restore` | Start, do nothing, close, start | The restore question comes, with an empty file name | **pin** G115, not decided | `data/session_manager.py:121`: ignore the editor's style text |
| `test_auto_save_every_three_minutes_but_not_during_a_run` | Look at the timer. With no session file yet, fire it. Delete the session file, park a run at pause 2 and fire it again. Then close the window (`.window.close()`), Yes to `Sending in Progress` | The timer is running and repeats every 180 000 ms. The first firing writes the session file. During the run no file comes. The closing writes it, although the run has not ended | R39 | `data/session_manager.py:336`: do not pause; and, separately, `:322`: the timer is joined to nothing |
| `test_new_session_clears_the_first_four_tabs[yes, no]` | Office ready, with a Universal BCC; File › Save Session; the Send tab in front; File › New Session | The question says only `This will clear all current data. Continue?`. Yes: no list, subject, letter, Universal BCC, files for everyone, folder or ticks are left; the first tab is in front; the session file is gone; the line at the bottom says `New session started`. No: the whole set-up, the tab in front and the session file are as before | feature F20 | `ui/main_window.py:632`: leave the list. For No: `ui/main_window.py:625`: go on whatever the answer |
| `test_save_session_is_no_separate_copy[new session, next save]` | Save Session; then New Session, or another list and the auto-save | The saved session is gone; it holds the other list. Neither says so | **pin** G161, not decided | `ui/main_window.py:626`: keep the file |
| `test_refresh_ticks_everyone_again` | Rows 0 and 2 ticked, the file unchanged; Refresh | All eight are ticked; `Refreshed — 8 rows reloaded from file` | **pin** G19, Change 2 | `ui/main_window.py:340`: keep the ticks |
| `test_search_text_decides_who_is_ticked_after_a_reload` | Nobody ticked; the search box holds `asha`; Refresh | Only Asha is ticked | **pin** G55, Change 2 | `ui/tab_recipients.py:296`: tick every row |
| `test_saved_list_ticks_every_row_with_that_address` | A list of three clients; the first two share an address (the second time written with a capital and a space at the end). Only the first is ticked; Save Selection… as `Demand notices`; then only the third is ticked; choose the saved list, Load | The first two are ticked, the third is not. No box. The Saved Lists box still says `Demand notices (1)`, the line below `2 of 3 recipients selected` | **pin** G56, decided | `data/recipient_lists.py:185`: tick only the first row with the address (the codes cannot be compared: the list file does not hold them) |
| `test_old_list_without_addresses_ticks_by_row_number` | Put a list file as the app wrote it before 5 July 2026 into the data folder: the keys of [Data] 4.3 without `recipient_emails`, rows [0, 2, 9]; restart with No (the Saved Lists box is filled when a window is built). A new client is put on top in the flow list's workbook; load it; untick everyone; choose the saved list, Load | Rows 0 and 2 are ticked: the new client and Bharat. Row 9, which does not exist, is left out. No box | **pin** G57, decided | `data/recipient_lists.py:168`: refuse it |
| `test_names_that_share_one_file[template-a sign, template-50 characters, saved list-a sign, saved list-50 characters]` | Save one under the first name, another under the second. A sign: `GST/Reminder`, then `GSTReminder`. 50 characters: two names that are alike in their first 50 characters and differ after them | One file, named by the letters, digits, spaces, `-` and `_` of the name, cut at 50 characters. The second time the question `Overwrite?` comes, with `Template '…' already exists. Overwrite?` or `List '…' already exists. Overwrite?`; it names the new name, not the one that will be lost. After Yes the file holds the second one, and the first name has gone from the box | R21; **pin** G105 (template), G106 (saved list), decided | `data/template_storage.py:50` and `data/recipient_lists.py:50`: put `_` for a character that is not kept; `:51` in both: cut at 60. (Keeping the slash only makes the save fail: red for another reason) |
| `test_template_save_load_delete` | Save As, change the letter, Load, Delete with Yes | The texts of [Tabs] 4.7; Load puts subject and letter back at once and leaves the Universal BCC | feature F8 | `ui/tab_compose.py:203`: do not set the letter |
| `test_picture_in_the_letter_is_kept[session, profile, template]` | A small picture made by the test is put into the letter with the editor's Image › From File…. Session: restart with Yes. Profile: Save Profile, another letter, Load Profile, Yes. Template: Save As…, another letter, Load. Then one client ticked; Send tab; Start, Yes, to the end | The email shows the picture through `cid:`, and the bytes handed over are those of the picture | feature F8, feature F20, feature F21 | `ui/components/rich_text_editor.py:432`: take the pictures out of the letter |
| `test_profile_round_trip` | The full set-up, files for everyone off; Send tab, note its eight emails; Save Profile. Then change everything: `ready_to_send("other")`, files for everyone on, client files off. Load Profile, Yes; Send tab | The profile has the layout of [Data] 4.6 with these values and no other key; `_profile_metadata` holds `version` `1.8.0`, `created_at` and `description` `Email Tool Profile`. Boxes: `Profile Saved`; `Load Profile?` with the file's name and `This will replace your current settings.`; `Profile Loaded` / `Profile loaded successfully!`. The whole set-up is back, except that all ten clients are ticked, and the eight emails noted are there again, field by field | feature F21 | `ui/main_window.py:861`: leave out the BCC. Each of these must turn it red too: CC, BCC and Identifier 2 (`:840`), the switches (`:894`), the subfolder tick (`:883`) |
| `test_profile_keeps_earlier_files_and_folder[none given, all missing]` | Office ready with the flow campaign. A profile for the next month: another workbook with the same eight clients, the other letter, and either no files and no folder, or a notice and a folder that do not exist; Load Profile, Yes; Send tab; Start, Yes, to the end | None given: only `Load Profile?` and `Profile Loaded`. All missing: between these two also `Some Attachments Missing` / `1 static attachment(s) were not found and will be skipped.` and `Attachment Folder Not Found` / `The attachment folder was not found:` with the folder. Both times `Profile loaded successfully!`; the old notice and the old folder are still there, and each of the eight clients is handed the new letter with the old notice and its own old file | **pin** G22, Change 4 | `ui/main_window.py:869`: always replace |
| `test_profile_without_its_workbook_keeps_the_old_list[gone, cannot be opened, not named]` | The flow list loaded, rows 0 and 2 ticked; a profile with the other letter whose workbook is gone, is a damaged file, or is not named; Load Profile, Yes; Send tab; Start, Yes, to the end | After `Load Profile?` come: gone, `Excel File Not Found` with the text of the profile ([Window] 2.2), then `Profile Loaded`; cannot be opened, `Profile Loaded`, then `Error Loading File` / `Error loading file: File is not a zip file`; not named, only `Profile Loaded`. Each time it says `Profile loaded successfully!`, and the new letter is handed to the two flow clients who were ticked | **pin** G77, Change 4 | `ui/main_window.py:835`: clear the list and the ticks first (at 848 only the first variant turns red) |
| `test_profile_with_its_workbook_gone_loses_its_columns` | In a new window: a profile with CC = `CC`, BCC = `BCC`, Identifier 1 = `Return Type`, Identifier 2 = `Client Code`, AND, the golden letter and folder, whose workbook is gone; Load Profile, Yes; the golden list is then put at that place and chosen with Browse…; Send tab | Boxes `Excel File Not Found`, then `Profile Loaded`. After Browse the columns are the app's guess (To = `Email`, Identifier 1 = `Client Code`, nothing else, OR), without a word: Asha's email also holds a file that AND would have kept out, and Bharat's has no CC | **pin** G53, Change 11 | `ui/main_window.py:848`: keep the profile's choices for the next list that arrives |
| `test_profile_for_the_list_on_screen_ticks_everyone` | Rows 0 to 2 ticked; a profile naming the same workbook | All eight are ticked; neither box says so | **pin** G164, not decided | `ui/main_window.py:340`: keep the ticks |
| `test_files_that_are_no_profile[other json, broken json]` | Load Profile with each | `Invalid Profile` / `This file does not appear to be a valid email profile.`; `Load Error` / `Invalid JSON file:…`; nothing changes | feature F21 | `ui/main_window.py:792`: accept it |
| `test_answer_no_changes_nothing[load profile, replace template, replace saved list, delete template, delete saved list]` | Save a template and a saved list; then change the letter and the ticks; then one of the five steps, answered No: Load Profile, Save As… and Save Selection… under the same name, Delete of the template, Delete of the saved list | The whole set-up is as before the step, and the folders `templates` and `recipient_lists` of the data folder have the same fingerprint | feature F8, feature F14, feature F21 | Go on whatever the answer: `ui/main_window.py:809`, `ui/tab_compose.py:244`, `ui/tab_recipients.py:210`, `ui/tab_compose.py:273`, `ui/tab_recipients.py:247` (one for each variant) |
| `test_two_preference_writers_keep_each_others_keys` | With the app started, so that its data folder exists (where it does not, both ways of saving do nothing and say nothing): `save_preference("last_dir/excel", "C:/one")`; then the theme manager's own save of `dark`; then `save_preference("last_dir/excel", "C:/two")` | After the second step and after the third both keys are there, each with its newest value | T5 | `utils/theme_manager.py:66`: start from an empty file; and, separately, `utils/file_utils.py:48`: the same |
| `test_window_size_and_last_folders_are_remembered` | Resize the window, which opens at 1100 x 750, to 1000 x 700; Browse… to the flow list, Browse… to its client folder; restart with No; click both Browse… buttons again and cancel | The new window is 1000 x 700. The choosers open where they were used last: `Select Excel File` in the folder of the workbook, `Select Attachments Folder` in the client folder itself (the `text` the guard notes, 8.3) | feature F22, R44 | `ui/main_window.py:73`: do not read it. For the folders: `ui/components/dialogs.py:113`: start nowhere |
| `test_two_windows_on_one_data_folder_share_everything` | Office ready, File › Save Session; Start, Yes, park at pause 2. A second driver on the same data folder: `ready_to_send()`; there tick only row 0 and fire the auto-save (its Send tab keeps its eight emails); there Resume Previous, to the end; then let the first run go on to its end | The second window shows Resume Previous and `⚠ Found incomplete session: 2/8 sent`, although that run is the first window's and still going. Its auto-save replaces the first window's session (ticks [0] instead of all eight). Its Resume hands rows 2 to 7, and the first run hands them once more: 14 emails, rows 0 and 1 once, the others twice | **pin** G24, Change 9 | `ui/tab_send.py:464`: compare who started the run; and, separately, `data/session_manager.py:36`: a file of its own for each window |

### 10.11 Part E: your two tools

**T7, `tests/test_office_pc_smoke.py`.** One check, `test_one_made_up_email_opens_in_the_real_outlook`
(marker `office_pc`). It is skipped unless the switch of P18 is set, and then says: `T7 opens one
email in the real Outlook. Start it with tests\manual\Run T7.bat`. With the switch it does, through the
app's own code:

1. First of all it wraps whatever `EnsureDispatch` and `Dispatch` hand out, so that no email made through it
   can be sent: `Send` raises an error with T7's own words, also when the app itself asks for it.
2. It connects (`OutlookSender.initialize()`) and prints every mailbox found (there must be at least one).
3. It puts one email together, to `nobody@example.com`, subject `TEST - please close without sending`, with a
   short letter that says what should be seen, one inline picture (a small blue square) and one made-up
   attachment, and hands it over with `send_email(email, display_only=True)`, which must answer `(True, "Email
   displayed in Outlook")`. It never calls `send_email` without `display_only=True`.
4. That answer is not enough: a picture that could not be put in, or a mailbox that could not be set, is only
   a warning in the app's log (tried). So T7 also checks that the app's log of this run holds no warning
   and no error.

The address ends in `example.com`, which no mail can reach, so even a click on Send by mistake reaches
nobody (P29). Before your sitting these steps are tried against the pretend Outlook, with the switch off
(`test_t7_opens_one_email_and_can_send_none`).

**`tests/manual/Run T7.bat`** holds exactly these lines, comments and `@echo off` aside: `setlocal` (the
switch ends with the file); `set "AET_REAL_OUTLOOK_SMOKE=1"`; `cd /d "%~dp0..\.."`; `py -3.14 -B -m pytest
tests/test_office_pc_smoke.py -s`; `pause`. You start it in the second working copy,
`C:\Apps-dev\advanced_email_tool`. In your usual project folder it refuses and says why (F1).

**The practice window, `tests/manual/practice_window.py`** (started by `tests/manual/Practice
Window.bat`: `pyw -3.14 -B`, no black window). You start it in the second working copy too. It does what
`main.py` does ([Window] 6.6), but first calls `apply_practice_fence()`, the one place that asks for the
refusal of F1. Because there is no black window, that refusal, and every error before the window is up, is
shown in a message box: what is wrong, and which folder to use.

- Its data (`data`) and its made-up office (`office`, Section 9) lie in one folder, `%TEMP%\Advanced Email
  Tool practice`, which **stays between two starts**, because some stories need closing and opening the app
  (1.2). The office is written only where a file is not there yet, so a workbook you changed, or have open
  in Excel, is left alone. A button "Start afresh next time" empties this one folder at the next start.
- The title is `PRACTICE - nothing is sent - Advanced Email Tool v1.8.0`.
- A small second window, "Practice switches", has: a list of the clients whose email shall fail (ticks);
  a tick "The save of progress fails"; a tick "Outlook cannot be reached"; the list of what the pretend
  Outlook was handed so far (time, to, subject, files, and `sent`, `displayed` or `refused`); and the folder
  with the made-up workbooks, to copy.
- Message boxes, file choosers and the pause between emails are the real ones.
- `practice_window.py --check` builds both windows off-screen, prints one line of JSON (`data_folder`, `title`,
  `outlook_is_pretend`, `switches`), saves nothing and ends. It finds out about Outlook by looking at the
  loaded module `win32com.client`, never by connecting: with the fence left out, connecting would start the
  real Outlook. The checks below use it, with a `TEMP` of their own, so that your practice folder is never
  touched.

`tests/test_safety_net_tools.py`:

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_t7_is_skipped_and_says_why` | A run of only that file in a small copy, without the switch | One skipped, none passed, with the sentence above | Take the skip out (with the stand-ins in place it then fails: Outlook is refused) |
| `test_t7_opens_one_email_and_can_send_none` | T7's own function is called as an ordinary function, with the switch off and the pretend Outlook of 8.4 in the gate; then, while T7's refusal is still in place, the app is asked to send another email (`send_email(email)` without `display_only`) | The mailbox was printed; exactly one email was displayed and none sent: to `nobody@example.com`, subject `TEST - please close without sending`, the picture first (with its content id) and then the made-up file, from the pretend's mailbox; the second email is refused with T7's own words, and still nothing was sent. With a pretend that refuses the picture, or the mailbox, T7 fails | Take T7's refusal of `Send` out; separately, `core/outlook_sender.py:360`: call `mail.Send()` in display mode; separately, do not look into the app's log |
| `test_run_t7_file_sets_only_the_switch` | Read `Run T7.bat`, comments and `@echo off` aside | Exactly these five lines, in this order: `setlocal`; `set "AET_REAL_OUTLOOK_SMOKE=1"`; `cd /d "%~dp0..\.."`; `py -3.14 -B -m pytest tests/test_office_pc_smoke.py -s`; `pause` | Add a second test file; separately, take `setlocal` out (the switch would then stay on in a command window the file was started from) |
| `test_practice_window_starts_fenced` | `practice_window.py --check` as a program of its own, in a small copy that also holds `tests/manual/practice_window.py`, with `TEMP` pointing beside the copy (8.8), so that the author's own practice folder is never touched | Exit code 0 and one line of JSON: the data folder lies in `<TEMP>\Advanced Email Tool practice`, where `logs\app.log` now stands; Outlook is the pretend one (`--check` looks at the loaded module and never connects to find out); the title is `PRACTICE - nothing is sent - Advanced Email Tool v1.8.0`; the copy holds no new file and no `.app_data` | In `practice_window.py` call only `install_outlook_stand_ins()` in the place of `apply_practice_fence()`. (With neither of them the program stops at a missing name, which proves nothing) |
| `test_practice_window_refuses_beside_a_data_folder` | The same in a small copy with a made-up `.app_data` | Exit code 4 and the refusal, naming that folder and the second working copy; no line of JSON, so no window was built; the made-up folder has the same fingerprint, and nothing was written into `TEMP` | Leave F1 out of `apply_practice_fence()` (the launcher must not ask a second time itself: with two calls, leaving out one is not noticed) |
| `test_practice_folder_stays_and_starts_afresh_when_asked` | `--check` three times in one small copy: after the first a made-up file is put into the practice folder; before the third, "Start afresh next time" has been asked for; a file that is not ours lies beside the practice folder | After the second start the made-up file is still there; after the third it is gone, and the file beside the folder is untouched | Empty the folder at every start; separately, never |
| `test_practice_switches_do_what_they_say[client fails, save fails, no outlook]` | Inside this run: build the practice window with a temporary folder, the pause between emails replaced for the test (P8) and the app's save function put back at its end; use each switch; make runs of three of the flow clients | Client fails: with Bharat ticked the box is `Complete with Errors`, the Send tab's list says `Failed: bharat@example.com - Error: made-up refusal`, and the list of the switches window shows `sent`, `refused`, `sent`; with the tick taken away the next run is `Complete`. Save fails: after a run that was recorded the tick goes on, and a second run leaves the progress file byte for byte as it was, while a session can still be saved; with the tick off a third run changes the file. No outlook: with the tick on the connection is refused and Start stays off; with the tick off Refresh connects. The gate has noted no breach | Connect the switch to nothing (each of the three) |

### 10.12 Nothing left out

**Contracts.** Every contract C1 to C14 has a check that can fail:

| Contract | Its checks |
|---|---|
| C1 | `test_c1_…`; the two of `test_outlook_sender_attachments.py` |
| C2 | `test_c2_…`; the three of `test_excel_handler.py` |
| C3 | `test_c3_…`, `test_run_continued_after_a_restart`, `test_cancel_while_an_email_is_going_out`, `test_two_clients_with_one_address_…`; `test_checkpoint.py`, `test_tab_send_resume.py`. Where today's app does not keep it: G43, G44, G45, G71, G145 in 10.5, and `test_email_in_hand_when_the_app_dies_goes_out_twice` in 10.4 |
| C4 | `test_c4_…`. Resume and Retry do not ask: G2 in 10.5 |
| C5 | `test_standard_start_cancelled`, `test_cancel_while_an_email_is_going_out`; the corrected `test_cancel_lands_…` (10.13); `test_cancel_takes_effect_without_confirmation_dialog` |
| C6 | `test_standard_start_stopped`; `test_circuit_breaker_…`, `test_successes_reset_…` |
| C7 | `test_c7_…`, `test_golden_emails`, 10.9. Not kept after a Rescan: G14 in 10.9 |
| C8 | `test_c8_…`; the corrected `test_save_session_is_atomic_…` (10.13) |
| C9 | `test_c9_…`; the six of `test_recipient_lists.py` |
| C10 | `test_c10_…`; `test_validation_covers_all_rows_not_just_preview` |
| C11 | `test_c11_…` (the folder and the run had none); `test_tab_excel_async_load.py`, `test_tab_send_startup.py` |
| C12 | `test_c12_…`; `test_tab_excel_mapping.py`. Its limit: G23 in 10.8 |
| C13 | `test_c13_…`; `test_recipient_selection.py`. Refresh: G19 in 10.10 |
| C14 | `test_c14_…`, `test_test_email_that_does_not_go_out`; the two of `test_tab_send_test_email.py` |

**Rules.**

| Rules | Written down in |
|---|---|
| R1 to R4 | `test_validate_emails_button`, `test_c10_…` |
| R5, R6, R16 to R20 | `test_golden_emails`; R5 also `test_headings_that_differ_only_in_capitals`; R6 also `test_universal_bcc_with_two_addresses` |
| R7 | `test_c14_…` |
| R8 to R14 | 10.8. That the workbook is read from a copy in memory (R9): `test_c2_…` and `test_excel_handler.py` |
| R15 | `test_c10_…` |
| R21 | `test_names_that_share_one_file` |
| R22, R23, R25 | 10.9, `test_golden_emails`, `test_c7_…`; as Preview shows them: `test_preview_shows_neither_cc_nor_bcc` |
| R24 | `test_subfolders_only_when_ticked`, `test_folder_read_that_breaks_off_looks_complete`, `test_file_added_after_the_read_needs_a_rescan` |
| R26 | `test_size_warnings`, `test_size_warning_shows_when_attachments_exceed_limit` |
| R27 | `test_c1_…` |
| R29 to R36 | 10.4, 10.5, `test_c4_…`; R30 also `test_pause_lasts_as_long_as_the_delay_says` |
| R37 | `test_friendly_send_error_maps_common_com_failures` |
| R38 | `test_new_outlook_is_explained` (what the app then says; how it finds out is shut off by F5) |
| R39 to R42, R44 | 10.10, `test_c8_…`, the fence |
| R28, R43, R45, R46 | Not written down: see 10.14 |

**The approved tests.** Every point of T1 to T7 (Decisions Log, Session 0; [Tabs] 1.1) has its row: T1 in
10.7, T2 in 10.6, T3 in 10.8, T4 in 10.9, T5 in 10.10, T7 in 10.11. The point that T3 and T5 share, the
sheet that a restore forgets (G23), is `test_sheet_chosen_by_hand_is_forgotten` in 10.8. T6 stands in 10.4
(G6, G7) and, because they belong to the first repair, in 10.5 (G1, G2, G3, G5; P16).

**The edge cases of the Brief, Section 6 ("must handle").** Each has a check above, or one of the existing
tests: the search box and the Select buttons in `test_recipient_table.py`, Rescan in
`test_attachment_matcher.py`, a fresh Outlook connection for each thread in
`test_outlook_thread_safety.py`. A locked workbook is a variant of `test_file_that_cannot_be_loaded`, a report
that is open in Excel one of `test_match_report`, and the letter's own style lines are looked at in
`test_golden_emails`. Not written down: paths over 240 characters (R28) and text files in other encodings
(Import File).

### 10.13 The four existing tests that are corrected (P17)

Each keeps its name, its purpose and every assertion it has. Only what is named here is added or changed.

| Test | Part | The change | The break that must now turn it red |
|---|---|---|---|
| `test_tab_send_startup.py::test_failed_init_keeps_start_disabled_and_refresh_reconnects` | A | Before Refresh it also waits until the first attempt's thread has ended (`tab._init_worker.isFinished()`), not only for the label | `ui/tab_send.py:414`: Refresh does not connect again (this turns the old test red too). What shows the correction: `ui/tab_send.py:128`, a pause of 0.3 seconds after `self.done.emit(...)`: the old test is red with it (`Timed out waiting for: reconnect`), the corrected one must stay green |
| `test_tab_send_test_email.py::test_test_send_runs_off_the_ui_thread` | A | Straight after the worker's thread has ended, and before its other assertions, it waits until `tab.test_btn` can be clicked again (`wait_until`, a new argument of the test), so that the late "Test Sent" meets its own stand-in and never the next test, also when an assertion fails | `ui/tab_send.py:567`: `run()` instead of `start()` (this turns the old test red too). What shows the correction: `ui/tab_send.py:572`, the button is not switched on again: the old test stays green, the corrected one is red |
| `test_send_batch.py::test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | B | Cancel now comes after the pause has begun. The flag is no longer set in the progress callback, which runs before the pause: `time.sleep` is replaced for this one test by a recorder that notes each length and sets the flag at its third call. No recorded length is above 0.1; none is asked for after the flag; the three together are about 0.3 seconds, not 30 ([Tests] 5.2, test 2). The three assertions the test has today stay | `core/outlook_sender.py:537`: look at Cancel only once, before the pause; and, separately, `:540`: sleep the whole pause in one piece |
| `test_persistence.py::test_save_session_is_atomic_no_tmp_left_behind` | C | The assertion that no `.tmp` is left stays where it is, after the good save. Then a second save breaks off in the middle of the write (its state holds, after one ordinary key, a value whose `__str__` raises); it returns `False`, the file is byte for byte as before, and the first state can still be read, whole. After this broken save a partly written `.tmp` stays behind: that is today's behaviour ([Tests] 5.2, test 1) | `utils/file_utils.py:26`: `tmp_path = path`, so that it writes straight into the file (with line 27 alone the first, good save fails already) |

### 10.14 What no check writes down, on purpose

These stay in the lists they stand in. Codex may still add checks for them at step .5. **Two on this list
are HIGH: G51 and G62.** They need typing in the letter box, and no sub-phase of the first repair touches
that code.

- **How things look** (letters, colours, sizes, both themes): G113, G114, G117, G128, G134, G135, G167,
  G193, G197, G198; R45. No screen changes in the first repair, and pictures differ from PC to PC.
- **Typing and pasting in the letter box, its pop-up list and its tools:** G34, G51, G52 (but for a space
  inside the brackets, which the golden emails hold), G62, G72, G79, G80, G91, G94, G96, G99, G107, G120,
  G125, G126, G127, G137, G156, G157, G158, G169, G172, G174, G180, G186, G192.
- **What only the real Outlook, Excel, Windows or a second PC can show:** G18, G35, G36, G37, G38, G39,
  G95, G123, G124 (seen by `test_c11_…`, which leaves it aside), G136, G139, G140, G141, G143, G170, G171,
  G187; R43.
- **Rare or small faults outside the first repair's code:** G13 (cannot happen through the window), G30,
  G82 (its check raises an error inside a button's code, which the fence counts as a failure: F8), G85, G87,
  G88, G89, G92, G100, G101, G102, G108, G109, G111, G119, G121, G122, G131, G132, G133, G138, G142, G173,
  G175, G176, G181, G182, G183, G184, G185; R28, R46.
- **Wishes for more help rather than behaviour:** G150, G151, G153, G163, G165, G166, G168, G188, G189,
  G190, G191, G194, G195, G196.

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
   line changed, what the check then said. One change may serve several checks, but every row of
   Section 10 has a line of its own, and each of its variants is shown red by this change or by another one,
   which the line names. The break named in the row is the one to try first; if another small change shows
   the same, the line says which.
4. A check, or a variant, that cannot be made to fail is rewritten or dropped, and the table says which.
5. A break is judged by what the check says, never by the exit code alone: it must be red for the reason
   the row names.
6. Every throwaway copy blocks Outlook a second way (P35). A folder `.app_data` that a break left behind is
   deleted before the next run there; otherwise F1 refuses that run, which looks red for the wrong reason. A
   break that takes a box guard away is run with `-o faulthandler_timeout=8`. No break may open a window or
   start a program on the PC.

---

## 12. The gate: the expected emails are worked out twice

0.1 has no real-data gate (no real client file is used). In its place, at step .3:

1. **First working-out (part C, the test writer).** From the made-up office of Section 9 and the
   rules in words (the Brief and the audit's Section 5, R1 to R27), the test writer works out by its own
   means what each golden client's email must be, stores it in `tests/golden/emails_v1_8_0.json`, and only
   then runs the app and compares. Every difference is looked into: a slip in the working-out is
   corrected; a behaviour of the app that no rule describes is written down as today's behaviour,
   and if it is a fault it gets a new G number for you.
2. **Second working-out (step .3, a second clean-slate sub-agent).** It is given Section 9 of this
   plan, choice P12 (how plain text is taken from a letter), the Brief, and Section 5 of the audit (the
   rules R1 to R46 in words), and nothing else: not the app's code, not the fact sheets (they describe the
   code line by line), not Section 10, not `tests/golden/`, not the app's output. It is told one thing more:
   for this work the audit's Section 5 completes the Brief, whose rules are shorter (R6, R16) or left out
   (R19, R20). It writes its own script, `Phase 0.1 golden re-count script.py`, which builds its own answer in
   the form of 9.3, and it marks every value that no rule settles.
3. **The coder only compares** the second answer with the golden file, entry by entry; the golden file and
   the app's output are compared by the golden check itself. The coder writes `Phase 0.1 golden
   re-count.md`: what was compared, every difference, and how each was settled (a fault in the second
   working-out is corrected by its writer; a fault in the golden file goes to the test writer; a fault in
   the app goes to you with a new number; a point no rule in words settles is today's behaviour, written
   down, and nobody's fault; a wrong number is never frozen).
4. The golden check then runs in the suite like every other check.

**Can this work?** Yes: in the trial of 26-12-2026 a sub-agent worked out all 20 entries from the rules in
words before it saw the app's code, and the app agreed in all 180 values. Its answers are not in this plan,
so that the two workings-out stay independent.

---

## 13. How the nine steps run in 0.1

("Commit": a saved version in the project's history. "Green": the check passes. "Red": it fails.)

| Step | What happens | Done when |
|---|---|---|
| **.1 Plan + plan check** | This plan. Codex checks it, read-only. The coder verifies each point, fixes or rebuts it, and adds the answers table at the end | Status "approved for tests"; commit; you say "next" |
| **before .2** | The coder adds `pytest.ini` and `requirements-dev.txt` (Section 6.2) and runs the 82 tests under them **in a throwaway copy with Outlook blocked** (Build Plan, Section 6). Never in the second working copy: there is no fence yet, so the run would leave a data folder there, and from part A on the fence would refuse to start beside it (F1) | 82 passed; the second working copy still holds no `.app_data`; commit |
| **.2 Tests first, part A** | The test writer writes the fence and its checks, makes spikes SP1 and SP2, and corrects the two existing tests that depend on timing (weak-test note T3). Until the fence stands, nothing is run in the second working copy: the test writer works in a throwaway copy with Outlook blocked (P35), and the finished files are brought over when their checks are green there | Section 6.3, part A; each new check shown able to fail; commit; stop |
| **.2 part B** | The pretend Outlook, the made-up office, the driver; T6; the marked checks of the first repair (the 19, G145, G146); spike SP5; "Cancel during the pause" corrected | the same, for part B; stop |
| **.2 part C** | The expected emails of the made-up list, worked out from the rules before the app is asked (the "golden" emails; first working-out); T1; spikes SP3 and SP4; "a save cut off half-way" corrected | the same, for part C; stop |
| **.2 part D** | T3, T4, T5 | the same, for part D; stop |
| **.2 part E** | T7, the practice window and its two small start files | the same, for part E; then a coverage pass over all parts: every row of Section 10 has its check, no check is doubled, the files agree with each other; stop |
| **.3 Code (here: the gate)** | No app file is changed. The second working-out of the golden emails (Section 12). The whole suite is run three times in a row in a clean copy. A fourth run is started in a copy in which a made-up data folder (a "decoy") lies where the app's own would be: it must refuse and leave the decoy untouched | Section 12 settled; the runs agree; `Phase 0.1 fence proof.md` written; commit; stop |
| **.4 Disputes** | Only if a check and today's app, or a check and the Brief, disagree. The test writer corrects the check, or re-marks it as a check of today's behaviour under a new G number that comes to you. The app is never repaired here | Every dispute ruled; suite green |
| **.5 Break-it tests** | Codex looks for behaviour of today that no check writes down, and for ways past the fence, and adds checks (new files only, `tests/test_breakit_0_1_*.py`). The coder runs them and sorts every failure: Codex expected the wrong thing of today's app (the test writer corrects or re-marks the check), or a fault nobody had listed (a new G number for you; the test writer marks the check as today's behaviour) | New checks added; failures sorted; commit; stop |
| **.6 Review** | Codex reviews all the test code: holes in the fence, checks that cannot fail, timing, any way to the real Outlook. You are asked whether you want the second, adversarial review | Review saved word for word; commit; stop |
| **.7 Answers, .8 Settle** | As in CLAUDE.md. Everything reviewed in 0.1 is test code, so each fix is made by the test writer | Every finding fixed, rebutted or handed on |
| **.9 Close** | Your sitting: you run T7 (`tests/manual/Run T7.bat`) and try the practice window. Then the gate check with evidence, and the records are brought up to date | Section 14 |

---

## 14. Exit gate

0.1 is closed when all of these hold, each with its evidence named in the close report (the entry of step
.9 in the Decisions Log, Session 2):

1. The whole suite is green three times in a row in a clean copy, run with `py -3.14 -B -m pytest`,
   and the exact count is recorded (the 82 existing tests, not one fewer, plus the new checks; one is
   always skipped, T7).
2. The decoy proof of the fence is green, and so is the check that a fence with a hole is caught; and
   the run started beside a decoy data folder has refused and left the decoy as it was.
3. After those runs the copy holds no `.app_data` folder, no `.pytest_cache` and no file that was
   not there before, `__pycache__` aside.
4. `Phase 0.1 shown able to fail.md` has a line for every new check, and for each of the four
   corrected tests.
5. `Phase 0.1 golden re-count.md` shows the two workings-out and the app's output agreeing, with
   every difference settled.
6. Each of the 19 defects, and G145 and G146, has its marked check, and the list of all marked checks,
   sorted by what closes each (`py -3.14 -B -m pytest -m pins_today --collect-only`; P34), is saved in the
   close report.
7. Every contract C1 to C14 has its check, new or named (10.12).
8. No file of the app differs from version 1.8.0 (`git diff f5b9511 -- core data ui utils resources
   config.py main.py requirements.txt` is empty).
9. You have run T7 on this PC, by a double-click on `tests\manual\Run T7.bat` in
   `C:\Apps-dev\advanced_email_tool`, and seen one made-up email open in Outlook, unsent; and you have
   tried the practice window.
10. Nothing was released, and the version is still 1.8.0.

---

## 15. Open flags and what is carried forward

- **Carried into the plan of 1.1 (P2):** after every saved version your usual project folder is brought to
  the same state. In 0.1 that brings documents and tests only. From 1.1 on it would bring app code nobody
  has reviewed yet into the folder that sits beside the real data and the real Outlook. The plan of 1.1
  settles this before any app file changes.
- **Carried forward, not repaired in 0.1 (P17, P20):** the six other weak tests (the Test Matching
  test, the step-tick test, the "empty session" test, the column-mapping test, the "controls
  disabled while loading" test, and the OR half of the mapping test), to be repaired before or with
  Changes 4, 9 and 11 (Build Plan, Section 8).
- **Office-PC check 1** (Decided 46) is run after 1.1 is closed, not inside 0.1. What that PC needs
  is given to you word for word then.
- **Carried into the plans of 1.1, 1.2 and the releases:** points 12 to 21 of [Check] 2.3. Above all: 1.1
  clears the Retry Failed button when another list is opened, and until 1.2 the failed clients are noted
  nowhere else, so they would be lost sooner than today (point 12). And its question 3 (wait while the
  client folder is being read) stops a run that is started during the reading (G65) and must cover Resume
  Previous as well; it does not cure files looked up during a Rescan (G14) or a profile loaded after an
  earlier folder (G50), and emails put together during the reading still go out without files when the run
  is started after it (tried: five of eight clients) (point 13).
- **What rough versions of 1.1 and 1.2 showed** (tried on 26-12-2026, thrown away): 1.1 also turns
  `test_failed_clients_can_be_retried_after_a_look_at_another_list` red, on purpose: ask before the Retry
  button is cleared. 1.2 also turns the three cases of `test_today_g71_first_save_fails` red, because a
  record that is written whole at each save cures them; the plan of 1.2 lists them. A 1.2 that begins a new
  record at the next Start leaves `test_today_g75_failed_clients_forgotten_when_another_run_starts` green:
  then the failed clients are still forgotten.
- **For you, at no cost to 0.1:** which repair comes second ([Check] 2.4), and what the cells with the
  client codes hold (G144).

---

## 16. Records added while the work is done

*(Filled in as the steps run: the results of spikes SP1 to SP5; technical choices made while the
tests were written, word for word; rulings that change a locked name of Section 8; Codex's plan
check and the coder's answers table.)*

### 16.1 First answers to the spikes (26-12-2026, throwaway copies, this PC)

The test writer repeats each one in the part that needs it.

| Spike | Answer |
|---|---|
| SP1 | Yes: under the `pytest.ini` of 6.2 a run has no line `plugins:` any more, and the 82 tests pass |
| SP2 | Yes: with a hook in place, an error inside a button's code fails that one test and the run goes on. Without one the whole run dies (exit code 3221226505) |
| SP3 | Yes: three separate runs gave the same plain text, and the same HTML |
| SP4 | `1010_…` comes before `101_…` |
| SP5 | Yes: 101 reads back as `101`, and so does 101.0 written by openpyxl |
| The fence | With a rough version of F1 to F10 the 82 tests pass, and the folder holds nothing new afterwards; a run beside a data folder ends with exit code 4 and the message |
| F11 | A test that sleeps is ended after the limit, with the list of threads and exit code 1 |

### 16.2 The trial of Section 10 (26-12-2026; throwaway copies of version 1.8.0, this PC)

**How.** Eight sub-agents (Opus 5.6, none failed) wrote every row of the first full draft of Section 10 as a
test, each from this plan and its sheets, ran it on version 1.8.0, and then ran it against the break the row
names. A ninth only read the plan critically. Outlook was blocked, the clients were made up, and no app file
was changed. The coder then merged the results and tried what had been put together from several of them.
The throwaway tests and helpers are not kept in the project and are not shown to the test writer (P27).

| Part of Section 10 | Rows tried | Held as written | Corrected | New rows |
|---|---|---|---|---|
| The fence, your two tools and two of 10.13 | 31 | 9 | 22 | 8 |
| 10.3 The helpers | 10 | 1 | 9 | 4 |
| 10.4 The send flow, and one of 10.13 | 24 | 13 | 11 | 9 |
| 10.5 The first repair's own faults | 34 | 16 | 18 | 8 |
| 10.6 and 10.7 The emails and the contracts, and one of 10.13 | 18 | 6 | 12 | 1 |
| 10.8 Excel reading | 26 | 12 | 14 | 4 |
| 10.9 Matching | 24 | 5 | 19 | 7 |
| 10.10 Saved state | 27 | 10 | 17 | 3 |
| Together | 194 | 72 | 122 | 44 |

Of the 122 corrected rows, 37 only needed clearer words, 32 another expectation, 22 another break, 28 both, and
3 could not be done with the names Section 8 then had. Section 10 now has 233 checks in its tables (390 with
their variants), and T7.

**What mattered most:**

- **Checks that could not have failed:** the proof of the fence itself stayed green with a fence that moved
  only one of the seven names; the test email (its first client had no CC); the restore, the profile and
  Refresh (they compared values every new window has anyway); C3 with only one interruption; the "online" line.
- **Breaks that changed nothing, or turned a check red for the wrong reason:** among them those for G71, G116,
  Preview's CC line, the guessed columns, the kinds of files and the save cut off half-way.
- **Holes in the fence:** with T7's switch on, a test file named on the command line ran with Outlook not shut
  out; pytest's time limit stops once a test has failed; a test that undoes its patches lost its guard.
- **T7 as first worded** would have passed although the picture or the mailbox had failed.
- **Missing behaviour that decides who gets what:** a sheet chosen by hand is forgotten by a restore and by a
  profile, and the ticks land on another sheet's clients (G23); rows moved in the same list (G1); a folder
  reading that breaks off (G69); the email in hand when the app dies (G10).
- **A plan for the later repairs:** with rough versions of 1.1 and 1.2 the checks were made to turn red only
  where the sub-phase that closes them is named (P30; Section 15).

**The critical reader** had 40 points: 3 that would have stopped the test writer, 29 that should be fixed and 8
small ones. All are worked in.

**What was not tried:** T7 with its switch on (only you run it); the two `.bat` files; the practice window on a
real screen; `ProgressSaveSwitch` and `DummyOffice.build(keep=True)`; and the names of Section 8 as one whole:
they were merged from eight proposals, each tried in its own copy. The test writer finds out in part B, and
writes a needed change into this section.

**For the later runs:** all checks together take a few minutes. A run has a temporary folder of its own, so the
test files can be run side by side.
