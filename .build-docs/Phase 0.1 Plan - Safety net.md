# Phase 0.1 Plan — The safety net

> **What this file is.** The plan of sub-phase 0.1 of the Build Plan (`BUILD_PLAN.md`, Section 3):
> what is written, by whom, in which order, and how we know it is right. The test writer writes the
> tests from this file and from the Brief, so it is long and exact on purpose (Build Loop rule 4).
>
> **Status: APPROVED FOR TESTS (26-12-2026).** Every check was tried on version 1.8.0 (16.2); Codex checked the
> plan, and each of its 68 points is fixed or answered (16.3). **Corrected on 27-12-2026** wherever part A has
> shown a sentence to be wrong or incomplete; each such place names its ruling in 16.4, or its point in 16.6.
> **CLOSED on 28-12-2026:** all ten points of Section 14 are met (Decisions Log, Session 2, the session entry at its end).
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
| **[Check]** | `Phase 0.1 facts - Check of 26-12-2026.md` (eight Claude Opus 5.6 sub-agents): the new points G144 to G198, in its Section 2 the points for this plan, and in its Section 7 six more faults that came to light while Codex's points were tried (G199 to G204) | each point by an independent checker |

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
client work. The one yes or no that part A had left, about one small new file, you answered with yes on 27-12-2026 (16.5).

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
| **P5** | Outlook is shut out for the whole run by stand-in modules: the names `pythoncom`, `win32com` and `win32com.client` are taken, before any app code is loaded, by harmless look-alikes. A look-alike hands out a pretend Outlook only when the test has installed one; otherwise it notes the attempt and refuses. A noted attempt fails the test afterwards | The app loads those three names only inside functions ([Data] 1.4, [Outlook] 1.1), so this is early enough and nothing of the app is patched. A refusal alone would be swallowed by the app as an ordinary failed email ([Data] trap 8), so every attempt is recorded. A test that takes the look-alikes away gets them again at the next import (16.4, ruling 9) |
| **P6** | Message boxes and file choosers: a guard sits on Qt's own entry points. It records every box (kind, title, text) and gives the answer the test supplied. A box nobody answered gets a safe answer (No, Cancel, nothing chosen) and fails the test afterwards. It never raises an error from inside the window's own code | Off-screen, an unanswered menu or a dialog of the app's own blocks for ever, and a message box ends the whole run at once (tried on this PC). An error raised inside a button's code can end the whole run instead of failing one test ([Window] trap 2) |
| **P7** | Every add-on of pytest is switched off for every run, pytest-qt among them, through `pytest.ini`. The fence itself does the two things pytest-qt did for these tests: it lets the window handle what is still waiting before a test ends, while the test's stand-ins are still in place; and it catches an error raised inside the window's code and fails that test | pytest-qt is on this PC but not on the office PCs, and the tests behaved differently with and without it (weak-test note T3). Other add-ons differ from PC to PC as well. With all of them off, a run means the same on every PC |
| **P8** | No test waits in real time for the pause between emails. The pause is replaced at its one narrow place, the function `OutlookSender._interruptible_sleep`, and a run can be held at a chosen email. `time.sleep` is never replaced, except in the two checks that are about the pause itself (the corrected test of 10.13 and `test_pause_lasts_as_long_as_the_delay_says`): they have no window and wait for nothing | The Send tab's delay cannot go below 1 second, so eight emails would take 7 seconds or more ([19] 1.6). Replacing `time.sleep` would also change the tests' own waiting ([Window] trap 11) |
| **P9** | A test that runs longer than 300 seconds ends the whole run with a list of what every thread was doing: two settings that pytest 9 has itself (`faulthandler_timeout`, `faulthandler_exit_on_timeout`), in `pytest.ini`, and small hooks that set the limit where pytest does not: once a test has failed, while the test files are loaded, and after the last test (F11; 16.4, ruling 11); no extra package. Since 28-12-2026 the fence ends the run itself, by functions of its own in the place of Python's, because Python's way stands still for good when something computes at that moment (16.8, point 134) | A stuck test must never look like a pass ([Tests] 6: nothing sets a time limit today). Tried: the run ends by itself |
| **P10** | A test run writes nothing into the folder it runs in: pytest's cache is switched off in `pytest.ini`, and the documented command uses `-B` (no compiled files). The proof of "nothing written" leaves `__pycache__` folders out | [Tests] trap 7 |
| **P11** | `pytest.ini` and `requirements-dev.txt` are added by the coder **before** step .2, not at step .3 as the Build Plan's table said. Their content is fixed word for word in Section 6.2 | Every check is then written and proved under the settings it will always run with (a point from the check of the Build Plan). The Build Plan's table is corrected |
| **P12** | The golden emails compare the body as plain text (what a reader sees), not as HTML | The body from the window is Qt's own HTML page, whose exact text depends on fonts and on the Qt version ([Outlook] trap 11, [Window] 7). The approved T2 says "body text". **The method is fixed:** the HTML is put into Qt's own document and its plain text taken (`QTextDocument.setHtml()`, then `toPlainText()`). Not the app's own converter: it puts the line `p, li { white-space: pre-wrap; }` in front of every letter (tried). The method stands once, as `plain_text()` (8.4) |
| **P13** | A check that writes down a known fault carries the marker `pins_today(gap=…, closes_in=…)`, one marker for each gap (P22 says what `closes_in` may hold, and what goes into `note`), and begins its description with the approved words "pins today's behaviour — G#; change only through the Brief". This also holds for a check that meets a known fault in passing, as part of a larger end state. No check is marked `xfail`, and none calls `pytest.xfail()`: with the fence no test may expect to fail (16.4, ruling 7) | So that 1.1 to 1.3 can each list, by name, the checks they replace: `py -3.14 -B -m pytest --collect-only -q -m "pins_today(closes_in='1.1')"`. All of them, with their gaps, sorted by what closes them: P34 |
| **P14** | Test code follows the coding standards as far as they fit: every new file has the file header (Standard 3); helpers in `tests/support/` have the full function description (Standard 4), type hints and constants in `tests/support/constants.py`; a test function has a short description (what it writes down, and which rule, contract or gap). The 82 existing tests are not reformatted. The names of Section 8 read as what a test asks for (`sent_to()`, `ticked()`, `Hold.reached`), without a verb or an `is_`: a deliberate exception to Standard 2, for test helpers only. App modules are imported inside a fixture or inside the test itself, never at the top of a test file. CLAUDE.md (step .2) names only the fixtures; an import inside a test keeps its purpose just as well: a missing module fails that test alone and never stops the collection (tried). A test file that makes a Qt application or a window at its top is refused, and named (16.4, ruling 11). An assumption made in a test is marked `# ASSUMPTION(date)`, told in the report and entered in the Decisions Log (Standard 11) | Standards 1 to 9 were written for app code; a test's name and its three or four lines are its documentation |
| **P15** | Step .2 is split into five parts, A to E, with a commit and a stop after each (Build Loop rule 8). Section 13 has the list | The Build Plan calls 0.1 large |
| **P16** | The marked checks of the first repair (the 19, with G145 and G146) live in a file of their own, `tests/test_safety_net_record_of_a_run.py`. T6 (`tests/test_safety_net_send_flow.py`) keeps the Send tab's sound behaviour and the pins that are not among these (G6 and G7 from the approved T6; G8, G10, G40, G41, G103, G104, G112, G160, G200 and G201) | The approved T6 named six gaps; four of them (G1, G2, G3, G5) are among the 19. One file per later sub-phase's work list is easier to follow |
| **P17** | Four weak existing tests are corrected in place by the test writer, each with the smallest change that keeps its purpose: the reconnect test and the test-email test (note T3), "Cancel during the pause" and "a save cut off half-way" (note T2). The other six weak tests are carried forward (Build Plan, Section 8) and listed in Section 15 | The Build Plan's block of 0.1 |
| **P18** | T7 is switched on by one environment variable, `AET_REAL_OUTLOOK_SMOKE=1`, set only by the small file you double-click (`tests/manual/Run T7.bat`), and by three checks of the fence (10.2) in small copies that do not hold T7 and in which Outlook is blocked a second way (P35). It counts only as the run was started with it: a test that sets it meanwhile opens nothing (16.4, ruling 8); two more checks of the fence do so, one to prove this and one to prove that no small copy gets it. With it set, a run that asks for anything but T7 is refused before a test file is loaded. The Outlook stand-ins stand in that run too: T7 alone takes them away while it works, and puts them back (`real_outlook()`, 8.2). The data fence stays on. Without the switch, T7 is skipped and says why | [Data] trap 7: the switch must lift only the Outlook block, never the data fence |
| **P19** | Evidence files: `Phase 0.1 shown able to fail.md` (each check and the one small break that turns it red), `Phase 0.1 golden re-count.md` with `Phase 0.1 golden re-count script.py` (the independent second working-out), `Phase 0.1 fence proof.md` (the runs of the exit gate) | CLAUDE.md, *Files the loop produces* |
| **P20** | Two corrections that would be red on today's app are not made: the "empty session" test and the step-tick test (both because of G115: an empty body is never seen as empty). They stay as they are and are listed as carried forward | A check in 0.1 must pass on today's app ([Tests] 5.2, tests 5 and 6) |
| **P21** | Checks of the fence that have to see a whole run stop, fail or stay clean start one in a **small copy** of the project, as a program of its own (8.8). The checks that provoke a fault share one such run | A run cannot watch itself end. One shared run keeps this part short: with part A the whole suite, its small copies included, takes about a minute (27-12-2026) |
| **P22** | `closes_in` holds one of these and nothing else: a sub-phase (`"1.1"`), a change of the Brief that is decided but in no plan (`"Change 7"`), `"decided"` (your answer BH… says how, not when), `"not decided"`, `"accepted"` (you accepted it: G11, G20). What it hangs on goes into a third name, `note`, which may be left out: an open question of a sub-phase or of a change (`closes_in="1.1", note="question 2"`; `closes_in="Change 4", note="open question"`), a question that still has to be added (`note="new question"`), another sub-phase that may cure it first (`closes_in="1.3", note="1.2 may cure it first"`) | T2 to T6 also write down faults that no sub-phase closes yet ([Check] 2.2, point 5). Sorted by this word, the list is also the work list of the later repairs. With the question inside `closes_in`, the command of P13 passed over every check that hangs on one (tried) |
| **P23** | A box that a test announced and that never came fails the test too | Otherwise a test whose box has vanished would still pass |
| **P24** | The off-screen windows use the PC's own letters (`QT_QPA_FONTDIR` = the Windows fonts folder, set only if nobody has set it) | Without it Qt warns on every run and draws with no letters at all |
| **P25** | pytest is made to choose its own temporary folder at the start of the run, before F10 moves Python's | Otherwise every test's `tmp_path` lands inside the first test's folder (tried) |
| **P26** | The pretend Outlook refuses a file that is not there, as the real one does | Otherwise a check could pass with a client's file missing |
| **P27** | Before Codex saw this plan, every row of Section 10 was tried on version 1.8.0 by sub-agents with throwaway helpers: green as written, red with its break. What did not hold was corrected here (16.2). The rows corrected or added after Codex's check were tried in the same way (16.3). The throwaway helpers and trials are not kept in the project and not shown to the test writer | A wrong expectation is cheaper to find now than in five parts of step .2; the tests themselves stay the test writer's own work |
| **P28** | The golden emails are compared as handed to the pretend Outlook at the end of a whole run, not as held by the Send tab; the golden file has the form fixed in 9.3 | It is what a client would receive. The approved T2 asks for "through the main window" |
| **P29** | T7's email is addressed to `nobody@example.com`, a reserved address no mail can reach | T7 itself can send nothing. It cannot stop your own click on Send in the window Outlook has opened: that click never comes back to Python. With this address such a slip reaches nobody and only brings you a "not delivered" reply. A block inside Outlook's own window was left out: it could be tried only at your sitting, on the real Outlook |
| **P30** | The checks read what the app has saved about a run through one method of the driver, `.run_record()`. Only the full run, the three standard starts and one case of G71 look into the progress file itself, and those few checks that are about the file as a file, where it lies and its bytes: the fence's (10.2), `test_only_progress_saves_fail_when_told`, `test_c8_…`, the practice window's switch (10.11), the two of 10.5 that put a file of their own in its place (`test_today_g143_…`, `test_today_g1_progress_file_…`), and four of the helpers' own (`test_refused_save_of_the_progress_is_printed`, `test_failing_saves_hold_for_every_window`, `test_switch_for_failing_saves_works_without_a_driver`, `test_dead_run_stays_away_from_the_saved_files`) | From 1.2 on a run is saved in another file. Without this, every check of 10.5 would turn red in 1.2, also those that close in 1.3 (tried with rough versions of 1.1 and 1.2) |
| **P31** | After Load Profile the driver lets the client folder be read before the workbook arrives; the checks of G50 hold both and fix the order themselves | Today chance decides which of the two ends first, and with it which clients get their own files (tried: 43 of 60 times some had none) |
| **P32** | An email in hand when the app is closed or dies counts as taken by Outlook | Nobody can know whether it went. The checks write down the case in which a client gets the email twice, which question 9 of 1.2 is about |
| **P33** | The pretend Outlook accepts only the calls the app makes today, and what a connection hands out works only in the thread that connected; anything else raises | With a lenient one, a wrong number for the mailbox went unnoticed, and so did a run that sent everything through the connection of the start-up thread (both tried); the real Outlook refuses that (the note in `core/outlook_sender.py:266`) |
| **P34** | `tests/conftest.py` prints, in a run with `--collect-only`, one line for each marker, sorted: `closes in …`, gap, check and, if there is one, the note. A marker without `gap` or `closes_in`, with a word in `closes_in` that P22 does not allow, with a value that is no text, or with any other name ends the run with an error that names the check, also when only the list was asked for (16.4, ruling 5) | pytest's own list shows neither the gap nor what closes it, so the work lists of the later repairs could not be read from it |
| **P35** | Every small copy, and every throwaway copy in which a check is shown able to fail, holds at its top the two files that block Outlook a second way (`pythoncom.py` and `win32com/__init__.py`, each raising ImportError: RESUME_CONTEXT, lesson 14). A small copy holds them once more in a folder beside it that every program started there has on its import path (16.4, ruling 13) | Some breaks take a part of the fence away, and some checks set T7's switch. The real Outlook is within reach on this PC |
| **P36** | A run draws nothing on the PC's screen (F15), no test starts a program but `SmallCopy` (F6), and the driver of a test is finished before the fence looks at its records; a run, a test email, a reading or an attempt to connect that nobody waited for fails its test (F9, 8.6; 16.8, point 99), and since part A also without the driver (P44) | Three points of Codex's check (16.3). Each was shown to be a hole, or a matter of luck, before it was changed |
| **P37** | Where Codex asked for more than the risk is worth, the smallest rule that closes the real risk was taken: the file windows of the practice window are not locked in, T7 does not block your own click on Send in Outlook's window, and the guards have no second recorder beneath them | More test code would need checks of its own. What stays open is said where it matters (10.11, P29, Section 11), and 16.3 names each such point |
| **P38** | The guard for other programs lies beneath every way Python has to start one: Python itself asks it before each start (`sys.addaudithook`). No class stands in the place of `subprocess.Popen` (16.4, ruling 1) | With the class, a test could still start a Python without any fence by `multiprocessing` (tried) |
| **P39** | The fence empties its records only by looking at them, five times for each test. What was noted before a test began counts for that test and says so. Nothing that becomes of a test hides a finding: not a skip, not an expected failure, not a failure without a trace (16.4, rulings 2 and 7) | Each of these had hidden an attempt to reach Outlook (tried) |
| **P40** | A run does not stand still for ever, and one that is cut short is red: it says why, in which test, and what every thread was doing (16.4, ruling 11; the few ways in which a run still stands still, or ends without a word, stand among the limits there). A run counts only with its last line, never by its exit code alone | Whoever reads only the exit code would take a run that died for a green one (tried with `sys.exit()` in a button) |
| **P41** | Between two tests nothing is left on the clipboard, among the windows that only wait to be deleted, as the current folder, or as Python's error hooks and temporary folder. What a test has patched is undone before the fence puts these back (16.4, ruling 12) | Later parts build hundreds of windows in one run; the leftovers made one style sheet take half a minute (a checker's trial). A test that had left a folder through `monkeypatch` sent all later ones back into it (tried) |
| **P42** | `tests/conftest.py` sets `OPENBLAS_NUM_THREADS` to 1 when nobody has set it, and on this PC no more than about six test programs run at the same time | openpyxl loads numpy where that is installed, and numpy reserves memory for each processor: 702 MB for each program on this PC, 27 MB with the setting. On 26-12-2026 sixty programs at once used up its memory |
| **P43** | The one Qt application of a run is made while `conftest.py` is loaded, before the app, as in `main.py`. The price: no test calls `main.main()`, which makes a second one and ends the run (it says so); a check of `main.py` starts it as a program in a small copy, and that program makes none of its own before. A test file that makes one at its top, or a window, is refused and named (16.4, ruling 11) | A picture made at the top of a module of the app, which the app itself can do, ended every run without a word (tried); and 1.1 to 1.3 change these modules |
| **P44** | A worker thread of the app that a test has started and left at work gets half a second at the very end of that test, and when it needs more, up to 5 seconds more. What comes of it counts for that test. One that needs more than the half second fails it, also when it has ended meanwhile (16.4, ruling 16; 16.6, point 85) | What became of such a test was chance: it was red, or green, or a harmless test behind it was red (tried) |
| **P45** | When a person stops a run (Ctrl+C), or a test stops it (`pytest.exit()`), the fence waits for no worker and tells nothing of the interrupted test (16.4, ruling 17) | Its finding took the reports of all red tests before it away (tried), and nobody counts a run that was stopped as green, by its last lines: `pytest.exit()` can be given the exit code 0 (16.8, point 105) |
| **P46** | A worker of a window that has ended (closed, "dead", or its test is over) is turned away wherever it asks next: at the connection, an email, a save, a reading, a pause (16.7, ruling 4), or when it replaces, renames or removes a file of the data folder by Python's own functions (16.8, point 126). That holds for every kind of worker which the window or one of its tabs holds as an attribute, also one that a later version brings (point 142) | One lock was not enough: the app tries its second way as soon as a connection is refused (tried) |
| **P47** | The driver does not wait the 0.3 seconds after which the window takes the letter over: it lets the window's own timer fire at once, by the timer's own signal (16.7, ruling 5) | The same code of the app runs, and some 250 checks begin with Office ready |

---

## 6. Files, who writes each, and the locked order

### 6.1 Where the work is done, and who may write what

- **Where:** the second working copy, `C:\Apps-dev\advanced_email_tool`, is a second working folder of this
  same repository (P1), on the branch `record-of-a-run`, without `.app_data`. The coder, the test writer and
  every commit of 0.1 work there; afterwards your usual project folder is brought to the same commit (P2).
- **The coder** writes only `pytest.ini`, `requirements-dev.txt` and the other documents in `.build-docs/`.
- **The test writer** (always a separate sub-agent that starts with a clean slate; Opus 5.6)
  writes everything under `tests/`: the fence, the helpers, the tests, the practice window, and the
  four corrections of P17; the small file `conftest.py` at the top of the project (your yes of
  27-12-2026: 16.5); and in `.build-docs/` `Phase 0.1 shown able to fail.md`, `Phase 0.1 test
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
    pins_today(gap, closes_in, note): writes down a known fault exactly as version 1.8.0 behaves today; change only through the Brief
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
| **B. The pretend Outlook, the made-up office, the driver, and the send flow** | First the file `conftest.py` at the top of the project (16.5) and the small points of 16.6, in the files of part A. Then `tests/support/hold.py`, `tests/support/fake_outlook.py`, `tests/support/dummy_office.py`, `tests/support/app_harness.py`, the fixtures `outlook`, `office` and `app` and the look at holds that ran out (F9) in `tests/conftest.py` | `tests/test_safety_net_support.py`, `tests/test_safety_net_send_flow.py` (T6), `tests/test_safety_net_record_of_a_run.py` (the first repair's own faults: the 19, G145 and G146); "Cancel during the pause" corrected (P17) |
| **C. The emails themselves** | `tests/golden/emails_v1_8_0.json` | `tests/test_safety_net_golden_emails.py` (T2), `tests/test_safety_net_contracts.py` (T1); "a save cut off half-way" corrected (P17) |
| **D. Excel, matching, saved state** | — | `tests/test_safety_net_excel_reading.py` (T3), `tests/test_safety_net_matching.py` (T4), `tests/test_safety_net_state.py` (T5) |
| **E. Your two tools** | `tests/manual/practice_window.py`, `tests/manual/Practice Window.bat`, `tests/manual/Run T7.bat` | `tests/test_office_pc_smoke.py` (T7); `tests/test_safety_net_tools.py` |

Names to avoid under `tests/`: git ignores any folder named `sessions`, `checkpoints`, `logs`,
`recipient_lists`, `lib`, `build` or `dist`, and any file ending `.log`, `.tmp` or `.bak`, wherever
it is ([Data] re-check, E). A made-up data file with such a name would silently never be committed.

---

## 7. The fence

"The fence" is everything that keeps a test run away from real data, the real Outlook and a frozen screen. It stands
only for files in `tests/`, because pytest reads `tests/conftest.py` for these alone; so the small file `conftest.py` at
the top of the project refuses a run that asks for anything outside that folder, with one plain line and exit code 4
(16.5; its check is `test_run_outside_the_folder_tests_is_refused`). Each
requirement below has a check in `tests/test_safety_net_fence.py` (10.2); F14 is shown by the suite itself. The
recipe, with the names that must be set and the order, is in [Data] 8.1 and 8.2, as corrected by its re-check
("Wrong" 1 and 2; "Missing" A), except where a requirement below says otherwise: its step 1 (F15: plain assignment,
not `setdefault`), its step 7 (only what F5 and F6 name is replaced, never `winreg.OpenKey`), its step 8 (the
folders stand where F3 says, not under `tmp_path`, and none is called `.app_data`) and its steps 9 and 10 (F9 says when
the records are looked at, and F2 when somebody looks for the app's own data folder). The requirements:

| No. | Requirement | Notes for the test writer |
|---|---|---|
| **F1** | **Refuse to start beside a real data folder** (P4). If the folder that `config` names as the data folder at load time exists, the run ends at once, with exit code 4 and one plain line that names that folder and the second working copy | The check uses a small copy (8.8); it never looks at a real folder. The original value of `config.USER_DATA_DIR` is kept before anything is moved. The refusal is raised in the hook `pytest_configure` as `pytest.UsageError`, not while `conftest.py` is being loaded: only then is it one plain line (tried). Exit code 4 alone is no proof, because any mistake in `conftest.py` gives it too: the check looks for the text |
| **F2** | **All seven data names point at a temporary folder before any app object can be built**: `config.USER_DATA_DIR`, `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR`, `PREFERENCES_FILE`, as `pathlib.Path`. Set by plain assignment when `tests/conftest.py` is loaded, so that undoing a later patch can never bring the real path back | [Data] 1.1 to 1.3, 8.2 steps 4 to 6, trap 4. A test that loads `config.py` anew brings the seven names back: before the next test those of the new module are moved too, and every look at the records (F9) also asks whether the app's own data folder has appeared; it then fails the test that is running, once in a run (16.4, ruling 10) |
| **F3** | **Each test has a folder of its own** ("the test's own folder"), in the temporary folder of the run (`run_folder`, 8.7), outside its `tmp_path` and outside the project, with two subfolders: `data`, its data folder, which exists and is empty at its start and in which the app's log starts afresh, and `temp` (F10) | Existing tests look at the top of their `tmp_path` ([Data] re-check, A). In a data folder that does not exist, a preference is lost without a word (tried). Order of the reset: [Data] 3.4. The log's file must be closed before the folder is removed |
| **F4** | **The real Outlook cannot be reached** (P5). `pythoncom.CoInitialize()` is allowed and only noted (the app calls it even when nothing else is reached: [Data] re-check, "Wrong" 2). A worker thread that has not called it is refused, as the real Outlook refuses it, also when a pretend Outlook is in the gate: `CoInitialize has not been called.` (16.8, point 111). `EnsureDispatch` and `Dispatch` hand out the test's pretend Outlook, or note a breach and refuse. The refusal's words must not contain `not registered`, `cannot start`, `rpc server`, `server unavailable`, `operation aborted`, `invalid class string`, `unknown recipient` or `address is not valid` | Those words change which message the app shows ([Data] re-check, E). The `win32com` look-alike must itself carry `client` ([Data] re-check, trap 10). Whoever takes the look-alikes out of `sys.modules` gets them again at the next import; only `real_outlook()` takes them away (16.4, ruling 9). The fence refuses to be loaded a second time, which would have made it forget them (Codex, finding 1) |
| **F5** | **`detect_new_outlook` never runs for real** (it starts the program `tasklist` and reads the Windows registry). A recording stand-in that answers "no" takes its place under both of its names, `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook`, when `conftest.py` is loaded and once more before every test, because an earlier one may have loaded the app anew (16.4, ruling 10) | [Data] 1.4; [Tests] trap 5. Existing tests that patch both names keep working |
| **F6** | **No test starts another program.** Every call to start one, whichever it is, is noted, refused with an `OSError`, and fails its test (the app may swallow the refusal, as with Outlook). `SmallCopy` (8.8) alone may start Python, in its own copy | [Data] 7; [Data] re-check, trap 12. Python is no exception: a program started by a test has no fence, so `main.py` would run with the data folder beside the code and with the real Outlook (tried with a harmless line). The app starts programs only through `subprocess`; the guard holds for every other way of Python as well (16.4, ruling 1). Neither pytest nor the app's packages start one during a run (tried) |
| **F7** | **A box nobody answered fails its test and never blocks** (P6). Entry points covered: `QMessageBox.information`, `.warning`, `.critical`, `.question`, `.about`; `QFileDialog.getOpenFileName`, `.getOpenFileNames`, `.getExistingDirectory`, `.getSaveFileName`; `QColorDialog.getColor`; `QDialog.exec_` and `QDialog.exec`; `QMenu.exec_` and `QMenu.exec` (PyQt5 has both spellings). The guard sits underneath the stand-ins the existing tests install, so theirs still win. The safe answer is Cancel where the box offers it, else No, else OK. A reply the box does not offer counts as no answer. An answer that was announced and never used fails the test too (P23) | One guard is put in place for the whole run by plain assignment when `conftest.py` is loaded, the guard of each test on top of it: a test that undoes its patches still has one (like F2; tried), and what this lower guard notes counts for the test that is running (F9). [Tests] 7.2, traps 9 to 13; [Window] 2 (the complete list of call sites). Return shapes: [Tests] trap 13. Never replace the `QMessageBox` class itself ([Tests] trap 12). The menu of the picture button (`rich_text_editor.py:227`) is opened by Qt itself and is not covered: no check clicks that button; the two actions in its menu are called directly. A test that clicks it all the same stands still, and F11 ends the run and names the line (tried) |
| **F8** | **An error raised inside the window's own code fails that test, and the run goes on** (P7): during each test, and already while it clears away what earlier tests have left (F10; 16.4, ruling 12), the fence holds Python's "uncaught error" hooks (`sys.excepthook`, `threading.excepthook`), records what arrives and fails the test afterwards | [Window] trap 2; spike SP2. Where the hooks are not held, as in a fixture of a whole file, such an error ends the run at once, with exit code 1, the error and the name of the test (16.4, ruling 11) |
| **F9** | **The end of a test has a fixed order**, while the test's own stand-ins and the guard are still in place: (1) what was handed in with `at_end_of_test()` is done (8.2; the driver hands in its `.finish()`), also when the body has failed; (2) the window handles what is still waiting; (3) the records are looked at, those of both guards of F7. A test fails for a breach (F4), a refused program (F6), a box nobody answered or an announced box that never came (F7, P23), an error of F8, an error raised in (1) and, from part B on, a hold that waited out its 30 seconds (8.4); a call of F5 is only noted. A check that causes a breach or a refused program on purpose empties the record itself, with `gate.take_breaches()` or `programs.clear()` | [Tests] 5.3 (b) and 7.3: (2) is what makes the late "Test Sent" box meet a stand-in. All three come straight after the test's body, in the hook `pytest_runtest_call` of `conftest.py`, so that pytest reports the test as failed (at the end of a fixture it counts the test twice: tried). (2) and (3) come once more at the very end, for what came while the fixtures were put away; before that, worker threads of Qt that the test has left at work get half a second to come to their end, and up to 5 seconds more when one needs it. One that needs it is a finding too, also when it has ended meanwhile; and while one is at work straight after the body, or the window has started one after it (16.8, point 107), announced boxes are judged at the very end alone (16.4, ruling 16). After a Ctrl+C or `pytest.exit()` nobody waits, and nothing is told of the interrupted test (ruling 17). And the records are looked at three more times: before the body (what a fixture of a whole file, the loading of a file or a thread of an earlier test has left there counts for this test, with the words `Before this test began:`), once the test's patches are undone (ruling 12), and when every fixture that ends with the test has ended. Nothing but a look empties them (16.4, ruling 2). When the body has already failed, announced boxes that never came, and an error raised in (1), are not reported on top. A body that skips itself hides nothing: the skip becomes a failure (16.4, ruling 7) |
| **F10** | **Temporary files of the app land in the folder `temp` of F3** (`tempfile.tempdir`), never in `tmp_path`; and the theme manager kept by the app, the style sheet of the shared application, its clipboard and the windows that only wait to be deleted are cleared away first of all before each test. The current folder, Python's temporary folder and error hooks, and the listener that hears Qt's words are put back at the end of a test that has changed them, once its own patches are undone (16.4, rulings 11 and 12) | [Data] 7 (the inline-picture file), 8.1 C. pytest must have chosen its own temporary folder before (P25). `conftest.py` also sets the PC's own letters before Qt is loaded (P24) |
| **F11** | **A test that runs longer than 300 seconds ends the run** with a list of what every thread was doing (P9). It ends a run that computes for ever as well as one that waits, and names the test (16.8, point 134; one case is left: a function written in C that never gives Python's lock back). The same limit holds while the test files are loaded, after the last test, and after a Ctrl+C or `pytest.exit()` (point 103). A run that dies on the way, because Qt or `sys.exit()` ends the program or a test has made a second Qt application, says why and in which test, with exit code 1 (16.4, ruling 11; what is not covered stands among the limits there) | Two lines of `pytest.ini` (6.2) and the hooks of `conftest.py` (8.7): pytest takes the limit off once a test has failed (tried), so `conftest.py` sets it again in `pytest_exception_interact` for the rest of that test (`faulthandler.dump_traceback_later`, writing to a copy of the error output made in `pytest_configure`). pytest and the fence both ask for the limit by two names of Python's module `faulthandler`; there the fence has put its own functions. Python's own limit stands 10 seconds behind them, for what they cannot reach |
| **F12** | **A run writes nothing into the folder it runs in** (P10) | An empty folder leaves no trace in a fingerprint: `.app_data` and `.pytest_cache` are looked for by name |
| **F13** | **T7's switch lifts only the Outlook block, and only while T7 works** (P18). The stand-ins of F4 are put in place in every run, also with `AET_REAL_OUTLOOK_SMOKE=1`. T7's own check alone takes them away, by `with real_outlook():` (8.2), and they come back when it ends, also after an error. The switch counts only as the run was started with it (16.4, ruling 8). With the switch on, the command line must name `tests/test_office_pc_smoke.py`, or the check in it, and nothing else. Any other run (another file, T7's file and another, no file at all) ends at once with exit code 4 and one plain line that names the switch. F1 to F3, F5 to F12 and F15 stay as they are | The refusal stands in `pytest_configure`, after that of F1: pytest already knows there what was asked for (`config.args`), and no test file has been loaded yet. In `pytest_collection_modifyitems` it would come too late: by then the named file has been loaded, and a line at its top could have reached the real Outlook (tried) |
| **F14** | **The 82 existing tests still pass, unchanged** except the four of P17 | [Tests] 7: by reading, none has to break, on the conditions of its 7.2 |
| **F15** | **A run draws nothing on the PC's screen.** A run inside a program that has a Qt application of its own on another platform is refused, with exit code 4 (Codex, finding 3). `conftest.py` sets `QT_QPA_PLATFORM` to `offscreen` by plain assignment, before Qt is loaded, so that a setting of the PC can never win. Today it can: the line says `setdefault` | On the real screen every window and menu would be a real one, and a click on a link in Preview would open the browser. Off-screen Qt itself refuses to open a link (tried) |

**The proof** (the "decoy" check, [Data] 8.4 as corrected by its re-check "Wrong" 1 and "Missing" C): a made-up data
folder with known contents stands in for "the real folder" (put there by the check's own assignments to the seven
names and to the app's log, never with the functions of `fence.py`: a hole in them would move the made-up folder
too, and the proof could not fail); the fence is applied; every way the app writes or reads its data is exercised
through the real classes and the real window; afterwards the decoy is the same, byte for byte and file for file,
nothing from it has appeared in the window, and Python has reported no opening and no listing of anything in it. The
same check is then repeated with a deliberately incomplete fence (only the first of the seven names moved) and must
show the decoy changed: a proof that cannot fail proves nothing.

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
`T7_FILE_NAME`, `T7_SKIP_REASON`, and one name for the title of each box, made by a rule:
`TITLE_` and the title in capitals, a `_` for whatever stands between two words, `_QUESTION` for a question
mark. So `Confirm Send` is `TITLE_CONFIRM_SEND`, the file window `Load Profile` is `TITLE_LOAD_PROFILE`, and the
question `Load Profile?` is `TITLE_LOAD_PROFILE_QUESTION`. The value is the title as 1.8.0 shows it; when a later
version rewords one, the value changes and the name stays. The box at the end of a Preview run has a name of its own,
`TITLE_COMPLETE_IN_PREVIEW_MODE`, today with the same value as `TITLE_COMPLETE`: 1.1 tells the two apart (16.8, point 130). A later part adds its own names at
the end; none is renamed.

### 8.2 `tests/support/fence.py`

| Name | What it does |
|---|---|
| `refuse_if_real_data_folder_exists() -> None` | F1: raises `RealDataFolderError` with the message for the reader. `conftest.py` calls it in its hook `pytest_configure` and passes the message on as `pytest.UsageError` (exit code 4) |
| `point_data_folder_at(folder: Path) -> None` | Sets the seven `config` names (F2). Creates nothing |
| `reset_app_logger() -> None` | Removes and closes the handlers of the app's logger, then clears its kept copy, in that order ([Data] 3.4) |
| `install_outlook_stand_ins() -> OutlookGate` | F4. Safe to call twice: it gives back the same gate |
| `real_outlook() -> ContextManager[None]` | F13, for T7 alone: inside `with real_outlook():` the look-alikes are gone, and with them the finder that hands them out again (16.4, ruling 9), so that the app loads the PC's own pywin32; afterwards they are back, also after an error. When the run was started without T7's switch it raises `OutlookBlockedError`, also in a test that has set the switch itself (16.4, ruling 8) |
| `OutlookGate.use(pretend) -> None`, `OutlookGate.clear() -> None` | Which pretend Outlook is handed out now, or none. A pretend is anything with a method `connect(how: str)`: the gate calls it at every attempt to connect, with the word `EnsureDispatch` or `Dispatch`, and hands the app what it gives back; an error it raises goes to the app. A pretend without `connect` is handed out itself |
| `OutlookGate.breaches -> list[str]` | Every attempt to reach Outlook with no pretend installed, as `EnsureDispatch(Outlook.Application)` |
| `OutlookGate.take_breaches() -> list[str]` | The same, and empties the list. For the looks of F9, and for a check that provokes a breach on purpose |
| `OutlookBlockedError` | What a refusal raises; a plain `Exception`, so the app's own `except Exception` catches it |
| `install_detect_new_outlook_stand_in() -> list[str]` | F5; returns the list its calls are noted in, each as the module that asked (`core.outlook_sender` or `ui.tab_send`). A call is only noted; it never fails a test. It always answers no. `conftest.py` calls it before every test as well. A test that needs a yes puts its own function in the place of `ui.tab_send.detect_new_outlook` with its own `monkeypatch`; from a fixture of a whole file it would be replaced again before each test (16.4, ruling 10) |
| `install_program_guard() -> list[str]` | F6; from now on Python asks the fence before it starts a program, whichever way is used (`sys.addaudithook`), and the fence notes the command and refuses it with an `OSError` (16.4, ruling 1). Python has no way to take this away again. `SmallCopy` alone may start one, inside `with small_copy_starts_a_program():`. Returns the list the refused commands are noted in, each as one text (`tasklist`, `explorer /select,"C:/x"`; a command given as a list as `subprocess.list2cmdline` writes it) |
| `at_end_of_test(action: Callable[[], None]) -> None` | F9: `action()` is called straight after the body of the test that is running, also when the body has failed; the newest first; forgotten after each test. An error it raises fails the test. `AppHarness.start` hands in its own `.finish`, so that every driver is finished, also one that a test has started by hand |
| `fingerprint(folder: Path) -> dict[str, tuple[int, str]]` | For the decoy proof and C2: for every file, its size and a SHA-256 of its bytes, keyed by its path inside the folder. An empty folder leaves no trace in it: where a folder must not appear, the check looks for it by name |
| `apply_practice_fence(folder: Path) -> OutlookGate` | What the practice window calls as soon as its Qt application stands (F5 loads the app: 16.4, point 63): F1, F2, the logger, F4 and F5 in one call (P3). `folder` is the data folder itself. It creates nothing. F6 and F7 are left out on purpose: a person sits before that window, and its boxes, file windows and Explorer are the real ones (10.11) |

### 8.3 `tests/support/dialog_guard.py`

| Name | What it does |
|---|---|
| `DialogGuard.install(monkeypatch) -> None` | Puts the guard on the entry points of F7. `conftest.py` calls it once for the whole run when it is loaded (with a small object whose `setattr` is plain assignment), and once more for each test with the test's `monkeypatch` |
| `DialogGuard.answer(title: str, reply, times: int = 1) -> None` | The next box with this exact title gets this reply (`"yes"`, `"no"`, `"cancel"`, `"ok"`, or for an input box the text, confirmed with OK). A reply the box does not offer is used up but counts as no answer: the box gets the safe answer and the test fails |
| `DialogGuard.answer_file(title: str, paths: list[Path]) -> None` | The next file, folder or save window with this title returns these paths (the last two take one), written with `/` as Qt's own windows give them. An empty list is a click on Cancel: the window counts as answered and nothing is chosen |
| `DialogGuard.answer_menu(entry: str) -> None` | The next pop-up menu that has this entry: the entry is chosen by its own `trigger()`, as a click would. The menu is noted with kind `menu`, an empty title and its entries as text |
| `DialogGuard.shown -> list[ShownDialog]` | Every box so far, in order: `kind` (`information`, `warning`, `critical`, `question`, `about`, `open file`, `open files`, `folder`, `save file`, `colour`, `dialog`, `menu`), `title`, `text`, `reply`, `was_answered`. `reply` is what the app was given, also when nobody answered: for a message box one of the words `yes`, `no`, `cancel`, `ok`; for a file or folder window the list of paths, empty for Cancel; for an input box the text, for a colour its name, for a menu the entry; `None` where nothing was given. For a file or folder window `text` is the place it opens in, exactly as the app hands it over. It is a copy, so that no check can empty it and hide a box nobody answered: for the boxes from some moment on, a check notes `len(guard.shown)` there |
| `DialogGuard.titles() -> list[str]` | The titles alone, in order |
| `DialogGuard.unanswered() -> list[ShownDialog]` | What F7 fails a test for |
| `DialogGuard.take_unanswered() -> list[ShownDialog]` | The same, and forgives them. Of the checks only the fence's own use it |
| `DialogGuard.unused_answers() -> list[str]` | The titles and menu entries announced that never came: these fail the test too (P23) |

### 8.4 `tests/support/hold.py` and `tests/support/fake_outlook.py`

**`Hold`** is one point at which a worker thread waits until the test lets it go on.

| Name | What it does |
|---|---|
| `Hold.stop_here() -> None` | Called in the worker thread: notes that it got here, then waits. After 30 seconds (`constants.HOLD_SECONDS`, read at every stop, so that a check can shorten it) it goes on by itself, as after `release()`, and its test fails and names this hold: the fence looks at such holds together with its other records (F9), so also where no driver is in use. Whoever makes a pretend Outlook by hand, without the driver and without the fixture `outlook`, lets its holds go himself (`release_holds(drop=True)`): otherwise a later, harmless test is running when the 30 seconds are over (16.8, point 109). Reached in the window's own thread it does not wait, because the test itself would stand still; `wait_until_reached()` then fails and says so |
| `Hold.reached -> bool` | Whether it has got there |
| `Hold.wait_until_reached() -> None` | Called by the test: lets the window work meanwhile, fails after 5 seconds, and then lets the window handle what is still queued, so that the last email's lines are on the screen ([19] re-check M1) |
| `Hold.release() -> None` | The worker goes on with what it was about to do. Released before anybody got here, it stops nobody. What becomes of a hold when its window is closed or dies, or when the test ends, stands in 8.6 |

**The pretend Outlook** offers everything the app's own send code touches, so that code runs unchanged ([Outlook]
3.2), and records what [Outlook] 3.3 lists. It accepts only the calls the app makes today: `CreateItem(0)`, for the
mailbox `_oleobj_.Invoke(64209, 0, 8, 0, account)`, for a picture `SetProperty` with the tag
`http://schemas.microsoft.com/mapi/proptag/0x3712001F`, and no other name on an email, neither set nor read. What a
connection hands out works only in the thread that connected, as with the real Outlook. Anything else raises, so
that a wrong call cannot pass for a right one (tried: with a lenient one, a wrong number for the mailbox went
unnoticed, and so did a run through the connection of the start-up thread).

| Name | What it does |
|---|---|
| `FakeOutlook(accounts: list \| None = None, offline: bool = False)` | A pretend Outlook with these mailboxes, each a pair of name and address; left out: `("Office", "office@example.com")` alone. It keeps a list of its own. `accounts` and `offline` may be changed later |
| `FakeOutlook.connect(how: str)` | Called by the gate at every attempt to connect: waits if a hold is set, then gives back the pretend application or raises the refusal. The app connects afresh for every email ([Outlook] 1.1), so this is called many times in a run |
| `FakeOutlook.connection_threads -> list[int]` | The thread of every attempt to connect, in order (C11) |
| `FakeOutlook.items -> list[FakeMailItem]` | One per email the app created, in order |
| `FakeMailItem` fields | `to`, `cc`, `bcc` (each the exact text, or `NEVER_ASSIGNED`, an object of `support.fake_outlook` that is compared with `is`), `subject`, `html_body` (these two start as `NEVER_ASSIGNED` as well), `body_text` (the letter as a reader sees it, by `plain_text()`, worked out when it is read, never in the worker's thread), `attachments` (a list of dictionaries with the keys `path` as passed, `name`, `refused`, and `content_id` and `data`, the file's bytes, only for a picture of the letter, otherwise `None`), `account` (the address of the mailbox the email was sent from, or `None` if the app never set one or the setting was refused), `send_count`, `display_count` (a refused, a dropped or a still held one counts in neither), `handed_at` (the time of the last one that worked, or `None`), `events` (one word for each step, in order: `account`, `to`, `cc`, `bcc`, `subject`, `html_body`, `file`, `content_id`, `send`, `display`; a refused step has ` refused` behind it, as in `file refused`, and the last step of an email that was in hand when its test ended ` dropped`: 16.7, ruling 2), `thread_id` (`threading.get_ident()` of the thread that created it), `connection` (the attempt to connect it came through, counted from 1 as in `connection_threads`) |
| `FakeOutlook.sent_to() -> list[str]`, `.displayed_to() -> list[str]` | The `to` of every item, once for each time it was really sent (or displayed), in the order in which the items were created |
| `FakeOutlook.send_count(to: str) -> int` | How many times the email with exactly this To line was sent |
| `FakeOutlook.refuse(to: str, error: str = "made-up refusal", times: int \| None = None) -> None`, `.accept(to: str) -> None` | `Send()` and `Display()` raise for the email with exactly this To line (`times=None`: always); `accept` ends that one refusal |
| `FakeOutlook.refuse_attachment(name: str) -> None` | `Attachments.Add` raises for a file with this name, capitals ignored; `*` stands for any text, so `"*.png"` refuses a picture of the letter, whose file has a random name each time. It also raises for a file that is not there, as the real Outlook does (P26); nothing ends that but the file itself |
| `FakeOutlook.refuse_connection(error: str = "made-up connection refusal") -> None`, `.allow_connection() -> None` | Both ways to connect (`EnsureDispatch` and `Dispatch`) fail, or work again. During a run this makes every further email fail, because the app connects afresh for each |
| `FakeOutlook.refuse_account(error: str = "made-up mailbox refusal") -> None` | Setting the mailbox raises this text (today: only a warning in the log, G7) |
| `FakeOutlook.accept_everything() -> None` | Ends every refusal above, the connection's too; a file that is not there stays refused |
| `FakeOutlook.hold_send(n: int) -> Hold` | The n-th `Send()` or `Display()` from now waits, whichever run or test email it belongs to; refused ones are counted, emails that never get as far (no address, a file that cannot be attached) are not. While it waits, the email counts as not handed and has no `handed_at`. After `release()` it goes on as asked: it is sent or displayed, or refused when a refusal for it is set at that moment. What becomes of it when its window is closed or dies, or when the test ends, stands in 8.6 |
| `FakeOutlook.hold_connection() -> Hold` | The next attempt to connect waits: that of a window that is connecting or, during a run, that of the next email |
| `FakeOutlook.release_holds(drop: bool = False) -> None` | Lets go every worker it holds or was told to hold. With `drop=True`, for the end of a test, an email in hand is dropped: its `Send()` or `Display()` ends with an error, and it counts neither as sent nor as displayed. When only one window is closed or dies, the driver lets go the workers of that window and no other (8.6) |
| `plain_text(html: str) -> str` | A letter as a reader sees it, by the method of P12. Used by `body_text`, `.set_up()`, the golden file and every check that compares a saved letter |

These refusal texts must not contain a word that changes the app's own message ([19] re-check M6; F4). Only
`test_each_outlook_error_leads_to_its_advice` (10.4) hands over such words, because it is about them.

### 8.5 `tests/support/dummy_office.py` — the made-up office

| Name | What it does |
|---|---|
| `DummyOffice.build(folder: Path, keep: bool = False) -> DummyOffice` | Writes the made-up files of 9.1 to 9.3 into `folder` and returns their places (the small lists and folders of 9.4 are made by the checks that need them); with `keep=True` a file that is already there stays as it is (the practice window uses this) |
| fields | `folder`; `flow_list`, `other_list`, `golden_list` (workbooks); `flow_folder`, `other_folder`, `golden_folder` (client folders); `notice_file`, `other_notice`, `golden_notice` (the file for everyone of each); `other_profile` (a profile file for the other list's campaign); `flow_clients`, `other_clients`, `golden_clients` (one dict for each client, keyed by heading, in the order of the list and without the blank row, an empty cell as `""`: exactly what `tab_excel.get_data()` holds once the list is loaded, so the place in this list is the row number); for each of the three `…_subject` and `…_body`; `golden_bcc` |
| `DummyOffice.write_list(name: str, headings: list, rows: list, sheet: str = "Clients") -> Path` | One more small workbook in the office's folder; `name` with its ending. The headings stand in row 1, the rows below; `None` in the place of a row leaves it blank, `None` in the place of a value leaves the cell empty. With the name of a list that exists it replaces that workbook, as when the office saves it again |
| `DummyOffice.edit_workbook(workbook: Path, change) -> Path` | What a person does in Excel: opens the workbook with openpyxl, hands it to `change(book)` and saves it in its place. For a second sheet, the sheet in view, merged cells, a cell format, a hidden row or column, and for a change saved while the app has the list |
| `DummyOffice.rewrite_sheet(workbook: Path, change) -> Path` | A copy of the workbook, beside it, with `_rewritten` added to its name, whose first sheet's XML went through `change(xml: str) -> str`: for what openpyxl cannot write (9.4). It fails the test when `change` gives the text back unchanged |
| `DummyOffice.write_files(folder_name: str, names: list[str]) -> Path` | One more client folder with small files of these names (`/` in a name makes a subfolder). Like every method that writes, it refuses a path that lies outside the made-up office (Codex, finding 4). Each file holds the name of its folder and its own, so no two are alike, also two of one name in two folders. No file is empty (a check that needs 0 bytes empties its file itself), and no check assumes a size: it reads the size from the disk |
| `DummyOffice.write_profile(name: str, workbook: Path \| None = None, mapping: dict \| None = None, subject: str = "", body: str = "", universal_bcc: str = "", everyone: list[Path] = [], client_folder: Path \| None = None, recursive: bool = False, enable_static: bool = True, enable_dynamic: bool = True, account: str = "") -> Path` | A profile file in the app's layout ([Data] 4.6), with every key. `mapping` is meant as in `.load_list`; a path or text left out is written as the app writes an empty one |
| `python -m support.dummy_office <folder>` (run from `tests/`) | Writes the same files into a folder you name, for the office-PC checks |

### 8.6 `tests/support/app_harness.py` — the driver of the real window

It drives the real `MainWindow` by the window's own methods and widgets ([Window] 5), never by private shortcuts
that skip the code a click would run, except where this table says so. A name that announces a box says so, and the
test does not announce it a second time. Every path the driver hands to the app is written with `/`, as Qt gives it;
the files the app finds in a client folder come back with `\` ([Outlook] trap 13). A second driver may be started in
the same test on the same data folder. Widgets that no sheet names: on the Excel tab `start_row_spin` and
`start_col_spin`; on the Attachments tab `scan_btn` (Rescan), `recursive_check` (Include subfolders),
`folder_input`, `enable_static_check`, `enable_dynamic_check`; on the Compose tab `load_btn`, `save_as_btn` and
`delete_btn` (the templates); on the Recipients tab `delete_list_btn`; the lines of the files for everyone
`static_file_list.list_widget`. The menu entries have no names and are found by their text. Whether something is
shown is asked with `isHidden()`, because the window itself may not be shown; whether a person could click it on the
Send tab, with `isVisibleTo(window)`, which is also `False` while another tab is in front.

**Starting, and getting ready**

| Name | What it does |
|---|---|
| `AppHarness.start(office, outlook, dialogs, monkeypatch, show: bool = False) -> AppHarness` | Builds the window in the fenced data folder with the pretend Outlook in the gate, as `MainWindow()` alone does: not connected, no restore question. The driver's own stand-ins (the pause, the save of the progress file, the reading of a workbook and of a folder) are put in place through the test's `monkeypatch`, so that they and the test's own are undone in the reverse order |
| `.window`, `.send_tab`, `.outlook`, `.dialogs`, `.office` | The real window, its Send tab, and the three helpers |
| `.load_list(workbook: Path, mapping: dict \| None = None, wait: bool = True)` | Loads the workbook as Browse does after its box (also while another load is going, like a file dropped on the tab), waits for the load, then sets the column choices with the app's `set_column_mapping` and checks that the boxes show them (auto-detection is not relied on: [Window] trap 17). `mapping` names only what differs from To = `Email`, Identifier 1 = `Client Code`, nothing else, OR, under the app's keys `to`, `cc`, `bcc`, `identifier`, `identifier2`, `identifier_logic`. Where the app's own guess, the capitals of a heading or the restoring itself matter, a check uses `.browse_list` and `.choose_columns`. `wait=False` only asks for the load and leaves the columns to the app's guess. It fails its test when the list has not arrived (a file that cannot be loaded, another load that is going, a hold): a check of such a case uses `.browse_list` or `wait=False` (16.7, ruling 7). That holds too when the same workbook was loaded before (16.8, point 117) |
| `.compose(subject: str \| None = None, body_html: str \| None = None, universal_bcc: str \| None = None)` | Sets the parts given, the BCC first, and leaves a part that is `None` alone; then lets the window's own small timer fire at once, in the place of a wait of 0.3 seconds, and looks whether the window has taken the letter over ([Window] 5, step 3; 16.7, ruling 5). A BCC given alone is only typed into its box: nothing takes it over (G4) |
| `.set_attachments(everyone: list[Path] = [], client_folder: Path \| None = None, recursive: bool = False, wait: bool = True)` | The files for everyone become exactly these (`[]`: none; when there were none either, nothing is touched, because the app would send a signal that no click sends). A client folder that is left out stays as it is. Waits until the reading of the folder has ended, whatever the tab then says, unless `wait=False`. It comes before `.switch_files()`: once a switch is off, a person could choose nothing there |
| `.tick(rows: list[int])`, `.tick_all()`, `.ticked(on_screen: bool = False) -> list[int]` | `ticked()`: all rows the app holds as ticked, also one that a search hides or that is no longer in the list; with `on_screen=True` those whose box a person sees ticked (16.7, ruling 1). `tick`: afterwards exactly these rows are ticked (`[]`: nobody); it clicks the table's own boxes, only those that have to change, and fails the test if it cannot (a search hides rows). After a load everyone is ticked, unless a text still stands in the search box of the Recipients tab: then only the rows it shows are (G55) |
| `.open_send_tab()` | Makes the Send tab build its emails; if it is already in front, leaves it and comes back ([Window] trap 14). Like `.compose`, `.tick`, `.tick_all`, `.preview`, `.apply_start` and `.test_matching` it first looks whether a person could do it now, and fails the test where a tab, a table or a box is hidden or greyed out (16.8, point 112) |
| `.connect_outlook(succeeds: bool = True)` | The connection as the app makes it at start-up, by the Send tab's own `start_outlook_init()` alone (the restore question belongs to `.restart`). Waits until the attempt and its thread have ended, or until it stands at a hold; then Start Sending must be switched on (not greyed out, whichever tab is in front), or with `succeeds=False` (refused or held) greyed out |
| `.wait_connection_end()` | Until the attempt to connect has ended, well or badly, its thread included: for after a `release()` |
| `.refresh_mailboxes()` | A click on the Refresh beside "Send from"; if that starts a new attempt to connect, waits until it has ended, its thread included, or until it stands at a hold. It does not look at Start Sending: the check does |
| `.choose_mailbox(address: str)` | Picks this mailbox in "Send from"; fails the test if it is not offered |
| `.ready_to_send(which: str = "flow") -> AppHarness` | All of the above for the flow list, for `"other"`, or for one campaign of 9.3, `"golden or"` or `"golden and"` (with its columns, logic and subfolder tick, and the Universal BCC typed before the letter or after it was taken over): everyone ticked, emails ready, Outlook connected (a window that is connected already is left so), the Send tab in front. Nothing of an earlier campaign stays: both switches for files are on, and the Universal BCC is empty where the campaign has none; Preview mode, the delay and the mailbox are left alone (16.7, ruling 6) |

**The Send tab**

| Name | What it does |
|---|---|
| `.click_start(answer: str \| None = "yes")`, `.click_resume(answer: str \| None = "yes")`, `.click_retry(answer: str \| None = "yes")`, `.click_cancel()`, `.click_test_email(answer: str \| None = "yes")` | Real clicks. Each first looks whether a person could make it now: the button is shown, the Send tab is in front, and the button is not greyed out. If not, it fails the test with an `AssertionError` that names the button and says why ([19] traps); only then does it announce its question, and click. `.refresh_mailboxes()`, `.choose_mailbox()` and `.set_preview_mode()` look in the same way. `answer=None`: no question is expected (nobody ticked, no mailbox). Every test clicks Resume and Retry through these two: when 1.1 makes the app ask first, the answer is announced here, and the checks that only use the buttons need no change. Their `answer` does nothing on 1.8.0; a check whose click ends in another box (`Resume Failed`, `Nothing to Retry`) says `answer=None` already, because no question comes there in 1.1 either (16.8, point 125) |
| `.set_preview_mode(on: bool)` | The tick box |
| `.park_at_pause(k: int, next_run: bool = False) -> Hold` | The run stops in the pause after its k-th email, sent or failed (P8); after the last email there is no pause. Meant is this window's run that is going at the call, its pauses counted from its launch; a pause it already has behind it fails the test at once. If none is going, or with `next_run=True`, it is the next run this window launches, also while one is going. It is armed before the click that launches that run: nobody waits in a pause, so afterwards it comes too late (tried: the second run of G43 had five pauses behind it). It may be called for several pauses of one run. Each waits once, so a later run, or the run of another window, goes through |
| `.pauses(worker=None) -> list[int]` | The length in seconds of every pause the newest run (or the one given) has asked for, in order. Nobody waits for them (P8): the driver puts its own function in the place of `OutlookSender._interruptible_sleep`, on the class and as a `staticmethod` ([19] re-check M2) |
| `.worker` | The worker of the newest run; a check that starts a second run keeps the first one from here for `.wait_run_end` ([19] re-check M4). The driver itself keeps every worker which the window or one of its tabs holds as an attribute, so that none is thrown away while it runs |
| `.wait_run_end(box: str \| None = "Complete", worker=None) -> ShownDialog \| None` | Until that run (the newest, or the one given) has ended, its thread has ended and the window has handled the end. It waits for the thread, not for `is_sending()`, which the end of a second run switches off for both. Like every wait of the driver it asks whether the thread still runs (`isRunning()`), not whether it has finished: `isFinished()` stays `False` when the work was done inside the click, and the breaks of C11 are then red for the wrong reason (tried). `box` is the title of the end box that must come; it is announced here, and returned. `None`: no box is announced, waited for or returned, because none comes (after Cancel) or because the test announced it before the click. Called straight after the click or `release()` that lets the run end. Fails with a plain message when no run was started, when the run has not ended within 5 seconds, or, with a title in `box`, when another box comes instead (both titles are named) or none has come by then. Of two runs that go at the same time one stands parked: the box is known by its title alone (16.8, point 140) |
| `.wait_test_email_end(box: str \| None = "Test Sent") -> ShownDialog \| None` | The same for the test email: until its thread has ended, the window has handled the end and the button can be clicked again |
| `.run_record() -> dict \| None` | What the app has saved about the newest run, read from the disk: `open` (`True` exactly when the saved status is `in_progress`; a record can be open with nobody left to send to, as in G76), `planned`, `sent` and `failed` as sorted lists of row numbers, and `account` (the mailbox noted for it); `None` only when there is no saved file (one that cannot be read fails the test). It is the one place that knows how a run is saved: from 1.2 on the progress stands in another file, and then this method changes, not the checks (P30). Like `.checkpoint()`, it fails the test if a run is going that does not stand at a hold. Now and then Windows itself refuses a save of the progress file, and the app only writes `Error saving checkpoint` into its log (Section 15): both methods print every such line of this test's log that the test did not cause itself (`.fail_progress_saves`), so that a check that is red for this reason says so |
| `.emails() -> list` | The emails the Send tab holds now |
| `.file_names(row: int) -> list[str]` | The names of the files in the email the Send tab holds for this row (found by its row number, not by its position), in the email's order |
| `.status_text() -> str`, `.online_text() -> str` | The Send tab's status line; the line that says whether Outlook is connected |
| `.before_sending() -> list[str]` | The three lines of the Pre-Send Summary: recipients, with attachments, without attachments |
| `.progress_lines() -> list[str]` | The lines of the progress list, without the clock at the front |
| `.progress_history() -> list[str]` | Every line ever written there since the driver was started, also those the app has wiped since, in the same form |
| `.progress_summary() -> str` | The small text of the progress list's own line (`Done: 8/8`) |
| `.buttons() -> dict[str, dict]` | The keys are `start`, `cancel`, `resume`, `retry`, `test`, and for the three boxes of [Send] 3 `mailbox`, `delay`, `preview`. Each holds `shown` (the part around it is shown too), `enabled` and `text` (for `preview`: `ticked` or `unticked`) |
| `.checkpoint() -> dict \| None` | The saved progress file, `None` if there is none. Fails the test if a run of any window of this test is going that does not stand at a hold, because reading the file while it is being written can make a save fail ([19] traps) |
| `.session() -> dict \| None` | The saved session file |
| `.app_log() -> list[str]` | The lines of the app's log of this test as they stand in the file, with time, name and level in front, so a check compares the end of a line; where a row speaks of the beginning of a line, it means the message behind the level (` - ERROR - `). A restart goes on in the same log |

**The other tabs and the menu.** Each of these waits until no workbook and no client folder is being read any more,
the reading threads themselves have ended and the window has taken the results in; a reading that stands at a hold
of the test is waited for only until it has got there. Waiting for the rows alone is not enough: while the first
thread is still ending, the app drops the next request without a word (tried). When the window has handled what was
still queued, the driver looks once more, because the end of one reading can start another; then it waits for that
one too (tried: without the second look, a check went on while the second reading had only just begun). Every one
that starts a reading has `wait: bool = True`; `wait=False` does not wait at all. A button of these tabs must be
shown and not greyed out, but its tab need not be in front: going to one of the first four tabs changes only the
line at the bottom (tried).

| Name | What it does |
|---|---|
| `.wait_for_reads()` | The same waiting on its own, for after a `release()`. Without it most breaks about a folder reading go unseen (tried). Readings that start each other are given up after ten in a row (16.8, point 137) |
| `.wait_for_list(workbook: Path)` | Until this list stands in the window, whatever the client folder is doing |
| `.browse_list(workbook: Path, wait=True)`, `.browse_folder(folder: Path, wait=True)` | The click on Browse… with its file window answered |
| `.refresh_list(wait=True)`, `.apply_start(row: int, column: int = 1, wait=True)` | The Excel tab |
| `.choose_sheet(name: str, wait=True)` | The Worksheet box. Fails the test when the sheet is not offered, or is the one already shown: choosing it again does nothing in the app |
| `.choose_columns(**choices)`, `.columns() -> dict` | Picks headings in the column boxes themselves, as a person does: this exact heading, capitals included (keys as in `.load_list`; `None` is `-- None --`), and OR or AND by its button; fails the test when a heading is not offered. The six choices as they stand now |
| `.validate_emails(box: str) -> ShownDialog` | A click on Validate Emails; `box` is the title of the box that must come; it is announced, and returned |
| `.rescan(wait=True)` | The Rescan button |
| `.switch_files(everyone: bool = True, client_files: bool = True)` | The two tick boxes at the top of the Attachments tab |
| `.test_matching(text: str) -> tuple[str, list[str]]`, `.match_report(path: Path, box: str = "Report Generated") -> ShownDialog` | Types a text into Test Matching and clicks Test: the title as a person reads it (its label holds it between `<b>` and `</b>`) and the lines of its list. Generate Report into this file: the file window `Save Match Report` and the one end box named in `box` are announced, and the end box is returned; for a file that cannot be written, `box="Report Not Saved"` |
| `.save_ticked_as(name: str)`, `.load_saved_list(name: str)` | Save Selection… on the Recipients tab with this name; choosing that list and Load. A box that must come (`Partial Load`) is announced by the test |
| `.preview(row: int) -> dict` | Opens the Preview tab, chooses the client of this row and returns what the tab shows: `to`, `subject`, `body_text`, `files` (the lines of the list) and `every_text` (a list: every text a person can see on the tab; a hidden part, such as the app's own empty line for CC, is left out, asked with `isVisibleTo()` the tab, because the window itself may not be shown) |
| `.new_session(answer: str = "yes")`, `.save_session()` | The File menu |
| `.load_profile(path: Path, answer: str \| None = "yes", wait=True)`, `.save_profile(path: Path, box: str = "Profile Saved")`, `.choose_in_menu(entry: str)` | The Profile menu. Load announces the file window, `Load Profile?` with this answer and, for `"yes"`, `Profile Loaded`; `answer=None` announces neither question, for a file that is no profile. Every other box is announced by the test beforehand. With `wait=True` the driver holds the workbook back until the folder has been read: the app reads both at once, and which ends first decides today whether the clients get their own files (G50; tried: 2 to 5 of 5 clients had theirs, by chance). The checks of that fault use `wait=False` with the two holds below. Save announces the box named (`Profile Saved`, or `Save Error` for a file that cannot be written). `.choose_in_menu` chooses an entry by the end of its text (`MENU_…` in `constants.py`), going down from the menu bar as a person does (16.8, point 113), and announces nothing (16.7, ruling 1) |
| `.fire_auto_save()` | Makes the window's own three-minute timer fire now, through the timer's own signal (`auto_save_manager._timer.timeout.emit()`), never by calling the function behind it: otherwise a timer that is joined to nothing would go unnoticed |
| `.hold_next_load() -> Hold`, `.hold_next_scan(after_files: int = 0) -> Hold` | The next reading of a workbook waits before anything of it is read, whichever way it was asked for. The next reading of a client folder waits when that many files have been taken in (at the end, if the folder has fewer): it has begun, so the app has already emptied its old list and answers. The place to do it is the name `core.attachment_matcher.scan_directory`, which hands out the files one by one. A folder reading that is held hands them out in the order of their names (capitals ignored), because Windows promises no order and the app sorts nothing: so "the first three" are the same files everywhere. Only that one reading waits |
| `.bottom_line() -> str` | The line at the bottom of the window as it stands now (most of these texts vanish after 4 seconds) |
| `.set_up() -> dict` | Everything a person has set up, read from the window itself, under these twelve keys: `workbook` (its path as the window holds it, `None` without a list), `rows` (copies of what `get_data()` gives), `columns` (as `.columns()`), `subject`, `body_text` (the letter, by `plain_text()`), `universal_bcc` (the text in its box), `everyone` (a list of paths), `client_folder` (the text in the Folder box), `subfolders` (the tick), `everyone_on` and `client_files_on` (the two switches), `ticked` (a sorted list of row numbers) |
| `.threads(work: str) -> list[int]` | In which thread it was done, in order, one entry for each time (C11). `"workbook"` and `"folder"`: the reading. `"connection"`: the attempt to connect (`connection_threads`). `"email"`: `CreateItem(0)`, by which the app creates an email in Outlook (`thread_id` of each item); not the putting together of its text and files, which the window does in its own thread. A check first requires as many entries as it expects: an empty list proves nothing |

**Ends and stories**

| Name | What it does |
|---|---|
| `.close_normally(answer: str = "yes") -> bool` | `close()`; during a run its question `Sending in Progress` is announced with this answer. Whether a run goes the driver knows by the run's worker, not by what the app says (16.8, point 115). `False` if the window stayed. Otherwise the program is over ([Window] 4.1 a): the timers are stopped, a run or reading still going is cut off, every thread is waited for, and the window handles the rest. A check of what closing does to a run (G10) calls `.window.close()` itself |
| `.restart(restore: str \| None) -> AppHarness` | Closes normally, then a new driver with a new window on the same data folder, started as `main.py` starts it ([Window] 4.1 b): shown, then `start_background_init()`. `restore` has no default, here and in `.kill_and_restart`, so that every call says it: `"yes"` or `"no"` announces the answer to the restore question, which on version 1.8.0 comes after every normal close, even of an untouched app (G115); `None`: it must not come. Any other box of a restore is announced by the test beforehand. Comes back when the question is answered, every reading has ended (or stands at a hold), the saved choices are applied, and the attempt to connect has ended or stands at a hold. A hold of the pretend Outlook or of the next reading that nobody has reached yet stays in force for the new window; a park does not. The driver of the old window can only be read from then on: any step through it fails the test (16.8, point 135). After `.close_normally()` it only starts the app again |
| `.kill_and_restart(restore: str \| None) -> AppHarness` | The app "dies": no close and no question. From that moment the old window's threads write and show nothing any more (cut off from the window, their files turned away from the data folder), and they are waited for; the old window is hidden (`hide()`). The saved files stay byte for byte as they were, the log aside. Then a new window, as in `.restart` ([Window] 4.1 c; [19] 1.6, point 3) |
| `.run_cancelled_after(k: int = 2)`, `.run_stopped_by_three_failures(rows=(2, 3, 4))`, `.run_with_failures(rows=(1, 4))` | The three standard starts of [19] 1.7 (S-CANCEL2, S-STOP3, S-ERRORS2), each a click on Start with the emails the Send tab holds at the call. They load nothing, tick nobody, choose no mailbox and leave Preview mode as it is; "all ticked" and "one account" in [19] describe Office ready, not these methods. `rows` are row numbers of the list. The refusals stay until `outlook.accept_everything()`. Each comes back when its run has ended and the window has handled the end; the second and the third announce their end box themselves (`Sending Stopped`, `Complete with Errors`). The first also works with Preview mode on, and with clients that are refused |
| `.fail_progress_saves(on: bool, times: int \| None = None)` | A save of the progress file fails while this is on, for every window of the test, whichever driver it is asked through; every other save works ([Window] 6.5; [19] 1.6, point 4). With `times=1` only the next one fails, which is the one the click on Start makes |
| `ProgressSaveSwitch.install(put=setattr) -> ProgressSaveSwitch`, `.turn(on: bool, times: int \| None = None) -> None`, `.fails -> bool`, `.put_back() -> None` | The switch itself, a small class in the same file; the practice window uses it too, because it has no driver. `install` puts one function of its own in the place of `utils.file_utils.write_json_atomic`, by `put(module, name, function)`: the driver hands over the `setattr` of the test's `monkeypatch`, the practice window nothing. While it is on, a save to a path whose file name is `config.CHECKPOINT_FILE` raises `PermissionError` and writes nothing, not even a `.tmp`; the app's own code around it runs as always. Every other save goes to the app's own function. `fails`: whether the next save of the progress file will fail. `put_back` puts the app's own function back; twice does no harm |
| `.finish() -> None` | The end of the test, as described below. `AppHarness.start` hands it to `at_end_of_test()` (8.2), so no test has to call it; it may be called earlier, and twice. Finishes every driver of this test, the newest first |

**An email in hand when the app ends.** Three ways lead out of an email held inside `Send()` or `Display()`.
`release()`: it goes on as asked (8.4); a Cancel does not take it back, because the app looks at Cancel only
before the next email. The window is closed or "dies": Outlook has it already, so it goes on as asked too, once,
while the saved files do not know it. Every other worker of that window is cut off where it stands, and nothing
after the email in hand is handed over; a worker cut off while it connects must not get through by the second
way the app tries at once (`Dispatch`; tried). The end of the test (`.finish()`): it is dropped, counts neither as
sent nor as displayed and has no `handed_at`. A hold of the pretend Outlook or of the next reading that nobody has
come to yet stays in force when a window is closed or dies.

**The end of a test** (`.finish()`). For every window it built, the newest first, the driver stops the auto-save
timer and the window's small timers; cancels every run still going and cuts every worker off from its window, so
that nothing it still does can open a box. Only when that is done for all of them does it let the held workers go,
at its own holds and at those of the pretend Outlook (`release_holds(drop=True)`: an email in hand is dropped),
and wait for every thread. A worker of a window that has ended is turned away wherever it asks next, so none comes to a
hold any more (16.7, ruling 4). Last of all it hides every window (`hide()`,
which closes nothing and saves nothing): Qt's own loop does not end while an earlier window is still shown, and
`test_practice_ends_with_its_main_window` would then fail (a checker's trial: 3 times in 3). All this happens before
the fence looks at its records (F9; [Window] 4.1). The order matters: a run let go first can reach its end before it
is cancelled, and its box `Complete` would then fail the test (tried: on a busy PC ten times out of ten). A run, a
test email, a reading or an attempt to connect that is still going when `.finish()` begins fails its test, unless it stands
at a hold, or one of its own kind is still set (16.8, points 99 and 120): nobody waited for its end, and whether its box would still have come is chance (tried: red 5 times in 30 without this
rule, 30 times in 30 with it). For a test without the driver the fence itself waits: half a second, then up to 5
seconds more, and one that needs more than the half second fails its test (16.4, ruling 16).

### 8.7 The fixtures of `tests/conftest.py`

`qapp` and `wait_until` stay as they are. New, and locked like the names above:

| Fixture | What a test gets |
|---|---|
| the fence itself | Runs for every test without being asked for: F2 to F10 (of F4: the stand-ins stand for the whole run, and their breaches are looked at before and after each test) |
| `run_folder` | The temporary folder of the whole run. The folder used between two tests and every test's own folder (F3) lie in it |
| `data_folder` | This test's own data folder. It exists and is empty when the test starts; its subfolders are made by the app |
| `dialogs` | The `DialogGuard` of this test |
| `gate`, `programs`, `new_outlook_calls` | The `OutlookGate`, and the lists of F6 and F5. Nothing from before the test stands in them: the look before it has emptied the first two, and what it found there counts for the test (F9; 16.4, ruling 2). What the test's own fixtures have asked for does stand there. None of these fixtures empties a list itself |
| `outlook` | A new `FakeOutlook`, already in the gate; at the end of the test its holds are let go (`release_holds(drop=True)`). It does not take itself out of the gate: the fence does that, once it has waited for the workers of the test (16.6, point 91) |
| `office` | A new `DummyOffice` in the folder `office` of the test's `tmp_path` |
| `app` | A started `AppHarness` with the three above and the test's own `monkeypatch`; it is finished at the end of the test's body (F9) |

`conftest.py` also holds these hooks of pytest: `pytest_configure` (F1, F13; F11: the limit while the test files are
loaded, and the copy of the error output), `pytest_unconfigure` (F11: the limit after the last test),
`pytest_make_collect_report` (a test file that makes a Qt application or a window while it is loaded is refused, and
named: 16.4, ruling 11), `pytest_collection_modifyitems` (a wrong marker ends the run: P34; and no test may expect to
fail: 16.4, ruling 7), `pytest_report_collectionfinish` (the list of P34), `pytest_runtest_call` and
`pytest_runtest_teardown` (F9), `pytest_exception_interact` (F11), and `pytest_keyboard_interrupt` (16.4, ruling 17:
the person has stopped the run, so nobody waits any more; it also sets the time limit once more and keeps Python's own
reports about the app's log quiet: 16.8, points 103 and 106). `pytest_configure` also puts the fence's own functions for the
time limit in their place (point 134). Helpers cannot import `conftest.py`: what part B
needs of it in `tests/support/`, such as waiting or letting the window work, it writes there once more.

### 8.8 `tests/support/small_copy.py`

| Name | What it does |
|---|---|
| `SmallCopy.make(folder: Path, inner_tests: dict[str, str], with_data_folder: bool = False) -> SmallCopy` | A copy of the app's own files, `pytest.ini`, both files `conftest.py` (at the top and in `tests/`), `tests/support/` and, once it exists, `tests/manual/` in a temporary folder, with only these files added to its `tests/` (the name and the text). At its top, and in a folder beside it that is the `PYTHONPATH` of every program started there, it also writes the two small files of P35, so that nothing started there reaches the real Outlook, whatever a switch or a break does (16.4, ruling 13) |
| `SmallCopy.folder`, `SmallCopy.temp_folder` | Where the copy is; and a folder beside it that is `TEMP` and `TMP` for every program started in the copy |
| `SmallCopy.run(*options: str, switches: dict[str, str] \| None = None, time_limit: float = 60) -> CopyRun` | A whole test run in it, as a program of its own, without T7's switch, the PC's own `PYTEST_…` settings, `TMPDIR`, `PYTHONSAFEPATH`, `PY_COLORS` and `FORCE_COLOR`, unless `switches` gives them; `PYTHONPATH` cannot be given (16.4, ruling 13). A program still running after `time_limit` is ended, and its `exit_code` is `None`, also when it has started another one that lives on. A Ctrl+C is heard while the program works, and ends it too |
| `SmallCopy.run_program(*arguments: str, switches: dict[str, str] \| None = None, time_limit: float = 60) -> CopyRun` | The same for another program: Python with these arguments (`tests/manual/practice_window.py --check`); `outcomes` stays empty. A program started by its path does not find the project folder on its import path: it must put it there itself, as under your hand (10.11) |
| `CopyRun` fields | `exit_code` (`None`: ended by the time limit), `output`, `outcomes` (by the name of the inner test, without its file: `.word`, which is `"passed"`, `"failed"` or `"skipped"`, and `.message`; an error before or after the test's body counts as failed; empty when the run died), `new_files` (what the run left in the copy, `__pycache__` aside) |

---

## 9. The made-up office (test data)

Made-up clients only: `example.com`, `example.org` and `example.net` addresses (reserved for
examples, so no real mailbox can ever be reached), made-up names, made-up client codes. One
exception: the misspelt `asha@gmial.com` in `test_validate_emails_button` (10.8), which rule R3 needs;
that check never opens the Send tab, so the address is only looked at, never handed over. Every file
is built by `tests/support/dummy_office.py` in a temporary folder. Nothing here comes from a real
client file, and no real data is needed for 0.1.

In the tables of 9.1 to 9.3 the column `Row`, and in 9.3 `What it settles` too, only explains: neither is
written into the workbook. All other columns are, under exactly these headings and in this order. The
workbooks are ordinary openpyxl workbooks, never its write-only kind, which leaves out the empty cells at
the end of a row (tried: nine of the ten golden clients then have no `Remark` at all).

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

The dates are real Excel dates, without a time of day; every number is written as a number, 101 as a whole
number; the code of row 6 is the text `abc77`, without the word in brackets. The name of row 1 is
`Bharat & Sons <Exports>`, with the signs `<` and `>`. The address cells are copied sign by sign, with every
space, comma and semicolon, as in `chandra@example.com ; chandra.two@example.com;`. Three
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
| `outcome` | `"handed"`, or the reason the app gives for a client who got no email: the reason alone, without the words the progress list puts in front of it |
| `to`, `cc`, `bcc` | The exact text handed over. Several addresses are joined with `; ` (a semicolon and one space); a client's own BCC comes before the Universal BCC. `null` when the app never set the field |
| `subject` | The exact text, nothing trimmed or tidied |
| `body_text` | The letter as a reader sees it (P12): the letter above with the client's values put in, given as HTML to Qt's own document (`QTextDocument.setHtml()`), and its `toPlainText()` |
| `everyone` | The names of the files for everyone, in order; they are the first attachments |
| `client_files` | The names of the client's own files, without folders, in the order of Python's `sorted()`, because the app does not sort them itself |

For a client who got no email, `to` to `body_text` are `null` and the two lists are empty.

### 9.4 Small lists for single checks

Each check builds the small workbook or folder its row in Section 10 describes, with `write_list`,
`edit_workbook`, `rewrite_sheet` and `write_files` (8.5). Where its row says nothing else, a client whose code
stands in 9.1 or 9.2 has the name and the address given there, a code is a whole number, and what is missing is
an empty cell (`None`). **A damaged workbook** is a file with the ending `.xlsx` that holds only the text
`this is no workbook`: other damage gives other messages (tried: a real workbook with one byte changed, and a
ZIP file that is no workbook). Three small sets are used more than once:

**(a) Three clients for C7.** Headings `Client Code`, `Return Type`, `Client Name`, `Email`; clients 201
/ GSTR3B, 202 / GSTR1, 203 / no Return Type; folder with `201_GSTR3B.pdf`, `201_GSTR1.pdf`,
`202_GSTR1.pdf`, `203_GSTR3B.pdf`; the notice `Office_Notice.pdf`. What each must get:

| Choice | 201 | 202 | 203 |
|---|---|---|---|
| OR, Client Code only | notice, 201_GSTR3B, 201_GSTR1 | notice, 202_GSTR1 | notice, 203_GSTR3B |
| OR, both codes | notice, 201_GSTR3B, 201_GSTR1, 203_GSTR3B | notice, 202_GSTR1, 201_GSTR1 | notice, 203_GSTR3B |
| AND, both codes | notice, 201_GSTR3B | notice, 202_GSTR1 | notice, 203_GSTR3B |
| OR or AND, no Identifier 1, Client Code as Identifier 2 | notice, 201_GSTR3B, 201_GSTR1 | notice, 202_GSTR1 | notice, 203_GSTR3B |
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
  `run_stopped_by_three_failures()`, `run_with_failures()`). Their full end state is checked once, in 10.4; every
  other check only uses them. They click Start on what the Send tab holds at that moment and set up nothing
  themselves: a second mailbox, fewer ticks, a changed list or Preview mode stay as the row has left them.
- **Where a check begins.** The fixture `app` gives an empty window: no list, no letter, no files, nobody ticked,
  nothing saved, Outlook not connected, no email in the Send tab. In 10.8 and 10.9 a check begins there, unless
  its row says Office ready or S-CANCEL2 (which needs Office ready before it). It then sets up only what its
  row names, in the row's order. It never calls `ready_to_send()` to fill a gap: that would put the flow
  campaign in the place of the row's own list, columns, letter and files (tried). In 10.4 to 10.7 and in 10.10 a
  check begins with Office ready, unless its row names another start: a list of its own, a campaign of 9.3, the
  full set-up of 10.10, an empty window, or a connection that is still to be made. What such a row names before
  its first click belongs to the beginning: the mailboxes of the pretend Outlook are set before Office ready;
  another list, ticks, the letter, files, Preview mode and refusals after it, and the Send tab is opened again
  when the emails it holds have to change.
- **Before a look at the emails, and before a Start.** The Send tab puts its emails together when it is opened;
  opening Preview does not do it (tried). So a check that did not begin with Office ready opens the Send tab
  after its last change, and only then looks at the emails, their subjects or their files. For a Start it also
  connects Outlook first (`connect_outlook()`), because otherwise the button cannot be clicked, and then waits
  for the end of the run with the box the row names. If its row names no letter, it writes the subject
  `Reminder` and the letter `<p>Please reply.</p>` before the Start. A row that wants an older state of the Send
  tab (a change made while it is in front, a reading that is still held) gives its own order, and that order is
  kept.
- **Two mailboxes** are `("Office", "office@example.com")` and `("Second", "second@example.com")`, in this
  order. They stand in `outlook.accounts` before Outlook is connected; added later they are not offered (tried).
- **Restart with Yes** or **with No** means `restart("yes")` or `restart("no")`: the window is closed normally, a
  new one is started on the same data folder, and `Restore Previous Session?` is answered so. Where a row gives no
  answer, it is No. **Send tab** as a step means `open_send_tab()`.
- **Row** is the position in the loaded list, counted from 0. **Handed** means handed to the pretend
  Outlook with `Send()`; **displayed** means `Display()`.
- **Park at pause k**, in a row, means: the hold is set before the click that starts the run, then comes the
  click, then `wait_until_reached()`; so no run can pass the point before the hold is there. For a run that
  is started while another one still stands at its hold it is `park_at_pause(k, next_run=True)`, also before
  the click.
- **Record** means what the app has saved about the run, read through `app.run_record()` (8.6): open (its saved
  status is `in_progress`, whether or not anybody is left to send to) or closed; planned, sent and failed as row
  numbers. What a click on Resume then does, the row says separately. Only the full run and the three standard
  starts in 10.4, the second case of `test_today_g71_first_save_fails` and the checks about the file as a file (P30)
  look into the progress file itself; every other row that speaks of "the file" or `sending_account` reads the
  record. Two checks of 10.5 damage that file or write it themselves (`test_today_g143_…` and
  `test_today_g1_progress_file_…`); both close in 1.2. So 1.2, which saves a run in another file, changes one method,
  the switch for failing saves (`ProgressSaveSwitch`), `.click_start()` (which then meets a question about an unfinished run) and
  these few checks, not every check. If 1.2 removes a closed record (its question 12), `.run_record()` must give what was
  saved last (16.8, point 127).
- **No question** means: no box opens between the click and the first email. After Resume and Retry only the
  rows of G2 and G146 assert it, because 1.1 makes both buttons ask; every other row lets such a question
  pass.
- **Kept, put back, reset.** Where a row says that a choice is kept or put back, the check first sets it to
  something the app would not choose by itself. Where it says that something is back at the app's guess,
  the check first sets it to something else and looks that it stood there. Otherwise the check could not
  fail (tried: that is how seven checks of this plan's first draft were blind).
- **Texts.** A text in the tables is exact. Where a row points to a sheet ("[Send] 2.5, no. 9"), the
  text there is meant. Special characters (`—`, `…`, `✓`, `⚠`, `↻`) are copied from the app's source,
  never typed anew. Where `…` stands at the beginning or the end of a text and the sheet shows no such
  character there, it stands for words left out: the check then compares the whole text as the sheet
  gives it. Lines of the progress list are compared without the clock in front. In a line of the
  app's log, what a row says about its beginning is meant for the message, which stands behind time, name and
  level. Where a file or a title carries the version, a check compares with `config.APP_VERSION` (1.8.0 today),
  so that a new version turns none red; only the golden file's name and the exit gate hold the number itself.
- **Boxes.** Every box that must come is announced to the guard (F7), and one that was announced and never came
  fails its test (P23). So "box X" in a row means: exactly this box, and no other. File and folder windows, which
  the guard notes too (8.3), are not counted as boxes unless the row names them. The titles of the boxes at the end
  of a run stand in `constants.py`, because 1.2 rewords one of them.
- **Writes down** names the rule (R), the contract (C), the gap (G), the feature of the audit's Section 3
  (always written "feature F17") or the office's decision the check describes. F with a number alone is
  always a requirement of the fence (Section 7).
- **Pins.** A row with **pin** carries the marker `pins_today(gap="G2", closes_in="1.1")`, always written with both
  names; what `closes_in` may say is in P22. A question or a condition that a row puts in brackets behind that word
  goes into `note`: "G40, 1.1 (question 2)" is `pins_today(gap="G40", closes_in="1.1", note="question 2")`. Other
  words in brackets, such as "met in passing", only explain and stand in no marker. One marker holds one gap: a
  check that writes down several carries one marker for each. Where only some variants are a pin, or each pins
  another gap or closes at another time, the marker stands on the variant (`pytest.param(…, marks=…)`). Where only a
  part of one check is a pin, the whole check carries it.
- **The break** is the one small change, made in a throwaway copy, that must turn the check red (Section 11). Line
  numbers are those of version 1.8.0. Where a break does something *afterwards*, it keeps the request and starts it
  from the signal with which the first thread reports its end, once that thread is really over (a `wait()` there
  takes no time). It never waits at the place of the request: the window would stand still with the reading that the
  test holds (tried: 30 seconds for each check). Nor does it ask again by a timer: the driver may then meet a moment
  in which nothing is being read, and the check stays green (tried). The matching rules stand twice in
  `core/email_builder.py`: lines 265 to 287 for the email, 421 to 450 for Preview; a break named in the first place
  is made there only. Every row and its break were tried on version 1.8.0 on 26-12-2026 (16.2, 16.3).

### 10.2 Part A: `tests/test_safety_net_fence.py`

A check of the fence often needs a whole run of its own, because it has to see that run stop, fail or
stay clean. Such a check starts one in a **small copy** (8.8). The rows marked *misbehaving* share one
such run: its inner tests each do one thing wrong, and the checks read what became of each. Two checks
need the PC's temporary folder to lie outside the project, as it does on every ordinary PC. The rows are corrected
where part A has built them otherwise; rulings 3 and 4 of 16.4 say how the breaks of two of them are run.

| Check | What is done | What must be seen | Writes down | The break (in the fence) |
|---|---|---|---|---|
| `test_run_refuses_to_start_beside_a_data_folder` | A run in a small copy that holds a made-up `.app_data` with one file; once more with T7's switch on (16.4, ruling 15) | Both times exit code 4; the output holds the refusal, which names the folder and tells the reader to use the second working copy; no inner test ran; the made-up folder has the same fingerprint | F1 | Take the call of `refuse_if_real_data_folder_exists()` out of `conftest.py` |
| `test_run_leaves_nothing_in_its_folder` | A run in a small copy without that folder, with `QT_QPA_PLATFORM=minimal` set outside it, as a PC might have it (never `windows`: under the break that would open real windows); the inner test builds the main window, saves a session and sends one email through the Send tab, to a few lines of pretend Outlook written in the inner test itself (the pretend Outlook of 8.4 comes only in part B). Then a second run that cannot start: it must not tell what became of the first (16.4, ruling 15) | Exit code 0 and the inner test passed; in it Qt draws off-screen (`QGuiApplication.platformName()` is `offscreen`); the files of the copy are the same before and after, `__pycache__` aside; there is no folder `.app_data` and no folder `.pytest_cache` (looked for by name: an empty folder leaves no trace in a fingerprint) | F2, F12, F15 | Leave `LOGS_DIR` out of `point_data_folder_at`; separately, take `-p no:cacheprovider` out of `pytest.ini`; separately, set the platform with `setdefault` |
| `test_every_saved_file_lies_in_the_tests_own_folder` | Build the main window; save a session, a saved list, a template, a preference; send one email through the Send tab to the same small pretend Outlook as above | The seven names of F2 are `Path`s, `USER_DATA_DIR` is `data_folder` and the other six lie inside it; so do the five copied paths ([Data] 8.4, step 5); `data_folder` holds exactly the session, the list, the template, `preferences.json`, the progress file and `logs/app.log`; there is no `.app_data` beside `config.py`; `data_folder` is not inside `tmp_path` and not inside the project | F2, F3 | Leave `TEMPLATES_DIR` out. This break leaves a data folder in the throwaway copy: delete it before the next run there, which F1 would refuse |
| `test_between_tests_the_names_never_point_beside_the_code` | As the last thing this test does: undo every patch of it by hand (`monkeypatch.undo()`), then read the seven names | All lie in `run_folder` (8.7), none in the project folder | F2 | Set the names only in the per-test fixture, through `monkeypatch`, not at load |
| `test_each_test_starts_with_an_empty_data_folder[first, second]` | The same body twice: look into the data folder, then write a session, a progress file, a list, a template, a preference and one marker line in the log | Both times no file is there at the start, and at the end the log holds the marker once | F3 | Use one data folder for the whole run |
| `test_outlook_is_refused_and_noted_without_a_pretend` | `OutlookSender().initialize()` with nothing in the gate; then `pythoncom.CoInitialize()` alone | `(False, "Failed to connect to Outlook: " + the refusal)`; the refusal changes none of the app's other messages: `friendly_send_error(refusal)` is `"Error: " + refusal`; `gate.take_breaches()` returns `EnsureDispatch(Outlook.Application)` and then `Dispatch(Outlook.Application)`, nothing else, also after a `gate.clear()` (16.4, ruling 15); `CoInitialize` adds nothing | F4 | Let `Dispatch` refuse without noting it; and, separately, put `server unavailable` into the refusal |
| `test_swallowed_outlook_attempt_fails_its_test` | *Misbehaving*: an inner test calls `initialize()` and ignores the result | That inner test is reported as failed, and the report names `EnsureDispatch` | F4 | Do not look at the breaches after a test |
| `test_swallowed_program_start_fails_its_test` | *Misbehaving*: an inner test starts `tasklist` and catches the `OSError` itself | That inner test is reported as failed, naming `tasklist` | F6 | Do not look at the refused programs after a test |
| `test_unanswered_question_gets_no_and_fails_its_test` | *Misbehaving*: a small list is loaded; the menu entry File › New Session is triggered and nobody answers; the inner test then prints how many rows are loaded | That inner test is reported as failed, naming `New Session?`; the printed line in the output of the run still gives the full number of rows (the answer was No); the inner tests after it ran | F7 | Answer Yes when nobody answers |
| `test_unanswered_file_chooser_fails_its_test` | *Misbehaving*: Browse… on the Excel tab | Failed, naming `Select Excel File`; nothing was loaded | F7 | Do not note file choosers |
| `test_box_that_never_came_fails_its_test` | *Misbehaving*: an inner test announces `Complete` and ends | Failed, naming `Complete` | P23 | Do not look at the unused answers |
| `test_error_inside_a_button_fails_only_its_test` | *Misbehaving*: a click on a button whose handler raises a made-up error | Failed, naming the error; the inner tests after it ran | F8 | Do not hold `sys.excepthook` (the whole run then dies: spike SP2) |
| `test_error_in_a_worker_thread_fails_only_its_test` | *Misbehaving*: a `QThread` and a plain Python thread that each raise | Failed, naming both errors; the inner tests after it ran | F8 | Do not hold `threading.excepthook` |
| `test_late_result_meets_the_tests_own_stand_in` | *Misbehaving*: an inner test puts its own function in the place of `ui.tab_send.show_info`, sends the test email, waits for the worker's thread and ends before the window has handled the result. The tab it uses comes from a fixture or is kept in a list of the file: as a mere local variable it goes away with the test, and the late result with it | That inner test passed; the next inner test finds that the function was called exactly once, with `Test Sent`, and sees no box itself | F9 | Do not let the window work before the test's stand-ins are taken away |
| `test_what_is_left_for_the_end_is_done_before_the_look` | *Misbehaving*, four inner tests. One hands `at_end_of_test()` two functions that note that they ran; the older one also opens a question nobody answers. One hands in a function that raises. One hands in a function that notes that it ran and raises, and then fails by itself. The last reads the notes | The first is reported as failed, naming that question; the second as failed, naming the error; the third with its own failure alone. The notes say: the newer, the older, then the one of the third test | F9 | Do not do what was handed in; separately, not after a body that failed; separately, the oldest first; separately, swallow what it raises, or report it on top of the body's own failure |
| `test_run_goes_on_after_every_misbehaving_test` | *Misbehaving*: the last inner test is harmless | It passed, and every inner test has a result. The last line of the run counts failed and passed tests and no `error`: each inner test was judged once, straight after its body | F4 to F9 | As for the button; separately, look at the records only when the fence's fixture ends (each failing test is then counted twice, as passed and as an `error`), or do what was handed in only after the look |
| `test_other_programs_are_refused_and_noted` | `subprocess.run(["tasklist"])`, `subprocess.Popen('explorer /select,"C:/x"')` and `subprocess.run([sys.executable, "-c", "print(1)"])`. At its end the check empties the list itself (`programs.clear()`), because a refused program that is still noted fails its test | All three raise `OSError`, and `programs` holds exactly these three commands, each once: `tasklist`, `explorer /select,"C:/x"`, and the third as `subprocess.list2cmdline` writes it. (That `SmallCopy` can still start its runs is shown by every check that uses one) | F6 | Let Python through: the third then only prints `1`. (Not `tasklist` or `explorer`: a break starts no other program, Section 11.) Separately, refuse without noting |
| `test_new_outlook_check_never_runs_for_real` | `start_outlook_init()` with nothing in the gate; wait for the label and for the end of the thread; then call `core.outlook_sender.detect_new_outlook()` directly; at the end take the two breaches with `gate.take_breaches()`, otherwise F4 fails this check | `online_label` is `⚠ Outlook not available — click Refresh to retry`; `new_outlook_calls` holds exactly one call, from `ui.tab_send`, and after the direct call, which answers no, a second one, from `core.outlook_sender`; `programs` is empty; no box | F5 | Replace the name only in `core.outlook_sender` (the real function then runs: F6 refuses its `tasklist`, and it reads one setting of Windows, which harms nothing); separately, only in `ui.tab_send` |
| `test_every_way_to_open_a_box_is_guarded[information, warning, critical, question, about, getOpenFileName, getOpenFileNames, getExistingDirectory, getSaveFileName, getColor, QDialog.exec_, QDialog.exec, QMenu.exec_, QMenu.exec]` | Each entry point of F7 is called once with ordinary arguments, unanswered | It returns at once with the safe answer in the right shape ([Tests] trap 13): OK for the three boxes with one button, No for a Yes/No question, nothing for About, `("", "")`, `([], "")`, `""` and `("", "")` for the four choosers, a colour that is not valid, `QDialog.Rejected`, nothing for a menu; it is noted once with kind, title and text (a colour chooser has no text); `take_unanswered()` returns it | F7 | Do not note menus. (Leaving the guard off `QMenu.exec_` altogether opens a real menu, which blocks: run that break only with `-o faulthandler_timeout=8`) |
| `test_answers_go_to_the_box_with_that_title` | A is `Complete` and B is `Complete with Errors`: the one title is the beginning of the other (16.4, ruling 15). Announced: A gets Yes, A gets No, B gets Cancel for two boxes (`times=2`). Then B, A, A, A and B are opened, each a question with Yes, No and Cancel | The replies are Cancel, Yes, No; the last A gets the safe answer and is noted as unanswered; the last B gets Cancel, as announced | F7 | Hand out answers in order, whatever the title |
| `test_a_reply_the_box_does_not_offer_is_no_answer` | `ok` is announced for `Confirm Send`; then a Yes/No question with that title is opened | The answer is No, and the box is noted as unanswered | F7 | Take any announced reply (the app then takes `ok` as No, and a check that expects "nothing handed" passes for the wrong reason) |
| `test_a_test_that_undoes_its_patches_still_has_a_guard` | *Misbehaving*: an inner test calls `monkeypatch.undo()`, opens a Yes/No question `Undone?` that nobody answers, and prints the answer | That inner test is reported as failed, naming `Undone?` (the guard of the whole run has noted the box, and its notes count for the test that is running); the printed answer is No; the inner tests after it ran | F7, F9 | Do not look at the notes of the whole run's guard; separately, do not install that guard (the box then ends the whole inner run) |
| `test_temporary_files_and_theme_do_not_leak[first, second]` | The same body twice: write a temporary file, register a theme manager and apply its light theme | At the start there is no theme manager, no style sheet on the shared application and no temporary file; `tempfile.gettempdir()` lies in the test's own folder (F3); `tmp_path` does not lie in `run_folder` (8.7) | F10, P25 | Do not reset the theme manager; separately, leave the style sheet in place; separately, do not let pytest choose its own folder first (P25) |
| `test_stuck_test_ends_the_run_with_a_list_of_threads` | A run in a small copy with `-o faulthandler_timeout=2` and `time_limit=40`, whose second inner test sleeps 60 seconds | The run ends by itself, with exit code 1 (`None` would mean that the small copy had to end it); after the word `Timeout` a line of the list of threads names the inner test's file (its name stands in the progress lines anyway, so before that word it proves nothing) | F11 | Take `faulthandler_exit_on_timeout` out of `pytest.ini` |
| `test_stuck_end_after_a_failure_ends_the_run_too` | A run in a small copy with `-o faulthandler_timeout=2` and `time_limit=40`; the inner test fails (without a trace, which on a busy PC takes longer to put together than the limit allows: 16.4, point 18), and the end of its fixture then sleeps 60 seconds | The run ends by itself, with exit code 1 (`None` would mean that the small copy had to end it), and after the word `Timeout` a line of the list of threads names the inner test's file | F11 | Take the hook `pytest_exception_interact` out; separately, let it set the limit without ending the run (`exit=False`) |
| `test_t7_switch_lifts_only_the_outlook_block[on, off]` | A run in a small copy with two inner files: a made-up `tests/test_office_pc_smoke.py` that only writes down what is in place, and a harmless second one. On: the switch is set and the made-up file is named on the command line; off: the switch has the value `0`, and no file is named. The PC's platform is set to `minimal`. The made-up file also holds a test that leaves a box open, so both runs end red (16.4, ruling 15). It looks four times: while it is loaded, in its check, inside `with real_outlook():`, where it then raises an error of its own, and after that. Nothing calls Outlook: whether the look-alikes are there is looked up in `sys.modules`, and who would hand out `pythoncom` to somebody who loads it anew is only asked | On: the look-alikes are in place while the file is loaded and in the check, gone inside `real_outlook()`, and back after the error; only the T7 file is collected. Off: `real_outlook()` refuses with `OutlookBlockedError`, so they never go; both files are collected. Both times the data names, the box guard, both names of F5, F6, F15 and the time limit are in place, on also inside `real_outlook()`, and the open box fails its test | F13 | Lift the data fence together with the Outlook block; separately, leave the look-alikes out when the switch is on; separately, put them back only when no error came; separately, let `real_outlook()` work without the switch (red in the second variant) |
| `test_with_t7s_switch_on_no_other_file_runs[another file, T7 and another, no file named]` | A run in a small copy with the switch on. The copy holds a made-up T7 file and another test file; each writes a small file beside itself as soon as it is loaded. The command line names the other file (`pytest tests/test_other.py`), or both, or none | Exit code 4 and a message that names the switch `AET_REAL_OUTLOOK_SMOKE`; no inner test ran, and no test file was even loaded (`new_files` is empty) | F13 | Leave the refusal out of `pytest_configure`; separately, refuse only in the hook `pytest_collection_modifyitems` (the exit code is the same, but the files have been loaded) |
| `test_decoy_data_folder_stays_untouched` | The proof of Section 7. The check itself puts a made-up data folder in the place of the real one: with seven assignments of its own to `config`, and by letting the app's log open `logs/app.log` there; never with the functions of `fence.py` (with them, a hole in `point_data_folder_at` moves the decoy too and the check stays green: tried). After that it listens to what Python itself reports (`sys.addaudithook`: the events `open`, `os.listdir`, `os.scandir` and `os.mkdir`; such a listener cannot be taken away again, so at its end the check only tells it to be quiet). Then the fence is applied (`reset_app_logger()`, `point_data_folder_at(data_folder)`), and every way of saving and reading is used through the real classes and the real window ([Data] 8.4, corrected by its re-check "Wrong" 1 and "Missing" C) | Nothing of the decoy was opened, listed or made, the folder itself included; it has the same fingerprint; straight after the window is built nothing of the decoy shows in it (no `DECOY TEMPLATE`, no `DECOY LIST (…)`, no saved session, no unfinished run, no saved window size) | F2, F3; T1 of the bug hunt's notes | In `point_data_folder_at` move only `USER_DATA_DIR`; separately, leave the log's handlers open in `reset_app_logger()`; separately, move all but `USER_DATA_DIR`, or read the old `preferences.json` there and forget it (only the listener notices these two) |
| `test_fence_with_a_hole_is_caught` | The same, but of the seven names the check moves only `config.USER_DATA_DIR` | The decoy has changed: straight after the window is built its `logs/app.log`, and in the end also the progress file, the session file and `preferences.json` | F2 | Move all seven names: this check must then fail |
| `test_list_of_marked_checks_says_what_closes_them` | In a small copy four inner tests: one closes in `1.2`; one in `1.1` with the note `question 2`; one carries two markers, `1.1` and `Change 3`; one has none. Runs with `-m pins_today --collect-only`, and with `--collect-only -q -m "pins_today(closes_in='1.1')"`. In a second small copy a marker without `closes_in`, one without `gap`, one with `closes_in="1.1 (question 2)"`, six more wrong ones (16.4, ruling 5), and a right one; it is asked twice, by a run and by `--collect-only` | First run: four lines, one for each marker, sorted by what closes them, each `closes in <closes_in> \| <gap> \| <check>`, with ` \| question 2` behind the one that has a note. Second: both checks of 1.1 are listed, the one with the question too, and not that of 1.2. Third: both times exit code 4, no inner test ran, and the error names every wrong one and not the right one | P13, P22, P34 | Leave the lines out; separately, leave the note out; separately, take any word in `closes_in` |

**Two existing tests are corrected in part A** (note T3; P17): see 10.13.

### 10.3 Part B: `tests/test_safety_net_support.py` (the helpers prove themselves)

These rows prove the helpers, not the app. Where a fault of 1.8.0 would show in one, the row goes round it, so that
its repair turns no helper's proof red (tried with rough versions of 1.1 and 1.3). Three variants cannot, and are
**pins** like any other. Where a row names no start but needs a run, ticked clients or a client folder, it begins
with Office ready. What the test writers have added or corrected stands in 16.7 and 16.8; 51 checks more stand in the same file.

| Check | What is done | What must be seen | The break (in the helper) |
|---|---|---|---|
| `test_pretend_outlook_notes_everything_in_order` | Through the app's own `OutlookSender`, connected, the second of two mailboxes chosen: one email with two To addresses, CC, BCC and two files; one without CC and BCC, sent from a thread of its own; one only displayed; one with a small picture in the letter and one file | Four items, one for each, every field as handed; `body_text` is the letter without any code; `account` is `second@example.com`. The `events` are `account, to, cc, bcc, subject, html_body, file, file, send`; then `account, to, subject, html_body, send`; then the same ending in `display`; then `account, to, subject, file, content_id, html_body, file, send`. For the second, `cc` and `bcc` are `NEVER_ASSIGNED` and `thread_id` is the other thread's. The four `connection` numbers differ, and each was made in its email's own thread. The picture's `content_id` and `data` are noted. `sent_to()` names the first, second and fourth, `displayed_to()` the third | Return the same item from every `CreateItem` (it then takes nothing more: `The item has been moved or deleted.`); separately, note always the window's own thread; separately, note always the first connection |
| `test_pretend_outlook_accepts_only_the_calls_of_today[item kind, mailbox number, mailbox missing, name set, name read, picture tag, another thread, no CoInitialize]` | An application straight from the gate (`win32com.client.Dispatch("Outlook.Application")`), and one call the app never makes: `CreateItem(1)`; `_oleobj_.Invoke(64208, 0, 8, 0, account)`; the same with 64209 but no account; `Importance = 2` on an email; reading its `SentOnBehalfOfName`; `SetProperty` for a picture with the tag `…/0x3712001E`; `CreateItem(0)` in another thread than the one that connected; a worker thread that connects without `pythoncom.CoInitialize()` | It raises each time. Nothing was sent or displayed, no item has an `account` or a content id; in the last two variants there is no item at all | Let that one call through (each turns its own variant red) |
| `test_pretend_outlook_refuses_what_it_is_told_to[address, once, file, missing file, mailbox, connection]` | Each `refuse…` of 8.4, for the address on displaying as well as on sending; an attachment path that does not exist | The refusal reaches the app: `(False, "Error: made-up refusal")`; `(False, "Not sent - could not attach: two.pdf (file may be open, moved, or renamed)")`; the warning `Could not set sender account: made-up mailbox refusal` in the log, with the email sent and `account` `None` (the variant `mailbox` is a **pin**: G7, Change 8); `(False, "Failed to connect to Outlook: made-up connection refusal")` for a new connection and `(False, "Error: made-up connection refusal")` for an email of a sender already connected. A refused email counts neither in `sent_to()` nor in `displayed_to()`; "once" refuses only once; `accept_everything()` ends all of them except the missing file, which is refused until it is there | Ignore `times`; for each other variant, let that one refusal do nothing |
| `test_pretend_outlook_holds_until_released[sent, displayed, refused, connection]` | Office ready, `hold_send(2)`, Start, Yes (second variant: with Preview mode on), another tab opened meanwhile; in the third variant a refusal for that client is set while the email is held. Connection: on a new window `hold_connection()` and `connect_outlook(succeeds=False)`, another tab opened meanwhile | While held: exactly one email is handed, the held one has no `handed_at`, and the status says `Sending to bharat@example.com (2/8)…` (not looked at in the second variant, whose words 1.1 changes); or `⏳ Connecting to Outlook…`, no mailbox to choose and Start off. After `release()`: all eight are sent, or all eight displayed, once each; or all but the held one, whose last event is `send refused`, with the box `Complete with Errors`; or `✓ Online` and Start on | Release at once; and, separately, forget the refusal of an email that was held (third variant) |
| `test_a_hold_nobody_releases_fails_its_test` | A run in a small copy with two inner tests, without a driver. The first shortens `constants.HOLD_SECONDS` to 0.2, holds the send of one email that a thread of its own hands over, and never releases it; the second is harmless | The held email went out by itself, as after `release()` (the inner test itself asks this). The first inner test is reported as failed, and its report begins with the fence's words, which name the hold; the second passed | Leave these holds out of the records the fence looks at (F9) |
| `test_made_up_office_is_what_the_plan_says` | Build it; read the workbooks back with openpyxl and compare them with tables that stand in the test itself, typed a second time from 9.1 to 9.3 and never taken from `dummy_office`; load each list with Browse… | Exactly the tables of Section 9, the blank row of the golden list in sheet row 6; `flow_clients`, `other_clients` and `golden_clients` are the rows as the app then holds them; the three folders hold exactly the files named there, and the three notices exist; `audit.json` holds the other campaign as 9.2 says; the codes are, sign by sign, what the app makes of whole numbers where Section 9 says so (16.7, ruling 13); every address ends in `example.com`, `example.org` or `example.net`; no code of the flow list occurs in another flow client's file name | Give two flow clients the same code; separately, mistype one amount of the golden list; separately, in the app, read whole numbers as `201.0` |
| `test_driver_reaches_office_ready[at once, slow workbook, slow folder]` | `app.connect_outlook()`, so that nothing else is left to wait for; then `app.ready_to_send()`. In the second and third variant the reading of the workbook (`ExcelHandler.load_file`), or of the folder (`core.attachment_matcher.scan_directory`), first sends the window 50 messages, one after the other, and waits each time until the window's own thread has handled it: so it can end only while the driver waits and lets the window work, however fast the PC is (one message was not enough: 16.7, ruling 11) | Rows 0 to 7 ticked; `Ready: 8 emails to send`; Start can be clicked; every email holds the notice and its own file; no box | Do not wait for the folder (red in the third variant, 15 times out of 15 on a busy PC; without such a reading it is seen only by luck); and, separately, do not wait for the workbook (all three) |
| `test_driver_refuses_a_click_a_person_could_not_make[not shown, greyed out, another tab in front]` | On the Send tab of a new window: `click_resume()` while the button is hidden; `click_start()` before Outlook is connected. Office ready, then the Compose tab in front: `click_start()`, although the button is neither hidden nor greyed out | An `AssertionError` that names the button; nothing happened in the app: no question, no announced answer left over, no run, no record, nothing created in Outlook | Leave out one of the three looks (each turns its own variant red) |
| `test_driver_parks_at_a_pause[one after the other, two windows]` | Office ready; `park_at_pause(3)`, Start, Yes. While that run waits, one after the other: `park_at_pause(5, next_run=True)`; release, to its end; Start, Yes once more; release that run too. Two windows: `park_at_pause(2, next_run=True)`; a second driver with the other list, its whole run; then release the first | While the first run waits: three emails handed, the third shown in the list; record open, sent 0 to 2; `park_at_pause(2)`, a pause it has behind it, fails at once. One after the other: the first run ends with `Successfully sent 8 emails!` without stopping at its own pause 5; the second stops there, with 13 emails handed, and then ends as well; `pauses()` holds seven pauses of 1 second for each. Two windows: the run of the other window does not park: it ends with `Successfully sent 5 emails!` while the first still waits; then the first hands its other five and ends with its own box; seven pauses and four | Park at every pause; let the park hold for every later run too; with `next_run` take the run that is going; let a park stop the run of another window |
| `test_restart_and_kill_differ[kill parked, kill with an email in hand, restart parked, restart with an email in hand]` | Office ready, File › Save Session; a run that has sent two emails and stands at `park_at_pause(2)`, or at `hold_send(3)`; then another subject is set. `kill_and_restart("no")`, or `restart("no")` | Kill: every saved file is byte for byte as at that moment (the log aside; the files are not named one by one), and the only box after `Confirm Send` is the question of the new window, `Restore Previous Session?`. Restart: the saved session holds the new subject, and the boxes that came are `Sending in Progress` and `Restore Previous Session?`. Each time the old run's thread has ended, the first window, which was shown, is hidden and the new one is shown, and the record says sent 0 and 1. Parked: exactly two emails were handed. An email in hand: three, because Outlook has taken the one in hand (8.6), and nothing after it. The two restart variants close the window during a run as 1.8.0 does it: **pin** G10, 1.1 (question 4) | Close the window normally in `kill_and_restart`; separately, let the dead run go on writing into the data folder, or drop the email in hand (both red in the variants with one); separately, let the dead run go on (all four) |
| `test_only_progress_saves_fail_when_told` | The app's own `utils.file_utils.write_json_atomic` is asked directly, for the progress file and for another file in the data folder: with `fail_progress_saves(True)`, twice for the progress file; then File › Save Session, a saved list and a preference; then with `False`; then with `True, times=1`. No run is used: from 1.3 on a failed save stops it | While it is on, each save of the progress file raises `PermissionError` and leaves every saved file as it was, with no `.tmp`; the other file, the session, the list and the preference are saved. Off again, the progress file is written. With `times=1` the next save fails and the one after it works | Let every save fail; separately, let none fail; separately, take no notice of `times` |
| `test_driver_leaves_no_thread_and_no_timer_behind` | Two windows: in the first a parked run; in the second a workbook has just been asked for. The test's own stand-in keeps that reading waiting until `app.finish()` is called, and lets it take half a second more; `app.finish()` is what the end of a test calls | When it comes back both threads have ended, and both auto-save timers are stopped; no email was handed after the park. `finish()` says that nobody waited for the reading | Do not wait for the threads |
| `test_drivers_stand_ins_end_with_the_test[first, second]` | The same body twice, without the fixture `app`: look at the five functions of the app the driver replaces, and at four of Python's own (`os.replace`, `rename`, `remove`, `unlink`: 16.8, point 126); then start a driver by hand with this test's `monkeypatch`, and do not finish it. The first turn keeps its driver for the second | At the start of both all nine are the genuine ones: the pause (a static method), the save of the progress file, the two functions that read a workbook (16.7, ruling 10), and the reading of a folder; while the driver runs none of them is. At the start of the second turn the auto-save timer of the first turn's window stands still: the end of the test has finished that driver (F9) | Put the pause in place by plain assignment instead of `monkeypatch` (red in the second turn; put back wrongly, four of the 82 existing tests failed later in the same run); separately, do not hand `.finish` to `at_end_of_test()` (red in the second turn) |
| `test_readings_wait_at_their_hold[workbook, folder before its first file, folder after three files]` | Office ready; `hold_next_load()` and Browse… to the other list; or `hold_next_scan()`, or `hold_next_scan(after_files=3)`, then Rescan and the Send tab again; then `release()` and `wait_for_reads()`; then the same kind of reading once more without a hold. In the two folder variants the client folder is listed back to front, from 208 down to 201: the test puts its own function in the place of `os.scandir`, for this one folder | While held: the window still has the eight flow clients; or the folder line says `Scanning...` and the emails hold no client file, or only those of 201 to 203, the first three by name (8.6). After the release the reading has ended (the five clients of the other list; `Found 8 files (…)`). The reading after it does not wait | Do not wait at the hold of a workbook (first variant), or of a folder (the other two); separately, wait at the first file whatever `after_files` says; separately, hand the files out as Windows lists them (both red in the third variant) |
| `test_profile_brings_the_folder_before_the_workbook` | Office ready; `load_profile(other_profile)`; the Send tab again. The test notes the order of two moments: the window has taken over the folder (`Found 5 files (…)`), and the app opens the workbook (`ExcelHandler._open_workbook`, which lies behind the driver's hold). The folder's reading waits up to half a second for the workbook, which so has every chance to come first | The folder was taken over before the workbook was opened; each of the five clients of the other list has its notice and its own file | Do not hold the workbook back in `load_profile` |
| `test_end_of_a_test_is_silent[last pause, last send, test email, connection, folder]` | A run parked at its last pause; a run held in its last send; a test email held in its send; a connection just asked for with `hold_connection()` set; a Rescan just asked for with `hold_next_scan(3)` set. In the last two the test's own stand-in lets the worker come to its hold only half a second after `finish()` was called. Nothing is released; `app.finish()` follows | It ends at once: no email is handed and no box opens after that moment, and no thread of the window is left. The email that was held in its send counts neither as sent nor as displayed and has no `handed_at` | Let a run that is held in a pause simply go on, neither cancelled nor cut off (red in the first variant: its last email is handed); separately, leave the workers joined to their window when letting them go (red in the second and third); separately, let the email in hand go out (second and third); and, separately, let go only those that already stand at their hold (`finish()` then waits 5 seconds in vain: the last two; six small edits at once, 16.7, ruling 4) |
| `test_a_run_nobody_waited_for_fails_its_test[run, test email]` | Office ready; the test makes each connection to the pretend Outlook take 0.1 seconds, so that the run is surely still going; Start, Yes (or Send Test Email First, Yes) and at once `app.finish()`, with no hold set | `finish()` raises an `AssertionError` that says that nobody waited for the end. Its work is done all the same: no thread of the window is left, and after that moment no box opens and no email is handed | Do not look whether a run is still going; separately, look only at runs (red in the second variant) |

### 10.4 Part B: `tests/test_safety_net_send_flow.py` (T6)

Only the full run and the three standard starts compare the progress file key by key; 1.2 replaces
these four. Every other row reads the record (10.1).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_full_run_from_start_to_complete` | Office ready; Start, Yes, to the end | Each of the eight handed once, in the order of the list, from `office@example.com`, with the notice first and then the own file; the progress list is `ℹ Starting: Sending emails`, eight `✓ Sent to: …`, `✓ Completed: Email sending (8 successful)`; `Done: 8/8`; status `Complete: 8 sent, 0 failed`; box `Complete` / `Successfully sent 8 emails!`; the progress file as [Data] 5.5 (f) with `sending_account` `office@example.com`; seven pauses of 1 second asked for | R25, R30, C3 | `core/outlook_sender.py:478`: leave out the last email |
| `test_standard_start_cancelled` | S-CANCEL2 | Its whole end state in [19] 1.7: handed, progress list, `Done: 2/2`, status, buttons, only the box `Confirm Send`, the file | R31, R33, C5; **pin** G116, 1.2 (met in passing: the line `✓ Completed: …`) | `ui/tab_send.py:748`: do not show Resume |
| `test_standard_start_stopped` | S-STOP3 | Its whole end state in [19] 1.7, with the box `Sending Stopped` and the full stop text | R32, R33, C6; **pin** G116, 1.2 (met in passing) | `core/outlook_sender.py:438`: 4 instead of 3 |
| `test_standard_start_with_errors` | S-ERRORS2 | Its whole end state in [19] 1.7, with the box `Complete with Errors` | R33; **pin** G75, 1.2 (met in passing: the run is saved as `completed` although two clients failed) | `ui/tab_send.py:773`: do not show Retry |
| `test_buttons_in_every_state[built, connecting, refused, ready, running, cancelling, cancelled, cancelled with a failure, stopped, complete, with errors, after preview mode, worker error]` | Each moment of [Send] 3 is reached once: 1, 1a, 1b, 2, 3, 3a, 4 (once with nobody refused, once with row 1 refused), 5, 6, 7, 8 and 8a. For "connecting" and "refused" the attempt to connect is held, and for "refused" then refused; for "worker error" `send_emails_batch` is made to raise | Every cell of that row of the table, from `.buttons()`: shown, can be clicked, caption or content (of a button that is not shown, only that). The first three moments have the same cells, so the line beside the mailbox is compared too: `Not connected`, `⏳ Connecting to Outlook…`, `⚠ Outlook not available — click Refresh to retry`, and `✓ Online` in all the others. Cancelled with a failure: Resume and `↻ Retry 1 Failed` are both shown. After preview mode: the tick is still there | [Send] 3; `running` and `cancelling` **pin** G40, 1.1 (question 2) (met in passing: the test button can be clicked) | `ui/tab_send.py:624`: leave Cancel off during a run (`running` and `cancelling`; the other variants have breaks of their own in the evidence file) |
| `test_run_continued_after_a_restart` | S-CANCEL2; restart with Restore = Yes; open the Send tab; Resume | Resume is shown with the line `⚠ Found incomplete session: 2/8 sent`; rows 2 to 7 are handed once each; the file ends `completed` with [0..7] | R33, R34, C3 | `ui/tab_send.py:464`: do not look for an unfinished run |
| `test_pre_send_summary[all, some without]` | All: office ready. Some without: first the files of 207 and 208 are deleted; only then the flow list is loaded, the letter written and the client folder read, with no file for everyone; Outlook connected; Send tab | All: `Recipients: 8`, `With attachments: 8`, `✓ All have attachments`, no red line. Some without: `Recipients: 8`, `With attachments: 6`, `⚠ 2 without attachments`, the red line `2 recipient(s) have no attachments`, and View List opens [Send] 2.5, no. 2, with `1. gopal@example.com` and `2. harsha@example.com` | feature F17 | `ui/tab_send.py:482`: count every email |
| `test_notice_for_everyone_hides_missing_client_files` | As "some without" above, but with the notice as the file for everyone | The emails of 207 and 208 hold the notice alone, yet the tab says `With attachments: 8` and `✓ All have attachments` and shows no red line | **pin** G41, not decided | `ui/tab_send.py:482`: count only emails with a client file |
| `test_chosen_mailbox_is_used` | Two mailboxes; the second is chosen; Start, Yes | The box lists `office@example.com (Office)` and `second@example.com (Second)`; every item was sent from the second; `sending_account` in the file is the second | R36 | `ui/tab_send.py:605`: do not select the mailbox |
| `test_refused_mailbox_sends_from_the_default_one` | Only row 0 ticked, Send tab; `refuse_account()`; Start, Yes | The email is handed with no mailbox set (`account` is `None`) and counts as sent: `✓ Sent to: asha@example.com`, `Complete: 1 sent, 0 failed`, box `Complete` / `Successfully sent 1 emails!`; the file still names `office@example.com`. The only trace is one line in the log that ends in `Could not set sender account: made-up mailbox refusal`, the refusal's own words | **pin** G7, Change 8 | `core/outlook_sender.py:318`: return a failure |
| `test_no_mailbox_found[from the start, after a Refresh that failed]` | From the start: the pretend Outlook has no mailbox (`outlook.accounts = []` before the connection); Send Test Email First (`answer=None`: no question will come); then Start, Yes. After a Refresh that failed: Office ready with two mailboxes, the second chosen; `refuse_connection()`, the Refresh beside "Send from", `allow_connection()`; Send Test Email First, Yes, to its end; then Start, Yes | Both times the box then shows `No accounts found` and nothing else, Start can be clicked, all eight emails are handed, and `sending_account` is empty. From the start: the test email ends at once in the box `Error` / `No Outlook account selected.`, with nothing created in Outlook; the eight are handed with no mailbox set; the log holds no `Could not set sender account` (the step is left out, not refused). After the failed Refresh the app goes on with the first mailbox, although the second had been chosen: the question says `To: office@example.com`, the test email goes to that address and from it, box `Test Sent`, and all eight emails go from it too. No line of the progress list speaks of it; the only trace is one line in the log that begins with `Error loading accounts: ` | R36; second variant **pin** G200, Change 8 | First `ui/tab_send.py:391`: leave Start off when there is no mailbox; second `core/outlook_sender.py:161`: forget the chosen mailbox together with the old list |
| `test_mailbox_is_taken_by_its_place_in_outlooks_list` | Two mailboxes, the second chosen; then a third one is put on top of the pretend Outlook's list, with no Refresh; Start, Yes | The box and `sending_account` in the file still say `second@example.com`, but all eight go from `office@example.com`, which now stands in second place; no word | **pin** G104, Change 8 | `core/outlook_sender.py:315`: look the mailbox up by its address |
| `test_resume_after_a_restart_goes_from_the_first_mailbox` | Two mailboxes, the second chosen; S-CANCEL2; restart with Yes; Send tab; Resume | The box shows `office@example.com (Office)` again; rows 0 and 1 went from the second mailbox, rows 2 to 7 go from the first. From the click on, no box and no progress line names either mailbox; `sending_account` in the file is still the second | **pin** G7, with two markers: Change 8 (which mailbox sends) and 1.2 (question 13) (that nothing says so) | `ui/tab_send.py:691`: take the mailbox named in the file; and, separately, `:695`: write a line when the two differ |
| `test_three_blank_addresses_stop_the_run` | A list of eight whose rows 2, 3 and 4 have no address; Start, Yes | The question says 8; rows 0 and 1 handed, no item for the blank ones; three lines `✗ Failed: Unknown - No recipients specified`; box `Sending Stopped`; rows 5 to 7 not tried | **pin** G6, Change 7 | `core/outlook_sender.py:505`: do not count a blank address |
| `test_nobody_ticked_starts_nothing` | S-CANCEL2; nobody ticked; Send tab; Start; Send Test Email First (`answer=None` both times) | `Recipients: 0`, `Ready: 0 emails to send`; no question; box `Error` / `No emails to send.`, then box `Error` / `No emails to test.`; nothing is created in Outlook, and the file of the stopped run stays as it was | feature F17, feature F18 | `ui/tab_send.py:584`: do not look whether the list is empty |
| `test_preview_mode_only_displays` | Preview mode ticked; Start, Yes | Question `Confirm Display` / `Are you sure you want to display 8 emails?`; eight displayed, none handed | R35 | `core/outlook_sender.py:359`: send although Preview mode is on |
| `test_delay_box_reaches_the_run` | The box as built; then 5 | 1 at the start, range 1 to 30, suffix ` seconds`; with 5 each of the seven pauses asks for 5 | R30 | `ui/tab_send.py:644`: always hand over 1 |
| `test_pause_lasts_as_long_as_the_delay_says` | `OutlookSender._interruptible_sleep(5, …)` itself, without a window, with `time.sleep` replaced by a recorder and no Cancel | No piece is longer than 0.1 seconds, and together they are 5 seconds | R30 | `core/outlook_sender.py:536`: a tenth of the time |
| `test_cancel_during_the_last_email_counts_as_complete` | Two clients; hold the second send; Cancel; release | Both handed; status `Complete: 2 sent, 0 failed`; box `Complete`; the file is `completed` | [Send] 4.6 | `core/outlook_sender.py:525`: look at Cancel once more after the loop |
| `test_cancel_while_an_email_is_going_out` | Office ready; hold the third send; Start, Yes; Cancel; release; then Resume | While it is held the status line says `Sending to chandra@example.com (3/8)…`. After the release that email still goes out and is noted: rows 0 to 2 handed once, `✓ Sent to: chandra@example.com` below `⚠ Cancelling — finishing the email currently being sent…`, status `Cancelled: 3 sent, 0 failed`, the file says [0, 1, 2] and `in_progress`, no box. Resume then hands rows 3 to 7: each of the eight once | R31, C3, C5 | `ui/tab_send.py:70`: note nothing once Cancel has been clicked |
| `test_email_in_hand_when_the_app_dies_goes_out_twice` | Office ready; File › Save Session; hold the third send; Start, Yes; kill while it is held, Restore = Yes; Send tab; Resume | Outlook has taken the email in hand, so row 2 has been handed, but the file of that moment says [0, 1]. Resume hands rows 2 to 7: row 2 gets the email a second time; box `Successfully sent 6 emails!`. In the new window no box and no line speaks of that client, but for the `✓ Sent to: chandra@example.com` of the second time | **pin** G10 (its second half; the first limit of C30), 1.2 (question 9) | `ui/tab_send.py:70` and `:78`, both at once: note the client before the email goes out; and, separately, `:678`: write a line that names the client in doubt |
| `test_letter_changed_after_start[during the run, before resume, before retry]` | During the run: park at pause 2. Before resume: S-CANCEL2. Before retry: S-ERRORS2 and accept everything. Then another subject, another letter and another file for everyone; Send tab; release, or Resume, or Retry; to the end | Compose takes the new letter each time without a word. During the run: rows 2 to 7 still get the old subject, letter and file. Before resume and before retry: the Send tab holds the new emails at once; the clients of the first part had the old ones, rows 2 to 7 (third: 1 and 4) get the new ones with their own file, and no box and no new progress line says that the email has changed | First **pin** G160, 1.1 (new question). Second and third Change 1 (h), Q24; **pin** G201 (nothing says that the email has changed), 1.3 | First `ui/tab_send.py:457`: write the new emails into the list the run is using; second and third `:678` and `:780`: take the emails of the stopped run; for their pin `:695` and `:797`: write a line when a subject is no longer the one of Start |
| `test_setup_replaced_during_a_run[new session, load profile, another workbook]` | Park at pause 2; File › New Session, Yes; or `load_profile(other_profile)`; or Browse… to the other list; when nothing is being read any more, look at the set-up; then release, to the end | The app takes each of them without a word about the run: only the action's own boxes come (`New Session?`; `Load Profile?` and `Profile Loaded`; none). The window then holds no list, letter, files or ticks; or the other campaign; or the other list, all five ticked, with the flow letter. The run goes on all the same: rows 2 to 7 get the flow letter, the notice and their own file, nobody of the other list gets anything; `Successfully sent 8 emails!`. Record: closed, planned and sent 0 to 7 | **pin** G160, 1.1 (question 1) | Do nothing while a run is going, one line for each variant: `ui/main_window.py:617`, `:772` and `ui/tab_excel.py:367` |
| `test_connection_states[refused then connected, offline, start was on]` | (1) Nothing connected yet; the attempt to connect is held, then refused; when it has ended, `allow_connection()`, the Send tab, and the Refresh beside "Send from". (2) The pretend Outlook is offline from the start; connect. (3) S-CANCEL2; restart with the connection refused, Restore = Yes; Send tab; Resume, which ends in the box `Sending Stopped` and leaves Start on; then the Refresh beside "Send from", held, then refused again | (1) `Not connected`; then `⏳ Connecting to Outlook…`; then `⚠ Outlook not available — click Refresh to retry` with the line `✗ Outlook not available: Failed to connect to Outlook: made-up connection refusal`; Start off all the time. After the Refresh `✓ Online`, the line `✓ Outlook connected`, Start on. (2) `⚠ Outlook is in offline mode`, Start on. (3) Start, which was on, goes off as soon as the app connects again and stays off after the refusal | feature F16; `start was on` **pin** G46, 1.1 (met in passing: only a run begun before the connection leaves Start on) | `ui/tab_send.py:391`: do not switch Start on; for (3) `:379`: do not switch Start off |
| `test_online_line_is_never_brought_up_to_date` | Connected and online; then the pretend Outlook goes offline; the Refresh beside "Send from"; leave and open the tab; a run of one | The line still says `✓ Online` each time, and the run ends with `Successfully sent 1 emails!` like any other. At the end the app's own `is_online()`, asked directly, answers `Outlook is in offline mode`: the pretend Outlook really was offline | **pin** G8, not decided | `ui/tab_send.py:419`: check again on Refresh |
| `test_new_outlook_is_explained` | The test puts a function that answers `True` in the place of `ui.tab_send.detect_new_outlook` (the fence's stand-in always answers no); the connection is refused | Box [Send] 2.5, no. 1, once and word for word | R38 | `ui/tab_send.py:399`: no box |
| `test_each_outlook_error_leads_to_its_advice[security prompt, restart Outlook, not installed, address was rejected, no Outlook, Outlook does not start]` | Through the app's own `OutlookSender`, without a window. First four: one email whose `Send()` is refused with a text that holds one word or number of R37 and no other, for each in turn: `-2147467260`, `operation aborted`; `-2147023174`, `rpc server`, `server unavailable`; `not registered`, `invalid class string`; `unknown recipient`, `address is not valid`. Last two: the connection is refused with `not registered`, or with `cannot start` | The answer holds the words the variant is named after, none of those of the other three, and not the raw text. Last two: `initialize()` answers no, with `is not installed` or `Cannot start Outlook`, not with `Failed to connect`. Only these words are compared: 1.2 may reword the rest | R37 | `core/outlook_sender.py:27`, `:30`, `:33`, `:35`: leave out one word or number of that line; `:135`, `:137`: do not look for it (each turns its own variant red) |
| `test_new_outlook_is_found_out[runs, switched on, switched off, no entry, list of programs fails]` | The app's own `detect_new_outlook()`. F5 keeps it out of both its names, so the test loads `core/outlook_sender.py` once more under another name and calls the function there. `subprocess.run` and the module `winreg` are stand-ins of the test that only note what they are asked: the list of programs holds `olk.exe`, or does not, or cannot be made (`OSError`); the entry is 1, is 0 (also in the first variant), or is not there | Yes, yes, no, no, yes. It asked for `tasklist /FI "IMAGENAME eq olk.exe"` with a limit of 5 seconds and, except in the first variant, for `Software\Microsoft\Office\16.0\Outlook\Preferences` of the current user, there for `UseNewOutlook`. `programs` and `new_outlook_calls` are empty: no program was started | R38 | `core/outlook_sender.py:55`: look for `outlook.exe` (`runs`); `:68`: always no (`switched on`, `list of programs fails`), or always yes (`switched off`); `:70`: yes (`no entry`); `:58`: answer no (`list of programs fails`) |
| `test_error_outside_an_email_frees_the_buttons` | `send_emails_batch` is made to raise | Box `Send Error` with the text; status `Error occurred`; Start on, Cancel off; the file stays `in_progress`; `send_completed` did not come | [Send] 4.5 | `ui/tab_send.py:807`: leave Start off |
| `test_test_email_during_a_run` | Park a run at pause 2; Send Test Email First, Yes; wait for its end; release | The button can be clicked. While the run is parked the test email goes out to `office@example.com` and the box `Test Sent` comes; the status line then says `Ready: 8 emails to send` although the run is going. After the release the run ends as usual: each of the eight once, box `Complete`, `Complete: 8 sent, 0 failed`, the file `completed` with [0..7] | **pin** G40, 1.1 (question 2) | `ui/tab_send.py:623`: switch the button off as well |
| `test_test_email_that_does_not_go_out[no, refused]` | Office ready; Send Test Email First, answered No; or answered Yes with the own mailbox's address refused | No: nothing is created in Outlook, no new line, the button can be clicked. Refused: the line `✗ Test email failed: Error: made-up refusal`, box `Test Failed` / `Could not send test email:` with `Error: made-up refusal` below it, status `Ready: 8 emails to send`, the button can be clicked again, no progress file | C14, feature F18 | First `ui/tab_send.py:550`: go on whatever the answer; second `:578`: leave out what follows a refusal |
| `test_refresh_during_a_run_moves_the_rest_to_the_first_mailbox` | Two mailboxes, the second chosen; park at pause 2; Refresh beside "Send from"; release | Rows 0 and 1 went from the second mailbox, the rest from the first | **pin** G103, 1.1 (question 2) | `ui/tab_send.py:412`: do nothing during a run |
| `test_refresh_between_runs_goes_back_to_the_first_mailbox` | Two mailboxes, the second chosen with `.choose_mailbox()`, no run going; the Refresh beside "Send from"; Start, Yes | The box shows the first mailbox again, with no box and no new line; all eight go from the first | **pin** G103 (its second half), Change 8 | `ui/tab_send.py:419`: choose the same mailbox again after the refill |
| `test_closing_during_a_run[no, yes]` | Park a run at pause 2; delete the session file if there is one (from 1.1 on a run saves one when it starts); the test announces the answer and closes the window with its own `close()` (not `.close_normally()`, which ends the run); then release | The question `Sending in Progress` with the text of [Send] 2.5. No: `close()` answers False, no session is written, the auto-save timer goes on. Yes: `close()` answers True, the session is saved, the timer stands still. In both cases the run is still going right after the click, neither cancelled nor waited for; after the release each of the eight has been handed once and the box `Complete` comes. (In the real app the program ends at Yes with the run still going; what becomes of that run no check can show) | `yes` **pin** G10, 1.1 (question 4); `no` is sound and stays | `ui/main_window.py:664`: do not ask; and, separately, `:677`: cancel the run after Yes (only `yes` turns red) |
| `test_log_lines_of_a_run` | S-ERRORS2 with rows 1 and 4 | The log holds, once each, a line that ends in: `Send session started: …`, `Checkpoint: sent #1 to asha@example.com`, `Checkpoint: failed #2 (bharat@example.com): Error: made-up refusal`, `Batch complete: 6 sent, 2 failed, cancelled=False`, `Session complete: 6/8 sent, 2 failed`; no line holds the subject | feature F24; **pin** G112, Change 9 (only its half about the subject) | `data/checkpoint.py:137`: leave out the reason |

### 10.5 Part B: `tests/test_safety_net_record_of_a_run.py` (the first repair's own faults)

The 19 faults of the Build Plan, Section 2.2, and the two that the check of 26-12-2026 found in the same code (G145,
G146), with the half of G143 that concerns the progress file. Every row is a **pin**, except those whose fourth
column says "No pin": sound behaviour of today that the first repair must not lose. Where that column gives several
values, they belong to the variants in their order. The routes and the exact texts are in [19], Section 2, as
corrected by its re-check ("Wrong" W1 to W7, "Missing" M1 to M10); those of G145 and G146 in [Check], Section 6.
[19] reckons with another list of eight clients, ours has five (9.2): for G1, G47 and G48 the numbers in the row
count.

Two rules keep every later sub-phase to its own checks (tried with rough versions of 1.1 and 1.2):

1. **What the app has saved about the run** is compared in every row that names a **Record**, through
   `app.run_record()`.
2. **"No question"** after Resume or Retry is asserted only in the rows of G2 and of G146, which 1.1 closes. From
   1.1 on Resume and Retry ask first; then only the driver's `click_resume()` and `click_retry()` change, and the
   checks 1.1 replaces. A check whose click ends in another box, such as `Resume Failed`, says `answer=None` (8.6).

Four checks more stand in the same file: they stand in 16.10, with the places where the checks say more than their row.

| Check | Route | What decides it | Closes in | The break |
|---|---|---|---|---|
| `test_today_g1_resume_sends_to_same_row_numbers_of_another_list` | S-CANCEL2; `ready_to_send("other")`; Resume | Rows 2 to 4 of the other list are handed, with its letter, its notice and their own file; rows 2 to 7 of the flow list get nothing; box `Complete` / `Successfully sent 3 emails!`. Record: closed, planned 0 to 7, sent 0 to 4, failed none | 1.2 | `ui/tab_send.py:609` and `:677`: note each planned client's address at Start, and refuse when the address at a waiting row is another one (the file holds no address, so one place is not enough) |
| `test_today_g1_rows_moved_in_the_same_list[resume, retry]` | S-CANCEL2; or S-ERRORS2 and accept everything. The same workbook is saved again with one new client in its first row (`write_list` under the same name); Refresh; Send tab; Resume, or Retry | Resume: the clients who were rows 1 to 6 are handed, so Bharat (row 1) a second time and Harsha (row 7) never; `Successfully sent 6 emails!`. Record: closed, planned and sent 0 to 7. Retry: Asha and Deepak (rows 0 and 3) get a second email, the two who had failed get nothing; `Successfully sent 2 emails!`. Record: closed, planned and sent 1 and 4 | 1.2 | `ui/tab_send.py:609`, `:677` and `:780`: note each planned client's address at Start, and refuse when the address at such a row is another one (a repair that only compares the name of the workbook leaves this check green) |
| `test_today_g1_clients_with_one_address_change_places[resume, retry]` | The flow list with row 4 at the address of row 1. S-CANCEL2; or the file of row 4 refused (`refuse_attachment("205_GSTR3B.pdf")`), Start, Yes, to the end, then accept everything. Then the same workbook is saved again with these two rows exchanged (`write_list` under the same name); Refresh; Send tab; Resume, or Retry | Counted by client code and own file, not by address: Bharat (202, now row 4), who had the email already, is handed the own letter and file a second time; Eshan (205, now row 1) never gets anything; `Successfully sent 6 emails!` (`1 emails!`). By the address nothing shows: it is sent to twice, as it should be. Record: closed, planned and sent 0 to 7 (second: planned and sent 4) | 1.2 | `ui/tab_send.py:609`, `:677` and `:780`: note the address and the client code of each planned client at Start, and refuse when another client stands at such a row. With the address alone noted this check stays green, and that is its use: Q23 asks for both |
| `test_today_g1_progress_file_of_version_1_8_0_is_continued_by_row_number` | Before Office ready the check writes a progress file itself, with the keys of [Data] 5.5 (c), typed in full and never taken from a run: `in_progress`, `planned_indices` [0, 2, 4], `completed_indices` [0], `failed_indices` [2]. Then Office ready; Resume | The tab says `⚠ Found incomplete session: 1/3 sent`; only row 4 is handed (Eshan, with the own file), `Successfully sent 1 emails!`: the app goes by the row numbers of a file that names no client. Record: closed, planned 0, 2 and 4, sent 0 and 4, failed 2 | 1.2 (question 1) | `ui/tab_send.py:671`: refuse a file that does not name its clients |
| `test_today_g2_resume_sends_without_asking` | S-CANCEL2; Resume | No question; rows 2 to 7 handed once each; `Successfully sent 6 emails!`. Record: closed, planned and sent 0 to 7 | 1.1 | Ask before `ui/tab_send.py:696` |
| `test_today_g2_retry_sends_without_asking` | S-ERRORS2; accept everything; Retry | No question; rows 1 and 4 handed once each; `Successfully sent 2 emails!`. Record: a new one, closed, planned and sent 1 and 4 | 1.1 | Ask before `ui/tab_send.py:792` (at `:800` a No would come too late: the old record has been replaced by then) |
| `test_today_g3_preview_run_counts_as_sent_and_resume_skips_them` | Preview mode on; `run_cancelled_after(2)`; Preview mode off; Resume | Rows 0 and 1 were displayed and are never handed; rows 2 to 7 are handed; `Successfully sent 6 emails!`. Record: after the cancel open, sent 0 and 1; at the end closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:70`: record nothing in Preview mode |
| `test_today_g3_preview_mode_ticked_while_continuing_a_real_run[resume, retry]` | S-CANCEL2; or S-ERRORS2 and accept everything. Preview mode on; Resume, or Retry; then the Send tab again | Rows 2 to 7 (second: 1 and 4) are only displayed, none is handed; yet `Successfully sent 6 emails!` (`2`), the record is closed with them as sent, and neither button is left: these clients never get their email | 1.1 | `ui/tab_send.py:70`: record nothing in Preview mode |
| `test_today_g5_start_after_cancel_sends_everyone_again` | S-CANCEL2; Start, Yes | Only the question `Confirm Send` / `Are you sure you want to send 8 emails?`, which says nothing of the unfinished run; rows 0 and 1 have now been handed twice, the others once; `Successfully sent 8 emails!`. Record: a new one, closed, planned and sent 0 to 7 | 1.2 | `ui/tab_send.py:584`: stop, with a box, when a run is unfinished |
| `test_today_g43_resume_during_a_run_sends_waiting_clients_twice` | Start, park at pause 2; keep `app.worker` as the first run; leave the Send tab and come back; Resume, wait for its end; release the first run, wait for its end | During the first run the tab says `Ready: 8 emails to send` and `⚠ Found incomplete session: 2/8 sent`, and Resume can be clicked. 14 emails are handed: rows 0 and 1 once, 2 to 7 twice; two boxes `Complete`: `Successfully sent 6 emails!`, then `… 8 emails!`. Record: closed, planned and sent 0 to 7 (what the first run sent later is not noted) | 1.1 | `ui/tab_send.py:667`: do nothing during a run |
| `test_today_g43_cancel_reaches_only_the_newer_of_two_runs` | As in the row above up to the second click: the first run stands at its pause 2 and the Send tab has been opened again. Then `park_at_pause(1, next_run=True)` and Resume; when the second run stands there, Cancel; release it and wait for its end; then release the first run and wait for its end | The second run has handed row 2 and ends with `Cancelled: 1 sent, 0 failed` and no box; yet the first run, which nobody can cancel any more, goes on to its end and hands rows 2 to 7, row 2 for the second time; box `Complete` / `Successfully sent 8 emails!` | 1.1 | `ui/tab_send.py:661`: cancel every run that is still going, not only the newest (a list of the workers, kept from `:651` on); and, separately, leave the `cancel()` out there. (`:667`, do nothing during a run, turns it red too, but before Cancel is reached) |
| `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent[same sitting, after a restart, after Cancel]` | S-STOP3; accept everything; (second: restart, Restore = Yes; Send tab); Resume. Third: row 1 refused, `run_cancelled_after(3)`, accept everything, Resume | Rows 5 to 7 handed, 2 to 4 never; `Successfully sent 3 emails!` (third: rows 3 to 7 handed, row 1 never, `5 emails!`); Retry and Resume are both hidden. Record: closed, planned 0 to 7, sent 0, 1, 5, 6, 7, failed 2 to 4 (third: sent 0 and 2 to 7, failed 1) | 1.2 | `ui/tab_send.py:768`: offer Retry for every failed client of the record, not only for those of this run (BH2). `data/checkpoint.py:290` turns it red too, but is not the repair that was decided |
| `test_today_g45_retry_drops_clients_not_yet_tried[stopped, cancelled]` | S-STOP3; accept everything; Retry. Second: row 1 refused, `run_cancelled_after(3)`, accept everything, Retry. Then the Send tab again; restart, Restore = Yes; Send tab | Rows 2 to 4 handed, 5 to 7 never; `Successfully sent 3 emails!` (second: row 1 handed, 3 to 7 never, `1 emails!`). Record: a new one, closed, planned and sent 2 to 4 (second: 1): the waiting clients stand nowhere any more. Neither button is left, also after the restart | 1.2 | `ui/tab_send.py:791` and `:730`: Retry goes on with the record of the run, and a run is closed only when nobody waits |
| `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[emails refused, Outlook not connected]` | First: S-STOP3; Retry while the refusals stay; accept everything; Resume. Second: S-CANCEL2; `refuse_connection()`; restart, Restore = Yes; Send tab; Resume, which marks rows 2 to 4 as failed, and Retry, both while Outlook is not connected; then `accept_everything()`, `connect_outlook()`, Resume | The Retry ends in the box `Sending Stopped`, in the second case with nothing created in Outlook; both buttons shown, `↻ Retry 3 Failed`; the last Resume ends in `Resume Failed` with the "not in the current email list" text and hands nothing: rows 5 to 7 are lost. Record: open, planned and failed 2 to 4, sent none | 1.2; the second also G46, 1.1 | `ui/tab_send.py:791` and `:730`: Retry goes on with the record of the run, and a run is closed only when nobody waits; for the second also `:777`: do nothing while Outlook is not connected |
| `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | S-CANCEL2; `refuse_connection()`; restart, Restore = Yes; Send tab; Resume three times | At first Start cannot be clicked, Resume can. The first click marks rows 2 to 4 as failed (`✗ Failed: … - Outlook not initialized`), the second rows 5 to 7, each with the box `Sending Stopped` and with nothing created in Outlook. After each, Start can be clicked although the line still says `⚠ Outlook not available — click Refresh to retry`, and Retry reads `↻ Retry 3 Failed`, then `6`. The third click ends in `Resume Failed` ("not in the current email list"). Record: open, planned 0 to 7, sent 0 and 1, failed 2 to 7 | 1.1 | `ui/tab_send.py:667`: do nothing while Outlook is not connected |
| `test_today_g46_clients_marked_early_are_never_sent` | As above, with one early click; then `allow_connection()` and `connect_outlook()`; Resume | Rows 5 to 7 handed, 2 to 4 never; `Successfully sent 3 emails!`; neither button is left. Record: closed, planned 0 to 7, sent 0, 1, 5, 6, 7, failed 2 to 4 | 1.1 | `ui/tab_send.py:667`: do nothing while Outlook is not connected |
| `test_today_g46_start_becomes_clickable_during_a_run` | S-CANCEL2; `hold_connection()`; restart, Restore = Yes; Send tab; Resume, park at pause 1; let the connection come; Start, Yes, to its end; release the first run | Start cannot be clicked until the connection comes; then it can, while the run is still going. Start asks for 8, and a second run hands all eight on top of the first; then the first goes on with rows 3 to 7. In all, rows 0, 1 and 3 to 7 have been handed twice, row 2 once. Boxes `Complete`, then `Complete with Errors` (row 2 of the first run: `Outlook not initialized`). Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:391`: not during a run |
| `test_today_g47_leftover_retry_button_sends_new_lists_rows[new session, another file, profile, another sheet]` | S-ERRORS2; then one of: File › New Session, Browse to the other list, its letter typed and its files chosen; only Browse to the other list; `load_profile(other_profile)`; another sheet of the same workbook, which holds the other list's clients (for this variant the flow list gets a second sheet with all five rows of 9.2, by `edit_workbook`, before it is loaded; `two_sheets.xlsx` of 9.4 has too few clients). Send tab; Retry | `↻ Retry 2 Failed` and the old progress lines are still there; rows 1 and 4 of the other list (Jaya, Mohan) are handed; `Successfully sent 2 emails!`. First and third: with the other list's letter, its notice and their own file. Second and fourth: with the flow letter (`GST return for Jaya Prints`), `Office_Notice.pdf` and no file of their own. Record: a new one, closed, planned and sent 1 and 4 | 1.1; 1.1; 1.1; 1.1 (question 8) | `ui/main_window.py:333`: hide Retry and empty the progress list when another list arrives |
| `test_today_g47_leftover_retry_button_without_such_rows` | S-ERRORS2; Browse to the other list; only row 0 ticked; Send tab; Retry | Box `Nothing to Retry` / `No failed recipients found.`; nothing is handed; the button is hidden. Record: unchanged: closed, planned 0 to 7, sent 0, 2, 3, 5, 6, 7, failed 1 and 4 | 1.1 | `ui/tab_send.py:784`: leave the button |
| `test_today_g48_start_after_load_profile_sends_previous_campaign` | Office ready; Load Profile (`other_profile`) with the Send tab in front; Start, Yes | The Send tab is still in front and says `Recipients: 8` while five clients are ticked; the question says 8; the eight flow clients get the flow letter and files; nobody of the other list gets anything. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:584`: put the emails together afresh at the click (`ui/main_window.py:348`, rebuild the tab when a list arrives, turns it red too) |
| `test_today_g48_send_tab_opened_while_a_list_is_loading[Start during the load, Start after it, Resume during the load, Retry during the load, test email during the load]` | Office ready (for Resume then S-CANCEL2; for Retry then S-ERRORS2 and accept everything); hold the next load; `browse_list(other_list, wait=False)`; leave the Send tab and come back. During the load: the click named, with Yes where a question comes, to the end, then release the load. After it: release the load, wait for the reads, then Start, Yes | The tab keeps the emails of the flow list, also when the other list (five clients, all ticked) is there. Start asks for 8, and the eight flow clients get the flow letter and files; Resume hands rows 2 to 7, Retry rows 1 and 4, each with the flow letter and the own file; the test email is Asha's, `[TEST] GST return for Asha Traders`, to the own mailbox. Nobody of the other list gets anything. Record of the two Starts: closed, planned and sent 0 to 7 | 1.1 | During the load, one line for each button: `ui/tab_send.py:584`, `:667`, `:777` and `:521`: do nothing while a workbook is loading. After it: `:584`: put the emails together afresh at the click |
| `test_today_g48_corrected_letter_of_a_profile_is_not_used[resume, retry, test email]` | S-CANCEL2; or S-ERRORS2 and accept everything; or Office ready. With the Send tab in front Load Profile: the same list and files, subject `Corrected return for {Client Name}`. Then Resume, Retry, or Send Test Email First (Yes) | The Compose tab holds the corrected subject, but rows 2 to 7 (second: 1 and 4) get `GST return for …`; the test email, to the own mailbox, has the subject `[TEST] GST return for Asha Traders` | 1.1 | `ui/tab_send.py:667`, `:777` and `:521`: put the emails together afresh at each of these clicks (a repair of Start alone leaves this check green) |
| `test_today_g70_session_not_saved_when_a_run_starts_or_ends` | Office ready with no saved session; a run, parked at pause 2, then to the end | No session file straight after the click, none at the park (also after the auto-save was fired there), none after `Complete`; File › Save Session afterwards writes one with rows 0 to 7 | 1.1 | `ui/main_window.py:322`: save when a run starts; and, separately, only when it ends |
| `test_today_g70_after_a_crash_an_older_campaign_continues` | Office ready; subject `OLD return for {Client Name}`, rows 0 to 5 ticked, File › Save Session; then subject `NEW return for {Client Name}`, all eight ticked, Send tab; Start, park at pause 2; kill; Restore = Yes; Send tab; Resume | Rows 0 and 1 got the subject NEW; rows 2 to 5 are handed with the subject OLD, `Successfully sent 4 emails!`; 6 and 7 get nothing. Record: closed, planned 0 to 7, sent 0 to 5 | 1.1 | `ui/main_window.py:322`: save when a run starts |
| `test_today_g71_failed_save_then_cancel_sends_two_clients_twice` | Route A: Start, parked at pause 2 and again at pause 4; saves fail from pause 2; Cancel at pause 4; saves work again; Resume | Four emails were handed; no box beside `Confirm Send`, and no progress line speaks of the save; the only trace is `Error saving checkpoint: …` in the app's log (two lines). Record: open, sent 0 and 1. Resume hands rows 2 to 7, so 2 and 3 a second time. Record: closed, planned and sent 0 to 7 | 1.3 | `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so (`:167` alone leaves this check green: `:157` catches the error again) |
| `test_today_g71_failed_saves_to_the_end_offer_the_run_again` | Route B: saves fail from pause 2 to the end; saves work again; Send tab again; Resume | `Successfully sent 8 emails!` and no word about the save (only `Error saving checkpoint: …` in the log, seven lines). Record: open, sent 0 and 1; so Resume is offered, and hands rows 2 to 7 a second time. Record: closed, planned and sent 0 to 7 | 1.3 | `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so |
| `test_today_g71_one_failed_save_passes_without_a_word[third client, end of the run]` | Exactly one save fails, every other works. Third client: pauses 2, 3 and 4 are armed; at pause 2 `fail_progress_saves(True, times=1)`; release one after the other, to the end. End of the run: park at pause 7, release, and wait for the run's own thread (Qt's own `wait` on `app.worker`) without letting the window work, so that all eight are noted and the run is not yet closed; then `fail_progress_saves(True, times=1)` and `wait_run_end()`; Send tab again; Resume | Each of the eight is handed once; `Successfully sent 8 emails!`; no box and no progress line speaks of the save, only one line `Error saving checkpoint: …` in the log. Third client: at pause 3 three emails have gone and the record says sent 0 and 1; at pause 4 the next good save has brought 0 to 3. Record: closed, planned and sent 0 to 7. End of the run: record open, planned and sent 0 to 7; the tab opened again says `⚠ Found incomplete session: 8/8 sent` and offers Resume, which ends in `Resume Failed` ("not in the current email list") and hands nothing | 1.3 (1.2 may cure the second first, when its record is closed with the last client's own save) | Third client: `data/checkpoint.py:158` and `:167`: let the error out, so that the run stops and says so. End of the run: `:167` the same, and `ui/tab_send.py:733`: catch it there and write a line |
| `test_today_g71_first_save_fails[no earlier run, an earlier finished run, an earlier unfinished run]` | Routes C1, C2, C3. The earlier run: none; a full run of the eight; a run of rows 0 to 3 cancelled after 1 (then everyone ticked, Send tab again). Then `fail_progress_saves(True, times=1)`, `run_cancelled_after(2)`, Resume | Rows 0 and 1 are handed; one line `Error saving checkpoint: …` in the log. C1: nothing is saved at all; `Resume Failed` / `No checkpoint found`. C2: the new rows stand in the old, finished file: `completed_indices` [0, 1], but `session_id`, `started_at`, `completed_at` and `final_completed` 8 are those read before the new run (the `session_id` alone proves nothing: it counts in seconds, and two quick starts can share one); `Resume Failed` / `No incomplete session to resume`. C3: record open, planned 0 to 3, sent 0 and 1; Resume hands rows 2 and 3 only, `Successfully sent 2 emails!`, and closes it; 4 to 7 never | 1.3 (1.2 may cure them first: its record is written whole at each save) | `data/checkpoint.py:167`: let the error out, and `ui/tab_send.py:609`: catch it there, say so in a box and do not start (without the second half the error only reaches the fence, F8: red, but nothing has been handled) |
| `test_today_g143_unreadable_progress_file_is_passed_over` | S-CANCEL2; the progress file is cut short after its first 40 characters, as a power cut can leave it; restart, Restore = Yes; Send tab; Start, Yes, to the end | Neither Resume nor Retry is on offer, the tab says `Ready: 8 emails to send`, and no box and no progress line speaks of the lost run; the only trace is `Error loading checkpoint: …` in the log. Start asks only `Confirm Send` and hands all eight, rows 0 and 1 for the second time. Record: a new one, closed, planned and sent 0 to 7 | 1.2 (question 11) | `ui/tab_send.py:464`: say so in a box when the file is there but cannot be read |
| `test_today_g73_preview_run_is_reported_as_sent` | Preview mode on; Start, Yes, to the end | Question `Confirm Display`; eight are displayed, none handed; yet the list says `ℹ Starting: Displaying emails`, eight times `✓ Sent to: …`, `✓ Completed: Email sending (8 successful)`, with `Done: 8/8`; status `Complete: 8 sent, 0 failed`; box `Successfully sent 8 emails!`; and the app's log holds `Checkpoint: sent #1 to asha@example.com` and so on for each of the eight, `Batch complete: 8 sent, 0 failed, cancelled=False` and `Session complete: 8/8 sent, 0 failed`. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:709`: other word in Preview mode; and, separately, `core/outlook_sender.py:526`: other word in the log |
| `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run[no longer ticked, gone from the list]` | S-CANCEL2; rows 6 and 7 unticked, or the workbook saved again without its last two clients and Refresh; Send tab again; Resume; then rows 6 and 7 ticked again, or put back into the workbook and Refresh; Send tab again | Rows 2 to 5 handed; `Successfully sent 4 emails!`; nothing says that 6 and 7 are left. Record: closed, planned 0 to 7, sent 0 to 5, failed none. With 6 and 7 back, neither button is shown and no line `Found incomplete session` comes | 1.2 | `ui/tab_send.py:730`: close only when everyone planned is done |
| `test_today_g74_resume_with_nobody_waiting_ticked_refuses` | S-CANCEL2; only rows 0 and 1 ticked; Send tab again; Resume | Box `Resume Failed` with the "not in the current email list" text; nothing is handed. Record: open, planned 0 to 7, sent 0 and 1 | 1.2 | `ui/tab_send.py:680`: do not refuse |
| `test_today_g75_failed_clients_forgotten_after_a_restart` | S-ERRORS2; restart, Restore = Yes; Send tab | `Ready: 8 emails to send`; no Retry, no Resume: nothing on the screen says that two clients failed. The record still knows it: closed, sent 0, 2, 3, 5, 6, 7, failed 1 and 4 | 1.2 | `ui/tab_send.py:464`: offer Retry from the file |
| `test_today_g75_failed_clients_forgotten_when_another_run_starts` | S-ERRORS2; untick rows 1 and 4; Send tab again; Start, Yes, park at pause 1; release, to the end; tick everyone; Send tab again | Before the click Retry is shown; at the click it is hidden, and at the park the record is a new one: open, planned 0, 2, 3, 5, 6, 7, sent 0, failed none. At the end box `Complete`, and neither button comes back: the two failed clients stand nowhere | 1.2 | `data/checkpoint.py:85`: keep the failed rows |
| `test_today_g75_retry_of_some_failed_clients_forgets_the_others` | S-ERRORS2; accept everything; only row 1 ticked, Send tab again; Retry; then everyone ticked, Send tab again; restart, Restore = Yes; Send tab | The button still says `↻ Retry 2 Failed`, but only row 1 is handed: `Successfully sent 1 emails!`. Record: a new one, closed, planned and sent 1, failed none. Row 4 never gets the email, and neither button is left, before and after the restart | 1.2 | `data/checkpoint.py:85`: keep the failed rows that are not planned now |
| `test_today_g76_resume_with_only_failed_left_gives_untrue_reason[refused, blank addresses, exactly three]` | Rows 5 to 7 refused; or the flow list written again without an address in rows 5 to 7; or only rows 0 to 2 ticked (Send tab again) and all three refused. Start, Yes; then Resume; then the Send tab again | Box `Sending Stopped`; status `Stopped: 5 sent, 3 failed` (third: `Stopped: 0 sent, 3 failed`; second: three lines `✗ Failed: Unknown - No recipients specified`). Resume ends in `Resume Failed` ("not in the current email list"), nothing is handed, and both buttons stay, Retry with `↻ Retry 3 Failed`. The tab opened again adds `⚠ Found incomplete session: 5/8 sent` (third: `0/3 sent`). Record: open, sent 0 to 4, failed 5 to 7 (third: planned and failed 0 to 2, sent none) | 1.2; the second also G6, Change 7 | `core/outlook_sender.py:511`: no stop at the last email |
| `test_today_g78_reopening_send_tab_during_a_run_replaces_its_list[failed client unticked, ticks unchanged, nobody ticked]` | Row 0 refused; Start, park at pause 1; then rows 1 to 7 ticked, or nothing changed, or nobody ticked; Send tab again; release | During the run: `Ready: 7 emails to send` (8; 0), `Recipients: 7` (8; 0), Resume on offer, `⚠ Found incomplete session: 0/8 sent`. The run goes on with its own eight: rows 1 to 7 are handed. Box `Complete with Errors` / `Sent: 7`, `Failed: 1`, `Use 'Retry 1 Failed' …`; but that button is missing (first and third) or shown (second). Record: closed, planned 0 to 7, sent 1 to 7, failed 0 | 1.1 | `ui/main_window.py:444`: do not rebuild during a run |
| `test_today_g116_stopped_run_is_logged_as_completed[cancelled, stopped]` | S-CANCEL2; S-STOP3 | The last two lines are `✓ Completed: Email sending (2 successful)` and `⚠ Operation cancelled by user`, with `Done: 2/2`; or `⚠ Completed: Email sending (2 successful, 3 failed)` and `✗ ` + the stop text, with `Done: 2/5` | 1.2 | `ui/tab_send.py:743`: write `Completed` only when the run reached its end (`ui/components/progress_log.py:268` changes only the line of a run without failures and leaves "stopped" green) |
| `test_today_g116_resume_and_retry_lines_are_wiped[resume, retry]` | S-CANCEL2; or S-ERRORS2 and accept everything. `outlook.hold_send(1)`, then Resume, or Retry; look while that first email is held; then release, to the end | While it is held, `progress_history()` holds `ℹ Resuming with 6 remaining` (`ℹ Retrying 2 failed recipient(s)…`) once, but `progress_lines()` holds only `ℹ Starting: Sending emails`: the earlier lines are gone as well, with the names of the clients that failed | 1.2 | `ui/tab_send.py:631`: do not clear |
| `test_today_g129_end_message_and_retry_button_disagree` | S-STOP3; accept everything, then refuse row 6 again; Resume | Rows 5 and 7 are handed; box `Complete with Errors` / `Sent: 2`, `Failed: 1`, `Use 'Retry 1 Failed' …`, but the button says `↻ Retry 4 Failed`. Record: closed, planned 0 to 7, sent 0, 1, 5, 7, failed 2, 3, 4, 6 | 1.2 | `ui/tab_send.py:763`: let the box name the number on the button (`:770`, count this run's failures only, turns it red too, but would forget the earlier ones) |
| `test_today_g145_any_other_start_forgets_the_waiting_clients[another list, a few clients, preview mode]` | S-CANCEL2; then a full run of the other list, or of row 7 alone, or of row 7 alone with Preview mode on; then (Preview mode off) the flow list with everyone ticked, Send tab; restart, Restore = Yes; Send tab; Start, Yes, to the end | After the run in between the record is another one: closed, planned and sent 0 to 4 (second and third: row 7, in the third only displayed). Resume and Retry are gone, before and after the restart. Start asks `Are you sure you want to send 8 emails?` and hands all eight: rows 0 and 1 for the second time, in the second case row 7 too | 1.2; 1.2 (new question); 1.1 | `data/checkpoint.py:81`: do not replace an unfinished record; for the third, also `ui/tab_send.py:609`: a Preview run opens no record |
| `test_today_g145_preview_look_after_a_stop_makes_resume_send_twice` | `run_cancelled_after(4)`; Preview mode on, `run_cancelled_after(1)` (a look at the first email, with everyone ticked); Preview mode off; Resume | The look has replaced the record; Resume hands rows 1 to 7, so 1 to 3 for the second time; `Successfully sent 7 emails!`. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:609`: a Preview run opens no record |
| `test_today_g146_preview_run_continued_after_a_restart_really_sends` | Preview mode on; `run_cancelled_after(2)`; restart, Restore = Yes; Send tab; Resume | The box "Preview mode" is unticked; no question; rows 2 to 7 are really handed, `Successfully sent 6 emails!`; rows 0 and 1 were only displayed and get nothing. Record: closed, planned and sent 0 to 7 | 1.1 | `ui/tab_send.py:609`: a Preview run opens no record, so that nothing is on offer after the restart. (Not `:70`, record nothing: the run then stays open and Resume really sends to all eight; red, but the fault is worse) |
| `test_preview_run_continued_in_the_same_sitting_only_displays` | The same without the restart | Rows 2 to 7 are displayed, none handed. Record: closed, planned and sent 0 to 7. The counterpart of the row above, and a **pin** like it (gap G146): 1.1 leaves nothing of a Preview run to resume, so it replaces this check too | 1.1 | `ui/tab_send.py:618`: always send |
| `test_two_clients_with_one_address_each_get_their_own_email[resume, retry]` | The flow list with row 4 at the address of row 1. S-CANCEL2 and Resume; or the file of row 4 refused (`refuse_attachment("205_GSTR3B.pdf")`), Start, Yes, accept everything, Retry | Each of the eight gets the own letter with the own file exactly once; the shared address gets two different emails | No pin; C3, Q23: every later version must keep it | `ui/tab_send.py:678` and `:780`: find the clients by their address alone |
| `test_clients_ticked_after_the_stop_are_no_part_of_the_run` | Rows 0 to 5 ticked, Send tab again; S-CANCEL2; everyone ticked, Send tab again; Resume | Rows 2 to 5 are handed, 6 and 7 are not. Record: closed, planned and sent 0 to 5 | No pin; R34: 1.2 keeps it and only names the two (its question 4) | `ui/tab_send.py:678`: take every ticked client not yet sent |
| `test_failed_clients_can_be_retried_after_a_look_at_another_list` | S-ERRORS2; accept everything; `ready_to_send("other")`; `ready_to_send()`; Retry | `↻ Retry 2 Failed` is still there; rows 1 and 4 get their own email | No pin; [Check] 2.3, point 12: 1.1 as planned turns it red, to be asked at its step .1 | `ui/main_window.py:333`: hide Retry when another list arrives |
| `test_corrected_address_is_used_by_retry` | `run_with_failures((1,))`; accept everything; in the workbook Bharat's address becomes `bharat.new@example.com`, in the same row, with the same code, saved under the same name; Refresh; Send tab; Retry | `↻ Retry 1 Failed` is still there; `bharat.new@example.com` is handed Bharat's own letter and file once, the old address never gets anything; `Successfully sent 1 emails!` | No pin; question 8 of 1.2 decides whether it stays (as recommended it does, and the app then names the change) | `ui/tab_send.py:780`: look for the failed clients by the address that failed |

**One existing test is corrected in part B**, "Cancel during the pause" (note T2; P17): see 10.13.

### 10.6 Part C: `tests/test_safety_net_golden_emails.py` (T2)

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_golden_emails[or, and]` | One campaign of 9.3 (`ready_to_send("golden or")`, `ready_to_send("golden and")`), through the real window; Start, Yes, to the end | Before Start the Send tab holds one email for each entry of `tests/golden/emails_v1_8_0.json`, in its order and with its `row` (a handed email no longer says which row it was for), and the log holds a line that ends in `Variable 'NoSuchColumn' not found in data` (the second half of R18). What was then handed is, client by client and field by field, what the file says. The emails are taken in their order, never looked up by address, because two clients share one; no other email was created, and each was sent exactly once and never displayed (`send_count`, `display_count`). Of an email's files the first ones, as many as the entry names under `everyone`, are compared in their order, and only the rest sorted; a name that stands there twice counts twice. The client without an address has no item and stands in the list as the only line with `✗`: `✗ Failed: Unknown - No recipients specified`; box `Complete with Errors` with `Sent: 9` and `Failed: 1`. In every `html_body` the letter's own style line `p, li { white-space: pre-wrap; }` is unchanged: its curly brackets are no variable. A failure names every difference: client, field, stored, handed | R2, R5, R6, R12, R16 to R20, R22 to R25; **pin**, one marker for each gap: on `and` only G4 (Change 3) and G12 (not decided); on both G6 (Change 7), G9 (not decided), G11 (accepted), G31 and G52 (Change 5; of G52 only a space inside the brackets), G32 (Change 6), G33 (not decided) | `core/template_engine.py:85`: write whole numbers with commas. For the files: `core/attachment_matcher.py:133`: match only at the start of the name. For "exactly once": `core/outlook_sender.py:363`: call `Send()` twice. For the log: `core/template_engine.py:87`: leave the warning out. For the style line: `core/template_engine.py:28` and `:38` together: take a text with a colon or a semicolon for a variable as well (three guards protect it: with `:28` and `:37` alone the check stays green, tried, because of `:43`) |
| `test_golden_file_is_complete` | Read the golden file and 9.3 | Every client of both campaigns has exactly one entry with every field of 9.3, and no other entry is there; an email was handed exactly to those who have an address; each subject names the client of its row; the files stand in the order of `sorted()`; nothing is filled in for a client without an email | P28 | Take one client out of the file |
| `test_universal_bcc_after_the_letter[typed last, emptied, replaced]` | Office ready (the flow list: no client has a BCC of its own). The letter is taken over with the Universal BCC box empty, or with `old.records@example.com` in it; only then is `records@example.com` typed, the box emptied, or the old address replaced by the new one (`.compose(universal_bcc=…)` alone). Send tab; Start, Yes, to the end. Then one more change of the subject, the Send tab again and a second run | First run: typed last, no email has a BCC; emptied and replaced, all eight still go to `old.records@example.com`, and the new address gets nothing. Second run: every email carries exactly what stands in the box | **pin**: `typed last` G4, `emptied` G61, `replaced` both; Change 3 | `ui/main_window.py:449`: read the box when the emails are put together |
| `test_universal_bcc_with_two_addresses[none, one of them, both]` | A list of one client whose own BCC cell is empty, holds `records@example.com`, or holds `records@example.com; audit@example.com`; in the Universal BCC box stands `records@example.com; audit@example.com`; Start, Yes, to the end | The box is taken as one text. Handed as BCC: `records@example.com; audit@example.com`; `records@example.com; records@example.com; audit@example.com`; `records@example.com; audit@example.com; records@example.com; audit@example.com` | R6; [Outlook] 6, no. 13 | `core/email_builder.py:241`: add only the first address of the box |
| `test_preview_shows_neither_cc_nor_bcc[or, and]` | One campaign of 9.3; Preview on each of the ten clients, one after the other, and what it shows is kept; then the Send tab; Start, Yes, to the end (box `Complete with Errors`: one client has no address) | For every client who is handed an email Preview has shown the To, subject and letter that are handed later, and the same files in the same order (`📎` before the file for everyone, `🔗` before each of the client's own). The client without an address is handed nothing: there Preview has shown `(no recipients)`, and the subject, letter (`plain_text()`) and files are those of the email the Send tab holds for that row before Start. None of the CC and BCC addresses that are handed, taken one by one and with capitals ignored, stands in any text a person can see on the tab (among them Bharat's CC `accounts@example.com`). Preview works the files out by a copy of the rules of its own, which only this check and `test_c7_…` look at | R22 to R25 as Preview shows them; **pin** G4 (its half "Preview never shows BCC"), Change 3 | `ui/tab_preview.py:372`: fill the CC line and show it (it is built hidden, `:150`: filled alone nobody sees it and the check stays green; line 444 only empties it when nobody is ticked). For the client without an address, the same line 372: stop there when there is no address. For the files: `core/email_builder.py:437`: treat AND as OR in Preview's copy |
| `test_inline_picture[goes out, refused]` | Office ready; a small picture made by the test stands in the letter; Send tab; Start, Yes; then the same with the picture refused (`refuse_attachment("*.png")`: its file has a random name) | Goes out: in each of the eight emails it is the first attachment, with a content id of `image_` and eight characters; the letter shows it through `cid:` and that id, and holds no `data:image` any more; its bytes are those of the picture; nothing is left in the temporary folder. Refused: all eight emails are handed all the same, with the notice and the client's own file, and count as sent; the letter still holds the picture as `data:image/png;base64,` text; only the log says so, one line that begins with `Could not embed image: ` for each email; one `.png` for each email, and nothing else, stays in the temporary folder | [Outlook] 1.4; second half **pin** G110, decided | `core/outlook_sender.py:413`: do not attach the picture. For the pin: `core/outlook_sender.py:432`: raise the error again instead of noting it |

### 10.7 Part C: `tests/test_safety_net_contracts.py` (T1)

Contracts whose check stands elsewhere are listed in 10.12.

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_c1_file_that_cannot_be_attached_holds_the_email_back[one file, two files]` | Office ready; `refuse_attachment("203_GSTR3B.pdf")`; Start, Yes; then accept everything and Retry. Two files: before the client folder is read it gets one more file, `203_a.pdf`, and that one is refused as well | Row 2 is not handed; its line is `✗ Failed: chandra@example.com - Not sent - could not attach: 203_GSTR3B.pdf (file may be open, moved, or renamed)`; with two files both names stand there, joined by a comma and a space, in the order in which they stand in the email (`.file_names(2)`), because the app goes on after the first refusal. The other seven are handed; box `Complete with Errors`; `↻ Retry 1 Failed`; after Retry, box `Complete`, each of the eight has been handed once, and row 2 with all its files | C1, R27 | `core/outlook_sender.py:351`: send without the file. For "two files": `:349`: stop at the first file that is refused ("one file" stays green) |
| `test_c2_workbook_and_client_files_stay_byte_for_byte` | The fingerprint of the office's folder; a byte-for-byte copy of the flow list outside that folder. From here on `os.remove`, `os.unlink`, `os.rmdir`, `os.rename` and `os.replace` are noted and carried out. Then, through the window: Browse to the flow list; while it is loaded, the test puts the copy in the workbook's place, with the `os.replace` it kept from before, so that this one is not noted; Refresh, read the folder, Rescan, a full run, Test Matching, a match report saved under a new name outside the office's folder, New Session, close | The same fingerprint: nothing changed, added or deleted; the replacing succeeds within 5 seconds (Windows refuses it while anybody holds the workbook open), and so does that of the notice and of one client's file after the run; eight emails were handed. Every file the app deleted or replaced lies in `data_folder` or in the test's own temporary folder (F3; both places are noted before the patches are undone). Of a replacing both ends count: the file that is moved and the place it takes. At least one must have been noted in `data_folder` | C2, R9 | `core/excel_handler.py:53`: add a byte to the workbook when opening it. For "not locked", the same line: let openpyxl open the file itself. For the deletions: `core/outlook_sender.py:359`: make and delete a file beside the code. For the replacing, `core/excel_handler.py:53` once more: put an identical copy from the temporary folder in the workbook's place (the fingerprint cannot see this) |
| `test_c3_each_client_once_over_cancel_resume_and_retry` | Office ready; Start, cancel after 2; then rows 3 and 6 are refused; Resume, and cancel again after 2 more (rows 2 and 3); Resume to the end; accept everything; Retry | After the second cancel rows 0, 1 and 2 have been handed once each and nobody else; after the second Resume, box `Complete with Errors`, all but rows 3 and 6, once each; `↻ Retry 2 Failed`; after Retry, box `Complete`, each of the eight has been handed exactly once | C3 ("even after several interruptions"), as far as today's app keeps it ([19] G44, G45 are the rest) | `data/checkpoint.py:292`: give back every planned row. And `data/checkpoint.py:313`: start the list of the sent ones afresh at a Resume (with one interruption only, nobody would notice) |
| `test_c4_start_asks_and_no_changes_nothing[send, display]` | Office ready; Preview mode off, on; Start, No | Box `Confirm Send` / `Are you sure you want to send 8 emails?`, or `Confirm Display` / `Are you sure you want to display 8 emails?`; no progress file (it would be written at the click itself), nothing created in Outlook, status, list, buttons and ticks as before | C4, R29 | `ui/tab_send.py:599`: go on whatever the answer |
| `test_c7_attachments_are_exactly_these[or one code, or two codes, and, everyone off, client files off, both off, second code only or, second code only and]` | The three-client list and folder of 9.4 (a); the choices as named (in the last two variants Identifier 1 is `-- None --` and Identifier 2 is `Client Code`); Preview on each of the three clients; Send tab | In the emails the Send tab holds, each client has exactly the files 9.4 (a) names: the notice first, then the client's own files, compared sorted because the app does not sort them. Preview has shown each client the same files in the same order (it works them out by a copy of the rules of its own) | C7, R23, R25; `and` **pin** G12, not decided (met in passing: client 203 has no Return Type) | All in `core/email_builder.py`. Line 265: do not look at the second switch (`client files off`, `both off`); line 270: take no first code (`or one code`, `or two codes`, `and`, `everyone off`); line 281: treat AND as OR (`and`); line 261: do not look at the first switch (`everyone off`, `both off`); line 265: ask for Identifier 1 alone (the last two variants). For Preview's copy: line 421: do not look at the second switch, and, separately, ask for Identifier 1 alone; line 408: do not look at the first switch |
| `test_c8_save_cut_off_half_way_keeps_the_last_good_file[session, progress, saved list, preferences]` | Each with the app's own class or function: save a good state; then a second save breaks off in the middle of the write. For this one save the `open` that `utils/file_utils.py` uses is replaced by one whose file takes the first 40 characters, counted over all its writes (one save is made of dozens of small ones), and then raises `OSError`; no app file is changed. The second state must need more than 40 characters: preferences with one short path do not. For the progress the good state is `start_session()` and one `record_success()`, and the next `record_success()` breaks off | The file is byte for byte as before, and read afresh it gives the earlier state, whole. The broken save answers `False` (session), `(False, "Error saving list: …")` (saved list) or nothing (progress, preferences; `start_session()` would answer its number even when its save fails); the log has a line that begins with `Error saving session: `, `Error saving checkpoint: ` or `Error saving list: `, and nothing at all for the preferences; a `.tmp` with the first 40 characters stays behind. The same save, made once more with room on the disk, puts a new file in the place of the old one | C8, R41; `progress` **pin** G71, 1.3 (met in passing: the broken save says nothing) | `utils/file_utils.py:26`: `tmp_path = path`, so that it writes straight into the file (with line 27 alone the good save fails too: red for the wrong reason); separately, `:29`: copy the finished `.tmp` over the old file in the place of the swap |
| `test_save_cut_off_half_way_destroys_the_earlier_file[template, profile, theme]` | The counterpart of the row above, for the three files the app does not write in its safe way. Saved first: a template (Save As…), a profile (Save Profile), or the theme `light` beside a remembered folder (`last_dir/excel`). Then the next file the app writes takes 40 characters and breaks off with an `OSError` (`open` replaced in the module that writes and in `utils/file_utils.py`): Save with another subject; Save Profile over the same file; the theme manager's own save of `dark` | The file holds 40 characters and is no JSON any more. Template: box `Error` / `Error saving template: …`; after a restart it is gone from the Template box. Profile: box `Save Error` / `Could not save profile:` and the reason; loading it ends in `Load Error` / `Invalid JSON file:…`. Theme: no box, no line in the app's log; the remembered folder is forgotten and the theme is `system` again, and the next thing the app remembers is then all that stands in the file | R41; **pin** G109, not decided | `data/template_storage.py:103`, `ui/main_window.py:755`, `utils/theme_manager.py:72`: write a new file and swap it in (`os.replace`): the earlier file then stays whole; each turns its own variant red |
| `test_c9_saved_list_follows_clients_and_names_the_missing_one` | The flow list; rows 0, 2 and 5 are saved as a list through the Recipients tab; in the workbook the rows are put in reverse order and the client of row 5 (Farida, 206) is taken out; Refresh; then the test ticks everyone itself (`tick_all()`), whatever Refresh has left (G19), so that the right ticks can only come from Load; load the saved list | Exactly Chandra and Asha are ticked, now rows 4 and 6; box `Partial Load` / `1 saved recipient(s) are not in the current Excel data and were skipped:`, an empty line, `• farida@example.com` | C9 | `ui/tab_recipients.py:161`: no box. For the ticks: `data/recipient_lists.py:166`: go by the old row numbers |
| `test_c10_every_address_is_checked_and_no_row_is_dropped` | 150 clients; row 149 has the address `wrong@example`, row 120 none | `⚠ 1 invalid email(s)`, `Showing first 100 of 150 rows`, 150 rows on the Recipients tab, all ticked | C10, R4, R15 | `ui/tab_excel.py:615`: check only the rows shown |
| `test_c11_slow_work_runs_off_the_windows_thread[workbook, folder, connection, test email, run]` | The check first notes its own thread, which is the window's (`threading.get_ident()`). Then each is done once through the window (the first three variants begin with an empty window, the last two with Office ready): Browse… to the flow list; Browse… to the client folder; the connection; one test email; a whole run of the flow list. The driver's `.threads()` says in which thread. Before the click on Start or Send Test Email First `.threads("email")` is still empty: the window puts its emails together in its own thread, and that is not meant here. For the test email and the run the end box is announced before the click, so that the check also ends properly when the work is done inside the click | First, that it was noted: one workbook, one folder, at least one connection, one email, eight emails. Then: never the window's own thread. For the connection this is said of the first one only, the connecting itself: straight after it the window asks Outlook in its own thread whether it is online (G124, see 10.14). Test email and run: each email came through a connection of its own, made after the click (`connection`, 8.4) | C11 | `start()` becomes `run()`: `ui/tab_excel.py:411`, `ui/tab_attachments.py:300`, `ui/tab_send.py:383`, `:567`, `:651`; each turns its own variant red. Separately, `core/outlook_sender.py:303`: use the connection of the start-up, `self.outlook` (the last two), or one connection for the whole run (`run`) |
| `test_c12_whole_mapping_comes_back[session, profile, profile with OR]` | A list with seven headings, so that every choice differs from the app's own guess. To, CC, BCC, Identifier 1 and 2 and AND are chosen in the drop-downs themselves (not through `load_list`, which uses the function that also restores). Session: File › Save Session, restart with Yes. Profile: Save Profile, change all six in the drop-downs, Load Profile, Yes. Profile with OR: the same, with OR saved and AND in place when the profile is loaded | All six come back each time | C12 | `ui/tab_excel.py:741`: leave out CC. For OR: `ui/tab_excel.py:750`: do not set it (a session cannot show this: a new window starts with OR) |
| `test_c13_mapping_change_keeps_hand_picked_ticks` | Rows 0 and 2 ticked; another CC column chosen in the drop-down | Rows 0 and 2 are ticked | C13 | `ui/main_window.py:388`: do not keep the ticks |
| `test_c14_test_email_goes_to_the_own_mailbox_only[normal, preview mode ticked]` | Two mailboxes; golden list, campaign `or`; only rows 1 and 2 ticked, then the Send tab again (without this step the first email would still be that of row 0), so that the first email is Bharat's, who has a CC and gets the Universal BCC; the check first looks that the first email the Send tab holds is that of row 1 and that its CC and BCC are filled. The second mailbox chosen. The check notes what this email holds: To, CC, BCC, subject, letter (`plain_text()`) and the full places of its files. Send Test Email First, Yes, to its end. Then Preview mode off and, without opening the Send tab again, Start, Yes, to the end | Box `Send Test Email` with the text of [Send] 2.5, no. 5, naming the second mailbox and `[TEST] ` + the first email's subject; one email to the second mailbox's address, from it, with that subject and the same letter, CC and BCC never set, with all the files of that first email; no progress file (looked at before Start); box `Test Sent`. With Preview mode ticked it is really handed all the same (no rule describes this; [Send] 4.9). The run that follows hands Bharat the own email as if there had been no test: To, CC, BCC, subject, letter and files are those noted before; box `Complete`; the own mailbox was sent nothing but the one test | C14, R7 | `ui/tab_send.py:557`: leave the CC in; and, separately, `:558`: leave the BCC in; and, separately, `:555`: change the first email itself instead of a copy (the run then sends the first client's email to the own mailbox) |

**One existing test is corrected in part C**, "a save cut off half-way" (note T2; P17): see 10.13.

### 10.8 Part D: `tests/test_safety_net_excel_reading.py` (T3)

The small workbooks are those of 9.4 (b) and (c); every other list is described in its row.

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_list_chosen_with_browse[workbook, macro workbook]` | Browse… to the flow list; the same with a copy of it named `CLIENTS.XLSM` | The file's name, `8 rows`, `✓ All 8 emails valid`, the line at the bottom `Loaded 8 rows from Excel`; headings and rows as in 9.1, also in the table on the tab; everyone is ticked; the folder is remembered as `last_dir/excel` | feature F1, feature F3, feature F22, R8 | `ui/tab_excel.py:480`: other text. For the macro workbook `core/excel_handler.py:101`: take `.xlsm` out |
| `test_apply_reads_from_the_chosen_row_and_column` | Browse… to the list of 9.4 (c); Apply with 3 and 2 | The three headings and the three clients under them, nothing from column A or from rows 1 and 2; `Reloaded starting from row 3, column 2` | R10 | `core/excel_handler.py:150`: take no notice of the chosen row (`header_row_idx = 0`) |
| `test_only_apply_and_refresh_use_the_boxes[another sheet, restore, profile]` | The list of 9.4 (c), Apply with 3 and 2, `Client Name` chosen as Identifier 2. Then: the sheet `Second` is chosen; or the session is saved and the app restarted with Yes; or a profile is saved and loaded again | Row 1 is read as the headings: the title, `Column_2`, `Column_3`, `Column_4`; the real headings stand there as the first client; the column choices are gone (To is the title's column, all others `-- None --`). No box speaks of it. The boxes still say 3 and 2 after the change of sheet and after the profile, 1 and 1 after the restart | **pin** G23, Change 11; the limit of C12 | `core/excel_handler.py:150`: take the first row with more than one filled cell as the headings (turns all three red) |
| `test_sheet_chosen_by_hand_is_forgotten[restore, profile]` | `two_sheets.xlsx` of 9.4 (b), saved once more with its second sheet, `Second`, in view (`edit_workbook`). Browse…; in the Worksheet box, which names `Clients` although the clients of `Second` are listed, first `Second` and then `Clients` is chosen. To = `Email`, CC = `Accounts Email`, Identifier 2 = `Return Type`, AND, and only row 1 (Bharat Steels) is ticked. Then the session is saved and the app restarted with Yes; or a profile is saved and loaded again. Send tab | The clients of `Second`, the sheet in view in Excel, are listed instead, while the Worksheet box says `Clients`; the column choices are put back on them. Restart: row 1 is ticked, which is now Jaya Prints, and the one email goes to `jaya@example.org`; nobody of `Clients` gets any. Profile: both clients of `Second` are ticked. No box says that this is another sheet | **pin** G23, Change 11; G42, Change 12 (what the Worksheet box says) | `ui/tab_excel.py:1003`: ask for the first sheet of the workbook by its name; and, separately, `:454`: show the sheet that was read. (With the first sheet in view, the first of these two goes unseen: tried) |
| `test_boxes_keep_the_last_workbooks_numbers[another file, new session first]` | The list of 9.4 (c), Apply with 3 and 2; in the second variant File › New Session, Yes; Browse… to the flow list; Refresh | After Browse eight clients, and the boxes still say 3 and 2. After Refresh six: the headings are now `Bharat Steels` and `bharat@example.com`, the first two clients are gone, and the only word is `Refreshed — 6 rows reloaded from file` | **pin** G49, Change 11 | `ui/tab_excel.py:440`: set the boxes back to 1 |
| `test_start_past_the_end_gives_an_empty_list[row, column, first row past the end]` | Browse… to the flow list; Apply with 50 and 1; or with 1 and 9; or with 10 and 1 (the list ends in row 9) | `0 rows`, no columns, nobody on the Recipients tab, no error box; the line at the bottom says `Reloaded starting from row 50, column 1`, or `… row 1, column 9` | R10 | `core/excel_handler.py:226`: answer with an error when no column is left (`if not self.columns: return False, …`) |
| `test_heading_cells[empty, zero, number, space, date]` | The sheet has a remark in column A and, from column B on, `Client Code`, `Email`, the heading in question, `Client Name`; Browse…, then Apply with 1 and 2 | The heading becomes: for an empty cell and for the number 0 `Column_3` (counted from column B, the first one read, not from A); for the number 2026 `2026`; for a space a space; for the date 01-04-2026 `2026-04-01 00:00:00`. The client's value stands under it | R11 | `core/excel_handler.py:162`: count from 0 (turns "empty" and "zero" red); and, separately, take only a text that is not blank for a heading (turns the other three red) |
| `test_repeated_heading_keeps_the_right_hand_value` | Two columns `Amount`: 100 and 900 for the first client, 200 and an empty cell for the second; `{Amount}` in the subject | `Amount` is offered twice in the column boxes; the rows and the subjects hold the right-hand value only: 900, and for the second client nothing (the 200 is lost); no message | **pin** G26, Change 10 | `core/excel_handler.py:177`: keep the first |
| `test_headings_that_differ_only_in_capitals` | Headings `Client Code`, `Email`, `EMAIL`, the client with `left@example.com` and `right@example.com`; Browse…, the column boxes left as the app sets them; Preview; Start, Yes, to the end; then Refresh. (`load_list` cannot be used here: it finds `EMAIL` under `Email`, as the app does) | The app sets To = `EMAIL` by itself. Preview shows `right@example.com`, the email is handed to `left@example.com`. After Refresh To says `Email`; no message | **pin** G67, Change 10 | `core/email_builder.py:221`: take the chosen heading exactly |
| `test_blank_rows_are_skipped_and_blank_cells_stay_blank` | Two clients with a wholly blank row between them, then a third client without an address, the last cell of its row | Three clients at positions 0 to 2, all ticked; every row has all three headings, and the missing address is an empty text | R12 | `core/excel_handler.py:170`: keep blank rows. For the second half `:143`: ignore the used-range note (`reset_dimensions()`) |
| `test_blank_row_is_judged_by_the_columns_read` | Headings `Remark`, `Client Code`, `Email`; four rows: only the remark `call first`; only the code 0 (a number); only the code FALSE (Excel's truth value); the code 201 with `asha@example.com`. Browse…; then Apply with 1 and 2 | After Browse… `4 rows`. After Apply, which leaves column A out, `3 rows`, all ticked: the one with only a remark is gone. The codes are the number 0, `False` and 201 (their types are compared too, because Python takes 0 and `False` for equal), the missing addresses empty texts | R10, R12 | `core/excel_handler.py:170`: look at the whole row instead of the columns read; and, separately, take 0 and FALSE for empty (`if not any(row_values)`: seen at `4 rows` after Browse…); separately, read FALSE as the number 0 |
| `test_row_with_only_a_space_counts_as_a_client` | A last row that holds one space | It is loaded, ticked and counted | **pin** G159, not decided | `core/excel_handler.py:170`: look at the trimmed text |
| `test_formula[never calculated, saved value]` | One client whose code, in A2, is the number 1; in a fourth column, `Code shown`, D2 holds `=TEXT(A2,"000")`: without, and with, the result `001` that Excel saves (`rewrite_sheet`, 9.4) | Under `Code shown` the client has an empty text; `001` | First **pin** G27, not decided; second R9 | `core/excel_handler.py:58`: read the formula itself |
| `test_wrong_used_range_note_drops_rows` | The flow list whose own note says `A1:C4` | `3 rows`, no warning | **pin** G25, not decided | `core/excel_handler.py:143`: ignore the note (`reset_dimensions()`) |
| `test_short_row_without_a_used_range_note_says_missing` | A list with a last column `Remark`, empty for the second of its two clients; the used-range note taken out (`rewrite_sheet`); `{Remark}` in the subject and the letter; Start, Yes, to the end. Once more with the note left in | Without the note the second client's subject and letter say `{MISSING}`; the only boxes are `Confirm Send` and `Complete`. With the note they are simply empty there | **pin** G68, Change 5 | `core/excel_handler.py:174`: fill a short row up with empty cells |
| `test_sheet_in_view_is_read_but_the_first_is_shown[refresh, apply]` | `months.xlsx` of 9.4 (b), saved with its second sheet, `Feb`, in view; Browse…; then Refresh, or Apply with 1 and 1 | The Worksheet box says `Jan` while February's client is listed. Refresh, and Apply as well, brings January's client; the box still says `Jan`; no message | **pin** G42, Change 12 | `ui/tab_excel.py:454`: show the sheet that was read |
| `test_another_sheet_or_apply_resets_columns_and_ticks[sheet and back, apply]` | `two_sheets.xlsx` of 9.4 (b); by hand To = `Email` (the app had guessed `Accounts Email`), CC = `Accounts Email`, Identifier 2 = `Return Type`, AND; rows 0 and 2 ticked. Then the sheet `Second` and back to `Clients`; or Apply with 1 and 1 | In between, the two clients of `Second`. At the end To is back at the wrong guess `Accounts Email`, CC and Identifier 2 are at `-- None --`, AND is still chosen, everyone is ticked; no message | **pin** G54 (Change 11), G58 (Change 2) | For G54 `ui/tab_excel.py:483`: put the columns back, but only when a list was there before (otherwise the first load changes too). For G58 `ui/tab_excel.py:475` and `:489`: remember the ticks of every list read and put them back |
| `test_sheet_names_ignore_capitals` | `load_file(path, "CLIENTS")` on the reader itself, and `load_file_with_offset`, which Apply uses; the workbook of 9.4 (b) with a third sheet, which is in view | The sheet `Clients` is read; an unknown name gives `Sheet '…' not found` | R13 | `core/excel_handler.py:65`: compare exactly |
| `test_file_that_cannot_be_loaded[old format, gone, damaged, locked]` | The flow list is loaded. Then: Browse… to a file `clients.xls`; or the flow list itself is renamed and Refresh is clicked; or Browse… to a file `damaged.xlsx` that is no workbook; or to a workbook that another program holds open for itself alone (the test opens it with Windows' own `CreateFileW` and no sharing) | Box `Error Loading File` with `File must be .xlsx or .xlsm format`; `File not found: ` and the full path; `Error loading file: File is not a zip file`; `Permission denied - file may be open in another program`. The eight clients stay on the tab, all ticked, under the old file's name; only the text `8 rows` is gone | R8; the third variant **pin** G130, not decided | `ui/tab_excel.py:418`: empty the tab when a load fails (all four red). For the first text also `core/excel_handler.py:101`: let `.xls` through |
| `test_failed_load_empties_the_reader_but_not_the_tab` | A list of eight clients, the last with the address `harsha.example.com` (no @); Validate Emails; Browse… to a damaged file; Validate Emails again | First the box `Email Validation Issues` with `Row 9: harsha.example.com: Missing @ symbol`. After the failed load the eight clients are still on the tab, but the button now says `Validation Complete` / `All 8 email addresses are valid!` | **pin** G29, not decided | `core/excel_handler.py:92`: do not empty the reader first |
| `test_error_cell_is_taken_as_text` | A client whose column `Balance` holds the saved error `#N/A`; `{Balance}` in the subject and in the letter; Start, Yes, to the end | Subject and letter say `#N/A`; the only boxes are `Confirm Send` and `Complete`, and the app's log holds no warning | **pin** G147, not decided | `core/excel_handler.py:177`: turn it into an empty text |
| `test_merged_cells_count_only_for_their_first_row` | Two clients, each with an own address (`asha@example.com`, `partner@example.com`); the code 201 and the name Asha Traders are merged over both rows (`edit_workbook`). The flow folder, no file for everyone; `{Client Name}` at the end of the subject; Send tab | Both are listed and ticked. The first has the code and the name, and gets `201_GSTR3B.pdf`. The second has neither: the name is missing in its subject, and it gets no file. No box | **pin** G148, not decided | `core/excel_handler.py:177`: give the value of the row above |
| `test_codes_shown_with_zeros_lose_them` | Codes 1 and 2 as numbers with the cell format `000`, and a third client with the text `003`; `{Client Code}` in the subject; Send tab | The table on the tab and the subjects say `1`, `2` and `003` | **pin** G144, not decided (the table); G32, Change 6 (the subjects) | `core/excel_handler.py:177`: fill up with zeros; and, separately, `core/template_engine.py:85`: the same, so that only the subjects change |
| `test_list_asked_for_during_a_load_is_dropped` | Hold the load of the flow list; ask for the other list as a file dropped on the tab does (`load_list(…, wait=False)`; Browse… is greyed out meanwhile); release; `.wait_for_reads()` | While the load is held: `Loading clients_flow.xlsx…`, and Browse… cannot be clicked. Afterwards the flow list is there with `8 rows`; the other never came: only one workbook was read (`.threads("workbook")`); no message | **pin** G66, not decided | `ui/tab_excel.py:398`: keep the second request and load it afterwards (10.1) |
| `test_profile_loaded_during_a_load_mixes_two_campaigns` | Office ready; hold the next load and click Refresh (`wait=False`); Load Profile (`other_profile`, `wait=False`), Yes; release; `.wait_for_reads()`; Send tab | Box `Profile Loaded` / `Profile loaded successfully!`, although the profile's workbook was never read: since the click on Refresh only one was (`.threads("workbook")`). The eight flow clients stand there with the other campaign's letter (`Audit papers for Asha Traders`) and its file for everyone (`Audit_Checklist.pdf`), without any file of their own | **pin** G66, not decided | `ui/tab_excel.py:398`: keep the second request and load it afterwards (10.1) |
| `test_new_session_during_a_load_brings_the_list_back` | Hold the load of the flow list; File › New Session, Yes; release | Straight after New Session: `No file selected`, nobody ticked. Once the load has ended, `clients_flow.xlsx` is back with all eight clients ticked; no message | **pin** G98, not decided | `ui/tab_excel.py:795` and `:415`: forget a list that arrives after New Session |
| `test_columns_are_guessed_by_these_words[plain, email before to, cc first, paid, no address]` | Browse… to a list with the headings `Client Code, Email`; `To Address, Client Code, Email`; `CC Email, Client Mail`; `Paid, Client Code, Email`; `Name, Code, Phone` | To and Identifier 1 are: `Email`, `Client Code`; `Email`, `Client Code`; `CC Email`, `Client Mail`; `Email`, `Paid`; `Name` (simply the first column), `Code`. CC, BCC and Identifier 2 stay at `-- None --` | R14; the last three **pin** G28, not decided | `ui/tab_excel.py:511`: do not guess (all five red). For the order of the words `:525`: `'to'` before `'email'` (turns the second red) |
| `test_change_saved_in_excel_counts_only_after_refresh` | The flow list, with `Client Name` chosen as Identifier 2 (a choice the app would not make by itself); Asha's address is changed in the workbook and saved; Send tab; then Refresh and the Send tab again | Before Refresh the email still goes to the old address, without a word; after it to the new one; Identifier 2 is still `Client Name` | feature F1; the whole check is marked **pin** G152, not decided | `ui/tab_excel.py:702`: do not put the columns back. For the first half `ui/main_window.py:477`: read the workbook afresh when the Send tab opens |
| `test_renamed_heading_is_swapped_for_the_guess_at_refresh` | To = `Client Mail`, chosen by hand; in the workbook it becomes `Mail of client`, beside `CC Email`; Refresh | To is now `CC Email`; no message | **pin** G81, Change 11 | `ui/tab_excel.py:730`: say so and leave To empty |
| `test_rows_and_columns_hidden_in_excel_are_loaded[row, column]` | The row of the second client is hidden in Excel; or the column `Old Email`, left of `Email`, is hidden | Row: both clients are loaded and ticked. Column: the app sets To = `Old Email`. No message | Row: **pin** G84, decided. Column: **pin** G149, not decided | Row: `core/excel_handler.py:57` and `:143`: open the workbook in the ordinary way (`read_only=False`) and leave hidden rows out (the read-only way does not know which rows are hidden). Column: `ui/tab_excel.py:527`: look at the headings from right to left |
| `test_validate_emails_button` | Headings in row 1, no empty row, seven clients, each with a code and a name (a client with nothing at all would be skipped). Their addresses: blank, `ashaexample.com`, `a@@example.com`, `a@example`, `a@example.com, b@example.com`, `asha@gmial.com`, and one that is right | The label counts only the wrong ones that are not blank; the button's box lists every blank and wrong one and `Did you mean asha@gmail.com?`, each with its Excel row ([Tabs] 2.6) | R1 to R4 | `core/excel_handler.py:424`: leave out the blank ones |
| `test_validate_emails_names_the_wrong_excel_row` | A title in A1, row 2 empty, the headings in row 3, Asha Traders in row 4, row 5 empty, Bharat Steels with the address `bad` in row 6; Browse…, Apply with 3 and 1; Validate Emails | The box `Email Validation Issues` says `Row 3: bad: Missing @ symbol`. In Excel this client stands in row 6; row 3 holds the headings | **pin** G203, not decided | `core/excel_handler.py:166`, `:179` and `:431`: note the number each row has in the sheet, and say that one |

### 10.9 Part D: `tests/test_safety_net_matching.py` (T4)

The small lists and folders are described in the rows and made with `write_list` and `write_files` (8.5). Unless a
row says otherwise: the headings are `Client Code`, `Client Name`, `Email`; the column choices are those of 9.1;
everyone is ticked; there is no file for everyone; subfolders are not ticked. "Gets" means: what stands in the email
the Send tab holds (`.file_names(row)`). Names of client files are compared as sorted lists, because the app does
not sort them, and never as sets, because a name that stands there twice must be seen. A check that releases a held
reading waits with `.wait_for_reads()` before it opens the Send tab again; without that wait its break mostly goes
unseen (tried). Where a file for everyone hides that a client's own files are missing, no row of this table but
`test_file_for_everyone_that_is_gone_still_counts` compares the Send tab's `✓ All have attachments`: that is G41,
which has a check of its own (10.4).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_code_anywhere_in_the_name_ignoring_capitals` | Two clients: the code `101` as a number, and the code `abc77` as text with a space before and behind it. Files `101_a.pdf`, `X101.PDF`, `Challan_20261010.pdf`, `ABC77_b.PDF`, `77.pdf` | 101 gets the first three, abc77 only `ABC77_b.PDF` | R22; **pin** G11, accepted | `core/attachment_matcher.py:133`: match only when no letter or digit stands beside the code; and, separately, compare capitals too |
| `test_folder_names_never_count` | One client with the code 101. The only file is `101/summary.pdf`; "Include subfolders" is ticked | The tab says `Found 1 files (…)`, so the file was read; yet client 101 gets no file | R22 | `core/attachment_matcher.py:133`: look at the whole path |
| `test_subfolders_only_when_ticked[off, on]` | The folder of the first row of this table, with `old/101_old.pdf` added to its five files. Off: Browse… to it as the app starts. On: first a click on "Include subfolders", then Browse… | At the start the box is not ticked. Off: `Found 5 files (…)`, and client 101 gets the three files of the first row. On: `Found 6 files (…)`, and client 101 gets `101_old.pdf` as well | R24 | `utils/file_utils.py:294`: always go into subfolders (turns "off" red); never go into them (turns "on" red) |
| `test_client_folder_with_a_long_path[240 characters, 241 characters, on a server]` | The flow list and letter, only Asha ticked. Browse… to a folder whose own path has exactly 240, or 241, characters (built by the test in `tmp_path`); in it one file of client 201, in the second variant with so long a name that its whole path is over 260 characters. Start, Yes, to the end. On a server: only the app's `ensure_extended_path()` is asked, for `\\server\share\…` with 240 and with 241 characters; no server is contacted | Asha is handed the file: with 240 under its ordinary path, with 241 under one that begins with `\\?\`. On a server: 240 unchanged, 241 becomes `\\?\UNC\server\share\…` | R28; second variant **pin** G102 (only that Outlook is handed the path in this form), not decided | `utils/file_utils.py:82`: never put the sign in front (last two variants); `>=` for `>` (first and last); `:85`: treat a server like a drive (last) |
| `test_subfolder_tick_counts_only_after_rescan` | The clients and the folder of `test_subfolders_only_when_ticked` (its six files, `old/101_old.pdf` among them), read with "Include subfolders" ticked. Then a real click on the box (`click()`, not `setChecked()`); wait until no folder is being read (today nothing is read here; without this wait the break mostly goes unseen); Send tab. Then Rescan, and the Send tab again | After the click the box is empty, but the tab still says `Found 6 files (…)` and client 101 still gets `101_old.pdf`. After Rescan it says `Found 5 files (…)` and client 101 no longer gets it | **pin** G17, not decided | `ui/tab_attachments.py:159`: read the folder again at a click on the box (the signal `clicked`) |
| `test_file_added_after_the_read_needs_a_rescan` | The flow list and the flow folder, read; then `201_late.pdf` is put into the folder; Send tab. Then Rescan, and the Send tab again | Before Rescan client 201 gets only `201_GSTR3B.pdf`, without a word; after it both files | feature F11, R24 | `core/attachment_matcher.py:124`: read the folder again before each answer |
| `test_and_with_one_code_empty_uses_the_other_alone[second empty, first empty]` | Identifier 2 = `Return Type`, AND. Three clients: 201 / GSTR3B; 203 / no Return Type; no code / GSTR1. Folder: `201_GSTR3B.pdf`, `201_GSTR1.pdf`, `202_GSTR1.pdf`, `203_GSTR3B.pdf`, `203_GSTR1.pdf` | In both variants client 201 gets only `201_GSTR3B.pdf`. This proves that AND is in force: with OR the other two clients would get the same files as here. Second empty: client 203 gets both files with 203. First empty: the client without a code gets `201_GSTR1.pdf`, `202_GSTR1.pdf` and `203_GSTR1.pdf`, all of them other clients' files | **pin** G12, not decided | `core/email_builder.py:281`: with AND, both codes or no file |
| `test_statistics_count_each_code_alone` | Identifier 2 = `Return Type`, AND. Clients 101 / GST and 202 / GST; files `101_GST.pdf` and `202_ITR.pdf` | The match line reads `<b>3/3</b> identifiers matched (100%) ✓`: it counts the three codes 101, GST and 202, not the two clients. Client 101 gets `101_GST.pdf`; client 202 gets no file | **pin** G15, not decided | `ui/main_window.py:374`: hand over only the codes of Identifier 1 (the line then reads `2/2`) |
| `test_match_line_and_its_list[all, two missing]` | The flow list and the flow folder. For "two missing" the files of 207 and 208 are deleted before the folder is read | All: `<b>8/8</b> identifiers matched (100%) ✓`, and no red line. Two missing: the line begins `<b>6/8</b> identifiers matched (75%)` and ends in `2 unmatched</span>` ([Tabs] 3.3); the red line `2 identifier(s) have NO matching files`; its button View List opens the box `Unmatched Identifiers`, which names 207 and 208 | feature F11 | `ui/tab_attachments.py:342`: other condition (`> 2` turns "two missing" red, `>= 0` turns "all" red) |
| `test_without_a_code_column_nobody_gets_a_client_file` | Office ready; Identifier 1 set to `-- None --`; Send tab again; then Generate Report into a temporary folder | Every email holds the notice alone. Yet the match line still says `<b>8/8</b> identifiers matched (100%) ✓`, and the sheet `Match Details` of the report still names the eight codes 201 to 208, each with its file | **pin** G118, not decided | `ui/main_window.py:366`: always tell the tab which codes there are; and, separately, at the same place: only empty the tab's own list of codes, so that the line stays on the screen (the box `Error` then comes in the place of `Report Generated`) |
| `test_answers_given_during_a_rescan_are_kept[one code, two codes with AND]` | One code: the flow list and the flow folder. Two codes: Identifier 2 = `Return Type`, AND; clients 201 / GST and 202 / no Return Type; folder `201_GST.pdf`, `202_GST.pdf`. The folder is read once; no file for everyone. Then Rescan, held before its first file; open the Send tab; release; wait until the folder has been read to its end; open the Send tab again. Then one more Rescan, and the Send tab once more | While the read waits, no client has a file. One code: afterwards the tab says `Found 8 files (…)`, but the match line says `0/8 … (0%)` and no client gets a file. Two codes: afterwards `Found 2 files (…)`; 201 gets its file, because an answer for two codes together is never kept, but 202, matched by its one code, gets none (the match line is not compared here: it counts each code alone). After the second Rescan every client gets its own file | **pin** G14, not decided; the second variant also **pin** G12, not decided | `core/attachment_matcher.py:94`: forget the answers at the end of the read (both variants). For the second variant also `:229`: keep the answer for two codes as well (201 then goes without) |
| `test_emails_put_together_during_a_folder_read` | The flow list; Outlook connected; the notice added as the file for everyone. Then the flow folder, its first read held after three files (`hold_next_scan(after_files=3)`: those of 201 to 203); open the Send tab; Start, Yes, to the end, while the read still waits | The run ends with the box `Complete`. But only 201 to 203, whose files had been read by then, are handed the notice and their own file; 204 to 208 are handed the notice alone | **pin** G65, 1.1 (question 3) | `ui/tab_send.py:582`: do not start during a read |
| `test_emails_stay_without_files_after_the_folder_has_been_read` | As the row above, but release before Start: wait until the folder has been read, open the Send tab again, Start, Yes, to the end | The Attachments tab says `Found 8 files (…)` beside `3/8 … (38%)`. Opening the Send tab again does not help: 201 to 203 are handed the notice and their own file, 204 to 208 the notice alone | **pin** G14, not decided (a start during the read, which 1.1 is asked about, is the row above) | `core/attachment_matcher.py:94`: forget the answers at the end of the read (the break of the row above leaves this check green) |
| `test_resume_during_a_folder_read_sends_without_the_files` | S-CANCEL2; hold the next folder reading before its first file; restart with Yes; Send tab; Resume, to the end, while the read still waits | Rows 2 to 7 are handed the notice alone; box `Complete` | **pin** G65, 1.1 (question 3) | `ui/tab_send.py:668`: do not resume during a read |
| `test_profile_after_an_earlier_folder_leaves_clients_without_files[before the first file, after three files]` | The flow folder read; hold the next load and the next folder reading (`after_files` 0 or 3); Load Profile (`other_profile`, `wait=False`); wait until the folder reading stands at its hold, and only then release the load; `.wait_for_list(office.other_list)`; release the folder reading; `.wait_for_reads()`; Send tab | The folder was read to its end (`Found 5 files (…)`). Yet each of the five clients gets `Audit_Checklist.pdf` alone; or only 301, 302 and 303 get their own file as well. In real use chance decides which of the two happens | **pin** G50, not decided | `core/attachment_matcher.py:59`: set the number of files back to 0 |
| `test_folder_chosen_during_a_read_is_never_read` | The flow list; hold the read of the flow folder; Browse… to the other folder; release; wait until the read has ended; Send tab | The box shows the other folder, the files in use are those of the flow folder | **pin** G63, not decided | `ui/tab_attachments.py:284`: read it afterwards |
| `test_same_folder_chosen_again_during_a_read_loses_its_first_files` | The flow list; the first read of the flow folder held after three files (those of 201 to 203); Browse… to the same folder again; release; wait until the read has ended; Send tab | `Found 5 files (…)`, with the size of all eight files in the brackets: the three files read before the second choice are lost. 201 to 203 get no file, 204 to 208 get theirs | **pin** G63, not decided | `ui/tab_attachments.py:284`: read it afterwards |
| `test_new_session_during_a_folder_read_keeps_its_files` | The flow list; the read of the flow folder held before its first file; New Session, Yes; release; wait until the read has ended; the flow list again; Send tab. Then Rescan, and the Send tab again | The Folder box is empty, yet the line under it says `Found 8 files (…)` and every client gets its file from the old folder. Rescan only says `No directory set. Use 'Rescan' to refresh.`, and the clients still get the files | **pin** G64, not decided | `ui/tab_attachments.py:302`: when no folder is set any more, ignore the read and empty the matcher's list as well (ignoring it in the window alone changes nothing for the clients) |
| `test_folder_that_cannot_be_opened_keeps_the_old_files` | The flow list and the flow folder, read; no file for everyone. Then Browse… to a folder that does not exist; Send tab | Box `Error` / `Cannot access directory: Path does not exist`. The Folder box shows the new name and Rescan cannot be clicked, but the line still says `Found 8 files (…)` and every client gets its file from the old folder | **pin** G97, not decided (Change 4 covers only a folder that comes from a profile) | `ui/tab_attachments.py:266`: set the name only when it worked |
| `test_folder_that_disappears_reads_as_empty` | The flow list, the notice and the flow folder, read. The folder is deleted; Rescan; Send tab | `Found 0 files (0 B). Use 'Rescan' to refresh.` and no box; every client gets the notice alone | **pin** G16, not decided | `utils/file_utils.py:320`: raise the error (not line 317, which is for a folder that Windows refuses) |
| `test_folder_read_that_breaks_off_looks_complete[closed subfolder, connection lost]` | The notice is the file for everyone. The test puts its own function in the place of `os.scandir`, for one folder only. Closed subfolder: clients 201 to 203, subfolders ticked, `open/201_a.pdf`, `open/202_a.pdf`, `closed/201_b.pdf`, `closed/203_b.pdf`; the folder `closed` answers with a `PermissionError`, as Windows does. Connection lost: the flow list and the flow folder; its files come in the order of their names, and in the place of the fourth comes a plain `OSError` (no `PermissionError` and no `FileNotFoundError`: the app catches those two on lines of their own, and the break would change nothing). Send tab | No box, and no warning or error in the log. Closed subfolder: `Found 2 files (…)`; 201 goes without `201_b.pdf`, 203 gets the notice alone. Connection lost: `Found 3 files (…)`; 201 to 203 get the notice and their own file, 204 to 208 the notice alone | **pin** G69, decided | Closed subfolder: `utils/file_utils.py:296`: give `os.walk` an `onerror` that writes a warning with the folder's name into the log (one that raises the error again ends the whole read at `Found 0 files`: red for another reason). Connection lost: `:322`: raise the error |
| `test_filler_in_the_code_cell_brings_other_clients_files[-, NA, 0, .]` | One client with the filler as its code (`0` is the number 0, the others are text); files `201_GSTR-3B_Final.pdf` to `203_…` | That client gets all three files; the match line counts the filler as matched | **pin** G59, decided | `core/email_builder.py:271`: skip fillers |
| `test_code_shown_with_zeros_brings_other_clients_files` | Three clients whose codes are the numbers 1, 2 and 3 (not text) in cells with the format `000` (set with `edit_workbook`), so that Excel shows 001 to 003. Files `001_GSTR3B.pdf` to `003_GSTR3B.pdf` | The first two clients get only their own file. The third gets all three files, because every name holds a 3 | **pin** G144, not decided | `core/excel_handler.py:177`: fill up with zeros |
| `test_two_codes_in_one_cell_find_nothing[semicolon, slash]` | One client whose code cell holds `201; 202`, or `GST/101`. The folder holds `201_a.pdf`, `202_a.pdf` and `GST-101_a.pdf`, so there is something to find | The client gets no file. The red line is there, and its View List names the text of the cell as it stands | **pin** G179, not decided | `core/email_builder.py:270`: split the cell at the semicolon and at the slash |
| `test_every_kind_of_file_is_taken[lock file, empty file, shortcut, copy, old version in a subfolder]` | One client, 201. Beside `201_a.pdf` the folder holds one more file: `~$201_a.xlsx`; or `201_b.pdf` of 0 bytes (the test empties it itself); or `201_a.pdf - Shortcut.lnk`; or `201_a (1).pdf`; or, with subfolders ticked, `old/201_a.pdf` | Client 201 gets both files each time, each once. In the last variant both have the same name, so this check compares places, not names: the paths in the email (`.emails()[0].attachments`), counted from the client folder on, are `201_a.pdf` and the other file as named on the left. Nothing is said: no box, the match line `<b>1/1</b> identifiers matched (100%) ✓`, and `✓ All have attachments` on the Send tab | **pin**, one for each variant in this order: G86, G155, G178, G154, G154; all not decided | `utils/file_utils.py:336`: leave out such names (lock file, shortcut, copy); line 312: leave out a file of 0 bytes (not line 300: it is used only with subfolders). For the last variant `core/attachment_matcher.py:91`: keep one file of each name; and, separately, `core/email_builder.py:287`: attach the file of this name in the client folder itself (`201_a.pdf` then goes twice and the old one never; the names alone would not show it) |
| `test_file_in_both_halves_is_attached_twice` | The flow list and the flow folder; the folder's own `201_GSTR3B.pdf` is also added as the file for everyone | Client 201 has `201_GSTR3B.pdf` twice and nothing else; every other client has it once, first, and then its own file | **pin** G177, not decided | `core/email_builder.py:287`: add a file only once. The two halves write the same path with different slashes, so the break compares `os.path.normcase(os.path.abspath(path))`; compared as they stand, nothing changes |
| `test_static_file_edits_reach_every_client` | Two clients, 201 and 202; the flow folder read. Then, in the list "Static Files" on the Attachments tab (`static_file_list`), one step after the other, each followed by the Send tab: Add Files… (`add_btn`, file window `Select Files to Add`) with `Z.pdf` and `A.pdf`, in this order; `M.pdf` dropped on the list (a drop event made by the test, handed to the list's own `dropEvent`, once the list has said that it takes files); Add Files… with `Z.pdf` once more; `Z.pdf` selected in its `list_widget` and Remove (`remove_btn`); Clear All (`clear_btn`) | Both clients get, in exactly this order and before their own file: `Z.pdf`, `A.pdf`; then `Z.pdf`, `A.pdf`, `M.pdf`; then the same three, `Z.pdf` still once; then `A.pdf`, `M.pdf`; at the end their own file alone | feature F10, R25, C7 | Each on its own: `ui/components/file_list.py:155`: a drop adds nothing; `:164`: take the file off the screen only; `:269`: add a file that stands there already; `:323`: empty only the list on the screen; `ui/tab_attachments.py:114`: tell nobody when the list changes |
| `test_file_for_everyone_that_is_gone_still_counts` | The flow list and its letter; Outlook connected; no client folder; the notice is the only file for everyone. The notice is renamed; Send tab; Start, Yes | Each of the eight emails holds exactly the old path of the notice, and the tab says `With attachments: 8` and `✓ All have attachments`. Nothing is handed: three failures `Not sent - could not attach: Office_Notice.pdf …`, then the box `Sending Stopped`, whose text does not name the file (today it blames Outlook; 1.2 rewords it, so its words are compared only in `test_standard_start_stopped`) | **pin** G162, not decided; **pin** G41, not decided (met in passing: nobody has a file of their own, yet `✓ All have attachments`) | `ui/tab_send.py:482`: look whether the files exist; and, separately, `core/outlook_sender.py:512`: put the reason of the last failure into the stop text |
| `test_test_matching_box[nothing typed, no folder, match, no match]` | Each case twice: by the Test button and by the Enter key. Before each of the two, the list is emptied and its title put back to `Matched Files`; otherwise the second way finds the first one's answer and cannot fail | The title as a person reads it (the label itself holds it between `<b>` and `</b>`), in the order of the variants: `Enter an identifier to test`; `Scan a folder first (Browse… above)`; `Matched Files for: 201`; `No files match "999"`. Only for the match the list has a line: the file's name, two spaces, and its size on the disk in brackets, as `201_GSTR3B.pdf  (… B)` | feature F11 | `ui/tab_attachments.py:390`: other text; and, separately, line 227: Enter is not joined to the test |
| `test_remove_on_test_matching_changes_nothing` | Client 101; the folder holds `101_a.pdf` and `1010_a.pdf`, which belongs to another client. Type 101, Test; select `1010_a.pdf` in the list; right-click, Remove; Send tab | The list goes from `2 files` to `1 file`, so it looks done. The email still holds both files | **pin** G60, not decided | `ui/tab_attachments.py:237`: tell the matcher when the list changes |
| `test_file_dropped_on_test_matching_goes_to_nobody` | As the row above, but in the place of Remove the notice is dropped on the list (a drop event made by the test, handed to the list's own `dropEvent`, once the list has said that it takes files) | The list goes from `2 files` to `3 files`; the email still holds only the two files found | **pin** G60, not decided | `ui/tab_attachments.py:237`: tell the matcher when the list changes |
| `test_match_report[saved, cannot be saved]` | The flow list; the flow folder without the files of 207 and 208; Generate Report into a temporary folder; or over an older report that another program holds open for itself alone (as in `test_file_that_cannot_be_loaded`; `.match_report(path, box="Report Not Saved")`) | Saved: box `Report Generated` with the path; the sheets `Summary`, `Match Details` and `Unmatched` with the numbers and names of [Tabs] 3.4: 6 files, 8 codes, 6 with and 2 without a file, `75.0%`; one line for each code; 207 and 208 as unmatched. Sizes are compared with the files on the disk; of `Generated At` only that the cell beside it (`B3` of `Summary`) holds a text which `datetime.fromisoformat` can read: the app writes a text there, no Excel date. Cannot be saved: box `Report Not Saved` with its text | feature F11 | `core/attachment_matcher.py:456`: leave out the sheet `Unmatched`; `:397`: take no notice of a save that failed |
| `test_size_warnings[approaching, over]` | The limit is lowered for the check: `config.MAX_ATTACHMENT_SIZE_BYTES` = 1000 (this name alone; the text goes on saying 25MB, which comes from another name). Two files for everyone; their sum counts | Approaching: 800 bytes together give no warning; 801 bytes give `⚠ Static attachments (801 B) approaching 25MB limit`. Over: 1000 bytes still give `⚠ Static attachments (1000 B) approaching 25MB limit`; 1001 bytes give `⚠ Static attachments (1001 B) exceed 25MB limit!` | R26 | `ui/tab_attachments.py:469`: other condition ("over"); line 474: other share ("approaching") |

### 10.10 Part D: `tests/test_safety_net_state.py` (T5)

**Start.** Where a row names no other start, its check begins with Office ready (10.1). Other starts are the
full set-up, an empty window and a list of its own. A restart closes the window normally, and that saves the
session: what stood in the window is what the new window offers.

**Full set-up** means: Outlook connected; the golden list with To = `Email`, CC = `CC`, BCC = `BCC`, Identifier
1 = `Return Type`, Identifier 2 = `Client Code`, AND; the golden letter, its Universal BCC typed first; the
golden notice; the golden client folder with "Include subfolders" ticked; everyone ticked but rows 1 and 3.
Apart from To, a window chooses none of this by itself, so a part that is not saved or not brought back
is noticed. **The whole set-up** means what `.set_up()` gives (8.6).

| Check | What is done | What must be seen | Writes down | The break |
|---|---|---|---|---|
| `test_session_file_holds_exactly_this[files for everyone off, client files off]` | The full set-up; the switch named by the variant is taken off; note the time, File › Save Session, note the time again | The session file holds the twelve keys of [Data] 4.1 and `_metadata`, and no other key, so none for sheet, row or column. The workbook, the notice and the folder stand there as full paths written with `/`; the six column choices, the subject and the Universal BCC are as set; `body_template` is the letter (compared as plain text, P12); `attachment_recursive` is true; in the first variant `enable_static_attachments` is false and `enable_dynamic_attachments` true, in the second the other way round; `selected_recipients` holds every row but 1 and 3; `selected_account` is `office@example.com`; `_metadata` holds only `saved_at`, which lies between the two times noted, and `version`, which is `config.APP_VERSION`. The line at the bottom says `Session saved` | feature F20; **pin** G23, Change 11 (met in passing: no key for sheet, row or column) | `ui/main_window.py:505`: other key. For the switches and the subfolder tick: `ui/main_window.py:502` to `:504`: always save what a new window has. For the pin: `ui/main_window.py:496`: save the name of the sheet as well |
| `test_restore_brings_back_the_whole_set_up[files for everyone off, client files off]` | The full set-up, the switch named by the variant taken off; open the Send tab and note its eight emails; restart with Yes; open the Send tab again | No box but the restore question. The whole set-up is as before. The Send tab holds the same eight emails, client by client: To, CC, BCC, subject, letter, file names (sorted) | feature F20, C12 | `ui/main_window.py:531`: leave out the BCC. Each of these must turn it red too: the columns (554), the first switch (547), the second switch (548), the subfolder tick (542) |
| `test_restore_question_always_says_custom_and_zero` | Office ready; Compose › Save As… under the name `Monthly GST`, which then stands in the Template box; six clients ticked; File › Save Session. The test then sets `saved_at` in the session file to two and a half hours ago, so that the time in the question does not depend on how long the test takes; `kill_and_restart("no")` (a normal close would write the time anew) | The question holds, each as a line of its own: `📁 File: clients_flow.xlsx`; `📝 Template: Custom`, although `Monthly GST` was chosen; `👥 Recipients: 0 selected`, although six were ticked; `🕐 Last saved: 2 hour(s) ago` | **pin** G21, not decided | Two, and each turns its own line red: `data/session_manager.py:149`: read the right key; `ui/main_window.py:506`: save the name of the chosen template as `template_name` |
| `test_restore_ticks_by_row_number` | Rows 0 and 2 ticked (Asha, Chandra); while the app still shows the old list, a new client is put on top in the workbook; restart with Yes; Send tab | Rows 0 and 2 are ticked, and the two emails are for the new client and for Bharat, who was row 1; there is none for Asha and none for Chandra. No box says so | **pin** G20, accepted | Two places, because the session holds no addresses: `ui/main_window.py:505`: save the addresses of the ticked rows as well; `:559`: tick the rows that hold them |
| `test_shorter_list_at_restore_keeps_ticks_nobody_can_see` | Rows 0 and 7 ticked; the last four clients are taken out of the workbook; restart with Yes; Send tab; File › Save Session | No box but the restore question. The Recipients tab says `2 of 4 recipients selected`, but only Asha's box is ticked, and hers is the only email (`Ready: 1 emails to send`). The saved session still holds the rows [0, 7] | **pin** G82, not decided (only its wrong count; the rest: 10.14) | `ui/main_window.py:559`: restore only rows that the list has |
| `test_restore_forgets_the_mailbox[session, profile]` | Two mailboxes, the second chosen. Session: restart with Yes, and look into the session file at once (from 1.1 on a Start saves the session, and with it the mailbox of that moment). Profile: Save Profile, choose the first mailbox, Load Profile, Yes. Then the Send tab; Start, Yes, to the end | The session file (`selected_account`), or the profile (`send`, `selected_account`), names the second mailbox; "Send from" shows `office@example.com (Office)`, and all eight emails are sent from that first mailbox. No box says so | **pin** G7: `session` Change 8, `profile` Change 4 | Session: `ui/tab_send.py:433`: once the box is filled, choose the mailbox the session names (at `ui/main_window.py:549` the box is still empty: a break there changes nothing). Profile: `ui/main_window.py:896`: choose the mailbox the profile names |
| `test_session_with_nobody_ticked_comes_back_with_everybody` | Nobody ticked; restart with Yes | All eight are ticked | **pin** G83, not decided | `ui/main_window.py:558`: also for an empty list |
| `test_answer_no_leaves_the_file_until_the_next_save[closing, automatic save]` | Restart with No; then close the window, or fire the auto-save | After No nothing is brought back, and the file still holds the list, the subject and the ticks; after the close, or after the auto-save, it holds the empty set-up: no list, subject, files, folder or ticks | **pin** G93, decided | `ui/main_window.py:678`: do not save an empty set-up. For the second variant `data/session_manager.py:340`: the same |
| `test_workbook_gone_at_restore_drops_columns_and_ticks[gone, cannot be opened]` | Office ready, with choices made by hand: CC = `Client Name`, Identifier 2 = `Client Name`, AND, only rows 0 and 2 ticked. The workbook is renamed; in the second variant a file with a few words of plain text is put in its place, under its name; restart with Yes; then Browse… to the renamed workbook; then fire the auto-save | Gone: box `Excel File Not Found` with the text of [Data] 6.3. Cannot be opened: box `Error Loading File` / `Error loading file: File is not a zip file`. Subject, letter, notice and folder are back, there is no list, nobody is ticked, and the line at the bottom says `Session restored`. After Browse the columns are the app's guess (To = `Email`, Identifier 1 = `Client Code`, nothing else, OR) and all eight are ticked, without a word. The auto-save writes this over the saved choices | **pin** G53, Change 11; `cannot be opened` also **pin** G130, not decided (met in passing: the text) | `ui/main_window.py:514`: keep the saved choices and apply them to the next list that arrives |
| `test_client_folder_gone_at_restore_is_not_mentioned` | The client folder is renamed; restart with Yes; Send tab; then fire the auto-save | The restore question is the only box. The eight clients and the notice are back, the Folder box is empty; every one of the eight emails holds the notice alone, and the tab says `✓ All have attachments`. After the auto-save the session file has forgotten the folder | **pin** G90, not decided; **pin** G41, not decided (met in passing: `✓ All have attachments`) | `ui/main_window.py:540`: say so. For the second pin: `ui/tab_send.py:482`: count only emails with a client file |
| `test_subfolder_tick_without_a_rescan_counts_after_the_next_load[session, profile]` | Office ready, so the client folder has been read without subfolders. `old/201_old.pdf` is put into it; a real click on "Include subfolders" (`click()`), no Rescan; wait until no folder is being read; Send tab. Then, session: restart with Yes; profile: Save Profile, Load Profile, Yes. Send tab again | Before: the box is ticked, but row 0 gets only the notice and `201_GSTR3B.pdf`. After: the box is still ticked, and row 0 gets `201_old.pdf` as well. Nobody has changed the set-up in between, and no box speaks of the third file | **pin** G17, not decided (its second half; the first is `test_subfolder_tick_counts_only_after_rescan` in 10.9) | `ui/tab_attachments.py:512`: save whether the folder was read with subfolders, not whether the box is ticked |
| `test_empty_app_is_offered_for_restore` | An empty window, in which nothing is done; restart with No | The restore question comes, with no file name behind `📁 File: ` | **pin** G115, not decided | `data/session_manager.py:121`: ignore the editor's style text |
| `test_auto_save_every_three_minutes_but_not_during_a_run` | Office ready. Look at the timer; with no session file yet, fire it. Start, Yes, park at pause 2; only there delete the session file, and fire the timer again. Release, to the end; delete the session file if there is one; close the window normally | The timer is running and repeats every 180 000 ms. The first firing writes the session file. The firing during the run writes none. The closing writes it. (The file is deleted at the hold and not before the Start, because from 1.1 on the Start itself saves the session. Closing during a run: `test_closing_during_a_run` in 10.4) | R39 | `data/session_manager.py:336`: do not pause; and, separately, `:322`: the timer is joined to nothing; and, separately, `ui/main_window.py:678`: do not save at the close |
| `test_new_session_clears_the_first_four_tabs[yes, no]` | Office ready, with a Universal BCC, CC, AND and "Include subfolders"; File › Save Session; the Send tab in front; File › New Session | The question `New Session?` comes. Yes: no list, subject, letter, Universal BCC, files for everyone, folder or ticks are left, and the Recipients tab says `No data loaded`; the first tab is in front; the line at the bottom says `New session started`. (What becomes of the session file, and that the question does not say it: the next row.) No: the whole set-up, the tab in front and the session file are as before | feature F20 | `ui/main_window.py:632`: leave the list. For No: `ui/main_window.py:625`: go on whatever the answer |
| `test_save_session_is_no_separate_copy[new session, next save]` | Office ready; File › Save Session. Then File › New Session, Yes; or Browse… to the other list, and fire the auto-save. Then look which files the folder `sessions` of the data folder holds | New session: the question says only `This will clear all current data. Continue?`, and afterwards the folder holds no file: the saved session is gone. Next save: the folder holds one file, `current_session.json`, and that names the other list; no box came but the file window | **pin** G161, not decided | New session: `ui/main_window.py:626`: keep the file. Next save: `ui/main_window.py:644`: let Save Session write a second file of its own as well |
| `test_refresh_ticks_everyone_again` | Rows 0 and 2 ticked, the file unchanged; Refresh | All eight are ticked; `Refreshed — 8 rows reloaded from file` | **pin** G19, Change 2 | `ui/main_window.py:340`: keep the ticks |
| `test_search_text_decides_who_is_ticked_after_a_reload[refresh, another list]` | The flow list. Refresh: nobody ticked, then `asha` typed into the search box of the Recipients tab; when only Asha is shown, Refresh. Another list: everyone ticked, then `jaya` typed; when no row is shown, Browse… to the other list; Send tab; at last the search box is emptied | Refresh: only Asha is ticked. Another list: all five clients are loaded (`Loaded 5 rows from Excel`), but only Jaya is shown and ticked (`1 of 5 selected (showing 1)`), and the Send tab holds one email, to `jaya@example.org`. With the box emptied all five are shown, the other four without a tick. No box | **pin** G55: `refresh` Change 2, `another list` not decided | `ui/tab_recipients.py:296`: tick every row |
| `test_saved_list_ticks_every_row_with_that_address` | A list of three clients; the first two share an address (the second time written with a capital and a space at the end). Only the first is ticked; Save Selection… as `Demand notices`; then only the third is ticked; choose the saved list, Load | The first two are ticked, the third is not. No box. The Saved Lists box still says `Demand notices (1)`, the line below `2 of 3 recipients selected` | **pin** G56, decided | `data/recipient_lists.py:185`: tick only the first row with the address (the codes cannot be compared: the list file does not hold them) |
| `test_saved_list_looks_at_the_whole_to_cell` | A list of two clients; the To cell of the first holds two addresses, `asha@example.com; asha.two@example.com`. Only the first is ticked; Save Selection… as `Pairs`. In the workbook the two addresses of that cell change places (`edit_workbook`); nobody is ticked at the Refresh, everyone after it; choose the saved list, Load | Nobody is ticked. Box `Partial Load` / `1 saved recipient(s) are not in the current Excel data and were skipped:`, an empty line, `• asha@example.com; asha.two@example.com` | C9 with R2: a limit of today, no pin (a client is found again only by the whole text of the To cell, and the box names the one who is left out) | `data/recipient_lists.py:175` and `:182`: compare the addresses one by one, in any order |
| `test_old_list_without_addresses_ticks_by_row_number` | Put a list file as the app wrote it before 5 July 2026 into the data folder: the keys of [Data] 4.3 without `recipient_emails`, rows [0, 2, 9]; restart with No (the Saved Lists box is filled when a window is built). A new client is put on top in the flow list's workbook; load it; untick everyone; choose the saved list, Load | Rows 0 and 2 are ticked: the new client and Bharat. Row 9, which does not exist, is left out. No box | **pin** G57, decided | `data/recipient_lists.py:168`: refuse it |
| `test_names_that_share_one_file[template-a sign, template-50 characters, saved list-a sign, saved list-50 characters]` | Save one under the first name, another under the second. A sign: `GST/Reminder`, then `GSTReminder`. 50 characters: two names that are alike in their first 50 characters and differ after them | One file, named by the letters, digits, spaces, `-` and `_` of the name, cut at 50 characters. The second time the question `Overwrite?` comes, with `Template '…' already exists. Overwrite?` or `List '…' already exists. Overwrite?`; it names the new name, not the one that will be lost. After Yes the file holds the second one, and the first name has gone from the box | R21; **pin** G105 (template), G106 (saved list), decided | `data/template_storage.py:50` and `data/recipient_lists.py:50`: put `_` for a character that is not kept; `:51` in both: cut at 60. (Keeping the slash only makes the save fail: red for another reason) |
| `test_template_save_load_delete` | A first subject, letter and Universal BCC; Save As… under the name `Monthly GST`. All three are changed; Load. Then Delete, Yes | The texts of [Tabs] 4.7. After Save As the folder `templates` holds one file, `Monthly GST.json`, with the first subject and letter, and the Template box shows the name. Load puts the first subject and letter back at once, and the Universal BCC stays the second one. After Delete the file is gone, the Template box offers and shows only `-- New Template --`, and the letter on the screen stays as it was | feature F8 | `ui/tab_compose.py:203`: do not set the letter; and, separately, at the same place: empty the Universal BCC as well; and, separately, `data/template_storage.py:160`: say that it is deleted, but keep the file |
| `test_text_file_is_imported[UTF-8, UTF-8 with BOM, Windows, Latin-1]` | Import File… on the Compose tab with a made-up `.txt` saved in that encoding: `Dear Müller – 50 €`, a line `second line`, an empty line, `Regards`; `Import Content`, Yes. For Latin-1 the first line is `Dear Müller`, the byte `0x90`, which the Windows encoding does not know, and `50` | The letter holds these three lines and nothing of the letter before; the line at the bottom says `Content imported`. UTF-8 with BOM: an invisible sign (`U+FEFF`) stands in front of `Dear`. Latin-1: the odd byte comes in as an invisible sign, without an error | feature F7; second variant **pin** G96 (its text-file half: your answer BH23 speaks of Word's tables only), not decided | `ui/tab_compose.py:528`: try `utf-8-sig` first (second variant); leave out `cp1252` (third) or `latin-1` (fourth); leave out both kinds of UTF-8 (first and second) |
| `test_picture_in_the_letter_is_kept[session, profile, template]` | A small picture made by the test is put into the letter with the editor's Image › From File…. Session: restart with Yes. Profile: Save Profile, another letter, Load Profile, Yes. Template: Save As…, another letter, Load. Then one client ticked; Send tab; Start, Yes, to the end | The email shows the picture through `cid:`, and the bytes handed over are those of the picture | feature F8, feature F20, feature F21 | `ui/components/rich_text_editor.py:432`: take the pictures out of the letter |
| `test_profile_round_trip` | The full set-up, files for everyone off. For a moment everyone is ticked: Send tab, note its ten emails, each with its row number. Then rows 1 and 3 are unticked again; Save Profile, the time noted before and after it. Then change everything: `ready_to_send("other")`, another Universal BCC, files for everyone on, client files off, and look that every part of `.set_up()` now differs. Load Profile, Yes; Send tab | The profile has the layout of [Data] 4.6 with these values and no other key, so none for ticks, sheet, row or column; `_profile_metadata` holds `version`, which is `config.APP_VERSION`, `created_at`, which lies between the two times noted, and `description` `Email Tool Profile`. Boxes: `Profile Saved`; `Load Profile?` with the file's name and `This will replace your current settings.`; `Profile Loaded` / `Profile loaded successfully!`. The whole set-up is back, except that all ten clients are ticked. The Send tab holds exactly ten emails, rows 0 to 9 in this order, and each is, field by field, the one noted for its row (file names sorted) | feature F21; **pin** G23, Change 11 (met in passing: no key for sheet, row or column) | `ui/main_window.py:861`: leave out the BCC. Each of these must turn it red too: CC, BCC and Identifier 2 (`:840`), the switches (`:894`), the subfolder tick (`:883`). For the pin: `:713`: save the name of the sheet as well |
| `test_profile_keeps_earlier_files_and_folder[none given, all missing]` | Office ready with the flow campaign. A profile for the next month: another workbook with the same eight clients, the other letter, and either no files and no folder, or a notice and a folder that do not exist; Load Profile, Yes; Send tab; Start, Yes, to the end | None given: only `Load Profile?` and `Profile Loaded`. All missing: between these two also `Some Attachments Missing` / `1 static attachment(s) were not found and will be skipped.` and `Attachment Folder Not Found` / `The attachment folder was not found:` with the folder. Both times `Profile loaded successfully!`; the old notice and the old folder are still there, and each of the eight clients is handed the new letter with the old notice and its own old file | **pin** G22, Change 4 | `ui/main_window.py:869`: always replace |
| `test_one_of_two_files_for_everyone_is_gone[session, profile]` | Office ready, but the files for everyone are `Keep.pdf` and `Gone.pdf`, in this order. Session: `Gone.pdf` is deleted; restart with Yes. Profile: Save Profile; `Gone.pdf` is deleted; the notice alone becomes the file for everyone; Load Profile, Yes. Then the Send tab | Session: no box but the restore question. Both files are back in the list in the old order, the line of `Gone.pdf` in red (`foreground()`), and every email holds both and then the client's own file. Profile: between `Load Profile?` and `Profile Loaded` comes `Some Attachments Missing` / `1 static attachment(s) were not found and will be skipped.`, which does not name the file. The notice is gone from the list; every email holds `Keep.pdf` and then the client's own file | **pin**: `session` G90, not decided; `profile` G22, Change 4 (met in passing: the box does not name the missing file) | Session: `ui/main_window.py:536`: take only files that are there. Profile: `ui/main_window.py:869`: replace the files only when every file of the profile is there |
| `test_profile_without_its_workbook_keeps_the_old_list[gone, cannot be opened, not named]` | Office ready, rows 0 and 2 ticked; a profile with the other letter whose workbook is gone, is a file with a few words of plain text (`damaged.xlsx`), or is not named; Load Profile, Yes; Send tab; Start, Yes, to the end | After `Load Profile?` come: gone, `Excel File Not Found` with the text of the profile ([Window] 2.2), then `Profile Loaded`; cannot be opened, `Profile Loaded`, then `Error Loading File` / `Error loading file: File is not a zip file`; not named, only `Profile Loaded`. Each time it says `Profile loaded successfully!`, and the new letter is handed to the two flow clients who were ticked | **pin** G77: `gone` and `cannot be opened` Change 4, `not named` Change 4 (open question); `cannot be opened` also **pin** G130, not decided (met in passing: the text) | `ui/main_window.py:835`: clear the list and the ticks first (at 848 only the first variant turns red) |
| `test_profile_with_its_workbook_gone_loses_its_columns` | An empty window; a profile with CC = `CC`, BCC = `BCC`, Identifier 1 = `Return Type`, Identifier 2 = `Client Code`, AND, the golden letter and folder, whose workbook is gone; Load Profile, Yes; the golden list is then put at that place and chosen with Browse…; Send tab | Boxes `Excel File Not Found`, then `Profile Loaded`. After Browse the columns are the app's guess (To = `Email`, Identifier 1 = `Client Code`, nothing else, OR), without a word: Asha's email also holds a file that AND would have kept out, and Bharat's has no CC | **pin** G53, Change 11; **pin** G77, Change 4 (met in passing: the rest of the profile is taken over all the same, and it says `Profile Loaded`) | `ui/main_window.py:848`: keep the profile's choices for the next list that arrives. For the second pin, at the same place: stop after the box and change nothing |
| `test_profile_for_the_list_on_screen_ticks_everyone` | Rows 0 to 2 ticked; a profile naming the same workbook | All eight are ticked; neither box says so | **pin** G164, not decided | `ui/main_window.py:340`: keep the ticks |
| `test_files_that_are_no_profile[other json, broken json]` | Office ready, rows 0 and 2 ticked; Load Profile (`answer=None`) with a file that holds only `{}`, which is good JSON without either of the two keys the app looks for (a file with the key `excel` counts as a profile: tried); or with a file that holds only `{` | `Invalid Profile` / `This file does not appear to be a valid email profile.`; or `Load Error` / `Invalid JSON file:` and on the next line Python's own words for the fault (the check takes them from its own `json.loads("{")`). No question comes, and the whole set-up is as before | feature F21 | First `ui/main_window.py:792`: accept it; second `ui/main_window.py:819`: no box |
| `test_profile_that_breaks_off_leaves_half_of_itself` | Office ready; a copy of `audit.json` (9.2) with `null` in the place of its part `attachments`, as after a change by hand; the menu entry Load Profile… itself, with its boxes announced by the check (`.load_profile` would announce `Profile Loaded`), Yes; Send tab | After `Load Profile?` comes `Load Error` / `Could not load profile:` with Python's own words on the next line, and no `Profile Loaded`. Yet half of the profile is in place: the five clients of the other list, all ticked, and the other letter. The old notice and the old client folder have stayed: each of the five has an email with the other letter, `Office_Notice.pdf` and no file of its own | **pin** G202, not decided | `ui/main_window.py:834`: look at every part of the profile before anything is changed |
| `test_answer_no_changes_nothing[load profile, replace template, replace saved list, delete template, delete saved list]` | Save a template and a saved list; then change the letter and the ticks; then one of the five steps, answered No: Load Profile, Save As… and Save Selection… under the same name, Delete of the template, Delete of the saved list | The whole set-up is as before the step, and the folders `templates` and `recipient_lists` of the data folder have the same fingerprint | feature F8, feature F14, feature F21 | Go on whatever the answer: `ui/main_window.py:809`, `ui/tab_compose.py:244`, `ui/tab_recipients.py:210`, `ui/tab_compose.py:273`, `ui/tab_recipients.py:247` (one for each variant) |
| `test_two_preference_writers_keep_each_others_keys` | With the app started, so that its data folder exists (where it does not, neither way of saving makes it, and the preference is lost: `save_preference` says nothing, the theme manager's own save prints `Warning: Could not save theme preference: …`): `save_preference("last_dir/excel", "C:/one")`; then the theme manager's own save of `dark`; then `save_preference("last_dir/excel", "C:/two")` | After the second step and after the third both keys are there, each with its newest value | T5 | `utils/theme_manager.py:66`: start from an empty file; and, separately, `utils/file_utils.py:48`: the same |
| `test_window_size_and_last_folders_are_remembered` | Resize the window, which opens at 1100 x 750, to 1000 x 700; Browse… to the flow list, Browse… to its client folder; restart with No; click both Browse… buttons again and cancel | The new window is 1000 x 700; its smallest size is 900 x 600 (R44). The choosers open where they were used last: `Select Excel File` in the folder of the workbook, `Select Attachments Folder` in the client folder itself (the `text` the guard notes, 8.3) | feature F22, R44 | `ui/main_window.py:73`: do not read it. For the folders: `ui/components/dialogs.py:113`: start nowhere |
| `test_app_data_lies_beside_the_code` | The app's own `config.py` is run once more as a module of another name (`importlib.util.spec_from_file_location("config_as_shipped", …)`, never entered in `sys.modules`), because the fence has moved the names of the real one (F2). Running it creates nothing | As shipped, the seven names of F2 are the folder `.app_data` beside `config.py` and, in it, `templates`, `sessions`, `logs`, `recipient_lists`, `checkpoints` and `preferences.json`. So all PCs that start the app from the one folder on the server share one session, one progress file and one log | R42; **pin** G24, Change 9; **pin** G36, Change 9 | `config.py:24`: a folder on the computer itself (`C:/Users/Public/Advanced Email Tool`) |
| `test_two_windows_on_one_data_folder_share_everything` | Office ready, File › Save Session; Start, Yes, park at pause 2. A second driver on the same data folder, like a second window on the same PC: `ready_to_send()`; there tick only row 0, fire the auto-save, and look at the session file. Then, still there, tick everyone, Send tab, Resume Previous, to the end; then let the first run go on to its end | The second window shows Resume Previous and `⚠ Found incomplete session: 2/8 sent`, although that run is the first window's and still going. Its auto-save replaces the first window's session (ticks [0] instead of all eight). Its Resume hands rows 2 to 7, and the first run hands them once more: 14 emails, rows 0 and 1 once, the others twice | **pin** G24, not decided (two windows on one PC: Change 9 gives each PC a folder of its own, not each window. Today two PCs do the same to each other: the row above) | `ui/tab_send.py:464`: compare who started the run; and, separately, `data/session_manager.py:36`: a file of its own for a second window |

### 10.11 Part E: your two tools

**T7, `tests/test_office_pc_smoke.py`.** One check, `test_one_made_up_email_opens_in_the_real_outlook`
(marker `office_pc`). It is skipped unless the switch of P18 is set, and then says: `T7 opens one
email in the real Outlook. Start it with tests\manual\Run T7.bat`. With the switch it takes the
steps below, inside `with real_outlook():` (F13). They stand in a function of their own,
`open_one_made_up_email()`, which takes the `monkeypatch` of its test, and go through the app's own code:

1. First of all it wraps whatever `EnsureDispatch` and `Dispatch` hand out for a name, and every email made through
   it by `CreateItem` (what pywin32 itself passes through `Dispatch` stays untouched), so that no such email can be sent: `Send` raises an error with T7's own words, also when the app itself asks for it. The wrap is set
   through that `monkeypatch`, never by plain assignment: the look-alikes are the same for the whole run, and no later
   check could send an email any more (a checker's trial).
2. It connects (`OutlookSender.initialize()`) and prints every mailbox found (there must be at least one).
3. It puts one email together, to `nobody@example.com`, subject `TEST - please close without sending`, with a
   short letter that says what should be seen, one inline picture (a small blue square) and one made-up
   attachment, and hands it over with `send_email(email, display_only=True)`, which must answer `(True, "Email
   displayed in Outlook")`. It never calls `send_email` without `display_only=True`.
4. That answer is not enough: a picture that could not be put in, or a mailbox that could not be set, is only
   a warning in the app's log (tried). So T7 also checks that the app's log of this run holds no warning
   and no error.

In the window Outlook has opened you look at four things: the mailbox it goes from, the address, the blue
square inside the letter, and the attached file. Then you close it with the X and do not save it. T7 cannot
stop a click on Send there, but the address ends in `example.com`, which no mail can reach (P29). Before your
sitting these steps are tried against the pretend Outlook, with the switch off
(`test_t7_opens_one_email_and_can_send_none`).

**`tests/manual/Run T7.bat`** holds exactly these lines, comments and `@echo off` aside: `setlocal` (the
switch ends with the file); `set "AET_REAL_OUTLOOK_SMOKE=1"`; `cd /d "%~dp0..\.."`; `py -3.14 -B -m pytest
tests/test_office_pc_smoke.py -s`; `pause`. You start it in the second working copy,
`C:\Apps-dev\advanced_email_tool`. In your usual project folder it refuses and says why (F1).

**The practice window, `tests/manual/practice_window.py`** (started by `tests/manual/Practice
Window.bat`: `pyw -3.14 -B`, no black window). You start it in the second working copy too. It does what
`main.py` does ([Window] 6.6), but as soon as its `QApplication` stands, and before it touches anything of the app,
it calls `apply_practice_fence()`, the one place that asks for the refusal of F1. The `QApplication` comes first,
because that call loads the app (16.4, point 63), and because the refusal is shown in a box: without a `QApplication`
either can end the program without a word (tried). The window takes the one that is there and makes one only where
there is none: some checks call the same function inside the run, and a second one ends that run (16.4, ruling 11). At
its very top the file puts the project folder and `tests/` on its import path, found from its own place: neither a
double-click nor a small copy does that for it (16.4, ruling 13). `Practice Window.bat` holds one line, comments and
`@echo off` aside:
`start "" /D "%~dp0..\.." pyw -3.14 -B "%~dp0practice_window.py"`. Because there is no black window, that
refusal, and every error before the window is up, is shown in a message box, `Practice window`: what is
wrong, and which folder to use. With `--check` nobody is there to click a box away: the same text is printed.
The exit code is 4 for the refusal of F1 and 1 for any other error.

- Its data (`data`) and its made-up office (`office`, Section 9) lie in one folder, `%TEMP%\Advanced Email
  Tool practice`, which **stays between two starts**, because some stories need closing and opening the app
  (1.2). The office is written only where a file is not there yet, so a workbook you changed, or have open
  in Excel, is left alone. A button "Start afresh next time" empties this one folder at the next start. The window does not start when that folder,
  or `data` or `office` in it, is only a link to another place (Codex, finding 2). The code
  asks `tempfile.gettempdir()` for the place, never the variable `%TEMP%`: inside a run the fence moves only the
  first (F10), and the checks that build the window there would otherwise use your own practice folder.
- The title is `PRACTICE - nothing is sent - Advanced Email Tool v` with the app's version behind it
  (`config.APP_VERSION`, today 1.8.0).
- A small second window, "Practice switches", has: a list of the clients whose email shall fail (ticks);
  a tick "The save of progress fails"; a tick "Outlook cannot be reached"; the list of what the pretend
  Outlook has taken or refused so far (the time it came into the list, to, subject, files, and `sent`,
  `displayed` or `refused`); and the folder with the made-up workbooks, to copy. The tick "Outlook cannot be
  reached" is kept for the next start, because the window connects as it opens, before anybody could set it
  (tried). In a window that is connected already it makes every further email fail. Closing the main
  window ends the program, and this small window with it.
- Message boxes, file windows, Explorer (Open File Location), a link clicked in Preview (it opens your browser) and
  the pause between emails are the real ones. The file windows open in the made-up office at first. What you choose
  in them yourself is read or written there, as in the real app, so choose only made-up files. A slip would send
  nothing: the app reads a workbook from a copy in memory (R9), and Windows asks before it replaces a file you have
  picked.
- What the writer has decided on top of this (the file `for_the_next_start.json`, the words beside "Start afresh next
  time", the box when something in the folder is in use, the greyed-out X, one line for each To line) stands in 16.15.
- `practice_window.py --check` builds both windows off-screen, prints one line of JSON (`data_folder`,
  `current_folder`, `title`, `outlook_is_pretend`, `switches`) and ends. It asks nothing, connects to nothing
  and closes no window, so neither a session nor a window size is saved; like every start it writes the missing
  files of the made-up office and the app's log. It finds out about Outlook by looking at the
  loaded module `win32com.client`, never by connecting: with the fence left out, connecting would start the
  real Outlook. The checks below use it, with a `TEMP` of their own, so that your practice folder is never
  touched.

`tests/test_safety_net_tools.py`:

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_t7_is_skipped_and_says_why` | A run without the switch, with `-m office_pc`, in a small copy whose only test file is T7's own, as it stands in the project (its text is read and handed to `SmallCopy.make`) | One skipped, none passed, with the sentence above | Take the skip out (it then fails: without the switch `real_outlook()` refuses) |
| `test_t7_opens_one_email_and_can_send_none[EnsureDispatch works, only Dispatch works]` | T7's own steps, `open_one_made_up_email()`, are run with the switch off and the pretend Outlook of 8.4 in the gate; in the second variant this pretend refuses the word `EnsureDispatch` at every attempt to connect (a `connect` of the check's own), so that the app falls back on `Dispatch`, as with a damaged pywin32. Then, while T7's refusal is still in place, a new `OutlookSender` connects and is asked to send another email (`send_email(email)` without `display_only`). Each variant once more with a pretend that refuses the picture, and with one that refuses the mailbox, each time with an app log that is still empty (the refused second email has left an error line in it, `core/outlook_sender.py:367`, and T7 would fail for that line alone) | The mailbox was printed; exactly one email was displayed and none sent: to `nobody@example.com`, subject `TEST - please close without sending`, the picture first (with its content id) and then the made-up file, from the pretend's mailbox; the second email is refused with T7's own words, and still nothing was sent. With the picture or the mailbox refused, T7 fails, because the app's log holds a warning | Take T7's refusal of `Send` out; separately, wrap only what `EnsureDispatch` hands out (red in the second variant); separately, `core/outlook_sender.py:360`: call `mail.Send()` in display mode; separately, do not look into the app's log |
| `test_start_files_hold_exactly_these_lines[Run T7, Practice Window]` | Read `Run T7.bat`, and `Practice Window.bat`, comments and `@echo off` aside | Run T7: exactly these five lines, in this order: `setlocal`; `set "AET_REAL_OUTLOOK_SMOKE=1"`; `cd /d "%~dp0..\.."`; `py -3.14 -B -m pytest tests/test_office_pc_smoke.py -s`; `pause`. Practice Window: exactly one line, `start "" /D "%~dp0..\.." pyw -3.14 -B "%~dp0practice_window.py"` | Run T7: add a second test file; separately, take `setlocal` out (the switch would then stay on in a command window the file was started from). Practice Window: leave one of the two `..` out |
| `test_practice_window_starts_fenced` | `practice_window.py --check` as a program of its own, in a small copy that also holds `tests/manual/practice_window.py`, with `TEMP` pointing beside the copy (8.8), so that the author's own practice folder is never touched | Exit code 0 and one line of JSON: the data folder lies in `<TEMP>\Advanced Email Tool practice` and holds `logs\app.log` and no other file (no session, no window size); the current folder is the made-up office beside it, with `clients_flow.xlsx` in it; Outlook is the pretend one (`--check` looks at the loaded module and never connects to find out); the title is `PRACTICE - nothing is sent - Advanced Email Tool v` and `config.APP_VERSION`; the copy holds no new file and no `.app_data` | In `practice_window.py` call only `install_outlook_stand_ins()` in the place of `apply_practice_fence()`. (With neither of them the program stops at a missing name, which proves nothing.) Separately, let `--check` close the main window; separately, leave the current folder as it is |
| `test_practice_window_refuses_beside_a_data_folder` | The same in a small copy with a made-up `.app_data` | Exit code 4 and the refusal, printed, naming that folder and the second working copy; no line of JSON, so no window was built; the made-up folder has the same fingerprint, and nothing was written into `TEMP` | Leave F1 out of `apply_practice_fence()` (the launcher must not ask a second time itself: with two calls, leaving out one is not noticed); separately, show the refusal in a box with `--check` too (off-screen the program then dies) |
| `test_practice_window_says_in_a_box_why_it_does_not_start[a data folder, another error]` | Inside this run: the start function of `practice_window.py` without `--check`, while the refusal of F1, or the installing of the stand-ins, is made to raise `made-up reason`. In the first variant once more as a program of its own, in a small copy with a made-up `.app_data` (`run_program("-c", …)`): a few lines put a `DialogGuard` in place there and call the same function | One box of kind `critical`, `Practice window` / `made-up reason`; the exit code is 4, or 1; no practice folder was made. As a program: one such box with the refusal of F1, exit code 4, and a `QApplication` was there when the box came | Show no box; separately, show one only for the refusal of F1 (red in the second variant); separately, make the `QApplication` only after the call of `apply_practice_fence()` (red as a program alone: inside this run there always is one). Without a box a double-click would simply do nothing |
| `test_practice_folder_stays_and_starts_afresh_when_asked` | `--check` three times in one small copy. After the first start one cell of `clients_flow.xlsx` in the practice office is changed and saved (`B2`), and `Office_Notice.pdf` is deleted. Before the third the button "Start afresh next time" is clicked, in a practice window built inside this run on the same folder; its log is then closed (`reset_app_logger()`), and the check goes back to the folder it came from (`os.chdir`; the window has made the made-up office its current folder), because Windows lets go neither of an open file nor of a folder in which a program stands (tried). A file that is not ours lies beside the practice folder | After the second start the changed workbook is byte for byte as it was left, and the notice is there again; the click alone changes nothing. After the third start `B2` says `Asha Traders` again, and the file beside the folder is untouched | Write the office anew at every start (`keep` left out); separately, empty the folder at every start, or never; separately, join the button to nothing |
| `test_practice_switches_do_what_they_say[client fails, save fails, no outlook]` | Inside this run: build the practice window with a temporary folder, the pause between emails replaced for the test (P8) and the app's save function put back at its end; use each switch; make runs of three of the flow clients, with the notice attached | Client fails: with Bharat ticked the box is `Complete with Errors`, and the Send tab's list says `✗ Failed: bharat@example.com - Error: made-up refusal`; with the tick taken away a run in Preview mode is `Complete`. The list of the switches window then holds six lines, each with a time, the address, the subject and `Office_Notice.pdf`: `sent`, `refused`, `sent`, then three times `displayed`. Save fails: after a run that was recorded the tick goes on, and a second run leaves the progress file byte for byte as it was, while a session can still be saved; with the tick off a third run changes the file; `save fails` is a **pin**: G71, 1.3 (met in passing: the second run goes on to its end although nothing of it is saved). No outlook: the tick is set, and the window is built once more on the same folder, as at the next start: the tick is on, the connection is refused and Start stays off; with the tick off Refresh connects, and at one more start the tick is off. The gate has noted no breach | Connect the switch to nothing (each of the three); separately, do not keep the tick for the next start; separately, call a displayed email `sent` |
| `test_practice_ends_with_its_main_window` | Inside this run, off-screen: both windows are shown and Qt's own loop is started (`exec_()`), which the check would end with another code 5 seconds (`WAIT_SECONDS`) after both windows are shown; the main window is closed | The loop ends by itself with 0, although the small window was still open; the session has been saved, as in the real app. (No window of an earlier test may still be shown, or the loop goes on: `.finish()` hides them, 8.6) | Let the small window keep the program going (leave `WA_QuitOnClose` on): it would run on unseen and hold its log, and "Start afresh" would fail |

### 10.12 Nothing left out

**Contracts.** Every contract C1 to C14 has a check that can fail:

| Contract | Its checks |
|---|---|
| C1 | `test_c1_…`, `test_client_file_gone_since_the_read_holds_its_email_back`; the two of `test_outlook_sender_attachments.py` |
| C2 | `test_c2_…`; the three of `test_excel_handler.py` |
| C3 | `test_c3_…`, `test_run_continued_after_a_restart`, `test_cancel_while_an_email_is_going_out`, `test_two_clients_with_one_address_…`, `test_only_ticked_clients_get_an_email`, `test_client_left_by_a_cancelled_retry_stays_on_offer`, `test_only_who_failed_again_is_retried_a_second_time`; `test_checkpoint.py`, `test_tab_send_resume.py`. Where today's app does not keep it: G43, G44, G45, G71, G145 in 10.5, and `test_email_in_hand_when_the_app_dies_goes_out_twice` in 10.4 |
| C4 | `test_c4_…`. Resume and Retry do not ask: G2 in 10.5 |
| C5 | `test_standard_start_cancelled`, `test_cancel_while_an_email_is_going_out`, `test_client_left_by_a_cancelled_retry_…`, `test_waiting_clients_can_be_resumed_after_a_look_at_another_list`; the corrected `test_cancel_lands_…` (10.13); `test_cancel_takes_effect_without_confirmation_dialog` |
| C6 | `test_standard_start_stopped`; `test_circuit_breaker_…`, `test_successes_reset_…` |
| C7 | `test_c7_…`, `test_golden_emails`, 10.9. Not kept after a Rescan: G14 in 10.9 |
| C8 | `test_c8_…`; the corrected `test_save_session_is_atomic_…` (10.13). Not kept for the theme choice, which stands in the preferences too: G109 in 10.7 |
| C9 | `test_c9_…`; the six of `test_recipient_lists.py`. Its limit: `test_saved_list_looks_at_the_whole_to_cell` in 10.10 |
| C10 | `test_c10_…`; `test_validation_covers_all_rows_not_just_preview` |
| C11 | `test_c11_…` (the folder and the run had none), `test_tab_is_greyed_out_while_a_list_is_loading`; that every thread prepares itself for Outlook the fence asks in every check (16.8, point 111); `test_tab_excel_async_load.py`, `test_tab_send_startup.py` |
| C12 | `test_c12_…`; `test_tab_excel_mapping.py`. Its limit: G23 in 10.8 |
| C13 | `test_c13_…`; `test_recipient_selection.py`. Refresh: G19 in 10.10 |
| C14 | `test_c14_…`, `test_test_email_that_does_not_go_out`, `test_test_email_leaves_a_stopped_run_alone`; the two of `test_tab_send_test_email.py` |

**Rules.**

| Rules | Written down in |
|---|---|
| R1 to R4 | `test_validate_emails_button`, `test_c10_…` |
| R5, R6, R16 to R20 | `test_golden_emails`; R5 also `test_headings_that_differ_only_in_capitals`; R6 also `test_universal_bcc_with_two_addresses` |
| R7 | `test_c14_…` |
| R8 to R14 | 10.8, and of its further checks (16.12) above all `test_every_word_of_the_guess_counts_in_its_order` (R14) and `test_refresh_reads_the_same_sheet_from_the_same_start` (R10, R13). That the workbook is read from a copy in memory (R9): `test_c2_…` and `test_excel_handler.py` |
| R15 | `test_c10_…` |
| R21 | `test_names_that_share_one_file` |
| R22, R23, R25 | 10.9, `test_golden_emails`, `test_c7_…`; as Preview shows them: `test_preview_shows_neither_cc_nor_bcc`, `test_c7_…` |
| R24 | `test_subfolders_only_when_ticked`, `test_folder_read_that_breaks_off_looks_complete`, `test_file_added_after_the_read_needs_a_rescan`, `test_another_folder_takes_the_place_of_the_first` |
| R26 | `test_size_warnings`, `test_size_warning_shows_when_attachments_exceed_limit` |
| R27 | `test_c1_…` |
| R29 to R36 | 10.4, 10.5, `test_c4_…`; R30 also `test_pause_lasts_as_long_as_the_delay_says` |
| R37 | `test_each_outlook_error_leads_to_its_advice`; `test_friendly_send_error_maps_common_com_failures` |
| R38 | `test_new_outlook_is_found_out` (how it finds out, with stand-ins for the list of programs and the registry), `test_new_outlook_is_explained` (what the app then says) |
| R39 to R42, R44 | 10.10, `test_c8_…`, the fence; for the files R41 leaves out, templates and the theme, `test_save_cut_off_half_way_destroys_the_earlier_file` |
| R28 | `test_client_folder_with_a_long_path` |
| R43, R45, R46 | Not written down: see 10.14 |

**The approved tests.** Every point of T1 to T7 (Decisions Log, Session 0; [Tabs] 1.1) has its row: T1 in
10.7, T2 in 10.6, T3 in 10.8, T4 in 10.9, T5 in 10.10, T7 in 10.11. The point that T3 and T5 share, the
sheet that a restore forgets (G23), is `test_sheet_chosen_by_hand_is_forgotten` in 10.8. T6 stands in 10.4
(G6, G7) and, because they belong to the first repair, in 10.5 (G1, G2, G3, G5; P16).

**The edge cases of the Brief, Section 6 ("must handle").** Each has a check above, or one of the existing tests:
the search box and the Select buttons in `test_recipient_table.py`, Rescan in `test_attachment_matcher.py`, a fresh
Outlook connection for each thread in `test_outlook_thread_safety.py` (the online line, the list of mailboxes) and
`test_c11_…` (every email). A locked workbook is a variant of `test_file_that_cannot_be_loaded`, a report that is
open in Excel one of `test_match_report`, and the letter's own style lines are looked at in `test_golden_emails`.
Paths over 240 characters stand in `test_client_folder_with_a_long_path`, text files in the four encodings in
`test_text_file_is_imported`.

**Further checks.** The writers have added 107 checks to the rows of 10.3 to 10.11, where sound behaviour or a known fault
stood under no row; 16.7, 16.9, 16.10 and 16.12 to 16.15 name them. Feature F4, the blank template, had no row at all.

### 10.13 The four existing tests that are corrected (P17)

Each keeps its name, its purpose and every assertion it has. Only what is named here is added or changed.

| Test | Part | The change | The break that must now turn it red |
|---|---|---|---|
| `test_tab_send_startup.py::test_failed_init_keeps_start_disabled_and_refresh_reconnects` | A | Before Refresh it also waits until the first attempt's thread has ended (`tab._init_worker.isFinished()`), not only for the label; and as its last step until the second attempt's thread has ended (`assert tab._init_worker.wait(5000)`), so that none of it is left for the next test | `ui/tab_send.py:414`: Refresh does not connect again (this turns the old test red too). What shows the correction: `ui/tab_send.py:128`, a pause of 0.3 seconds after `self.done.emit(...)`: the old test is red with it (`Timed out waiting for: reconnect`), the corrected one must stay green; without its last step the second thread still ran at the end of the test (tried) |
| `test_tab_send_test_email.py::test_test_send_runs_off_the_ui_thread` | A | Straight after the worker's thread has ended, and before its other assertions, it waits until `tab.test_btn` can be clicked again (`wait_until`, a new argument of the test), so that the late "Test Sent" meets its own stand-in and never the next test, also when an assertion fails | `ui/tab_send.py:567`: `run()` instead of `start()` (this turns the old test red too). What shows the correction: `ui/tab_send.py:572`, the button is not switched on again: the old test stays green, the corrected one is red |
| `test_send_batch.py::test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | B | Cancel now comes after the pause has begun. The flag is no longer set in the progress callback, which runs before the pause: `time.sleep` is replaced for this one test by a recorder that notes each length and sets the flag at its third call. No recorded length is above 0.1; none is asked for after the flag; the three together are about 0.3 seconds, not 30 ([Tests] 5.2, test 2). The three assertions the test has today stay | `core/outlook_sender.py:537`: look at Cancel only once, before the pause; and, separately, `:540`: sleep the whole pause in one piece |
| `test_persistence.py::test_save_session_is_atomic_no_tmp_left_behind` | C | The assertion that no `.tmp` is left stays where it is, after the good save. Then a second save breaks off in the middle of the write (its state holds, after one ordinary key, a value whose `__str__` raises); it returns `False`, the file is byte for byte as before, and the first state can still be read, whole. After this broken save a partly written `.tmp` stays behind: that is today's behaviour ([Tests] 5.2, test 1) | `utils/file_utils.py:26`: `tmp_path = path`, so that it writes straight into the file (with line 27 alone the first, good save fails already) |

### 10.14 What no check writes down, on purpose

These stay in the lists they stand in. Codex may still add checks for them at step .5. **Two on this list
are HIGH: G51 and G62.** They need typing in the letter box, and no sub-phase of the first repair touches
that code.

- **How things look** (letters, colours, sizes, both themes): G113, G114, G117, G128, G134, G135, G167,
  G193, G197, G198; R45. No screen changes in the first repair, and pictures differ from PC to PC.
- **Since Codex's one pass** (28-12-2026) four of the gaps named below have a check for one of their ways: G62 (Hide HTML after
  Load Profile), G82 (a row number below 0), G89 and G181, in `tests/test_breakit_0_1_client_mail.py`.
- **Typing and pasting in the letter box, its pop-up list and its tools:** G34, G51, G52 (but for a space inside the
  brackets, which the golden emails hold), G62, G72, G79, G80, G91 (but for a plain Save, which
  10.10 holds), G94, G96 (but for a text file with a BOM, which
  10.10 holds), G99, G107, G120, G125, G126, G127, G137, G156, G157, G158, G169, G172, G174, G180, G186, G192.
- **What only the real Outlook, Excel, Windows or a second PC can show:** G18, G35, G36 (where the data lies is
  written down in 10.10; what sharing or syncing does to it is not), G37, G38, G39, G95, G123, G124 (seen by
  `test_c11_…`, which leaves it aside), G136, G139, G140, G141, G143 (that a save is not forced onto the disk; what
  the app does with a progress file it cannot read stands in 10.5), G170, G171, G187; R43.
- **Rare or small faults outside the first repair's code:** G13 (cannot happen through the window), G30, G82 (its
  wrong count is written down in 10.10; that Save Selection… and Copy Selected Emails then close the app is not,
  because an error inside a button's code counts as a failure: F8), G85, G87, G88, G89, G92, G100, G101, G102 (but
  for the form of a long path, which 10.9 holds), G108, G111, G119, G121, G122, G131, G132, G133, G138, G142, G173,
  G175, G176, G181, G182, G183, G184, G185, G199 (it needs Windows' own Save window), G204, G208; R46.
- **Wishes for more help rather than behaviour:** G150, G151, G153, G163, G165, G166, G168, G188, G189,
  G190, G191, G194, G195, G196.
- **A file the person replaces on purpose.** The match report, the blank template and a profile are written
  where the person says in Windows' own Save window, also over a client's file or over the list itself (tried:
  a client then gets the report in place of the document). Windows asks first whether the file may be
  replaced, and the app leaves that question on (`ui/components/dialogs.py:237` passes no option). C2 promises
  what the app does of its own accord.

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
   the same, the line says which. T7 is never run for this: its line names
   `test_t7_opens_one_email_and_can_send_none`, which runs its steps against the pretend Outlook.
4. A check, or a variant, that cannot be made to fail is rewritten. To drop or weaken it needs the ruling of
   10.1, and the table names that ruling.
5. A break is judged by what the check says, never by the exit code alone: it must be red for the reason
   the row names.
6. Every throwaway copy blocks Outlook a second way (P35). A folder `.app_data` that a break left behind is
   deleted before the next run there; otherwise F1 refuses that run, which looks red for the wrong reason. A
   break that takes a box guard away is run with `-o faulthandler_timeout=8`. No break may open a window on the PC's
   screen (off-screen nothing shows) or start a program, Python itself aside.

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
   code line by line), not Section 10, not `tests/golden/`, not the check that reads it, not part C of `Phase 0.1 shown
   able to fail.md`, not the app's output. It is told one thing more:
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

**"Stop" in the table below.** On 27-12-2026 you asked Claude to go on from part to part without waiting for your
"next" (Decided 52). Each part still ends with its own commit, its lines in the records and a place in the report; what
only you can decide or do still waits for you: T7 and the sitting of .9, the second review (.7b), a push, a release, and
every question about what the app does with client work.

**When a check is red on today's app**, the test writer first finds out what it is, at .2 as at every later
step:

1. a fault in the fence or in a helper: it is repaired, and the check stays as it is;
2. a mistake in the check or in this plan, or a point this plan leaves open: it is corrected or decided;
3. a behaviour of today's app that nobody had written down: the check writes it down, and a fault gets a new G
   number that comes to you.

Only the third kind may carry a marker: a way past the fence is never written down as today's behaviour. Each
ruling stands in Section 16. What comes up in a part of .2 is settled before that part ends, because a part
ends green.

**Shortened by the author on 28-12-2026** (Decided 53 and 54): for 0.1, whose app files do not change, Codex makes one pass in
the place of .5 and .6, a review and at most ten new checks, with GPT-6.3-Astra at Ultra; no second review (.7b); and no more
rounds of checkers beyond the nine steps.

| Step | What happens | Done when |
|---|---|---|
| **.1 Plan + plan check** | This plan. Codex checks it, read-only. The coder verifies each point, fixes or rebuts it, and adds the answers table at the end | Status "approved for tests"; commit; you say "next" |
| **before .2** | The coder adds `pytest.ini` and `requirements-dev.txt` (Section 6.2) and runs the 82 tests under them **in a throwaway copy with Outlook blocked** (Build Plan, Section 6). Never in the second working copy: there is no fence yet, so the run would leave a data folder there, and from part A on the fence would refuse to start beside it (F1). If only the reconnect test is red, the run is made once more: on a busy PC that test fails now and then (note T3), until part A corrects it | 82 passed; the second working copy still holds no `.app_data`; commit |
| **.2 Tests first, part A** | The test writer writes the fence and its checks, makes spikes SP1 and SP2, and corrects the two existing tests that depend on timing (weak-test note T3). Until the fence stands, nothing is run in the second working copy: the test writer works in a throwaway copy with Outlook blocked (P35), and the finished files are brought over when their checks are green there | Section 6.3, part A; each new check shown able to fail; commit; stop |
| **.2 part B** | First the file of 16.5 and the 13 small points of 16.6. Then the pretend Outlook, the made-up office, the driver; T6; the marked checks of the first repair (the 19, G145, G146); spike SP5; "Cancel during the pause" corrected | the same, for part B; stop |
| **.2 part C** | The expected emails of the made-up list, worked out from the rules before the app is asked (the "golden" emails; first working-out); T1; spikes SP3 and SP4; "a save cut off half-way" corrected | the same, for part C; stop |
| **.2 part D** | T3, T4, T5 | the same, for part D; stop |
| **.2 part E** | T7, the practice window and its two small start files | the same, for part E; then a coverage pass over all parts: every row of Section 10 has its check, no check is doubled, the files agree with each other; stop |
| **.3 Code (here: the gate)** | No app file is changed. The second working-out of the golden emails (Section 12). The whole suite is run three times in a row in a clean copy. A fourth run is started in a copy in which a made-up data folder (a "decoy") lies where the app's own would be: it must refuse and leave the decoy untouched | Section 12 settled; the runs agree; `Phase 0.1 fence proof.md` written; commit; stop |
| **.4 Disputes** | Only what .3 has brought up and what a part of .2 has left open: a check and today's app, or a check and the Brief, disagree. The test writer rules as said above. The app is never repaired here | Every dispute ruled; suite green |
| **.5 Break-it tests** | Codex looks for behaviour of today that no check writes down, and for ways past the fence, and adds checks (new files only, `tests/test_breakit_0_1_*.py`). Its brief says that no test may expect to fail here (a known fault is a green check with `pins_today`: 16.4, ruling 7), that `main.main()` is not called inside a test (`main.py` is started as a program in a small copy: ruling 11), that no test file makes a Qt application or a window at its top (ruling 11), that a test waits for every worker it starts (ruling 16), that every try is written into `tests/`, because a file beside the code is refused (16.5), and that a check of an inner run's report looks for the fence's own words, never for the title of a box alone (point 98). The coder runs them and sorts every failure as said above: Codex expected the wrong thing of today's app (the test writer corrects or re-marks the check); a fault of the app nobody had listed (a new G number for you; the test writer marks the check as today's behaviour); or a way past the fence, or a fault in a helper (the test writer repairs it, and the check stays, without a marker) | New checks added and green; failures sorted; every way past the fence closed; commit; stop |
| **.6 Review** | Codex reviews all the test code: holes in the fence, checks that cannot fail, timing, any way to the real Outlook. You are asked whether you want the second, adversarial review | Review saved word for word; commit; stop |
| **.7 Answers, .8 Settle** | As in CLAUDE.md. Everything reviewed in 0.1 is test code, so each fix is made by the test writer | Every finding fixed, rebutted or handed on |
| **.9 Close** | Your sitting: you run T7 (`tests/manual/Run T7.bat`) and try the practice window. Then the gate check of Section 14, its runs made afresh on the last saved state, and the records are brought up to date | Section 14 |

---

## 14. Exit gate

0.1 is closed when all of these hold, each with its evidence named in the close report (the entry of step
.9 in the Decisions Log, Session 2). The runs of points 1 to 3 are made again at .9: those of .3 are older than
Codex's checks (.5) and the repairs (.7, .8). `Phase 0.1 fence proof.md` names the commit they were made on:

1. The whole suite is green three times in a row in a clean copy, run with `py -3.14 -B -m pytest`,
   and the exact count is recorded (the 82 existing tests of version 1.8.0, each still there by its
   name, plus the new checks; one is always skipped, T7). A run counts by its last line, never by its exit
   code alone (16.4, limits).
2. The decoy proof of the fence is green, and so is the check that a fence with a hole is caught; and
   the run started beside a decoy data folder has refused and left the decoy as it was.
3. After those runs the copy holds no `.app_data` folder, no `.pytest_cache` and no file that was
   not there before, `__pycache__` aside.
4. `Phase 0.1 shown able to fail.md` has a line for every new check, and for each of the four
   corrected tests. A check that was changed after its red run has been shown red again.
5. `Phase 0.1 golden re-count.md` shows the two workings-out and the app's output agreeing, with
   every difference settled.
6. Each of the 19 defects, and G145 and G146, has its marked check, and the list of all marked checks,
   sorted by what closes each (`py -3.14 -B -m pytest -m pins_today --collect-only`; P34), is saved in the
   close report.
7. Every contract C1 to C14 has its check, new or named (10.12).
8. No file of the app differs from version 1.8.0 (`git diff f5b9511 -- core data ui utils resources
   config.py main.py requirements.txt` is empty), and nothing lies there that git does not know
   (`git status --porcelain` is empty: `git diff` says nothing about a file that was never added).
9. You have run T7 on this PC, by a double-click on `tests\manual\Run T7.bat` in
   `C:\Apps-dev\advanced_email_tool`, with Outlook open already (if it is closed, T7 starts it, and what waits in its
   Outbox goes out then, as after a click on its icon), and seen one made-up email open in Outlook, with the right mailbox and
   address, the blue square inside the letter and the file attached; you have closed it unsent, and the close
   report notes these four things; and you have tried the practice window.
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
- **Carried into the plans of 1.1, 1.2 and the releases:** points 12 to 21 of [Check] 2.3. One is a further question
  for 1.1: what happens to a letter, files or ticks that somebody corrects while a run is going (point 15, G160).
  Above all: 1.1 clears the Retry Failed button when another list is opened, and until 1.2 the failed clients are
  noted nowhere else, so they would be lost sooner than today (point 12). And its question 3 (wait while the client
  folder is being read) stops a run that is started during the reading (G65) and must cover Resume Previous as well;
  it does not cure files looked up during a Rescan (G14) or a profile loaded after an earlier folder (G50), and
  emails put together during the reading still go out without files when the run is started after it (tried: five of
  eight clients) (point 13).
- **What rough versions of 1.1 and 1.2 showed** (tried on 26-12-2026, thrown away): 1.1 also turns
  `test_failed_clients_can_be_retried_after_a_look_at_another_list` red, on purpose: ask before the Retry button is
  cleared. 1.2 also turns the three cases of `test_today_g71_first_save_fails` red, because a record that is written
  whole at each save cures them, and the second case of `test_today_g71_one_failed_save_passes_without_a_word`, when
  the record is closed with the last client's own save; the plan of 1.2 lists them. A 1.2 that begins a new record
  at the next Start leaves `test_today_g75_failed_clients_forgotten_when_another_run_starts` green: then the failed
  clients are still forgotten.
- **Carried into the plan of 1.2** (part A, point 26): the guard notes only a box or window that is run with
  `exec_()`, or one of Qt's ready-made ones. If 1.2 opens its new window with `show()` or `open()`, its check looks
  for that window itself; and if a question gets buttons with words of their own ("Continue it", "Start again"),
  `answer()` must learn to take the text of a button.
- **Carried into the plan of 1.3** (part A, point 44): a save of the progress can fail although nobody has done anything
  wrong ([Check] 8). Windows itself refused 8 of about 100,000 saves that followed each other without a pause, and none
  of 37,640 with 2 to 10 milliseconds between them; in one of 11,089 runs of eight emails the file still said
  `in_progress` at the end, although all eight had gone. So G71 needs no other fault to happen, and a second try after
  a moment is worth planning.
- **Carried into the plan of 1.1** (parts B and D, 28-12-2026):
  - its question 2 is about both halves: also whether Start, Resume and Retry may be clicked while a test email is still
    going out (G206). The checks that replace those of G40, G78, G103, G160 and G206 look at every button of the tab, as
    `check_that_only_cancel_can_be_used()` does today for five of them (16.16);
  - its question 3 covers Retry Failed and Send Test Email First as well: neither waits for the reading of the client folder
    (`test_retry_and_test_email_during_a_folder_read_go_without_the_files`);
  - once a Preview run opens no record, a look in Preview mode after a run with failures leaves the failed clients in the
    record, but the Retry button does not come back by itself (seen in a rough 1.1).
- **The checks that the plans of 1.1, 1.2 and 1.3 must bring themselves** (points 155 to 157 of the row checkers, 28-12-2026).
  A checker wrote rough versions of the three, with every open question answered as recommended, planted 57 likely mistakes in
  them, one at a time, and ran the suite of 0.1: 41 went unnoticed. That is no hole in the net: a check of a known fault turns
  red at the first difference, so it shows that something was repaired, not that the repair is whole. The names are proposals;
  25 of these checks were tried roughly, and the material is kept for the coder of 1.1 to 1.3 (not for a test writer: P27).
  - **1.1** (16 of 22 unnoticed):
    1. No to Resume or Retry changes nothing, neither the record nor the buttons:
       `test_no_to_resume_or_retry_changes_nothing[resume, retry; send, display]`;
    2. the question names those who are left, says what happens in Preview mode, and comes every time:
       `test_question_names_those_who_are_left_and_what_happens`, `test_resume_asks_each_time`;
    3. nothing can start while a cancelled run still has an email in hand: `test_nothing_can_start_until_a_cancelled_run_has_ended`;
    4. a look in Preview mode in the middle of a real run leaves its record alone:
       `test_preview_look_in_the_middle_of_a_real_run_leaves_its_record_alone`;
    5. the session is saved before the first email and again at the end, and a run does not start when it cannot be saved:
       `test_session_is_saved_before_the_first_email_and_again_at_the_end`, `test_run_does_not_start_when_the_session_cannot_be_saved`;
    6. the app's log never calls a Preview run sent: `test_log_never_calls_a_preview_run_sent`;
    7. closing finishes and notes the email in hand (question 4): `test_closing_finishes_and_notes_the_email_in_hand`;
    8. all three buttons send what is on the screen at the click, and the summary says so:
       `test_buttons_send_what_is_on_screen_at_the_click[resume, retry, test email]`.
  - **1.2** (14 of 24 unnoticed, one of them harmless there):
    1. the client whose email was in hand is asked about, and is never noted as sent before the email went:
       `test_client_whose_email_was_in_hand_is_asked_about[yes, no]`;
    2. the three answers to Start over an unfinished run: `test_start_over_an_unfinished_run[continue, start again, cancel]`;
    3. a waiting client who is no longer ticked: `test_waiting_client_who_is_not_ticked_any_more[drop, cancel]`;
    4. a waiting client who is gone from the list holds everybody back: `test_waiting_client_gone_from_the_list_holds_everybody_back`;
    5. a run stays open until both groups are served: `test_run_stays_open_until_both_groups_are_served[resume first, retry first]`;
    6. a record that cannot be read is told: `test_record_that_cannot_be_read_is_told`;
    7. the third failure on the last email does not say "Stopped, use Resume": a rule in the place of G76's check;
    8. a corrected address is asked about: one more look in `test_corrected_address_is_used_by_retry`;
    9. each list has a record of its own: `test_each_list_has_a_record_of_its_own`; and the check of No from 1.1 once more.
  - **1.3** (all 11 unnoticed, one of them harmless there; with its repair left out altogether the same checks are red as with it):
    1. a run stops after the email in hand when nothing can be saved, and that email is not sent again:
       `test_run_stops_after_the_email_in_hand_when_nothing_can_be_saved`,
       `test_email_just_sent_is_not_sent_again_after_its_save_failed`; Resume and Retry cannot be used before a save has worked;
    2. a run does not start when its first save fails, a Retry included: `test_run_does_not_start_when_its_first_save_fails`;
    3. the stop is not called a cancel: `test_stop_for_a_failed_save_is_not_called_a_cancel`;
    4. a failed save behind the last email is told: `test_failed_save_behind_the_last_email_is_told`;
    5. the question says whether the email differs: `test_question_says_whether_the_email_differs[nothing, subject, letter, files for
       everyone]`.
- **What turns red beyond the work list of the markers** (points 145, 146 and 158). `py -3.14 -B -m pytest -m pins_today
  --collect-only` names the checks a sub-phase replaces, but these come on top:
  - 1.1: `test_failed_clients_can_be_retried_after_a_look_at_another_list`; of the older tests
    `test_send_ux.py::test_finish_with_failures_offers_retry_of_only_failed_rows` (it pins G45 itself) and
    `test_tab_send_resume.py::test_resume_continues_checkpoint_and_sends_only_remaining`, because Resume and Retry then ask;
  - 1.2: `test_full_run_from_start_to_complete` and the checks that know the progress file (P30); of the older tests
    `test_aborted_batch_stays_resumable`, `test_cancel_leaves_checkpoint_resumable`, `test_full_run_completes_checkpoint` and, if the
    words "3 consecutive" go, `test_circuit_breaker_stops_after_three_consecutive_failures`. The checks of C8 and
    `test_checkpoint.py` then guard a file that no run uses any more: 1.2 points them at the new record. And 1.2 writes the ten
    marked checks of G71 (Codex's came last) anew for its own record and shows them green; none is dropped before 1.3 has repaired G71.
  The coder changes none of these: they go to the test writer of that sub-phase.
- **For Change 9:** the fence refuses to start beside the folder that `config` names (F1). Once that folder is
  `C:\Users\Public\Advanced Email Tool`, it is there on every PC on which the app has been used, and no second working copy helps:
  F1 must then ask something else, and its words change (point 195).
- **What the later repairs must know about the helpers** (16.8, points 116, 125 to 133, and 142; tried with rough versions). The
  same stands at the head of `app_harness.py`.
  - **1.1:** if question 4 is answered with yes (closing first finishes the email in hand), `.close_normally()` and `.restart()`
    must change with it: the app then waits for a worker that stands at a hold of the test. There are two ways to build that, and
    each needs another driver. The question of Resume and Retry, and the start of a run, come before the click is over, with no
    timer and no worker in between; otherwise the driver looks too early. If a change of the letter during a run is held back
    (G160), the four variants of `test_restart_and_kill_differ` turn red.
  - **1.2:** the new module says `from utils import file_utils` and saves by `file_utils.write_json_atomic(...)`: imported by its
    own name, that function would be out of reach of the switch for failing saves. `.run_record()`, `ProgressSaveSwitch` and
    `.click_start()` change.
  - **1.3:** the moment before a second try of a save must not be waited by `_interruptible_sleep`: the driver would count it as a
    pause between two emails.
  - **All three:** a new worker is held as an attribute of the window or of a tab, never in a list: only then the driver cuts it
    off with its window. When a repair adds `CoUninitialize()` (Standard 12), the look-alike of `pythoncom` in `fence.py` needs
    one line for it.
  - **Change 2:** it names every ticked client who is no longer in the file; checks that refresh a changed list then meet that box
    (points 163 and 182). When everyone is ticked, everyone stays ticked, without a word (point 236).
  - **Change 4** replaces `test_profile_brings_the_folder_before_the_workbook`, and `.load_profile()` then needs a parameter for its
    end box. **Change 5:** the reader must fill up a short row first (G68); alone it would hold back the whole run for one blank
    cell (point 233). **Change 8** turns `test_restart_and_kill_differ` red if the mailbox is saved at the start of a run.
  - **Change 11** brings new keys for `.write_profile()` and `.set_up()` and touches three checks of the helpers. Only a choice made
    by hand is kept or missed: on a list with its headings below row 1 the app itself has set Identifier 1 to `-- None --` before
    the first Apply, and that is no choice of a person (point 236).
- **For the repair of G14:** to hold back the Send tab during a Rescan is not enough. One look at a client in Preview, or at
  its code in Test Matching, takes that client's file away as well (`test_a_look_during_a_rescan_takes_the_file_away`).
- **For the plan of 1.3:** the three checks of G71 that look for a word about the save look for the letters `sav`.
- **For Change 8:** a mailbox for which Outlook gives no address is passed over without a word (G205); and the mailbox must not
  be taken from the session as it is saved today, because any save without Outlook empties it there (G209).
- **For Change 11:** a window that is closed before the restored list has been read saves a session without list, columns and
  ticks (G53; `test_closed_while_the_saved_list_is_read_loses_it`); BH4 speaks only of a workbook that is not found. And one
  question for the author: somebody types a number into "Data starts at", does not click Apply, and clicks Refresh later.
  Today the typed number counts, and the first clients drop out without a word. (Recommended: Refresh reads the list from
  where it was read before, and sets the box back.)
- **Of the six weak tests** the one about controls that are disabled while a list is loading has a check beside it now that can
  fail (`test_tab_is_greyed_out_while_a_list_is_loading`).
- **For the change that brings the `main.py` of Standard 13** (none of 1.1 to 1.3; part A, point 27): its lines set
  Python's hook for uncaught errors, and from then on F8 hears nothing. The fence must then look at the end of each
  test whether the hook is still its own.
- **Answered by you on 27-12-2026 with yes** (16.5; Decided 51): one small file, `conftest.py`, is added at the top of
  the project. It only stops a test run that asks for a test file outside the folder `tests`, where there is no fence.
  The app never uses it, and it does not go to the office.
- **For you, at no cost to 0.1:** which repair comes second ([Check] 2.4); what the cells with the client codes hold
  (G144); and whether a client code also stands inside another code, a year or a date in the file names (202 in
  2026).

---

## 16. Records added while the work is done

*(Filled in as the steps run: the results of spikes SP1 to SP5; technical choices made while the
tests were written, word for word; rulings that change a locked name of Section 8; Codex's plan
check and the coder's answers table.)*

### 16.1 First answers to the spikes (26-12-2026, throwaway copies, this PC)

The test writer repeats each one in the part that needs it: SP1 and SP2 in 16.4, SP5 in 16.7, SP3 and SP4 in 16.11.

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
3 could not be done with the names Section 8 then had. Section 10 then had 233 checks in its tables (390 with
their variants), and T7; since Codex's check it has more (16.3).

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

**What was not tried then** (most of it has been since: 16.3): T7 with its switch on (only you run it); the two
`.bat` files; the practice window on a real screen; `ProgressSaveSwitch` and `DummyOffice.build(keep=True)`; and the
names of Section 8 as one whole: they were merged from eight proposals, each tried in its own copy. The test writer
finds out in part B, and writes a needed change into this section.

**For the later runs:** all checks together take a few minutes. A run has a temporary folder of its own, so the
test files can be run side by side.

### 16.3 Codex's check of this plan and the coder's answers (26-12-2026)

**How Codex was run.** Three read-only runs at the same time, each over one part of the plan and in a clean copy
of its own (tracked files only, so no data folder), from Bash, with no model, no effort and no time limit given.
Its session logs show what it used: `gpt-6.2-astra`, effort `ultra`, as set in its own settings (the helpers it
started itself ran at `xhigh`). Its three reports stand word for word in `Phase 0.1 Codex plan check.md`. Each
ends with the same judgement: once the blocking points are settled, this part can go to the test writer.

**How it was answered.** 68 points: 23 blocking, 42 should-fix, 3 minor. Seven sub-agents (Opus 5.6, none failed)
checked every point before a word was changed: what can happen they made happen on version 1.8.0, in throwaway
copies with Outlook blocked; the rest is a matter of words. They tried every corrected and every new row, green as
written and red with its break (a few breaks that came unchanged from the first draft were not run a second time);
where a later repair matters, also against a rough version of it. The coder read every answer, checked the new
faults in the app's code, settled by hand what two or three of them had changed in the same place, and tried again
the two rows that were put together from several versions.

**Outcome.** 53 points are right, 13 right in part, and 2 right but left as they are; no point is wrong as a whole.
93 rows are corrected (one of them has a new name too) and 27 are new. Section 10 now has 260 checks in its tables
(469 with their variants), and T7.

**Six more faults of the app came to light** (G199 to G204; [Check], Section 7). None is HIGH, nothing about them
is decided, and none is repaired in 0.1.

**Then the merged plan was read once more** by four sub-agents with a clean slate (Opus 5.6, none failed): three as
the test writer would, part by part, and one to check every line of the table below. They had 25 points. None stops
the writer, but some would have made a check red on version 1.8.0 as it was worded. All are worked in: rows that no
longer said where they begin, markers that were missing (G7, G41, G71), an old sentence that forbade what a new row
needs, and five lines of this section that were not exact. One was settled by a trial, because it depends on how a
helper is built.

"1-3" below is point 3 of the first report.

| No. | Kind | What Codex found | Right? | What was done |
|---|---|---|---|---|
| 1-1 | blocking | T7's switch: a test file is loaded, and can reach the real Outlook, before the refusal comes | yes | The stand-ins stay in place in every run; T7 alone takes them away while it works (`real_outlook()`). The refusal comes before any test file is loaded (P18, F13, two rows of 10.2) |
| 1-2 | blocking | A test may start Python, which has no fence | yes | F6 refuses every program. Only `SmallCopy` may start Python, in its own copy |
| 1-3 | blocking | In the practice window, real files and Explorer stay within reach | in part | Its file windows open in the made-up office, and 10.11 says what they do. Left out: a lock on every path (P37); Explorer and a link in Preview stay real too. Nothing can be sent there, and Windows asks before it replaces a file. Found on the way: G199 |
| 1-4 | blocking | T7 cannot stop a click on Send in Outlook's own window | in part | P29 says so plainly, and your sitting notes four things (Section 14, point 9). Left out: a block inside Outlook's window, which could be tried only at that sitting (P37) |
| 1-5 | blocking | Some breaks start programs; a setting of the PC can beat off-screen drawing | in part | F15: every run draws off-screen, whatever the PC says. No break starts a program but Python itself (Section 11). Left out: a recorder beneath every guard (P37) |
| 1-6 | blocking | The order at the end of a test contradicts itself | yes | One fixed order (F9): the driver is finished, the window works, the records are looked at. A run nobody waited for fails its test (8.6). Two new checks |
| 1-7 | blocking | There is no rule for a check that finds a hole in the fence | yes | The rule before the table of Section 13: a way past the fence is repaired, never written down as today's behaviour |
| 1-8 | should fix | One release of a held email had three different outcomes | yes | Three named ends (8.4, 8.6). A hold that ran out fails its test. One new check |
| 1-9 | should fix | The second of two runs could not be held for certain | yes | `.park_at_pause(k, next_run=True)`, set before the click; a second break for Cancel |
| 1-10 | should fix | Three proofs of the helpers wrote down faults of the app without a marker | yes | The rows go round those faults (tried with rough versions of 1.1 and 1.3); two variants carry G10, one carries G7 |
| 1-11 | should fix | "Open" had two meanings | yes | Open means the saved status `in_progress`; what a click on Resume does is said separately (8.6, 10.1) |
| 1-12 | should fix | The switch for failing saves could not be built from its description | yes | Its four names are written out (8.6) |
| 1-13 | should fix | Other names that two writers could build differently | yes | 8.1, 8.3 and 8.6: a rule for the names of the titles, what `reply` holds, the keys of `.set_up()`, no default for `restore`, a `box` for `.match_report` |
| 1-14 | should fix | "Email put together" named the wrong moment | yes | `.threads("email")` is the thread of `CreateItem(0)`. The C11 check counts first and asks for a connection of its own for each email |
| 1-15 | should fix | Proofs of the helpers hung on speed and on the order of a folder | yes | They wait for each other, not for a time. A held reading hands its files out by name |
| 1-16 | should fix | The driver clicked Start while another tab was in front | yes | A click on the Send tab needs that tab in front (8.6); one more variant |
| 1-17 | should fix | The proof of the fence and the time limit could stay green when broken | yes | The proof listens to what Python itself opens and lists; the exit code must be 1 |
| 1-18 | should fix | A pretend Outlook that takes anything would pass its proof | yes | A new check with seven calls the app never makes. What a connection hands out works only in its own thread (P33) |
| 1-19 | should fix | T7's proofs missed the app's second way to connect | yes | A variant in which only that way works. T7 itself is never run to be shown red (Section 11, rule 3) |
| 1-20 | should fix | The unattended mode of the practice window contradicted itself | yes | `--check` prints where the window shows a box, saves no session and has fixed exit codes; the line of the start file is written out. One new check |
| 1-21 | should fix | A practice workbook you changed could be overwritten unnoticed | yes | The check changes a cell, deletes a file and clicks the real button |
| 1-22 | should fix | The tick "Outlook cannot be reached" came too late; how the practice window ends was open | in part | The tick is kept for the next start; closing the main window ends the program. One new check. Left out: waiting for its threads, because the real app does not wait either |
| 1-23 | should fix | The known timing fault can turn the run before part A red | yes | That run is made once more if only that test is red. The corrected test also waits for its second thread |
| 1-24 | should fix | An existing test names `C:/nowhere/gone.xlsx` | yes, but left | If that file existed, the test would turn red and harm nothing. A fifth changed test would break P17 |
| 1-25 | should fix | The work list missed checks that hang on a question | yes | A third name, `note`, holds the question (P22), so the command of P13 finds every check of a sub-phase |
| 1-26 | should fix | The coverage list claimed more than the checks showed | yes | Five new checks: files that are not saved the safe way (G109), the error numbers of R37, how New Outlook is found, long paths, a text file in four encodings |
| 1-27 | should fix | The proof at the close could describe an older state | yes | The runs of the gate are made again at .9, on the last saved version (Sections 13 and 14) |
| 1-28 | minor | A new version number would turn checks red; P14 goes beyond CLAUDE.md | in part | The checks compare with the app's own version. Imports inside a test stay: they keep the purpose of the rule (tried), and P14 says so openly |
| 2-1 | blocking | A match report can be saved over a client's own file | yes, but left | A person picks that file, and Windows asks before it is replaced. Written down in 10.14, without a check |
| 2-2 | blocking | The check of the test email could look at the wrong first client, and miss a redirected real email | yes | The Send tab is opened again first, and the run that follows must hand that client the own email |
| 2-3 | blocking | The Preview check had nothing to compare with for the client without an address, and its break filled a hidden line | yes | That client is compared with the email the Send tab holds; only what a person can see counts; the break shows the line |
| 2-4 | blocking | Two clients with one address who change places were in no check | yes | A new check: G1, 1.2 |
| 2-5 | blocking | Two checks depended on which thread is quicker | yes | `next_run=True`; the wiped lines are read while the first email is held |
| 2-6 | blocking | "Putting an email together" meant two things | yes | As 1-14 |
| 2-7 | blocking | The standard starts could undo what a row has set up; "open" had two meanings | yes | They only click Start (8.6, 10.1). Where each check begins stands in 10.1. "Open" as 1-11 |
| 2-8 | blocking | The C2 check forbade what it does itself | yes | Its own replacing is not noted; both ends of every noted one are looked at |
| 2-9 | should fix | Section 9 could be built in two ways | in part | Made exact in 8.5, 9, 9.3 and 9.4, and a sheet with five clients for one variant. Two of the points stood there already |
| 2-10 | should fix | The golden check could miss an email sent twice, and one break changed nothing | yes | Each email must be sent exactly once; the break for the style line names the right two lines |
| 2-11 | should fix | Several markers named the wrong repair | in part | Corrected, each tried against rough repairs. The marker G4 stays on the Preview check, because G4's own text says that Preview never shows BCC. Found on the way: G201 |
| 2-12 | should fix | Ways to lose a client, or to send the wrong list, had no check | in part | Two new checks, and new variants in three rows. That Retry reaches a corrected address is sound, so its check has no pin |
| 2-13 | should fix | Saves of the progress that fail at other moments had no check | in part | Three new checks: one single failed save; a progress file that cannot be read (G143); a file written by version 1.8.0. Left out: fixed session numbers, because the times of the earlier run prove the same |
| 2-14 | should fix | Names and counts alone can hide a wrong handover | yes | Four rows look closer: a Refresh that fails (G200), Identifier 2 alone, two refused files, two files of one name |
| 2-15 | should fix | New Session, Load Profile or another workbook during a run had no check | yes | A new check: G160, 1.1 (question 1) |
| 2-16 | should fix | "The first three files" hung on the order in which Windows lists them | yes | As 1-15 |
| 2-17 | should fix | Three breaks proved something else | yes | The ends of a held email as 1-8; another break for G146; a second one for closing during a run |
| 2-18 | minor | A line of the log does not begin with the app's own words; what a broken save answers | yes | One rule in 10.1; the C8 row says how the save is cut off |
| 3-1 | blocking | The check of two windows on one data folder names a repair that does not close it | yes | Its marker is now "not decided". A new check looks where the app puts its data today (G24 and G36, Change 9) |
| 3-2 | blocking | Six rows left "the first three files" to chance | yes | As 1-15; the rows name the clients, and one break is corrected |
| 3-3 | blocking | Several rows did not say where their check begins | yes | Two general rules in 10.1 and one at the top of 10.10; the names of some buttons in 8.6 |
| 3-4 | blocking | The check of the sheet a restore reads could not fail | yes | The sheet in view is now the second one |
| 3-5 | blocking | A profile brings back ten emails, not eight | yes | Ten are noted beforehand, and every part must differ before the profile is loaded |
| 3-6 | blocking | Two calls lacked what their checks need | yes | `.wait_for_list(office.other_list)` and `.match_report(path, box=…)` |
| 3-7 | blocking | Three breaks never reached one of their variants | yes | A break for each variant |
| 3-8 | blocking | The break for a missing file for everyone could leave the check green | yes | The notice is now the only file |
| 3-9 | should fix | The auto-save check would turn red in 1.1 although the pause works | yes | The session file is deleted during the run, not before it; two more rows had the same weakness |
| 3-10 | should fix | Several markers mix two repairs | in part | Corrected in 10.8 to 10.10. The row of 10.9 on codes shown with zeros was right as it stood |
| 3-11 | should fix | The small test files were not described exactly enough | in part | 9.4 says what holds when a row says nothing, and what a damaged workbook is. Fixed file names for its folder (a) were not needed |
| 3-12 | should fix | Version number, clock and template name in the checks of the saved state | yes | The app's own version; the saved time is set back in the file; a template is chosen first (G21) |
| 3-13 | should fix | Two files of one name cannot be told apart by name | yes | The check compares their places |
| 3-14 | should fix | The check of merged cells would pass with the matching switched off | yes | The first client must get a file |
| 3-15 | should fix | A break "wait and load it afterwards" stops the window | in part | It stops for 30 seconds, not for ever. The rule in 10.1: such a break keeps the request and starts it when the first thread reports its end |
| 3-16 | should fix | An old search text also decides who gets a new list's emails | yes | A second variant of the search check (G55, not decided) |
| 3-17 | should fix | Three steps that change a client's files had no check | yes | One new variant (AND after a Rescan) and two new checks (a subfolder tick without a Rescan, G17; one of two files gone, G90 and G22) |
| 3-18 | should fix | Three cases that change who is in the list, or whose row is named, had no check | yes | Three new checks: which row counts as blank; Validate Emails names a wrong row (G203); ticks beyond a shorter list (G82) |
| 3-19 | should fix | Two everyday-looking inputs take another way | yes | Two new checks: a To cell with two addresses in a saved list; a profile that is taken over by half (G202) |
| 3-20 | should fix | The buttons of the list of files for everyone were never clicked; the match report keeps the old codes | yes | One new check; the G118 check reads the report as well |
| 3-21 | should fix | The template check could not notice a lost BCC, or a Delete that deletes nothing | yes | Each state now differs, and the check looks into the folder |
| 3-22 | minor | Three texts differ from the code | in part | Two corrected. Of the third only the title, because the form of the line stood there already. Found on the way: G204 |

**Tried since 16.2 was written:** the lines of the two start files (with Outlook blocked, the practice window
off-screen), the switch for failing saves without a driver, `DummyOffice.build(keep=True)`, and the helpers of
Section 8 as one whole (but for the few methods no corrected row needed). **Still not tried:** T7 with its switch
on, which only you run, the practice window on a real screen, and Windows' own file windows.

### 16.4 Part A: what the test writer found and decided (26 and 27-12-2026, throwaway copies, this PC)

Part A was finished on 26-12-2026. Then five independent checkers looked at it, each from another side: ways past the
fence, the plan row by row, whether every check can fail, whether the runs are steady, and whether the later parts can
be built on it. When their points were settled, three more looked at the repaired fence: whether each repair holds,
what the repairs have broken or opened, and whether every word here is true. When these were settled too, three more
looked at the finished version, and at the end two at the last repairs alone: whether they hold, and what they have
opened. The test writer has settled the points of all four rounds. At the beginning of part B the file `conftest.py`
at the top of the project was added, with the author's yes (16.5), and the 13 small points of a last look were settled
(16.6). When the helpers of part B stood, one more checker looked at these last repairs (16.8, points 99 to 110). This
section describes the fence as it now stands, with all of that.

**The spikes, repeated with the finished fence**

| Spike | Answer |
|---|---|
| SP1 | Yes: under `pytest.ini` a run has no line `plugins:`. Without `--disable-plugin-autoload` the same run says `plugins: anyio-4.15.1, qt-4.5.0` |
| SP2 | Yes: an error inside a button's code fails that one test, and the run goes on to its last test (exit code 1). With `sys.excepthook` not held, Qt would end the program at that test. The fence then ends the run itself, with exit code 1, the error and the name of the test. (Before ruling 11 the same run died there without a word, with exit code 3221226505) |

**Rulings:** where part A departs from this plan, corrects it or decides what it left open

| No. | Place | Ruling | Why |
|---|---|---|---|
| 1 | F6; 8.2, `install_program_guard()` | No class stands in the place of `subprocess.Popen`. One guard lies beneath every way Python has to start a program: Python reports each start before it happens (`sys.addaudithook`), and the guard notes it and refuses it with an `OSError`. So no genuine `Popen` is kept under a private name; `SmallCopy` starts its programs inside `with small_copy_starts_a_program():`, which holds for its own thread and that moment. Not covered: Qt's `QProcess` and calls into Windows by `ctypes` or `win32api`, which the app does not use | With the class, and stand-ins for the functions of `os`, a test could still start a Python without any fence by `multiprocessing`: it ran, wrote a file, and its test passed (tried) |
| 2 | F9; 8.7 (`gate` and `programs`: "emptied for each test"; the list of hooks) | The records are emptied by a look at them and nowhere else. There are five looks: before a test, straight after its body, when its own fixtures have ended, once its patches are undone (ruling 12), and when every fixture that ends with it has ended (one more hook, `pytest_runtest_teardown`). What the look before a test finds (from a fixture of a whole file, from the loading of a test file, from a thread that has outlived its test, or from a window of an earlier test that is cleared away, ruling 12) counts for that test, with the words `Before this test began:` in front. A test whose body never runs, because a marker skips it or a fixture of a whole file fails, has no such look. What the last look finds there came before the test or from such a fixture at its end, nobody can say which; it is told with the words `Not by this test, whose body never ran:`. So nothing from before a test stands in the lists when its body starts; what its own fixtures have asked for does, and counts for it | Emptied at the start of each test without a look, an attempt to reach Outlook, a refused program and a box nobody answered in a fixture of a whole file were forgotten: the tests passed (tried). Without the words the report blamed a harmless test |
| 3 | 10.2, `test_other_programs_are_refused_and_noted`, the break "Let Python through" | It is let through from the first report on, for the rest of that thread | Python reports such a start twice (`subprocess.Popen`, then `_winapi.CreateProcess`). Let through at the first alone, it is still refused at the second, and the check is red for another reason |
| 4 | 10.2, `test_each_test_starts_with_an_empty_data_folder[first]`, its break | Run together with `test_every_saved_file_lies_in_the_tests_own_folder`, which comes first | With one data folder for the whole run, the first turn finds something only when an earlier test has saved |
| 5 | 10.2, `test_list_of_marked_checks_says_what_closes_them` | The second small copy holds six more wrong markers (a name nobody knows; two gaps in one marker; a value without a name; a wrong marker above a right one; a number in the place of a text, once in `closes_in` and once in `note`). It is asked for the right one alone (`-m`), once by a run and once by `--collect-only`, and both must refuse. In the first copy the gaps of 1.1 are G9 and G12 | P34 and P13 forbid them, and no row proved it. The `-m` proves that the markers are looked at before any check is taken away. By `--collect-only` the work lists are asked for, and there a marker without `gap` or `closes_in` ended in an internal error, not in the refusal (tried). G9 and G12 prove that numbers are sorted as numbers |
| 6 | F7, 8.3 (left open) | A message box that offers neither Cancel nor No nor OK gets no button, as when it is closed by its X; a dialog that nobody answers is left as by its X. More paths than a file window can return count as no answer | Nothing may look like a choice that nobody has made |
| 7 | F9 (left open) | Nothing that becomes of the body hides a finding. A body that skips itself, by `pytest.skip()` or `unittest.SkipTest`: every finding turns the skip into a failure, an announced box that never came and an error at the end among them. A body that fails: the findings stand behind its own failure, also when it fails without a trace. And no test may expect to fail: a test marked `xfail` is judged like any other, and one that calls `pytest.xfail()` ends there and is red (said in the hook `pytest_collection_modifyitems`, which is called wherever a run is started). A known fault is a green check with `pins_today` (P13). What is not covered stands among the limits | Each of these hid an attempt to reach Outlook: the run was green, or the reader was not told (tried). Switched off by pytest's own option `--runxfail`, `pytest.xfail()` does nothing: a test that gave up went on, and passed (tried) |
| 8 | P18, F13 (left open); 8.2, `real_outlook()` | T7's switch is on only with the value `1`, and only as the run was started with it. A test that sets it meanwhile opens nothing | Any other value counts as off, which is the safe side. A run that was started without the switch has not been looked at by `pytest_configure`; a test could open the way itself (tried) |
| 9 | F4, P5 | The look-alikes also stand first among the places where Python looks for a module (`sys.meta_path`). A test that takes them out of `sys.modules`, to load the app afresh or to see it without pywin32, gets them again. Only `real_outlook()` takes both away | Python then found the next `pythoncom` on the disk, which in the second working copy is the PC's own; nothing was noted, and the test passed (tried) |
| 10 | F2, F5; [Data] 8.2, step 10 | When a test has loaded `config.py` anew, or has only taken it out of `sys.modules`, the names of the module that everybody gets from then on are moved as well before the next test. The stand-ins of F5 are put in place once more before every test, on whatever modules of the app are loaded then. The fence asks for each of these modules by its whole name, so it also bears a test that has taken out a package alone (`core`, `ui` or `utils`; its parts stay). Later tests do not bear it: see the limits. A `config` that a test has loaded by its patches is fenced too, before the patches are undone. And each look (ruling 2) also asks whether the app's own data folder has appeared; it is reported once, by the test that is running. The fence never deletes it. The words of F1's refusal now hold in the second working copy too: "there too such a folder must be gone first" | A test could undo the data fence for the rest of the run. The run was green, the later tests wrote beside the code, and the next run was refused with a sentence that was not true there. After a test that had loaded the app anew, the app's own function of F5 ran in the next, harmless test, and that one was red. After one that had taken out a package alone, every later test ended in an error (all tried) |
| 11 | F8, F11, P9 | The time limit also holds while the test files are loaded and after the last test. A run that ends in its middle says why, in which test, and what every thread was doing, with exit code 1: when Qt is about to end the program (a worker thrown away while it runs, an error in a button's code where F8 holds no hook), when `sys.exit()` is called in the window's own code or in a worker, and when a second Qt application has been made, as `main.main()` does. The first one is made while `conftest.py` is loaded, before the app, as in `main.py`: so a second one is noticed whatever a test has asked for, and a module of the app may make at its top what needs an application. A test file that makes an application, or a window, while it is loaded counts as a file that cannot be loaded, and pytest names it (one more hook, `pytest_make_collect_report`). The listener that hears Qt's words stays until PyQt has cleared up at the end of the program, and is put back at the end of a test that has put another, or none, in its place. What pytest has printed last is written out before the run is ended. What is not covered stands among the limits | A file whose first lines wait, or a plain thread left waiting, held the run for ever. `sys.exit(0)` in a button ended it with exit code 0. Qt ended it without a word. After a second application it crashed in the next, harmless test, and the report named that one. A picture made at the top of a module of the app, which the app itself can do, ended every run without a word. An application made at the top of a test file ended the run in its first, harmless test; with a misspelt name below it, nobody was told of that either. A window made there saved where no test looks, and a check of it was green for nothing (all tried) |
| 12 | F10, F8 | Nothing goes on into the next test on the clipboard, among the windows that only wait to be deleted, or as the current folder, Python's error hooks or its temporary folder. What a test has patched through `monkeypatch` is undone before the fence puts these back; the listener of ruling 11 is back before that, and what the undoing sets off in the code of a window that goes with its patch (an error, a box, an attempt to reach Outlook or to start a program) is told with its own test. The clearing away comes first of all before a test, with the hooks of F8 already held, because it can still run code of an earlier window. The clipboard is the pretend one Qt has off-screen; the person's own is not touched (Windows' own count of its changes stayed the same) | An address copied in one test stood on the clipboard in the next. A window that Python's own clean-up finds in a worker thread was never deleted (both tried). A checker had 570 windows in one run, and the next practice window took 37 seconds to build. An error in the code of a window that was cleared away ended the whole run and named a harmless test (tried). pytest itself undoes the patches only after the fence: a test that had left a folder by `monkeypatch.chdir()` sent all later ones back into it, after one with an error hook of its own later errors were swallowed, and one that showed the app without `config` was red at its end (all tried) |
| 13 | P35, 8.8 | The two files that block Outlook lie at the top of the small copy, and once more in a folder beside it that every program of the copy has on its import path (`PYTHONPATH`, which no `switches` can change). The top of the copy itself is not put there. The time limit also holds when the program has started another one. A Ctrl+C is heard while a program works, and ends it. Kept from the programs besides: `PYTHONSAFEPATH`, `PY_COLORS`, `FORCE_COLOR` | A program started by its path, as `practice_window.py` will be, has the top of the copy not on its path: it found the PC's own pywin32 (looked up, not loaded). With the top of the copy on the path, a practice window that forgets to put the project folder there would pass its check and not start under your hand. One long wait for a program hears no Ctrl+C on Windows before the program has ended by itself (tried) |
| 14 | 10.2, the two rows of a run that stands still: `time_limit=20` | 40 seconds instead of 20 | A checker saw such a run need 12 on a slow, busy processor. The limit costs nothing while the check is green |
| 15 | 10.2, what five rows see besides | `test_run_refuses_to_start_…` makes a second run with T7's switch on. `test_run_leaves_nothing_…` makes a second run that never starts, and that one must not tell what became of the first. `test_outlook_is_refused_…` calls `gate.use()` and `gate.clear()` before it looks at the record. `test_t7_switch_…` starts with `QT_QPA_PLATFORM=minimal` and looks at the platform, at both names of F5, at what is left of pywin32 and at who would hand out `pythoncom` to somebody who loads it anew; one more inner test leaves a box open and must be reported, so these inner runs end red; `off` means the value `0`. `test_answers_go_to_the_box_…` uses the titles `Complete` and `Complete with Errors` for A and B; B is announced for two boxes (`times=2`) and opened once more at the end | With the switch on, F1, F9, F15 and half of F5 could be lifted without notice; T7 could get the look-alikes in the place of Outlook, or leave the way open behind it; an answer for `Complete` could be taken by `Complete with Errors`; and so on (planted: every check stayed green) |
| 16 | F9, P36, P44; 8.6 | At the very end of a test, when its own fixtures have ended, the fence waits for the worker threads of Qt that the test has started and left at work: half a second, and when one needs more, up to 5 seconds more. The window works meanwhile, and what the test has put in place by `monkeypatch` is still there; what one of its fixtures takes away at its end is gone. So what comes of the worker (a box, an attempt to reach Outlook, an error) counts for its own test. One that needs more than the half second is a finding too, also when it has ended meanwhile and nothing has come of it: `Nobody has waited for this worker thread, and it has worked on after its test: SendWorker`, or in the end `… and it is still at work: SendWorker`. The first of the two is left out when the test has failed, because it only follows from that. The fence counts its looks, not the time, so a PC that stands still for a while makes no worker late; and nobody at work must be seen three times in a row before the wait ends, because the end of one worker may start the next. When a worker is at work straight after the body, or the window has started one when it worked once more after it (16.8, point 107), a box that was announced is judged at the very end alone: it may come with the end of that worker. Every worker is noted when somebody asks for its `start()`; the note does not keep it alive, and whoever asks gets Qt's own method (`note_every_worker()` in `fence.py`). Straight after the body nobody waits, because a fixture may still hold the worker and let it go at its end. Not looked at: plain Python threads, of which the app has none, and what an earlier test or a fixture of a whole file has started | The driver sees a run that nobody has waited for (8.6); a test without the driver did not. What became of such a test hung on some milliseconds, and a harmless test behind it was red now and then. With the steps at the end of a test in the order before point 64, 20 of 20 such tests were red on an idle PC, but 4 of 12 on one busy processor; in the order since then none of 32; in three other orders 1, 4 and 19 of 20. At first the fence told only what came of such a worker, or that it was still at work after 5 seconds. So a test whose window went away with its body, or whose boxes were replaced by nothing, was green after a long wait that nobody heard of (point 85), and one that had announced the end box was red by chance (point 87). Now each that needs more than the half second is told, idle and busy (all tried); a quicker one stands among the limits. No test of part A, and none of the 82, makes the fence wait, but for the inner ones that are made for it |
| 17 | F9 (left open) | When the person stops the run by a Ctrl+C, or a test by `pytest.exit()`, the fence does what was handed in with `at_end_of_test()`, so a driver still ends its workers; but it waits for no worker and tells nothing of the test that was interrupted (one more hook, `pytest_keyboard_interrupt`). The same hook sets the time limit once more, and keeps Python's log from complaining that it has nowhere to write to (16.8, points 103 and 106) | The fixtures of that test end only when pytest is about to print its reports. The fence waited there for up to 5 seconds, and its finding then stopped pytest: the reports of all red tests before it were lost, and the exit code was 1 in the place of 2 (point 86). pytest takes its own limit off when it leaves the interrupted test: a fixture whose end stood still held the run for ever. And it has closed the output of the app's log by then: a window that the driver ended only there brought 56 lines of complaints behind the reports (all tried) |

**What the five checkers found, point by point.** The numbers are those of their joined list. Points 20, 21, 26, 27,
44 and 45 belong to other sections of this plan and are the coder's.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 1 | A test file outside `tests/`, named on the command line, runs with no fence at all | repaired, with the author's yes | The new file `conftest.py` at the top of the project refuses a run that asks for anything outside `tests/`: one plain line, exit code 4, and no test file loaded. It goes along into every small copy. Own check `test_run_outside_the_folder_tests_is_refused`. What it does not reach stands among the limits (below) |
| 2 | The look-alikes taken out of `sys.modules` | repaired | Ruling 9. `LookAlikeFinder` in `tests/support/fence.py`; own check `test_look_alikes_come_back_when_they_are_taken_out` |
| 3 | The second lock of a small copy does not hold for a program started by its path | repaired | Ruling 13. `tests/support/small_copy.py`; `test_small_copy_blocks_outlook_a_second_way` now starts a program both ways, and only looks before it loads |
| 4 | `config` loaded anew undoes the data fence; a data folder that has appeared is noticed only by the next run | repaired | Ruling 10. `point_data_folder_at()` and `data_folder_has_appeared()` in `fence.py`; own check `test_config_loaded_anew_is_noticed_and_fenced_again`. Left out: a comparison of all files of the project folder at the end of a run, for a file saved under a mere name such as `report.xlsx`; the exit gate compares them (Section 14, point 3) |
| 5 | `sys.exit()` in a button's code ends the run, with exit code 0 | repaired | Ruling 11. `tests/conftest.py`; own check `test_run_that_dies_is_red_and_says_where` |
| 6 | A test that ends right after starting a worker kills the run without a word; so does a widget without an application | repaired in part | Ruling 11: the run says why, where, and ends with exit code 1; and a widget always finds an application now (point 63). Not done: to keep a worker that goes away with its test. Thrown away right after its start it ends the real app too, and a fence that keeps it would hide that. One that is still there at the end of its test is waited for now (ruling 16) |
| 7 | `xfail`, `pytest.xfail()` and `unittest.SkipTest` hide what the fence has found | repaired | Ruling 7. `conftest.py`; four more variants of `test_a_breach_counts_whatever_became_of_the_body` |
| 8 | No time limit while a file is being loaded, nor after the last test | repaired | Ruling 11. `conftest.py`; own checks `test_run_stuck_while_a_file_is_loaded_ends_too` and `test_run_stuck_after_its_last_test_ends_too` |
| 9 | `main.main()` in a test: a second Qt application takes the run down in the next test | repaired | Ruling 11: the run ends at the guilty test and names it; a variant of `test_run_that_dies_…`. A check of `main.py` starts it as a program in a small copy |
| 10 | `real_outlook()` asks for the switch at the moment of the call | repaired | Ruling 8. `T7_IS_SWITCHED_ON` in `fence.py`; own check `test_t7s_switch_counts_only_from_the_start_of_the_run` |
| 11 | The fixed order of F9 is proven only in part | repaired | The box of `note_and_open_a_box` now comes from the window, a moment later: `test_run_goes_on_after_every_misbehaving_test` is red with either pair of steps exchanged |
| 12 | The gate's call of `connect(how)` is exercised by no check | repaired | Own check `test_gate_asks_a_pretend_how_it_connects` |
| 13 | The practice-window check cannot notice that programs are refused there | repaired | `test_practice_fence_in_one_call` starts a Python that does nothing |
| 14 | One warning of a library turns a check red | repaired | `test_run_goes_on_…` no longer looks at what follows the word `passed` |
| 15 | Nothing notices when the seven names are no longer set while `conftest.py` is loaded | repaired | The inner file of `test_run_leaves_nothing_in_its_folder` writes into the app's log while it is loaded |
| 16 | Two of the three records may be emptied when a test begins without anybody noticing | repaired | Ruling 2. The fixture of `test_a_fixture_of_a_whole_file_is_watched_too` now does all three wrong things, and each must be told |
| 17 | Nothing holds three settings of `pytest.ini` | repaired | Own check `test_settings_of_pytest_are_those_of_the_plan`: every line of 6.2 but the markers |
| 18 | The check of the stuck end is red on a slow or busy PC although the fence works | repaired | Its inner test fails without a trace, which pytest needed up to two seconds to put together; and ruling 14 |
| 19 | Windows of earlier tests are often never deleted | repaired | Ruling 12. `reset_application()` in `fence.py`; own check `test_nothing_is_left_on_the_application_or_the_current_folder` |
| 22 | The current folder is not put back after a test | repaired | Ruling 12. `fence_of_this_test` in `conftest.py`; the same check |
| 23 | The guard of the whole run is put in place only after the app has been loaded | repaired | The lines of `conftest.py` stand in another order: F5, the only one that loads the app, comes last. Tried with a module of the app that keeps one of Qt's functions; no check of its own |
| 24 | What one test copies, the next one finds on the clipboard | repaired | Ruling 12; the same check as point 19 |
| 25 | Fixtures of whole files share one data folder; their temporary files go into the PC's own | left as it is | Nothing real is reached, and no planned check needs such a fixture. A limit (below): it belongs to one test |
| 28 | What was noted before a test began is blamed on that test without saying so | repaired | Ruling 2: `Before this test began:` |
| 29 | Nobody looks whether the refusal of F1 names the folder | repaired | `test_run_refuses_to_start_beside_a_data_folder` |
| 30 | Further promises of Sections 7 and 8 without a check that would notice | repaired in part | Proven now: `fingerprint()` (own check `test_fingerprint_sees_every_change`), `breaches`, `titles()`, `unanswered()`, `shown` as a copy, `times`, a menu entry in `unused_answers()`, the same gate at a second call, the letters of P24, a check in T7's file, the value of the switch, both names of F5 with the switch on, announced boxes after a failure. The rest stands below |
| 31 | A test that skips itself hides an error of what was handed in, and an announced box that never came | repaired | Ruling 7; `test_what_is_left_for_the_end_is_done_before_the_look` |
| 32 | A body that fails with `pytrace=False` drops the findings from its report | repaired | Ruling 7; `test_a_breach_counts_…[fails without a trace]` reads what the terminal shows |
| 33 | Statements about records and locked names that contradict the rulings | repaired | With ruling 2 the descriptions of `gate` and `programs` are true again; `constants.py` says which of its names are locked |
| 34 | Some helpers have only the short description | repaired | `dialog_guard.py`, `fence.py`, `conftest.py` |
| 35 | With T7's switch on, F1, F9 and F15 could be lifted without notice | repaired | Ruling 15 |
| 36 | An answer announced for `Complete` could be taken by `Complete with Errors` | repaired | Ruling 15 |
| 37 | The list of the marked checks: sorting by numbers, and two kinds of wrong marker | repaired | Ruling 5 |
| 38 | Two line numbers and one sentence of the evidence file; one break loads the PC's own pywin32 | repaired | Every break was planted again, and the line numbers are those of the unbroken files. That break now only looks where pywin32 lies |
| 39 | Some thirty more single faults that nothing notices | left as it is | All but two were planted again then; the two came to light in the second round (point 49). Those that touch the real Outlook, or that later parts lean on, are proven now (points 16, 30, 48, 49 and 67); the others are harmless today and stand below |
| 40 | Colour settings of the PC, and `PYTHONSAFEPATH`, reach the small copies | repaired | Ruling 13; `test_small_copy_shields_its_programs` |
| 41 | The time limit of `SmallCopy` does not hold when its program has started another one | repaired | Ruling 13: the output goes into a file, not through a pipe; own check `test_small_copy_ends_its_program_after_the_time_limit` |
| 42 | With `-s` into a file or a pipe, a sign such as ⚠ turns a check red | repaired | `small_copy.py` prints its number in its place; `test_small_copy_shields_its_programs` |
| 43 | A Ctrl+C that arrives while the window's own code runs is swallowed | left as it is | The test is red and names it, and the person presses once more. The description in `conftest.py`, which promised more, says so |

**What the three checkers of the repaired fence found, point by point.** The numbers go on. Points 60 and 61 belong to
other sections of this plan and are the coder's. Each point was made to happen first, on the version they had seen.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 46 | While a small copy works, a Ctrl+C is not heard until its program has ended by itself | repaired | Ruling 13. `SmallCopy._start()` looks again and again whether the program has ended, and ends it when the run is stopped. Own check `test_ctrl_c_is_heard_while_a_small_copy_works`. With a real Ctrl+C and a program that wanted 12 seconds, the run was over after 12.4 seconds before and after 0.5 now |
| 47 | An error in the window's own code while leftovers are cleared away ends the whole run and names a harmless test | repaired | Ruling 12. `fence_of_this_test` in `conftest.py`; what comes of it is told with `Before this test began:`. Own check `test_error_of_a_window_left_behind_fails_one_test` |
| 48 | No check notices when the finder of ruling 9 stays inside `real_outlook()`, or is not put back after it | repaired | Ruling 15, `test_t7_switch_…[on]` |
| 49 | Six more likely mistakes go unnoticed and stand nowhere; point 39 said otherwise | repaired | Each is noticed now: `gate.clear()` that empties the record too, and one report for all runs of a small copy (ruling 15); a last look that asks for boxes alone (`test_a_fixture_of_a_whole_file_…`: the fixture does all three wrong things at its end too); a switch that replaces `PYTHONPATH` (`test_small_copy_blocks_…`); look-alikes that leave in place what stands under their names (`test_gate_asks_…`); a name dropped from the list of settings kept from a small copy (`test_small_copy_shields_…`, which now has them written out). The harmless ones they found stand below |
| 50 | A marker with a number in the place of a text counts as right and is missing from a work list; as a note it ends the list with an internal error | repaired | Ruling 5. `_faults_of_a_pin()` takes texts alone. Found on the way: pytest asks for the list also after a refusal, so with `--collect-only` even a marker without `gap` ended in an internal error; the list now leaves wrong markers out |
| 51 | F5's stand-in is lost once a test has loaded the app anew; `config` taken out, but not loaded again, is not fenced | repaired | Ruling 10. `point_data_folder_at()` in `fence.py`, `fence_of_this_test` in `conftest.py`; `test_config_loaded_anew_…` looks at both |
| 52 | `-p no:faulthandler` breaks every run | repaired | `set_time_limit()` in `conftest.py` sets no limit then. No check of its own (below) |
| 53 | After a test that leaves another listener for Qt's words, or none, a dying run is silent | repaired | Ruling 11. Not put back before the next test, as was suggested, but at the end of the guilty one: otherwise the listener of a whole file would hear nothing, and a check that waits for Qt's complaints would be green for nothing (tried). `test_run_that_dies_…[worker thrown away]` now begins with such a test |
| 54 | A second Qt application, where the first one was made only after the fence's set-up, takes the run down in the next test | repaired with point 63 | The application of the run is there before any test |
| 55 | A program that calls `pytest.main()` and goes on is ended when the time limit is over | left as it is | The documented command is not touched. A limit (below) |
| 56 | A row of the evidence file and a few descriptions are not exact; a name and a hook are missing here | repaired | The row now says `gate.breaches`; the descriptions stand right in `conftest.py`, `fence.py`, `small_copy.py` and `test_small_copy_shields_…`; `PROJECT_FOLDER` and `pytest_unconfigure` stand among the choices (below) |
| 57 | The limits do not name `--noconftest` | repaired | A limit (below) |
| 58 | The proposal of point 1: its words do not fit `pytest .`; it leaves out three ways around it; what changes here with it stands nowhere | repaired | The line of `conftest.py` at the top now also says how to ask for all tests; its description names those three ways and one more (`-c`) |
| 59 | Three things nobody had tried: a fixture that skips its test, a red test that leaves a worker running, a program in a small copy started with `-I` or `-E` | left as it is | Tried. The first tells what was asked for or opened, but not an announced box that never came, nor an error at the end. The second names the red test and goes on, but for a bare `QThread`. The third finds the PC's own pywin32 (looked up, not loaded). Limits (below) |

**What the three checkers of the finished version found, point by point.** The numbers go on. Each point was made to
happen first, on the version they had seen.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 62 | A test that gives up by `pytest.xfail()` goes on, and can pass | repaired | Ruling 7. `conftest.py` (where the line stands now: point 80); `test_a_breach_counts_…[gives up]` asks for the body's own words as well |
| 63 | While `conftest.py` loads the app, a run that dies says nothing, and one that stands still never ends | repaired in part | Ruling 11: the Qt application comes first, `SHARED_APPLICATION` in `conftest.py`. `test_run_that_dies_…[second application]` no longer asks for `qapp`; and the stand-in for the practice window in `test_practice_fence_in_one_call` makes its application first too. With a picture at the top of a module of the app the whole suite is green. Not done: to load the app only when the time limit and the listener stand. A misspelt name in the app would then end in an internal error of 28 lines, not in a short report. A limit (below) |
| 64 | pytest undoes a test's `monkeypatch` only after the fence has put its own things back | repaired | Ruling 12. `fence_of_this_test` in `conftest.py`; `test_nothing_is_left_…` leaves its folder in both ways now |
| 65 | A test that takes only the package `core`, `ui` or `utils` out of `sys.modules` makes every later test end in an error; one that shows the app without `config` is red at its end | repaired | Rulings 10 and 12. `fence.py`, in three places; one more inner test for `test_config_loaded_anew_…` and `test_run_goes_on_…`. What it does not cure: point 77 |
| 66 | The words `Before this test began:` are missing when the next test is skipped by a marker, and when a late thread asks while the next body runs | repaired in part | Ruling 2. `pytest_runtest_teardown()` in `conftest.py`; `test_the_very_end_of_a_test_…`. That a thread belongs to an earlier test nobody can see: a limit (below). The words are other ones now (point 82) |
| 67 | Three slips by which something noted would be forgotten; no check notices them | repaired | None of the three was there, but each would be noticed now: `test_outlook_is_refused_…` (`gate.use()`), and one more variant of `test_a_fixture_of_a_whole_file_…` (the fixtures `gate`, `programs` and `dialogs`). The descriptions of these fixtures no longer invite the slip |
| 68 | The list "What no check of part A would notice" is not complete, and nothing says so | repaired | It says so, and names what these three have planted (below) |
| 69 | Ways in which a run still ends without a word stand nowhere | repaired | Limits (below) |
| 70 | Two corners in which a skip still hides a finding | left as it is | This suite has neither. Ruling 7 and `conftest.py` no longer claim more; limits (below) |
| 71 | The description of `_build_look_alikes()` says more than is true | repaired | `fence.py`: the other modules of pywin32 are the PC's own |
| 72 | A bare worker thread that a red test keeps in hand: with the output in a pipe or a file, the reports of all red tests are lost | repaired | Ruling 11. `end_this_run()` in `conftest.py` writes out first what pytest has printed; no check of its own (below). The listener stays until the end of the program: point 76 |
| 73 | A PC that goes to sleep while a small copy works | left as it is | Not tried with a real sleep. But the clock of `SmallCopy` counts it: this PC had slept almost nine hours since its start, and all of them stood on that clock. With such a jump planted, the checks tried were red for nothing. A clock that leaves the sleep out has to be asked of Windows itself; for a check that is green when it is run again, a limit is enough (below) |

**What the two checkers of the last repairs found, point by point.** They looked at the repairs of the points 62 to 73
alone; the numbers go on. Each point was made to happen first, on the version they had seen and on the one before it.
When all rulings stood, the cases of the checkers and their rough later parts were run once more on all three
versions, some 230 of them. Whatever differs follows from a ruling, or is chance on all three alike (a program with
two Qt applications dies at its end, or it does not); nothing that the version before those repairs told rightly is
lost.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 74 | A test that starts a run and does not wait for its end is green, or a harmless test is red a second later; before the repair of point 64 its own test was red | repaired | The undoing of point 64 stays, because it closes more than it has opened. That the right test was red before was luck (ruling 16), so its old place alone would not do: now the fence waits for the worker. `note_every_worker()` in `fence.py`, `workers_left_at_work()` in `conftest.py`; own check `test_worker_nobody_waited_for_counts_for_its_own_test`. Not done: to find the workers by the code they are running. On a busy PC one that has only just been started runs none yet, and was missed. Nor to put a function of Python in the place of `start()`: joined to a signal that hands on a word, a harmless worker never began (both tried) |
| 75 | A test file that makes a Qt application at its own top ends the whole run in its first, harmless test; the guilty file is named nowhere | repaired | Ruling 11. `pytest_make_collect_report()` in `conftest.py`; own check `test_file_that_makes_an_application_or_a_window_is_named`. Found on the way, and opened by point 63 as well: when such a file could not be loaded, for a misspelt name below that line, its application went with it and took the program down (exit code 3221225477) before the misspelt name was told. The application is kept now, and the name is told; at its very end, when everything has been said, the program may still die |
| 76 | At the very end the program can die without a word again, because the application now outlives the listener | repaired | Ruling 11. The listener goes in a line of its own at the top of `conftest.py`, registered before PyQt is loaded: so it goes last, after PyQt has thrown the application away. One more variant of `test_run_that_dies_…`, `[window kept to the end]` |
| 77 | Ruling 10 said that a test may take out a package alone; the fence bears it, but later harmless tests that patch by name are red | left as it is | The ruling said too much. It says now what is true, and so does `fence.py`; a limit (below) names the way that disturbs nobody. Not done: to put back after each test what it has taken out. Tried, that cures a package taken out alone, but after a test that has loaded the app anew in part it lays old parts beside new ones, and two harmless tests that are green today were red |
| 78 | What the undoing of a test's patches itself sets off is lost, and the test's own listener still stands meanwhile | repaired | Ruling 12. `fence_of_this_test` in `conftest.py`; one more inner test for `test_the_very_end_of_a_test_…`. That the listener is back first has no check of its own (below) |
| 79 | A `config` that a test has loaded anew through `monkeypatch` keeps its shipped names after the test | repaired | Ruling 10. `fence_of_this_test` in `conftest.py`. No check of its own (below) |
| 80 | Started from a folder above the project, `xfail` hides findings again | repaired | Ruling 7. The hook `pytest_sessionstart` is taken back; its one line stands in `pytest_collection_modifyitems()`. No check of its own (below) |
| 81 | A window made at the top of a test file no longer ends the run; it saves into the folder between the tests, and its checks can be green for nothing | repaired | With point 75, by the same hook and the same check. For other objects of the app a limit (below) |
| 82 | `Before this test began:` stands where it is not true; and no check notices these words in front of everything the last look finds | repaired | Ruling 2: words that are true in either case. `test_a_fixture_of_a_whole_file_…` now wants each finding at the beginning of its line |
| 83 | Words: the way a run ends with exit code 0 while the app is loaded; the limit on late threads; a description in `conftest.py`; the order of application and fence | repaired | Three limits and an assumption (below), `conftest.py`, and the description of `apply_practice_fence()` |
| 84 | A shown window that an earlier test has left keeps Qt's own loop going | left as it is | A limit (below) for the checks of the practice window. The fence does not hide windows: a test without a loop of its own does not notice them |

**Technical choices made while the tests were written**

- `tests/conftest.py` sets `OPENBLAS_NUM_THREADS` to 1 when nobody has set it. openpyxl loads numpy where that is
  installed, and numpy reserves memory for each of a PC's processors: on this PC 702 MB in every program that loads
  it, 27 MB with the setting. A full run now needs about 189 MB at its peak, the programs in the small copies
  included. (On 26-12-2026 too many runs at once used up this PC's memory.) No test computes with numpy;
  `requirements.txt` does not ask for it.
- Twenty-nine checks stand in `tests/test_safety_net_fence.py` beside the 30 of 10.2, for what else the later parts
  rely on. Ten were there before anybody checked part A: a breach counts whatever became of the body; the very end of
  a test, and a fixture of a whole file, are watched too; programs started without `subprocess`; announced answers for
  every kind of box; two files for a window that takes one; a menu entry chosen as by a click; the small copy shields
  its programs, and blocks Outlook a second way; the practice window's fence in one call. Eleven came with the points
  of the first round, two with those of the second, two with those of the fourth, one with the author's yes to point 1,
  two with the last small points (16.6) and one with those of 16.8, where they are named; the third round brought one
  more variant.
- Names beyond Section 8, not locked: `DialogGuard.take_unused_answers()`; in `fence.py`, for `conftest.py` and
  `small_copy.py` alone, `PROJECT_FOLDER`, `T7_IS_SWITCHED_ON`, `data_folder_has_appeared()`,
  `do_what_was_handed_in()`, `uncaught_errors_noted()`, `note_every_worker()`, `reset_application()` and
  `small_copy_starts_a_program()`, and for itself `LookAlikeFinder`; in `constants.py` everything but the names of 8.1
  and the titles.
- Hooks of `conftest.py` that this plan did not have at first: `pytest_runtest_teardown` (ruling 2),
  `pytest_make_collect_report` (ruling 11: a test file that makes an application or a window), `pytest_unconfigure`
  (ruling 11: the time limit after the last test) and `pytest_keyboard_interrupt` (ruling 17: the person has stopped
  the run).
- What became of each inner test is read from pytest's own report file (`--junitxml`), which lies beside the copy, not
  from what the run prints.
- Where the report of an inner test shows lines of code, because its set-up or its body has failed with a trace, a
  check looks there for the fence's own words, never for a title alone: the title stands in the lines shown as well.
  One new check was blind for that reason, until a planted fault showed it (point 98).
- The folder of a run (`aet_test_run_…` in the PC's temporary folder) goes away when the run ends, also when it was
  refused. A run that is ended by force (F11, ruling 11, or from outside) leaves it there; it holds made-up data only.
- No check prints the PC's settings as a whole: they may hold passwords, and a red check would show them.
- A check that is red because a lock on Outlook is gone has loaded nothing of the PC's own pywin32: it looks where
  Python would find it, and stops there.

**Assumptions** (each stands in the code as well)

- Neither pytest nor the app's packages start a program during a run (F6), and nobody starts one by `QProcess`,
  `ctypes` or `win32api`.
- `tests/support/fence.py` is loaded before anybody moves `config.USER_DATA_DIR` (F1).
- The practice window makes its Qt application before it calls `apply_practice_fence()`, because that call loads the
  app (point 63); that order holds for 8.2 and 10.11 too. Only a program that then calls `main.main()`, as a check of
  `main.py` does, makes no application: `main.main()` makes its own, and with two of them 24 of 32 such programs died
  at their very end (exit code 3221225477), none of 16 with one.
- A worker thread is started by its own `start()`, as everywhere in the app (ruling 16). Two kinds are not noted, so
  nobody waits for them: a worker that a test starts by a function of its own around the genuine `start()`, for
  instance to count the starts, and one that was joined to a signal in one test and is started by that signal in a
  later one (point 90).
- A worker whose work is done comes to its end within the ten looks of `MOMENT_SECONDS`, half a second at least, also
  on a busy PC (ruling 16). Tried on one processor beside three programs that compute: no right test was told.

**Limits of the fence, for the later parts** (all tried, the last one without a real sleep; and nobody let a test get
as far as the real Outlook)

- A test file outside `tests/` has no fence: it would read and write the data folder beside the code, and in the
  second working copy nothing would stand between it and the real Outlook. The file `conftest.py` at the top refuses
  it (point 1), but only where pytest reads that file: not for a test file outside the project folder, a script that
  is started without pytest, a subfolder with a settings file of its own (or one named with `-c`), and the options of
  the next point. So every try is written into `tests/`.
- With pytest's option `--noconftest`, or a `--confcutdir` that leaves `tests/` out, pytest does not read
  `tests/conftest.py`: then the files in `tests/` have no fence either, and F1 does not refuse. With the option
  `--pyargs`, in a run that is started inside `tests/`, a test file outside that folder can be named as a module: it
  runs behind the fence, but nobody tells what it asked for. With `--import-mode=append` no run begins, because two
  files are called `conftest.py` (both 16.8, point 108). No command of this plan uses any of these.
- While `conftest.py` loads the app, before the first test file, neither the time limit nor the listener to Qt's words
  stands (point 63). A module of the app that waits at its top would hold every run for ever. One that makes Qt end
  the program there would end it without a word (exit code 3221226505), and one that calls `sys.exit(0)` there without
  a word, without a test and with exit code 0: so a run counts only with its last line, never by its exit code alone.
  No module does either today. Nor is anything said when Qt itself cannot start there, because its part for drawing
  off-screen is missing; in a trial the run stood still. An ordinary error, such as a misspelt name in the app, is
  told in a few lines (exit code 4).
- A run that ends in its middle still does not say why in these cases (points 69 and 63): the test that dies has put
  its own listener to Qt's words in place, as a style-sheet test does (CLAUDE.md, Standard 14); such a listener was
  put there at the top of a test file, or by a fixture of a whole file that never takes it away, and the run dies
  later (each with exit code 3221226505); a test, or a test file while it is loaded, throws away a second Qt
  application that it has made itself (3221225477; the list of threads names the line); somebody calls `os._exit()`,
  which ends the run with whatever exit code it is given, also with 0. The app does not call it.
- A fixture of a whole file, or of the whole run, has less of a fence than a test: all such fixtures share one data
  folder, their temporary files go into the PC's own temporary folder, an error in a button's code ends the run
  (ruling 11), and what they put in the place of `detect_new_outlook()` is replaced before each test (ruling 10). So a
  fixture that saves something or uses the window belongs to one test. An object of the app that is made at the top of
  a test file, such as a `SessionManager`, has no more of a fence: it saves into the folder that lies between the
  tests, and a look into `data_folder` is green for nothing. (Only a window is refused there: point 81.)
- When a fixture skips its test, an attempt to reach Outlook, a refused program and a box nobody answered are told all
  the same; an announced box that never came, an error of what was handed in, and a worker that has worked on after
  the test (16.8, point 110) are not. Two skips hide everything (point 70): that of a fixture of a whole file at its
  own end, after the last test of the run, and any skip in a class of `unittest`, where a failure of the test's own
  stands without the findings as well. This suite has neither.
- A worker that a test has left at work, and that comes to its end within the half second of ruling 16, is not told
  when nothing comes of it: the test may have looked at its run too early, and nobody says so (point 85). With the
  driver it is told, whether it was a run, a test email, a reading or an attempt to connect (8.6; 16.8, point 99).
- A plain Python thread that outlives its test, and a worker that needs longer than the 5 seconds of ruling 16, work
  on beside the later tests (point 90). While such a test has no pretend Outlook in the gate, they are refused like
  any other. What they ask for then is reported with that later test (ruling 2), and without the words `Before this
  test began:` as soon as it has begun, its set-up included; after the very last test of a run nobody reports it. When
  the later test has a pretend Outlook of its own, they get that one: their emails stand among its own, and this
  harmless test is red for them. After a forgotten worker the guilty test is red too, and first. Nor does a run
  without any test, such as `--collect-only`, report what its files asked for while they were loaded.
- When the person has stopped a run, nobody is told what the interrupted test had asked for or left open (ruling 17).
  A worker of it that is still at work goes on without what the test had put in place, until the program ends; the
  fence itself still stands (tried). The same holds for a test that calls `pytest.exit()` with the exit code 0: then
  only the last lines say that the run was stopped (16.8, point 105). And at the end of a fixture a `pytest.exit()`
  does not stop the run when the fence has a finding of its own there: pytest tells both with that test, which is
  red, and goes on with the next one (point 104). No test of this suite does either.
- A test that lets go of a tab or window right after it has started a worker of it, before that one has begun its
  work, ends the run (point 6). Once the work has begun, Python itself keeps the worker to its end, and the run goes
  on (point 90: 0 of 15 runs ended). In either case the test waits for the worker first. A test that fails keeps what
  it had in hand: one of the app's own workers then goes on with its work, the fence waits for it (ruling 16), and the
  run goes on. A bare `QThread`, which the app never uses, comes to no end by itself, and Qt ends the run when Python
  throws it away. Mostly that is when the run is over: the reports are there then, the one that names its test (ruling
  16) among them, and behind them Qt's reason. When it happens in a later test, the run ends there, and only that one
  is named.
- `main.main()` cannot be called inside a test, not even in the first one: it makes a second Qt application, and the
  run ends there and says so (ruling 11). A check of `main.py` starts it as a program in a small copy (point 9), and
  that program makes no application of its own (see the assumptions).
- What a test takes out of `sys.modules`, or loads anew, stays so for the tests behind it. The fence bears that
  (ruling 10). But a harmless test that says `core.outlook_sender`, or patches the app by such a name, can then be
  red, while the guilty one is green (point 77). So a test does it by `monkeypatch.delitem()`: pytest then puts
  everything back (tried with one package, and with the whole app).
- A window that an earlier test has left shown keeps Qt's own loop going: `exec_()` does not end when the window of
  the running test is closed (point 84). The driver hides its windows at the end of a test (8.6); a check that starts
  that loop first hides every other window that is still shown.
- A run that is started in a folder above the project, with nothing or `.` named, does not read `pytest.ini`: it would
  have no time limit, and the add-ons of the PC. The file `conftest.py` at the top refuses it (point 1), there with an
  error report and with exit code 2. pytest leaves its folder `.pytest_cache` in the folder above all the same (point
  96).
- The `conftest.py` of a subfolder of `tests/` that makes a Qt application or a window at its top is not refused as a
  test file is (point 94): pytest loads it without asking the hook of ruling 11. With the application the run ends in
  its first, harmless test, and that one is named; a window is not noticed at all. A guilty test file has the same end
  with pytest's option `--continue-on-collection-errors`. No part of this plan has such a file, and no command uses
  that option.
- A program of one's own that calls `pytest.main()` and goes on afterwards is ended 300 seconds after that run: the
  limit for the end of the program (ruling 11) counts for all that follows.
- The second lock on Outlook (ruling 13) does not hold for a program that a check starts in a small copy with Python's
  options `-I` or `-E`: Python leaves `PYTHONPATH` aside then. No check does.
- When the PC goes to sleep while a small copy works, its sleep counts for the time limit of that copy (point 73): a
  check can then be red for nothing, and is run once more.

**What no check of part A would notice.** The list names what the test writer and the checkers have planted, each
fault alone in the finished fence, with every check still green. It is not complete: there are other slips like these.
Whoever leans on one of them in a later part gives it a check there:

- `conftest.py`: `OPENBLAS_NUM_THREADS`, the names or Python's temporary folder not set back between two tests; a
  test's folder not removed at once; only one of the two resets of the log, or of the two `GATE.clear()`;
  `new_outlook_calls` not emptied; the look after the body as the outermost wrapper; the time limit not set again
  after a set-up that failed or after a test file that could not be loaded, or asked for although pytest's own is
  switched off (point 52); an uncaught error left out when the body has failed too; a box of a window left behind told
  without `Before this test began:`; F5 in front of F2, F4, F7 or the Qt application (point 63) while the file is
  loaded, or put in place before the tests alone; a second application looked for only when the body has not failed;
  one round for the window in the place of three; the listener to Qt's words put back before the next test, not at the
  end of the guilty one (point 53), or always the fence's own in the place of the one that was found, or put back only
  after a test's patches are undone (point 78); what pytest has printed last not written out when a run is ended
  (point 72); an error in undoing a test's patches not held back (point 64); the names of a `config` that a test has
  loaded by its patches not moved before these are undone (point 79), or an error in that not held back; the pretend
  Outlook taken out only after the undoing; `xfail` switched off in a hook that is not called when a run is started
  above the project (point 80); a worker that Qt has deleted already asked all the same, or only the first of several
  workers named (ruling 16); of the wait for them (points 85, 87 and 88): fewer than three looks without anybody at
  work enough, the time counted in the place of the looks, the wait ended at its limit although the last look has
  found nobody, a moment of ten times the length; a worker that has worked on told beside one that is still at work,
  or on top of a set-up that has failed; whether an announced box may come yet asked only after the window has worked,
  or also when the body has failed; a second, wrong message on a Python without PyQt5 (point 93); a test file that
  makes an application and then skips itself left a skip; what was noted thrown away when the end of a fixture has
  failed; a Ctrl+C or `pytest.exit()` in the body not let through at once; Qt's ordinary messages swallowed, or still
  handed to Python while the program ends; a Ctrl+C in the window's code not noted; the list of threads left out when
  a run dies; F1 not asked for `--collect-only`; T7's file known by its name alone, whatever folder it lies in.
- `fence.py`: an empty data folder, or a link that leads nowhere, not counted by F1; no look whether `config` is the
  app's own; the log's file not closed when its handler is taken off; another program than Outlook given the pretend
  one; an action that hands in another one; `pytest.fail()` in an action not caught; `SystemExit` in a plain thread
  taken for an error; an error of a plain thread noted without its trace; the leave to start a program given to every
  thread; a second program guard at a second call; the log not closed in the practice fence, or its refusal coming
  last. Two more would break a promise of this plan: a data folder that has appeared deleted (ruling 10), and F8
  lifted with T7's switch on (F13).
- `dialog_guard.py`: a dialog that stays open, or whose button is greyed out, counted as answered; an announced About
  box counted as unanswered; a menu that may not be given a place; Cancel in the colour chooser; ruling 6 for a
  message box.
- `small_copy.py`: the word `skipped`; an input for its programs that is not empty; what they print not shown; a time
  limit five times too long.

**The two corrected tests** (10.13) are changed exactly as written there. On one busy processor the reconnect test
failed 6 times in 1,500 as it was, and never in 1,500 as it is now.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part A: 210 breaks. 202 of them were planted again when the
points of 16.6 had been settled, and once more after those of 16.8, which brought the other eight. **New faults of the
app:** none came to light in this part. **Size:** 59 checks, 105 with their variants; with the 82 existing tests 187
passed, in about a minute (53 to 83 seconds beside other work on this PC).

### 16.5 One small file at the top of the project: proposed, allowed by the author and added (27-12-2026)

**What was done.** The author said yes on 27-12-2026, and the test writer added it at the beginning of part B, as
proposed: the file `conftest.py` at the top of the project, word for word as below; its check, in
`tests/test_safety_net_fence.py`; its name in `SMALL_COPY_TEST_PARTS`; its three breaks, seen red again, in `Phase 0.1
shown able to fail.md` (own 26); one sentence of `Phase 0.1 test disputes.md`; and the changes in 16.4. Tried once
more with the finished fence: of 25 ways to name something, from four folders, those that lie in `tests/` ran, and
every other one was refused before a test file was loaded. Five things in the proposal are out of date by now: the
figures at its end (16.4 has the new ones); "there in seven lines and with exit code 2" (point 97: with an error
report, of 23 lines at an ordinary start); what still comes of a run above the project (point 96); the place
`tests/support/constants.py:160` among its breaks (point 110: the evidence file has the present one); and its check,
which tries one path more, `tests/../test_try.py` (point 108). The rest of this section is the proposal as the author
allowed it.

**The hole** (16.4, point 1). pytest loads `tests/conftest.py`, and with it the fence, only for files in `tests/`. A test
file that somebody writes beside the code for a quick try, and names on the command line, runs without any of it: it uses
the data folder beside the code, and in the second working copy nothing stands between it and the real Outlook.

**The proposal** (written and tried by the test writer, and tried again by checkers). A second file `conftest.py`, at the
top of the project, refuses such a run with one plain line and exit code 4. The app never uses it, and a release to the
office leaves it out, like `pytest.ini`, `requirements-dev.txt` and `tests/`. As a new file outside `tests/` it needs the
author's yes (CLAUDE.md, Standard 1).

**With a yes**, the test writer adds at the start of part B: the file; its check, in `tests/test_safety_net_fence.py`; its
name in `SMALL_COPY_TEST_PARTS` (`tests/support/constants.py`), so that every small copy has it as well; its breaks in
`Phase 0.1 shown able to fail.md`, where some counts and line numbers move; one sentence of `Phase 0.1 test disputes.md`;
and the changes in 16.4 below. The coder names the file in Sections 6.1, 6.3, 7 and 8.8. **With a no**, everything stays as
it is, and every try is written into `tests/`.

The file, word for word:

~~~python
"""
FILE: conftest.py

PURPOSE: Refuses a test run that asks for anything outside the folder tests, because the fence stands only there.

CONTAINS:
- pytest_configure() — the refusal, before any test file is loaded

DEPENDS ON:
- nothing: for a file outside tests, pytest never loads tests/conftest.py, which puts up the fence

USED BY:
- pytest, for every file and folder of this project that is named on its command line

CHANGE LOG:
| Date       | Change  | Why                                                                                 |
|------------|---------|-------------------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part A: a quick try beside the code ran with no fence at all; it     |
|            |         | read and wrote the data folder beside the code and was on its way to the real       |
|            |         | Outlook                                                                             |
"""

# Group 1: Python standard library
from pathlib import Path

# Group 2: Third-party libraries
import pytest

TESTS_FOLDER = Path(__file__).resolve().with_name("tests")
REFUSAL = (
    "Not started: {outside} does not lie in {tests}. Only there does the fence keep a test away from the office's "
    "data, the real Outlook and other programs. Put the test file there; for all tests, name that folder or nothing."
)


def pytest_configure(config: pytest.Config) -> None:
    """
    WHAT:
        Ends the run before a test file is loaded when a file or folder on its command line lies outside tests.

    WHY ADDED:
        pytest loads tests/conftest.py, and with it the fence, only for files in that folder. A test file beside
        the code ran without any of it, and the run was green (tried).

    CALLED BY:
        → pytest, once, after the command line has been read

    EDGE CASES HANDLED:
        - Nothing is named → pytest.ini fills in the folder tests
        - The whole project is named (`pytest .`) → refused as well, because it holds more than tests; the line
          says how to ask for all of them
        - Several are named → one outside is enough

    ASSUMPTIONS:
        - Not covered, because pytest does not read this file then (all tried): a test file outside the project
          folder; a script that is started without pytest; a subfolder with a settings file of its own, such as a
          second pytest.ini, or one named with -c; the options --noconftest and --confcutdir.

    PARAMETERS:
        config (pytest.Config): holds what was asked for.

    RETURNS:
        None. Raises pytest.UsageError for a refused run: one plain line, exit code 4.
    """
    started_in = config.invocation_params.dir
    for argument in config.args:
        asked_for = (started_in / argument.split("::")[0]).resolve()
        if not asked_for.is_relative_to(TESTS_FOLDER):
            raise pytest.UsageError(REFUSAL.format(outside=asked_for, tests=TESTS_FOLDER))
~~~

Its check:

~~~python
def test_run_outside_the_folder_tests_is_refused(tmp_path):
    """The file conftest.py at the top: a quick try beside the code never runs, because it would have no fence."""
    copy = SmallCopy.make(tmp_path, {"test_inner.py": LEAVES_A_TRACE_WHEN_LOADED})
    quick_try = copy.folder / "test_try.py"
    quick_try.write_text(LEAVES_A_TRACE_WHEN_LOADED, encoding="utf-8")

    for asked_for, outside in (
        (["test_try.py"], quick_try),
        (["tests/test_inner.py", "test_try.py::test_inner"], quick_try),
        (["."], copy.folder),
    ):
        run = copy.run(*asked_for)

        assert run.exit_code == constants.EXIT_REFUSED
        assert run.new_files == [], "a test file was loaded"
        [line] = lines_of(run)
        assert line.startswith(f"ERROR: Not started: {outside} does not lie in {copy.folder / 'tests'}.")
~~~

Its breaks, each seen red:

| The change | Where | What the check then said |
|---|---|---|
| The refusal left out of the file `conftest.py` at the top | `conftest.py:69` | Exit code 0 instead of 4: the quick try beside the code ran |
| Only the first name on the command line looked at | `conftest.py:66` | The same, when a file in `tests/` is named before it |
| That file not taken along into the small copies | `tests/support/constants.py:160` | Exit code 0 instead of 4 |

What then changes in 16.4 (a line that begins with a minus goes, one with a plus comes):

~~~diff
-| 1 | A test file outside `tests/`, named on the command line, runs with no fence at all | left as it is, until the author decides | It needs a new file at the top of the project, `conftest.py`, and only the author can allow one (Standard 1). It lies ready, with its check, as a proposal; tried, the whole suite is green with it. Until then a limit (below) |
+| 1 | A test file outside `tests/`, named on the command line, runs with no fence at all | repaired, with the author's yes | The new file `conftest.py` at the top of the project refuses a run that asks for anything outside `tests/`: one plain line, exit code 4, and no test file loaded. It goes along into every small copy. Own check `test_run_outside_the_folder_tests_is_refused`. What it does not reach stands among the limits (below) |
-| 58 | The proposal of point 1: its words do not fit `pytest .`; it leaves out three ways around it; what changes here with it stands nowhere | repaired | In the proposal: its line now also says how to ask for all tests; its description names those three and one more (`-c`); this section and the evidence file, as they would read, lie with it |
+| 58 | The proposal of point 1: its words do not fit `pytest .`; it leaves out three ways around it; what changes here with it stands nowhere | repaired | The line of `conftest.py` at the top now also says how to ask for all tests; its description names those three ways and one more (`-c`) |
-- Twenty-five checks stand in `tests/test_safety_net_fence.py` beside the 30 of 10.2, for what else the later parts
+- Twenty-six checks stand in `tests/test_safety_net_fence.py` beside the 30 of 10.2, for what else the later parts
-  of the first round, two with those of the second and two with those of the fourth, where they are named; the third
-  round brought one more variant.
+  of the first round, two with those of the second, two with those of the fourth and one with the author's yes to
+  point 1, where they are named; the third round brought one more variant.
-- A test file beside the code, outside `tests/`, has no fence when it is named on the command line (point 1): it reads
-  and writes the data folder beside the code, and in the second working copy nothing stands between it and the real
-  Outlook. So every try is written into `tests/`. A plain script, and a test file outside the project folder, have no
-  fence whatever is decided.
+- A test file outside `tests/` has no fence: it would read and write the data folder beside the code, and in the
+  second working copy nothing would stand between it and the real Outlook. The file `conftest.py` at the top refuses
+  it (point 1), but only where pytest reads that file: not for a test file outside the project folder, a script that
+  is started without pytest, a subfolder with a settings file of its own (or one named with `-c`), and the options of
+  the next point. So every try is written into `tests/`.
-- A run that is started in a folder above the project, with nothing or `.` named, does not read `pytest.ini`: it has
-  no time limit, and the add-ons of the PC are on. The rest of the fence holds there (point 80). No command of this
-  plan starts there.
+- A run that is started in a folder above the project, with nothing or `.` named, does not read `pytest.ini`: it would
+  have no time limit, and the add-ons of the PC. The file `conftest.py` at the top refuses it (point 1), there in
+  seven lines and with exit code 2.
-**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part A: 182 breaks, all planted again in the finished
-fence. **New faults of the app:** none came to light in this part. **Size:** 55 checks, 101 with their variants; with
-the 82 existing tests 183 passed, in about 45 seconds.
+**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part A: 185 breaks, all planted again in the finished
+fence. **New faults of the app:** none came to light in this part. **Size:** 56 checks, 102 with their variants; with
+the 82 existing tests 184 passed, in about 45 seconds.
~~~

### 16.6 The last look at part A: 13 small points for the start of part B (27-12-2026)

Two fresh checkers looked only at what the last settling of 16.4 had changed (points 74 to 84), on the version before
it and on the finished one. Nine of these eleven points hold as 16.4 says, and two but for the cases below (74: points
85 to 90; 78: point 95). The counts of 16.4 and the line numbers of all 182 breaks are right; the breaks they planted
again, all 15 new ones among them, were each red for the reason given.

Nothing they found lets a test reach the office's data, the real Outlook or another program. Points 85 to 87 need a test
that does not wait for the run it has started, and the driver (8.6) waits, or fails the test itself. So the coder did
not have part A opened once more: each round of repairs had brought something new with it. **The test writer of part B
settles these points first of all,** in the files of part A and in the way of 16.4: each is made to happen first, then
it is repaired, with a check or a planted break where that is worth it, or it is left as it is with a reason.

The cures named here are proposals. The checkers tried them in copies of their own: those of points 85 to 89 together
(the whole suite and 49 rough later tests: 230 passed, 2 skipped), and those of 93 to 95 together (all checks of the
fence passed, the rough later tests as without them). All eight together: not tried. The cure of 85 builds on that of 88.
The coder has made points 85, 86 and 87 happen as well; those numbers stand in brackets.

**What helps with it** lies in `C:\Apps-dev\_claude-scratch` on this PC, outside git, until part B is closed: the
reports of the two checkers (`findings\H1.md`, `H2.md`), their cases and cures (`h1_work`, `h2_work`), the 49 rough
later tests (`g2_work\cases\mylater`), the files of 16.5 as they would be taken over (`proposal`), and in `pa_work`
the test writer's own tools: `run_breaks.py breaks_part_a.py` plants the breaks of part A once more, in copies of the
folder `part_a` beside it, and `write_evidence.py` writes `Phase 0.1 shown able to fail.md` from the results. Every
change in the files of part A moves the line numbers in that file. Test programs are started there through
`gentle.py`, which lets no more than five work at the same time (RESUME_CONTEXT, lesson 21).

| Point | Where | What was seen | The cure that was tried |
|---|---|---|---|
| 85 | `workers_left_at_work()` in `conftest.py`; ruling 16, "Now each of them is" | A test that does not wait for the end of its run is green when nothing comes of that end, and the fence waits for up to 5 seconds without a word: with the tab as a local variable, which goes with the body, 16 of 16 times (3 of 3); with the app's boxes replaced by nothing, as in the fixture `tab` of `tests/test_send_ux.py`, 8 of 8 (3 of 3). What the test itself claims is still true, and no other test is harmed; only the mistake is not told. The version before was mostly red there, nearly always at a harmless test. With the genuine boxes, with the fixture `outlook` or with the whole window it is always told | A worker that needs more than half a second longer than its test is a finding too, also when it has ended meanwhile. No false alarm in the 82, in 14 right tests (also on a busy processor), in the rough later ones, or in the fence's own |
| 86 | `fence_of_this_test`; the description of `pytest_runtest_call`, "The person stops the run → at once" | After a Ctrl+C or `pytest.exit()` in a test whose worker is at work, the reports of all red tests before it are lost: the fixture ends while pytest is about to print them, the fence waits there, and its `pytest.fail()` stops pytest. Exit code 1 in the place of 2, 4 of 4 times (4 of 4). New since ruling 16. Right with a driver that ends its workers, and when the Ctrl+C comes only during the wait | The hook `pytest_keyboard_interrupt()` notes in `RUN` that the person has stopped the run; then the fence neither waits for a worker nor calls `pytest.fail()` |
| 87 | `end_of_test()`, `take_unused_answers()`; the first line of `test_worker_nobody_waited_for_…`, "so what comes of it is not chance" | A test that announces the end box `Complete`, but waits only for the last email, is red by chance: 37 of 240 times (12 of 60). It is always the right test, but its report contradicts itself: `This box was announced and never came`, and then `Nobody answered this box`, both about `Complete`. The version before did the same | When a worker of the test is still at work straight after the body (looked at before the window works), the announced boxes are judged at the very end alone, after the wait: 0 of 360 red |
| 88 | `workers_left_at_work()`, "that one is waited for as well" | Not always: when one worker ends between the window's work and the look, the wait is over, and what it says after that may start the next. 10 of 120 chains of twelve computing workers were let go in their middle; none of 120 with the app's own list and folder. No worker of the app starts another today | Stop only after two looks in a row with nobody at work, the window at work before each |
| 89 | The same, `QThread.isRunning(own)` | A right test that puts an `isRunning()` of its own on `QThread` itself is red after 5 seconds. On the app's own class it is right | `QThread.isRunning` kept when `conftest.py` is loaded, as with the clock and the pause |
| 90 | Words of 16.4, and of `note_every_worker()` in `fence.py` | Four sentences say too much. (a) Limits, and `note_every_worker()`: a test that lets go of a tab or window while a worker of it is at work "ends the run". Only while that worker has not begun its work; after that Python keeps it, and 0 of 15 runs ended. (b) Limits: a thread or worker that outlives its test is "refused like any other". Not when the later test has a pretend Outlook of its own: that one gets the leftover's emails, and the later, harmless test is red for it. After a forgotten worker the guilty test is red too, and first. (c) Ruling 16: "the test's stand-ins are still in place". Those of `monkeypatch` are; what a fixture of the test takes away at its end is gone. (d) The assumption about `start()`: a worker is not noted either when a test counts the starts by a function of its own around the genuine one, or when it was joined to a signal in one test and is started by it in another | The words |
| 91 | 8.7, the fixture `outlook` (no fault of part A) | With `gate.clear()` at the fixture's own end, a test that starts the window as `main.py` does, and does not wait for the connection, is green on an idle PC (8 of 8) and red on a busy one (14 of 14) | **Done by the coder:** 8.7 now leaves the taking out to the fence, which does it after its wait. Tried: green in both (5 of 5, busy 6 of 6), and a forgotten run is still told (6 of 6) |
| 92 | "What no check of part A would notice" | Two more slips, each of which would blame a harmless test again: a worker waited for only when the body has not failed; only the last started worker noted | One inner test that leaves two workers, and one that fails with a worker at work; or both slips named in the list |
| 93 | `conftest.py`, the line with `atexit.register` | On a Python without PyQt5 the right message, `No module named 'PyQt5'`, is followed by a wrong one: `NameError: name 'qInstallMessageHandler' is not defined` | `lambda: "qInstallMessageHandler" in globals() and qInstallMessageHandler(None)` |
| 94 | `pytest_make_collect_report`, "and of each folder and class"; ruling 11 | A `conftest.py` in a subfolder of `tests/` that makes a Qt application at its top is still named nowhere: the run ends in its first, harmless test and names that one (3 of 3). A window made there is not noticed at all. The version before did the same, and no part of this plan has such a file. A guilty test file has the same end with pytest's option `--continue-on-collection-errors`, which no command of this plan uses | A hook `pytest_plugin_registered(plugin)` that looks at the application and the windows when the plugin is another `conftest.py`; or a sentence among the limits |
| 95 | `fence_of_this_test`, the last look; point 78 | A box that opens while the patches of a test are undone is lost: the test's own guard answers it, and nobody reads its notes any more. An error, an attempt to reach Outlook and a program in the same place are told. No window of the app opens a box when it is thrown away | `in_one_text(what_was_noted(guard) + what_nobody_caught(errors))` in that look |
| 96 | Words of 16.4, limits: a run started above the project, "The rest of the fence holds there" | Two things more do not hold there: pytest writes its folder `.pytest_cache` into the folder above (F12); and the PC's add-on for Qt loads PyQt before `tests/conftest.py` is read, so that a window kept to the end still ends the program without a word | The words. With the file of 16.5 such a run is refused |
| 97 | Words of 16.5: "there in seven lines and with exit code 2" | The exit code is right; how many lines come depends on pytest's options (23 at an ordinary start) | "there with an error report and with exit code 2" |

**How the points were settled** (by the test writer, at the beginning of part B, in the night of 27 to 28-12-2026).
Each point was made to happen first, on the version the two checkers had seen, with their cases or with one of the
test writer's own. The cures stand in the fence together. Then the checkers' cases were run once more on both
versions, 81 of them for the points 85 to 92, and the rough later tests, also on one busy processor: they end
differently only where a point wants it, or by chance on both alike. A point that comes from this work itself follows
at the end.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 85 | A test that does not wait for the end of its run is green, after a wait nobody hears of | repaired | Ruling 16: a worker that needs more than half a second longer than its test is told, also when it has ended meanwhile. The fence counts its looks, not the time as in the checkers' cure, so that a PC that stands still makes no right test red; and after a failure of the test it is not told on top. `end_of_test()` and `workers_left_at_work()` in `conftest.py`, `MOMENT_SECONDS` in `constants.py`; own check `test_worker_that_works_on_after_its_test_is_told`. No false alarm on one busy processor: the 82 existing tests six times, 14 right tests of a checker five times, the rough later ones twice. A quicker worker of which nothing comes is still not told: a limit |
| 86 | After a Ctrl+C or `pytest.exit()` in a test whose worker is at work, the reports of all red tests before it are lost | repaired | Ruling 17. `pytest_keyboard_interrupt()` and `fence_of_this_test` in `conftest.py`; own check `test_run_that_the_person_stops_still_tells_its_reports`. Exit code and reports are right now after a Ctrl+C in a body, in a set-up, during the wait and twice in a row, and after `pytest.exit()`. What was handed in is still done. What the interrupted test had asked for is not told: a limit |
| 87 | A test that announces the end box, but waits only for the last email, is red by chance | repaired | Ruling 16: with a worker at work straight after the body, announced boxes are judged at the very end alone. `end_of_test()`; one more inner test for `test_worker_nobody_waited_for_…`. The checkers' case: 29 of 120 red before, none of 240 now |
| 88 | A worker that is started by the end of another is not always waited for | repaired | Nobody at work must be seen three times in a row (`LOOKS_IN_VAIN`): with the two looks of the checkers' cure 1 of 288 chains of quick workers was still let go in its middle, with three none of 384 (before: 16 of 144). One more inner test for the same check; its break needs a planted pause, because the gap is met by chance alone |
| 89 | A right test that puts an `isRunning()` of its own on `QThread` itself is red | repaired | `IS_RUNNING` in `conftest.py` is Qt's own, kept when the file is loaded; one more inner test for the same check |
| 90 | Four sentences that say too much | repaired | (a) and (b): two limits of 16.4; (c): ruling 16; (d): the assumption about `start()`. (a) and (d) also in the description of `note_every_worker()` in `fence.py`. (d) is left as it is: to note a start that is asked of the class breaks other tests (a checker's trial) |
| 91 | The fixture `outlook` must not take its pretend out of the gate itself (no fault of part A) | done by the coder | Seen again on a busy processor: with the taking out left to the fence 12 of 12 runs were green, with `gate.clear()` in the fixture 1 of 12 was red. Because 8.7 leans on this order now, the same check also notices when the fence takes the pretend out before it has waited (one more inner test) |
| 92 | Two more slips that would blame a harmless test, and no check notices them | repaired | Both are noticed now, by two more inner tests for the two checks about workers: a set-up that fails and leaves two of them, and a body that fails with one at work. (Where the checkers had planted the first slip, it meant a failed set-up, not a failed body; both are looked at) |
| 93 | On a Python without PyQt5 a wrong message stands behind the right one | repaired | The line with `atexit.register` in `conftest.py`, as proposed. No check of its own: the list in 16.4 names it |
| 94 | A `conftest.py` in a subfolder of `tests/` that makes a Qt application or a window at its top is named nowhere | left as it is | No part of this plan has such a file, and one more hook would have to be proved like the others (P37). The description of `pytest_make_collect_report()` no longer claims more, and a limit of 16.4 says what happens |
| 95 | A box that opens while the patches of a test are undone is lost | repaired | Ruling 12. The last look of `fence_of_this_test` asks for all records, as proposed; `test_the_very_end_of_a_test_…` wants the box as well as the error |
| 96 | Words: two things more that do not hold in a run started above the project | repaired | With the file of 16.5 such a run is refused before a test file is loaded. What is left of it, the folder `.pytest_cache` in the folder above, stands among the limits |
| 97 | Words of 16.5: "there in seven lines" | repaired | 16.4 says "with an error report", and 16.5 that its own words are out of date |
| 98 | Found on the way: a check that looks for the title of a box in the report of a test whose set-up or body has failed is green for nothing, because pytest shows the lines of the code there as well, with the title in them | repaired | It was one of the new checks of this step, and only its planted fault showed it. It looks for the fence's own words now. The earlier checks of part A were thought to do so already; seven of them did not, and were put right after Codex's review (its finding 5). For the later parts it stands among the choices of 16.4 |

### 16.7 Part B: the helpers (27 and 28-12-2026, throwaway copies, this PC)

This is row B of 6.3 from `tests/support/hold.py` up to `tests/test_safety_net_support.py`, with spike SP5. The checks
of 10.4 and 10.5, and parts C to E, are written by others on top of these files, side by side. So every row of 10.4 to
10.11 was read with one question: what does it need from the helpers, and is it there? Whatever uses them in a way of
its own was tried roughly on the real window: 219 small tests, all green. What was missing was added (ruling 1). Three
checkers then looked at the finished helpers; what they found, and what became of it, stands in 16.8. This section
describes the helpers as they now stand, with all of that.

**The spike, repeated with the finished office**

| Spike | Answer |
|---|---|
| SP5 | Yes: 101 written by openpyxl reads back as `101`, and so does 101.0, because openpyxl writes both as `101`; the text "101" stays a text. Only where another program has written `101.0` into the file does the app hold `101.0`, and then no file name holds the code. `test_made_up_office_is_what_the_plan_says` compares the codes sign by sign, as the app makes them |

**Rulings:** where the helpers depart from this plan, correct it or decide what it left open

| No. | Place | Ruling | Why |
|---|---|---|---|
| 1 | 8.6: what the rows need and the plan's names do not give | Three additions, none of them locked. `.choose_in_menu(entry)` chooses an entry of the window's menus by the end of its text (`MENU_…` in `constants.py`) and announces nothing. `.ticked(on_screen=True)` gives the rows whose box a person sees ticked; `.ticked()` alone gives all that the app holds, also one that a search hides and one that is no longer in the list. `.save_profile(path, box="Profile Saved")` takes the title of another end box | `test_profile_that_breaks_off_leaves_half_of_itself` (10.10) brings other boxes than those `.load_profile` announces. `test_shorter_list_at_restore_keeps_ticks_nobody_can_see` (10.10) needs both kinds of ticks. In `test_save_cut_off_half_way_…[profile]` (10.7) the box is `Save Error` |
| 2 | 8.4, `FakeMailItem` | An email that was in hand when its test ended has ` dropped` behind its last step (`send dropped`). `subject` and `html_body` start as `NEVER_ASSIGNED` too | Nobody has refused it, and a red check should show what became of it. An app that forgets to set the subject must not look like one that sets an empty one |
| 3 | 8.4, `.hold_connection()`, `.hold_send(n)`; 8.6, `.hold_next_load()`, `.hold_next_scan()` (left open) | Asked for twice, they hold the two next attempts or readings, in this order, each at a hold of its own. `hold_send(n)` asked for twice for the same email gives the same hold | One hold cannot wait for two; two holds at one email would need two releases |
| 4 | 8.6, how a window ends; 10.3, `test_end_of_a_test_is_silent`, its last break | A worker of a window that has ended is turned away wherever it asks next: when it connects, creates an email, hands one over, saves, begins a reading or takes the next file of it, or comes to a pause. So it comes to no hold any more, and uses none up. The break "let go only those that already stand at their hold" therefore needs six small edits at once; the evidence file names their places | One layer was not enough: the app tries its second way as soon as a connection is refused (tried). With all of them it makes no difference where the worker is when its window ends |
| 5 | 8.6, `.compose` ("waits until the window has taken the letter over") | The window waits 0.3 seconds after the last key. The driver does not: it stops that timer, lets it fire at once by its own signal, and then looks whether the window has taken the letter over | The same code of the app runs, and a timer that is joined to nothing is noticed (own check). Waiting would cost 0.3 seconds in each of the many checks that begin with Office ready |
| 6 | 8.6, `.ready_to_send()` | Nothing of a campaign that was set up before stays: both switches for files are put on, and the Universal BCC is emptied where the campaign has none. Preview mode, the delay and the chosen mailbox are left alone | Several rows of 10.4, 10.9 and 10.10 set up a second campaign in the same window |
| 7 | 8.6, `.load_list()` | It fails its test when the list has not arrived: the file cannot be loaded, or another load is going, or a hold stops it; also when the window held the same workbook before (16.8, point 117). A check of such a case uses `.browse_list()` or `wait=False` | The columns would be set on the list that stood there before, and the check would go on with the wrong clients |
| 8 | 8.6, `.wait_run_end()` | When its box had come before the wait began, the failure says so | It happens as soon as a step between the click and the wait lets the window work, and "no box" alone would send the reader the wrong way |
| 9 | 8.6, `.run_record()`, `.checkpoint()` | A run whose end the window has handled gets a moment for its thread to end, before it counts as going | The app tells the window first and ends its thread after that: without the moment it would be chance whether the file may be read |
| 10 | 8.6; 10.3, `test_drivers_stand_ins_end_with_the_test`: "the four places of the app the driver replaces" | They are four kinds of work, but five functions: the app reads a workbook by `load_file`, and by `load_file_with_offset` after Apply, and after Refresh when "Data starts at" says something else than 1 and 1. The driver holds and notes both. Beneath the save stand four more, in the place of Python's own `os.replace`, `os.rename`, `os.remove` and `os.unlink`: they turn away a worker of a window that has ended, and nobody else (16.8, point 126) | With the first alone, `.hold_next_load()` would let Apply through (own check). By the app's own function alone, a later version could save past the driver |
| 11 | 10.3, `test_driver_reaches_office_ready[slow workbook, slow folder]` | The slow reading sends the window its message 50 times over, each time waiting until it was handled | With one message the check could fail only by luck: of the three times that the break of the third variant was planted, the check was green once. A step in passing lets the window handle up to nine such messages (tried on a busy processor) |
| 12 | 10.3, `test_a_hold_nobody_releases_fails_its_test` | Whether the held email went out by itself is asked by the inner test; the check then wants the words of the fence at the very beginning of its report | pytest shows what an inner test prints only when it fails: with the fence blind, the check was red for want of a printed line, not for the word `passed` |
| 13 | 10.3, `test_made_up_office_is_what_the_plan_says` ("codes are whole numbers") | The codes are compared as the signs the app makes of them, and shown able to fail by a change of the app (`core/excel_handler.py`: whole numbers read as `201.0`) | openpyxl cannot write 201.0, so no change of the office could turn a comparison of the kinds of number red |
| 14 | 10.3, `test_restart_and_kill_differ` | The first window is shown at the beginning. At the end it must be hidden, and the new one shown | A window that was never shown counts as hidden: the look proved nothing |
| 15 | 10.3 ("these rows prove the helpers, not the app"); P13 | The checks the plan does not name go round the faults of version 1.8.0 as well, and none of them carries a marker. Since 16.8 (points 128 and 133) seven checks, some of 10.3 among them, also go round what else 1.1, 1.2 and Change 2 will repair. What a later version still turns red stands in 16.8 | Six of them met G4, G71, G115 or G116 at first and would have turned red when these are repaired |

**What was changed in the files of part A.** `tests/conftest.py`: the fixtures `outlook`, `office` and `app`, their
imports, one line in `what_was_noted()` (a hold that ran out), and the words that belong to these. `constants.py`: new
names at its end, and its head. Nothing else; what 16.8 has changed there stands there.

**Technical choices made while the helpers were written**

- There is one set of the driver's own stand-ins for each test. The first window of the test puts them in place,
  through the test's `monkeypatch`, and every later one shares them: so the holds and the switch for saves hold for
  all windows.
- A run is known by its worker itself, not by the number of its thread, and the pretend Outlook knows the thread that
  connected by a mark of its own: Windows gives the number of a thread that has ended to a later one (here after some
  9,000 threads).
- To cut a worker off takes three steps: it is silenced, it is taken off everybody who listens to it, and what it has
  told the window already, but nobody has heard yet, is thrown away. Each step alone lets something through (tried).
- The waits of the driver look every 5 milliseconds and let the window work between two looks. They use a clock and a
  pause of their own, so a check may replace those of Python.
- What the pretend Outlook hands to the app has exactly the names the app uses. The fields of an email can be set but
  not read, because the app never reads them back.
- Each made-up file holds the name of its folder and its own, so no two are alike, and a check can tell by the bytes
  which one was attached.
- `openpyxl` is loaded only when a workbook is written. In a test run that spares nothing: the app itself loads it as
  soon as `tests/conftest.py` loads the app (16.8, point 124).
- 46 checks stand in `tests/test_safety_net_support.py` beside the 17 of 10.3. Most of them prove that a helper fails
  its test where it has to: a helper that keeps silent there lets a later check be green for the wrong reason. The
  others prove names that no row of 10.3 uses.
- Names beyond Section 8, not locked: in `hold.py` `wait_until()`, `let_the_window_work()`,
  `take_holds_that_ran_out()`, `Hold.is_set` and `Hold.is_holding()`; in `fake_outlook.py` `FakeOutlook.holds()`,
  `FakeOutlook.cut_off()`, `MadeUpRefusal` and `WrongOutlookCall`; in `dummy_office.py` `whole_mapping()`; in
  `app_harness.py` those of ruling 1; in `constants.py` the names under the heading of part B.

**For the writers of the rows 10.4 to 10.11.** How to use the helpers stands at the head of each file, above all of
`app_harness.py` ("What a check has to know"). What else came up while the rows were tried:

- What the points of 16.8 have changed for whoever writes a check stands there, in a list of its own.
- `support.hold.wait_until(condition, "what it is")` waits for anything the driver has no name for. The fixture
  `wait_until` of `conftest.py` is another one, with other words. An example: the search box of the Recipients tab
  works a quarter of a second after the last key, so a check waits until the table shows what it finds.
- A check that counts what the pretend Outlook was handed counts over the whole test: a restart or a second window
  begins no new list. Keep `len(outlook.items)` before the step that matters.
- A check that wants one of the app's two ways to connect refused puts a `connect(how)` of its own in the place of
  `outlook.connect`, by `monkeypatch`, and calls the one it finds there for the other way (T7).
- Whatever wraps the pretend application, as T7 does, passes every name on, set or read; only then does a wrong name
  still raise.
- Where a break of C11 lets the app do its work inside the click, the holds do not wait and the box comes before the
  click is over. The driver then hangs nowhere, and `.threads()` gives the window's own number (tried with all five).
- A slow worker of a check's own must not be slow by a mere pause, or by one message to the window: whether the check
  can fail then hangs on luck (ruling 11). A hold is the better way. Plant a break more than once.
- A test that fails in the middle of a run, at a hold, or with a second window open keeps its own failure, and the
  tests behind it are not disturbed (tried in eleven ways).
- With `-s` into a pipe or a file, Python cannot print signs such as `✓` on this PC: set `PYTHONIOENCODING=utf-8`.

**Assumptions** (each stands in the code as well)

- The window's own thread is the main thread of the program, in every test and in the practice window (`Hold`).
- `plain_text()` is called there, and there is a Qt application.
- The app never looks into a file it attaches, so the made-up files need not be real documents.
- Whether a worker has ended is asked by `isRunning()` (8.6).

**Limits of the helpers**

- The "death" of the app is played inside one program. What lives outside the window goes on: the log, the loaded
  modules, the theme. A worker that is cut off goes on with its own sums until it next asks for something (ruling 4).
  A save that breaks off half-way is no part of it: the rows about C8 make that themselves.
- The pretend Outlook takes any address, any text and a file of any size, and never answers later. A wrong address,
  the security question or a full mailbox are known to it only as words a check hands it. It has no Outbox: an email
  it has taken counts as sent.
- The gate holds one pretend Outlook at a time: with two windows and two pretends, the first window's next email goes
  to the second one (tried).
- A click is the button's own `click()`, not one of the mouse: that something covers the button, that a key does the
  same, and the order of the Tab key are not seen. Before a restart the window is not shown at all.
- `.preview()` reads labels, buttons, boxes, lists and letters. A hint that appears under the mouse is not read; the
  list of the files has one for each file, its path.
- `.set_up()` has the twelve keys of 8.6 and no more: not the worksheet, "Data starts at", the template, the mailbox,
  the delay or Preview mode.
- `.set_up()`, `.ticked()`, `.columns()`, `.emails()` and `.session()` tell what the app holds, not what stands on the
  screen (16.8, point 118). `.tick()`, `.choose_mailbox()` and `.preview()` compare the two where they click. What a
  person sees is read by `.ticked(on_screen=True)`, `.preview()`, `.buttons()`, the texts and the lines; a check that
  is about another part of the screen reads that part itself, as `test_second_list_stands_on_every_tab` does.
- `.load_list()` and `.set_attachments()` look whether a person could do it now, and then hand the work to the app by
  its own functions, not by its buttons and boxes. That these are joined to something is seen by `.browse_list()`,
  `.browse_folder()` and `test_every_column_box_reaches_the_emails`; for Add Files… by a row of 10.9
  (`test_static_file_edits_reach_every_client`).
- The four names `.before_sending()`, `.progress_summary()`, `.click_retry()` and `.run_stopped_by_three_failures()`
  are used by no check of the helpers. They are proven by the rows of 10.4 that are about them (16.8, point 123).
- A pretend Outlook that a check makes itself, and uses without the driver, keeps its holds when the test ends: a
  worker left there waits out its 30 seconds, and the harmless test that is running then is red (16.8, point 109).
  Such a check calls `release_holds(drop=True)` itself.
- A worker of a dead window that wrote straight into a saved file, without a new file beside it, or that copied one,
  would not be turned away. The first is forbidden by contract C8, and the app does neither.
- `.wait_for_reads()` sees a reading that the end of another one starts, but none that a timer starts later.
- Only a held reading hands out the files of a folder in the order of their names. Otherwise they come as Windows
  lists them, and a check in which the order matters says so by a hold or by an `os.scandir` of its own.
- `ProgressSaveSwitch` knows the progress file by its name (`config.CHECKPOINT_FILE`). When 1.2 saves a run in another
  file, it changes together with `.run_record()`. What else changes in the driver with 1.1 to 1.3 stands at its head,
  under "FOR LATER VERSIONS OF THE APP".

**What no check of the helpers would notice.** Some seventy likely slips more were planted, each alone. Where nobody
noticed one that breaks a promise of Section 8, a check was added. These are left, and every check stays green with
them: some do no harm, some are caught by a second layer, and some will be seen by the rows that use the name. The
list is not complete either. Whoever leans on one of them gives it a check:

- `hold.py`: one round for the window in the place of three; a hold whose time is over counted as still set; the clock
  or the pause that a test has replaced used in the waits.
- `fake_outlook.py`: the number of a thread in the place of its mark; one alone of the places at which a worker that
  is cut off is turned away (when it creates an email, when it hands one over, or behind a hold at its connection):
  the others catch it.
- `dummy_office.py`: a folder that is named by a part of its path only, not made whole.
- `app_harness.py`, runs and workers: of the workers that are no runs only the newest of each kind kept; a run noted
  only at a click or at its first pause; a worker that is cut off not silenced, or not taken off its listeners (the
  other two steps do); a dead run that comes to a pause still stopped at its hold; no moment for a run that is only
  ending (ruling 9); no word when a thread does not end while its window is closed.
- `app_harness.py`, the end of a test: the oldest window finished first; the switch for saves left on, or the
  stand-ins kept until the next driver.
- `app_harness.py`, the rest: the button not looked at when a test email has ended; Outlook connected once more
  although it is connected; the three standard starts refusing only the first of a client's several addresses; paths
  compared with their capitals; `.load_profile()` holding back although the test has a hold of its own; of several
  boxes of one title the last given back, not the first.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part B: 204 breaks; 42 of them came with 16.8, and ten in the
place of older ones. **New faults of the app:** none came to light in this part; whatever the trials met has its number
already. **Disputes:** none (`Phase 0.1 test disputes.md`). **Size:** 63 checks, 188 with their variants (17 with 48 from
the plan); with part A and the 82 existing tests 375 passed, in about two minutes beside other work on this PC. On one
slow, busy processor the checks of the helpers need about three times as long and are green.

### 16.8 What three checkers found in the helpers and in the last repairs of the fence: 35 points (28-12-2026, throwaway copies, this PC)

Three fresh checkers looked at the finished version of 16.7: one at the last repairs of the fence (points 99 to 110), one
at whether the helpers tell the truth (111 to 124), one at whether they bear the repairs of 1.1 to 1.3 (125 to 133). None
of them found a new way to the office's data, the real Outlook or another program. A fourth, who looks whether the
checks are steady, was still at work when this was written; its points come later and begin at 134.

**What most of them have in common.** A helper that forgives a fault makes every later check blind for it. The pretend
Outlook connected a worker that the real one refuses, and took changes to an email that had gone (111, 119). The driver
did what nobody could do at that moment, and read what the app holds where a person sees something else (112, 113, 118).
It let a test go home that had not waited for the end (99, 120).

Each point was made to happen first, on the version the checkers had seen: with their cases, with 23 small tests of the
test writer's own, or by planting the slip that nobody noticed. For what is to come, rough later versions of the app were
built and thrown away again: the table behind the points says what the helpers did under them, before and now.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 99 | With the driver, nobody says that a test has left a reading or an attempt to connect at work | repaired | `_nobody_waited_for()` in `app_harness.py` asks for both kinds of reading and for the connection as well, also when the thread has ended and the window has not heard of it yet. Own check `test_other_work_nobody_waited_for_fails_its_test`; `test_driver_leaves_no_thread_and_no_timer_behind` leaves such a reading on purpose and expects the word now |
| 100 | No check notices when an announced box that never came is no longer told beside a worker at work | repaired | One more inner test for `test_worker_nobody_waited_for_counts_for_its_own_test` |
| 101 | In the evidence file the places in `conftest.py` are not those of the finished file | repaired in part | True: the look at the holds was given as line 871 and stood at 942. Part B's four changes in `conftest.py`, and all 202 of part A, were planted again in the files as they now stand, and were red for the reasons given. The line numbers themselves are worked out once more when the files of all writers have been joined; the evidence file says so |
| 102 | No check notices when the fixture `outlook` takes its pretend out of the gate itself | repaired | The inner test `test_worker_asks_for_the_pretend_outlook` asks for that fixture now |
| 103 | After a Ctrl+C or `pytest.exit()` no time limit holds while the fixtures end | repaired | `pytest_keyboard_interrupt()` in `conftest.py` sets it once more (16.4, ruling 17). Own check `test_run_stuck_after_it_was_stopped_ends_too` |
| 104 | A `pytest.exit()` at the end of a fixture does not stop the run when the fence has a finding of its own there | left as it is | The test is red, and both are told with it; only the tests behind it run as well. No test of this suite does that, and one more hook around the end of a test would have to be proved like the others (P37). A limit of 16.4 |
| 105 | `pytest.exit()` with the exit code 0 hides what the test had asked for | repaired | Only words were wrong: `conftest.py` said that such a run "is not green anyway". Its last lines say that it was stopped, and P40 goes by these. A limit of 16.4 |
| 106 | After a Ctrl+C in a test with the driver, 56 to 160 lines of Python's complaints stand behind the reports | repaired | The same hook keeps Python's log quiet, whose output pytest has closed by then (`logging.raiseExceptions`). `test_run_that_the_person_stops_still_tells_its_reports` writes into the app's log at that moment now |
| 107 | Point 87 comes back when the window starts the worker only after the body | repaired | `end_of_test()` in `conftest.py` looks a second time, when the window has worked: a worker that was started only there counts as well, whether it is still at work or not, for that would be chance again. One more inner test for `test_worker_nobody_waited_for_…` |
| 108 | The file at the top: (a) its check misses a likely slip; (b) `--pyargs` and (c) `--import-mode=append` stand nowhere | repaired in part | (a) `test_run_outside_the_folder_tests_is_refused` names `tests/../test_try.py` too. (b) and (c) are limits of 16.4 |
| 109 | A hold on a pretend Outlook that a test makes itself turns a harmless test red half a minute later | repaired | Words: the head of `hold.py`, and a limit of 16.7. Whoever makes a pretend Outlook without the driver lets its holds go himself |
| 110 | Four small statements that are not true or not complete | repaired | `hold.py` speaks of five looks; the count in 16.7; the limit of 16.4 about a fixture that skips its test; the list in 16.5 of what is out of date there |
| 111 | The pretend Outlook connects a worker thread that never called `CoInitialize()`. The real one refuses that, and this app has had the fault | repaired | The look-alike of `pythoncom` notes the call for each thread, and the gate refuses a worker thread without it, in the words of the real one and whatever pretend is in place (`fence.py`, `OutlookGate`). One more variant of `test_pretend_outlook_accepts_only_the_calls_of_today`. With the call taken out of the app everywhere, all 326 checks were green before; now the first run ends in `Sending Stopped` |
| 112 | The driver ticks, types and opens where no person could | repaired | Every name that does so looks first: at the table and the box in it, at the text box (one that takes no text counts as well), at the button, at the tab. Fourteen more variants of `test_driver_fails_a_check_that_makes_a_mistake`. It has a price for the later checks: files are chosen before their switch is taken off |
| 113 | `choose_in_menu()` finds entries that stand in no menu, or in one that is greyed out | repaired | It goes down from the bar at the top of the window (`_entries_of_the_menus()`). Two more variants of the same check |
| 114 | A column box, or OR and AND, that is joined to nothing is noticed by no check | repaired | Own check `test_every_column_box_reaches_the_emails`: one variant for each of the six, and only that one is chosen by hand |
| 115 | `close_normally()` takes the app's word for whether a run goes | repaired | It asks the run's worker. An app that does not ask although a run goes, or still asks although the test has waited for the end of every run, turns its test red now; the second in words of its own (`SENDS_FOR_NOTHING`), because it is no mistake of the test. Own check `test_close_knows_by_itself_whether_a_run_goes` |
| 116 | With the recommended answer to question 4 of 1.1 every check that closes the window during a run stands still for 30 seconds and is red | left as it is | The question is open, and the two ways to build it want two different drivers: an app that waits for the email in hand inside `close()`, or one that closes by itself a little later. Both were tried roughly: 30 seconds and red, or red at once with `The window has stayed open`. The head of `app_harness.py` says what `close_normally()` must do then |
| 117 | `load_list()` does not notice that its list has not arrived when the window held the same workbook before | repaired | It wants a new reading that has ended, and the app's own reader must name this workbook (16.7, ruling 7). Three more variants of `test_driver_fails_…` |
| 118 | What the driver reads is what the app holds, not what a person sees | repaired in part | `tick()`, `choose_mailbox()` and `preview()` compare what a person reads beside the box, or in the entry, with whom it stands for; `buttons()` calls a button in a hidden part not shown. Own checks `test_second_list_stands_on_every_tab` and `test_button_in_a_hidden_part_is_not_shown`; three more variants of `test_driver_fails_…`. With a checker's 18 visible slips planted at once, one check of the helpers was red before, and 39 of the 63 are now. What the driver does not look at stands among the limits of 16.7 |
| 119 | The pretend Outlook takes changes to an email after `Send()`, and writes them down as if they had gone out | repaired | Whatever is asked of an email that has been sent raises, as from the real Outlook; one that was only displayed can still be changed. Own check `test_email_that_has_been_sent_takes_no_more` |
| 120 | Any hold that nobody has come to switches off the rule "a run nobody waited for fails its test" | repaired | Only a hold at which the worker stands, or to which its kind of work can still come, excuses it (`may_be_held()` in `app_harness.py`). Own check `test_only_a_hold_of_its_own_excuses_a_run` |
| 121 | An entry chosen by the driver does not bring Qt's signal for a person's own choice | repaired | `_choose()` in `app_harness.py` sends what Qt sends: the change, and then that a person has made it. Own check `test_driver_chooses_an_entry_as_a_person_does` |
| 122 | `set_up()` hands out the app's own rows, so a client changed in its place looks unchanged | repaired | It gives copies. One more variant of `test_set_up_shows_every_change` |
| 123 | The profile of 9.2, and four names of 8.6, are proven by no check of the helpers | repaired | `test_made_up_office_is_what_the_plan_says` compares `audit.json` with the texts typed there. The four names are left to the rows of 10.4 that are about them, and 16.7 says so now |
| 124 | Five small sentences that are not true | repaired | The count in 16.7; `hold.py`; when `openpyxl` is loaded (`dummy_office.py` and 16.7); two files of one name in two folders, which hold the name of their folder now; and what becomes of a park at a restart (`restart()`) |
| 125 | When 1.1 asks first, `click_resume()` turns the variants red that end in the box `Resume Failed` | repaired | `click_resume()` and `click_retry()` take `answer=None` already, which does nothing on 1.8.0. A check whose click ends in another box than the end of a run says it |
| 126 | The played death can hide a second email from 1.2 on: a dead run saves, or removes its record, past the driver | repaired | A worker of a window that has ended is also turned away by Python's own `os.replace`, `os.rename`, `os.remove` and `os.unlink`, for everything in the data folder and however the app calls them. (The checker's cure put the old files back when the threads had ended; like this they never change.) Own check `test_dead_run_stays_away_from_the_saved_files`, with three habits a later version may have |
| 127 | `run_record()` cannot tell a closed run from the disk when 1.2 removes its record, nor name its rows without the list on the screen | left as it is | Whether a closed record is removed is question 12 of 1.2. The head of `app_harness.py` holds the cure the checker has tried |
| 128 | Some of the helpers' own checks turn red with 1.1 and 1.2 without a marker | repaired in part | Four go round it now: `test_pretend_outlook_holds_until_released[displayed]`, `test_restart_and_kill_differ`, `test_worker_cut_off_while_it_connects_does_not_get_through` and `test_two_runs_of_one_window_are_told_apart`. What is left stands below |
| 129 | The list of what must change in the driver with 1.1 and 1.2 is too short | repaired | The head of `app_harness.py` names it by sub-phase. What Sections 10.1, 10.5 and 15 should say is in the coder's hands |
| 130 | One name stands for the end of a real run and for that of a Preview run, which 1.1 is to tell apart | repaired | `TITLE_COMPLETE_IN_PREVIEW_MODE` in `constants.py`, with the same value today. A check waits for the end of a Preview run by that name, and 1.1 changes one value |
| 131 | After 1.1 the driver blames a test email that somebody has waited for | repaired | What the window holds back is a sign of other work only while no run goes. `test_only_a_hold_of_its_own_excuses_a_run` greys these buttons out during its run, as 1.1 is to do |
| 132 | Two things the driver takes for granted, and nobody tells 1.1 and 1.3 | repaired | Words, at the head of `app_harness.py`: the question and the start of a run come before the click is over; and every pause the app asks for by `_interruptible_sleep` lies between two emails |
| 133 | Changes 2, 4, 8 and 11 of the Brief turn some of the helpers' own checks red without a marker | repaired in part | The three that Change 2 would touch go round it now: `test_made_up_office_writes_more_lists`, `test_other_tabs_do_what_their_names_say` and `test_every_way_to_read_a_workbook_waits`. The other three changes stand below |

**The helpers under rough later versions.** Each version is one small change of 1.8.0. All checks of the helpers ran on
it, 140 variants before and 188 now, and small stories of the checkers. Both columns name what was red.

| Rough later version | The helpers as they were | The helpers now |
|---|---|---|
| 1.1: Resume and Retry ask first (G2), and the two clicks announce that question | All checks green; three stories that end in `Resume Failed` red: `This box was announced and never came: Confirm Resume` | All green |
| 1.1: the session is saved when a run starts (G70) | `test_worker_cut_off_while_it_connects_does_not_get_through` | All green |
| 1.1: a Preview run says `Displaying to …` (G73) | `test_pretend_outlook_holds_until_released[displayed]` | All green |
| 1.1: a Preview run ends in a box with a title of its own | The same variant, and a story that waits for the end of such a run | All green once `TITLE_COMPLETE_IN_PREVIEW_MODE` has the new value |
| 1.1, question 2: Send Test Email First is greyed out during a run | A story: a test email that was waited for is told as well | All green |
| 1.1: all five together | Not tried | All green |
| 1.1, question 4: closing during a run finishes the email in hand first; built in two ways | The two restarts of `test_restart_and_kill_differ` and four stories: 30 seconds each, or `The window has stayed open` | The same (point 116) |
| 1.1: a letter changed during a run is held back (G160) | All four variants of `test_restart_and_kill_differ` | The same four |
| 1.2: Start stops while a run of the same list is unfinished (G5) | `test_two_runs_of_one_window_are_told_apart` | All green |
| 1.2: the function that saves is imported by its own name | `test_restart_and_kill_differ` in both variants with an email in hand, `test_refused_save_of_the_progress_is_printed`, and stories: the played death hides the second email, and no save fails | `test_refused_save_…`, and the stories about failing saves: the switch must know the new place. The death tells the second email |
| 1.2: the record is removed as soon as everyone has his email | `test_progress_file_is_not_read_while_it_is_written`, and a story: with the last email in hand the played death hides the second one | The first alone (point 127) |
| 1.2, question 12: a closed record is removed | `test_progress_file_is_not_read_while_it_is_written` | The same (point 127) |
| Change 2: a list that is read again keeps its ticks and names who is gone | `test_made_up_office_writes_more_lists` and `test_other_tabs_do_what_their_names_say`; in a checker's version `test_every_way_to_read_a_workbook_waits` as well | All green |

**What a later version still turns red,** and should, among the checks of the helpers:

- 1.1: with a letter held back during a run (G160, a new question) all four variants of `test_restart_and_kill_differ`,
  which types another subject during the run. With question 4 answered as recommended its two restarts, which are pins.
- 1.2: `test_only_progress_saves_fail_when_told`, `test_refused_save_of_the_progress_is_printed`,
  `test_failing_saves_hold_for_every_window` and `test_switch_for_failing_saves_works_without_a_driver`, because they are
  about the saves of the progress file themselves; `test_dead_run_stays_away_from_the_saved_files`, which gives today's
  class three habits; and, if a closed record is removed, `test_progress_file_is_not_read_while_it_is_written`, until
  `run_record()` knows it.
- Change 4: `test_profile_brings_the_folder_before_the_workbook`, which wants the order of today. Change 8: the pin
  `[mailbox]`, and `test_restart_and_kill_differ` if the mailbox is saved when a run starts. Change 11:
  `test_made_up_profile_is_like_one_of_the_app` (new keys), `test_every_way_to_read_a_workbook_waits` and
  `test_restart_comes_back_when_everything_is_in_place[workbook]` (a checker's trial).

**What a check has to know since then**

- The driver does only what a person could do at that moment. So files are chosen before their switch is taken off
  (`.set_attachments()`, then `.switch_files()`), and nothing is typed into a letter whose code is shown.
- Every run, test email, reading and attempt to connect that a test starts is waited for, or stands at a hold of its own
  kind. A hold for something else, or a park of an earlier window, no longer excuses it.
- `.click_resume(answer=None)` where the click ends in `Resume Failed`, `.click_retry(answer=None)` where it ends in
  `Nothing to Retry`: from 1.1 on no question can come there.
- The end of a Preview run: `.wait_run_end(constants.TITLE_COMPLETE_IN_PREVIEW_MODE)`.
- A thread of a check's own that asks for Outlook first calls `pythoncom.CoInitialize()`, as the app does.
- Behind `Send()` an email takes nothing more, not even a second `Send()`: `The item has been moved or deleted.` A break
  that sets something there, or sends twice, brings these words into the app's own message.
- Where two runs of one window go at the same time and the first has ended, today's app asks nothing when it is closed
  (G43): `.close_normally()` fails there, and the check calls `.window.close()` itself.

**Technical choices**

- The missing `CoInitialize()` is refused by the gate, not by the pretend Outlook: so it holds for every pretend, also
  for one a check has written itself.
- The app's own `is_sending()` is no longer believed alone: the worker of a run says whether it goes, and the driver
  notes whether the test has waited for its end (`_Run.was_waited_for`).
- What still goes on in the window, but has no thread any more, is read off the window: the test button, the line beside
  the mailbox, Browse… of the Excel tab and the bar of the folder reading. While a run goes these say nothing (point 131).
- Names beyond Section 8, not locked: `COM_NOT_INITIALISED`, `EMAIL_HAS_GONE`, `ONLINE_LINE_WHILE_CONNECTING`,
  `SENDS_FOR_NOTHING` and `TITLE_COMPLETE_IN_PREVIEW_MODE` in `constants.py`, and the parameter `answer` of
  `.click_resume()` and `.click_retry()`.

**Assumptions** (each stands in the code as well)

- The window's own thread may ask for Outlook without `CoInitialize()`, because Qt has made that call for it on the real
  screen. Known of Qt, not tried: nobody asks the real Outlook here.
- The real Outlook refuses whatever is asked of an email after `Send()`, and not after `Display()`. Known of Outlook, not
  tried: no test sends anything through it.

**What no check would notice** in what was repaired here. Twenty-three likely slips were planted. Five were noticed,
and these eighteen were not; they do no harm today, or a second look catches them:

- `app_harness.py`: a hidden menu gone through like one that is shown, and a line between two entries taken for one;
  `.close_normally()` without a look for new workers first; `.load_list()` content although the window names another
  list, when the app's reader has read the right one; only one of the two signs asked by which a box of the Recipients
  table is greyed out; the whole row of tabs greyed out; a box of one line that takes no text; the box of Preview not
  looked at, and its entry compared in the form "Custom..." as well; a hold for a folder that also excuses the reading
  of a workbook; a park to which its run has not come yet that does not excuse it; what the window holds back taken for
  a sign although the worker of a run goes; a dead worker turned away from files outside the data folder as well, and
  its save turned away by Python's own functions alone, no longer at the app's own.
- `conftest.py`: the time limit set once more although the run is over; the second look of point 107 also after a
  failure, or at the very end; the first one left out.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`: 50 changes more, and ten in the place of ten old ones that
these repairs have made impossible, given other words, or put behind a second lock (rows 1, 10, 17, own 8, own 13, own 14
and own 26 of part B). Everything that was planted before was planted again. **New faults of the app:** none came to
light. **Disputes:** none. **Size:** 10 checks more, and 49 variants more in all: the fence has 59 checks with 105
variants, the helpers have 63 with 188; with the 82 existing tests 375 passed, in 122 seconds in one program and in 90
in four side by side, beside other work on this PC. On one processor, beside two programs that only compute, each of the
three parts was green as well.

**The points 134, 135, 137, 138, 140 and 142** (by a test writer of its own, 28-12-2026, throwaway copies, this PC). Each
was made to happen first, on commit 5656e7c. The repairs stand in the files together. Points 136, 139, 141, 143 and 144
touch the places of points 99 to 133 and are looked at after those.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 134 | A run whose test computes for ever does not end at its time limit: the list of threads is written, then the program stands still for good | repaired, but for one case | Ruling 11. Seen: an endless loop in a test, in a worker beside a window and in the app's own log stood still 3 of 3 times each, a plain thread that computed after the last test 2 of 2; tests that only waited did end. pytest and the fence set the limit by two functions of Python's module `faulthandler`; the fence now puts its own in their place (`end_run_later()` and `take_time_limit_off()` in `conftest.py`, put there by `pytest_configure()`). When the time is over a thread that has Python's lock ends the run through `end_this_run()`, so the reason and the test stand above the list now. And `end_this_run()` ends the program by Windows' own `TerminateProcess` in the place of `os._exit()`, after which Qt still clears up and calls the fence's listener: with pytest's option `-s` a test that printed without an end then stood still 3 of 3 times, and one that wrote into the app's log without an end 1 of 3 times; now they end (10 of 10). Python's own limit stays behind the fence's, 10 seconds later (`SECOND_LIMIT_SECONDS`): a run that computes while Python takes itself apart is ended by that one alone (tried), as it was before. Own checks `test_run_that_computes_for_ever_ends_too[in Python, in C, while it prints]` and `test_no_time_limit_is_left_over_from_an_earlier_test`; the four checks of a stuck run now want a line of the list itself, because the name of the inner file stands in the new line above it as well. Left: a function written in C that never gives Python's lock back; a limit (below) |
| 135 | After a restart the driver of the old window still clicks and runs there without a word; a check that forgets `app = ` is green beside an app that restores nothing | repaired | Every step through the driver of a window that has ended is an `AssertionError` now: `The window of this driver has ended, so nobody can do anything in it. A restart gives back a new driver: write …`. `_fail_if_it_has_ended()` in `app_harness.py`, asked by `_look()`, so before every click, and by the ten steps that click nothing through it. More than the checker proposed: `compose()`, `tick()`, `tick_all()`, `connect_outlook()`, `preview()` and the menu went through in silence too. Reading stays allowed. Own check `test_nobody_can_go_on_in_a_window_that_has_ended`. Found on the way: a test that closes the app by `close_normally()`, changes a saved file and then calls `restart()` had its window closed a second time, and the session was saved over the change (tried). Now such a `restart()` only starts the app again; own check `test_restart_after_a_close_only_starts_the_app_again`. A test that only reads after a forgotten `app = ` is still not told: a limit |
| 137 | `wait_for_reads()` has no end of its own: readings that start each other hold the test until the time limit ends the whole run | repaired | Given up after ten in a row (`READINGS_IN_A_ROW` in `constants.py`): `The readings come to no end: 10 times in a row the end of one has started the next`. The rounds are counted, not the time: two slow readings in a row are right, and each has its own 5 seconds. Own check `test_readings_that_come_to_no_end_fail_their_test` |
| 138 | A check that shortens `WAIT_SECONDS` also shortens the end of its own window, and is red when a worker needs a moment longer | repaired | The end of a window has a time of its own, `WINDOW_ENDS_SECONDS` in `constants.py`; `wait_until()` in `hold.py` takes it as a third word. So a check may go on shortening the one wait it is about. Own check `test_shortened_wait_does_not_count_for_the_end_of_a_window`. The fence's own waits stay as they are: they read `WAIT_SECONDS` only for a worker that is a finding already |
| 140 | With two runs going at once and none held, `wait_run_end()` gives back the box of the other run | left as it is | It never hides anything: the test is red (14 of 18), or its own box has come first by luck and it is rightly green. The guard knows a box by its title, and to know its run would need the parent of every box, in a class whose fields are locked (P37). The head of `app_harness.py` now says it, and what to do: one of the two stands parked; or both boxes are announced before the clicks and each end is waited for by `wait_run_end(box=None, worker=...)` (tried in two windows and in one, 72 of 72 green) |
| 142 | The driver knows the app's workers by five names; one more worker of a later version outlives its window without a word, and saves into the files of the next one | repaired | P46. `_note_workers()` takes every worker thread that the window or one of its tabs holds as an attribute, whatever its name is. Own check `test_worker_of_a_new_kind_ends_with_its_window`. Not known: a worker that is kept in a list, or by an object that is neither the window nor a tab; and `wait_for_reads()` knows the two readings of today alone. Both stand in the head of `app_harness.py`, under "For later versions of the app" |

**Technical choices made on the way**

- Python's own time limit was not taken away but moved 10 seconds back. A thread that ends the run needs Python's lock
  for a moment; it does not get it from a function written in C that never gives it back, nor while Python takes itself
  apart. In the second case Python's own limit ended the run before and still does (tried with a limit of 3 seconds: the
  program was over after 15 seconds; before, after 4 to 5).
- Tried and left out (P37): a timer of Windows' own that ends the program without Python's lock. It would close the last
  case as well (8 of 8), but the exit code is then a random number.
- The limit is kept by one plain thread for each test (`threading.Timer`), as Python's own is by one of its own. Both wait
  by Windows' own waiting, which leaves out the time a PC sleeps (read, not tried).
- An old window is refused by its driver, not made useless itself (greyed out, for instance): a check may still read it,
  and compare it with the new one.

**What is no longer true in 16.4**

- *Ruling 11.* The time limit now ends a run that computes as well as one that waits, and says so in the way of the other
  ends: `Timeout: this run was ended by its time limit, after 300 seconds`, the test, and the list of threads. "With exit
  code 1" holds for it too, but for the last case under the limits.
- *Technical choices.* Thirty checks stand in `tests/test_safety_net_fence.py` beside the 30 of 10.2 (28 before).
- *Assumptions*, one more: pytest looks the two functions by which it sets its limit up in the module `faulthandler` at
  every test (pytest 9.1.1 does). Should a later version not do so, `test_run_that_computes_for_ever_ends_too` is red.
- *Limits*, two more:
  - A function written in C that never gives Python's lock back, such as a regular expression that computes for ever:
    after 310 seconds the list of threads is written, and it names the line, but then the program mostly stands still
    (5 of 5), as it did before point 134 (5 of 5). Whoever sees the list ends it by hand.
  - During every test one more plain thread runs, the time limit of that test. A check that counts threads knows it, or
    counts worker threads of Qt.
- *What no check of part A would notice.* "The list of threads left out when a run dies" is noticed now when the time
  limit ends it, and still not for the other ends.
- *Shown able to fail* and *Size:* 7 breaks more; 60 checks, 108 with their variants.

**What is no longer true in 16.7**

- *Limits of the helpers.* `.wait_for_reads()` sees a reading that the end of another one starts, but gives up after ten
  in a row. And three more:
  - A test that forgets the `app = ` in front of a restart, and then only reads through the old driver, is not told: it
    reads the old window. Its break (Section 11) shows it: with the app at fault the check stays green.
  - Of two runs that go at the same time, neither of them parked, the driver cannot tell whose box has come (point 140).
  - A worker of a later version that is kept in a list, or by an object that is neither the window nor one of its tabs,
    is not cut off with its window (point 142).
- *Technical choices.* 42 checks stand in `tests/test_safety_net_support.py` beside the 17 of 10.3 (37 before). Beyond
  Section 8: `wait_until()` takes a time of its own as a third word; in `constants.py` `WINDOW_ENDS_SECONDS` and
  `READINGS_IN_A_ROW`, for the fence `SECOND_LIMIT_SECONDS` and `RUN_ENDED_BY_THE_TIME_LIMIT`.
- *Shown able to fail* and *Size:* 19 breaks more; 59 checks, 145 with their variants. With part A and the 82 existing
  tests 335 passed (326 before: point 144). All these numbers without what the other test writer adds. Of the 162 older
  breaks one has another old text now, because the line names the time of the wait itself: 18c, "A wait that was in vain
  says nothing" (`hold.py`, `{seconds:g}` in the place of `{constants.WAIT_SECONDS:g}`).

### 16.9 Part B: the send flow (28-12-2026, throwaway copies, this PC)

This is Section 10.4, `tests/test_safety_net_send_flow.py` (T6), and of Section 10.13 "Cancel during the pause", in
`tests/test_send_batch.py`. No helper and no other shared file was changed.

**Rulings:** where the checks depart from this plan, correct it or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.4, `test_buttons_in_every_state` ("every cell of that row of the table") | A button that is not shown is compared as `hidden` and nothing more: neither its caption nor whether it could be clicked | Nobody sees either. 1.1 lets Resume and Retry be clicked only when Start can: a hidden button that is greyed out as well would turn the row red, although nothing on the screen has changed |
| 10.4, the full run and the three standard starts ("the progress file") | Compared key by key, as [Data] 5.5 says; a key more or less turns them red. Of a time it is looked at whether it lies between the click and now, and in the order in which the app writes them: number of the session (whole seconds only), beginning, last change, end | The times differ in every run |
| 10.4, `test_letter_changed_after_start[before resume, before retry]` ("no box and no new progress line says that the email has changed") | Every line that comes after the change must begin like one of the six kinds the app writes there today, so any other line turns the check red, whatever its words. The boxes are searched for words of a change (`changed`, `differs`, `another`, `no longer` and the like) | After Resume and Retry the boxes cannot be compared one by one: 1.1 brings a question there (10.1, "No question") |
| 10.4, `test_refused_mailbox_…`, `test_no_mailbox_found` ("the only trace is one line in the log") | All warnings and errors in the app's log are compared, not only the line that is looked for | Otherwise a second trace would go unnoticed |
| 10.4, `test_new_outlook_is_found_out[no entry]` ("is not there") | The place in the registry is there, only the entry `UseNewOutlook` is not | So the check also sees that the app has asked for it. A missing place ends in the same line of the app |
| 10.4, `test_cancel_during_the_last_email_counts_as_complete` ("two clients") | Office ready, with only rows 0 and 1 ticked | No list of its own is needed for it |
| 10.13, `test_cancel_lands_within_a_sleep_slice_not_the_full_interval` | The function for the progress goes away altogether, because it did nothing but set the flag. The three new assertions stand in front of the three old ones | With the pause in one piece the run also sends three emails; the reader should hear about the pause first |
| P13, for a check of which only some variants are a pin | Its description begins with the names of these variants, and then with the approved words | So that nobody takes the other variants for faults |

**Technical choices made while the checks were written**

- Twelve checks stand there beside the 35 of 10.4. Ten hold sound behaviour that no row of 10.4 and 10.5 holds, and that
  every later version must keep:
  - only ticked clients get an email, in the order of the list, also when the run is cancelled and resumed;
  - the Pre-Send Summary and its red line follow the ticks, and View List names 50 clients and counts the rest;
  - Resume and Retry are hidden while a run goes on, and a finished run is not offered again: not at its end, not at the
    next visit, not after a restart;
  - what the tab shows while a run is going: whose email goes out now, how many have gone, the time that is left, the bar;
  - Copy Log, which the staff note leans on, takes the whole list, and Clear leaves the run alone;
  - Resume and Retry send from the mailbox that stands in the box at their click, and Refresh offers a mailbox that
    Outlook has got since;
  - every thread that talks to Outlook has called `CoInitialize()` itself. The real Outlook answers no other, and the app
    once failed like that (its commit a56ea66); the pretend one does not mind.

  Two pin faults that came to light on the way (G205, G206: see the disputes).
- A few rows look at a little more than they name: that a pause also follows a refused email (`…_with_errors`), all three
  lines of the summary when nobody is ticked, and every line of the list after an error that belongs to no email.
- What a person sees of a button is written as one text: its caption, with `greyed out: ` in front when nobody can click
  it, or only `hidden`. So one table holds the 13 moments of [Send] 3, and a red check shows the difference in plain words.
- `core/outlook_sender.py` is loaded once more under another name for `test_new_outlook_is_found_out`, without entering it
  in `sys.modules`: nothing of it is left for the next test, and the stand-in of F5 stays in its place.
- Where a row speaks of a box, its kind (information, warning, critical, question) is compared as well as its title and text.

**Assumptions** (each stands in the code as well)

- Nobody sets the PC's clock back while one of the four checks runs that look at the times in the progress file.
- The clock of Python 3.13 and later counts parts of a millisecond. `test_progress_is_shown_while_a_run_is_going` wants
  the time that is left behind `Sending: 3/8`; the app leaves it out when no time at all has passed.
- The checks run on Windows. Elsewhere `detect_new_outlook()` answers no before it asks anybody.

**Limits**

- The pretend Outlook answers every thread, also one that has not called `CoInitialize()`. Only
  `test_every_thread_prepares_itself_for_outlook` looks at that, for the start of the app, Refresh, the test email and a
  run. If 1.1 to 1.3 bring a further worker that talks to Outlook, it needs a step of its own there.
- `test_closing_during_a_run[yes]` shows that nobody stops the run and nobody waits for it. In the real app the program ends
  at that moment, with the run still going; what becomes of the email in hand no check can show.
- Whether the real Outlook of an office PC ever has a mailbox without an address (G205) is not known. Microsoft's description
  allows for it; here only the pretend Outlook has one.
- A box that says in quite other words that the email has changed would go unnoticed in
  `test_letter_changed_after_start` (ruling above).

**What no check of these two files would notice.** A small program made 476 changes, one after the other, in the four files
of the app that send, note and show a run (one step left out, a condition turned round, a number one higher), and ran for
each the forty quickest checks that pass through the line. 379 were noticed, and 5 cannot be made that way. The other 92
were looked at one by one. For 20 of them there is a check now, or one of the slower checks notices them. These are left:

- Held by other files of the safety net: which email goes to the own mailbox as a test, from where, with which subject, and
  the text of its question (10.7, `test_c14_…`); the new record that a Retry begins, the lines of Resume and Retry that are
  wiped at once, and that no Retry comes back after a Resume (10.5); CC, BCC and pictures in the letter (10.6); the mailbox
  that is saved with the session (10.10).
- Seen on the screen, but held nowhere: the colour of a line in the progress list; that the newest line is scrolled into
  view; that a new line comes at the end when a person has clicked further up; that Clear also takes the bar away, until the
  next email; the bar of a run with a single client before its email has gone; a percentage that is wrong by less than one.
- Without effect in version 1.8.0, because a second layer does the same: the start-up worker calls `CoInitialize()`, and
  `initialize()` does so again; Start is switched off once more after a refusal; the progress file is read again when the
  copy in memory is missing; the folder it lies in is made in several places; View List, which can only be clicked when
  somebody goes without a file, looks once more whether there is anybody to name.
- Without effect, because nobody asks for the value: the signals `send_started` and `send_completed`; the answers of
  `select_account()`, `refresh_accounts()`, `start_session()` and `complete_session()`; the default values for keys that
  are always there; whether a run still counts as active once it has ended; how far the lines of the progress file are
  indented.

The program left alone what only lays out the window, `detect_new_outlook()`, and the loop of the app's own pause, which a
change could make endless; for the last two the checks of 10.4 have breaks of their own.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part B, the send flow: 127 breaks with 172 results. **New
faults of the app:** two, G205 (MEDIUM) and G206 (LOW), each with its pin. **Disputes:** none. **Size:** 47 checks, 80 with
their variants (35 with 66 from the plan), 27 of them marked as today's behaviour; with everything that stood there before
406 passed. Both files together take about 21 seconds, and on one processor beside two computing programs 60 to 100.

### 16.10 Part B: the first repair's own faults (28-12-2026, throwaway copies, this PC)

This is Section 10.5: `tests/test_safety_net_record_of_a_run.py`. All 48 rows are written, 77 variants, and each was green
on version 1.8.0 at the first run, exactly as its row says. Four checks more (5 variants) stand beside them. No helper had
to be changed, and no spike belongs to this step.

**Rulings:** where these checks depart from the plan, correct it or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.5, `test_today_g76_…[blank addresses]` | It carries a second marker: G6, Change 7 | That run stops only because blank addresses count as failures, which is G6 (`test_three_blank_addresses_stop_the_run` in 10.4 has the same marker). By P13 a check that meets a known fault in passing carries its marker: a repair of G6 that came before 1.2 would turn this variant red, and its work list would not name it |
| 10.5, the rows with a Refresh (G1 rows moved, G1 places changed, G74 gone from the list, the corrected address) | After each Refresh the check clicks Select All itself, as `test_c9_…` in 10.7 does | Today Refresh ticks everyone (G19). Once Change 2 keeps the ticks by address, the new client, the two who come back and the one with a corrected address would come unticked, and checks that are about something else would turn red |
| 10.5, G143 and G75 after a restart: "no progress line speaks of the lost run", "nothing on the screen says that two clients failed" | Nothing but the line `✓ Outlook connected` may stand in the progress list, and whether that one does is not compared | From 1.1 on a list that arrives empties the progress list; at a restart it would be chance whether that comes before the connection or after it. Both checks close only in 1.2 |
| 10.5, G71: "no box and no progress line speaks of the save" | Every line the list ever held, also a wiped one, the status line at the end of the run and every box are looked at for the letters `sav`, whatever the words | Nobody knows yet how 1.3 will say it. The lines themselves cannot be compared: after a Cancel one of them says `Completed` (G116), and that ends with 1.2 |
| 10.5, G74: "nothing says that 6 and 7 are left" | Neither Gopal nor Harsha stands in the list as it is at the end, nor in a box, and the status line is `Complete: 4 sent, 0 failed`. The line `Resuming with 6 remaining` does not count | It is written and wiped in the same moment (G116), so nobody can see it |
| 10.5, every click that has to start a run, and every one that has to be refused | The check looks straight after the click whether a run has begun. If not, it fails there and names the boxes that came; and the other way round | `wait_run_end()` would look at the run of before and only say that no box came. Most of the later repairs refuse or ask, so this is what a red check will mostly have to say |
| 10.5, G2 and G146: "no question" | Asked straight after the click, before the window works again | So the box at the end of the run cannot be taken for a question, however fast the PC is |
| 10.5, "with its letter, its notice and their own file" | Every email is compared as a whole, in every row: To, subject, letter (as a reader sees it) and the names of its files in their order; and the emails in the order in which the app made them | A name or a number alone can hide a wrong handover (point 2-14 of 16.3) |

**Four checks the plan does not name.** Three of them hold what is right today and is easily lost in 1.1 or 1.2; they
have no marker. The fourth writes down a fault.

- `test_waiting_clients_can_be_resumed_after_a_look_at_another_list[another list, new session]` (C5): the counterpart for
  Resume of the plan's own check of Retry. A run is cancelled, another campaign, or File › New Session, comes in between,
  the list comes back: Resume is on offer and reaches the six who wait. 1.1 clears the leftovers of the Send tab.
- `test_client_left_by_a_cancelled_retry_stays_on_offer` (C3, C5): Retry is cancelled after the first of two clients; the
  other one is still on offer and gets the email once. The check clicks whichever of the two buttons is there: today it
  is Resume, and from 1.2 on, when Retry goes on with the record of the run, it will be Retry (BH2).
- `test_test_email_leaves_a_stopped_run_alone` (C14): stop, a test email, Resume. The test email is no part of the run and
  opens no record; from 1.1 on it puts the emails together afresh, in the same place in the code.
- `test_today_g75_look_in_preview_mode_forgets_the_failed_clients`: after a run with two failures somebody looks at the
  emails in Preview mode. From then on the record says that all eight were sent, and Retry is gone. **Two pins:** G3, 1.1 (the
  record) and G75, 1.2 (the button). It is the counterpart for the failed clients of what `test_today_g145_…[preview
  mode]` says of those who wait. For the plan of 1.1: once a Preview run opens no record, the two clients are still
  noted, but the button does not come back by itself (seen in the rough 1.1 below).

**Tried against rough versions of the later repairs.** A rough 1.1 and, on top of it, a rough 1.2 were written for this
alone, each in a throwaway copy, with the driver changed as 8.6 foresees (Resume and Retry ask; a run is saved in another
file). They are not kept.

| Version | Turned red | Stayed green |
|---|---|---|
| rough 1.1 | the 36 variants whose marker names 1.1, and `test_failed_clients_can_be_retried_after_a_look_at_another_list`, as its row says | the other 45 |
| rough 1.2 on top of it | of the 46 whose marker does not name 1.1, 33: the 30 that name 1.2 but for one, and the four of G71 with the note `1.2 may cure it first` | 13: the three of G71 that only 1.3 closes, the nine without a marker, and `test_today_g75_failed_clients_forgotten_when_another_run_starts`, which Section 15 foresees |

**Technical choices**

- The clients of 9.1 and 9.2 are typed once more at the top of the file, as named rows (`BHARAT`, `ESHAN`), because in many
  rows the clients move while the row numbers stay.
- Texts of the app that several checks compare stand once, at the top of the file. None was added to `constants.py`: no
  helper needs them.
- The approved words of P13 stand on a line of their own in every description, so that a search for them finds the gap.

**Assumption** (it stands in the code as well)

- Whatever the app will say about a save that fails holds "save", "saved" or "saving" (`said_about_saving()`).

**Limits**

- A word about the save that uses other letters ("Your progress was not noted") would go unseen by the three checks of G71
  that look for one; in 1.3 they turn red all the same, because the run stops.
- Where a row says that nothing on the screen speaks of something (G71, G74, G75, G143), the check looks at the progress
  list, the status line as it stands once the run has ended or the tab is open again, the two buttons and the boxes. A
  word that stands in the status line only during the run would go unseen, and so would one in a new place of the window
  or in the line at its bottom (from 1.1 on that line may well say `Session saved`, so it is left out).
- The progress file of G143 is cut after 40 characters, as its row says. An empty one was not tried: the app treats every
  file it cannot read alike (`data/checkpoint.py:177`).

**Shown able to fail:** `Phase 0.1 shown able to fail.md`: 92 changes, looked at through 151 results: 135 red, and 16 green
because they had to be. **New faults of the app:** none came to light. **Disputes:** none.
**Size:** 52 checks, 82 with their variants (48 with 77 from the plan), in about 35 seconds; on one processor beside two
programs that only compute, a minute and a half.

### 16.11 Part C: the emails themselves (28-12-2026, throwaway copies, this PC)

Sections 10.6 and 10.7, the golden file, the corrected test of 10.13 ("a save cut off half-way"), the first working-out
of Section 12 and the spikes SP3 and SP4. No file that belongs to all was changed.

**The spikes, repeated with the finished helpers**

| Spike | Answer |
|---|---|
| SP3 | Yes. Six separate programs handed over the same 31 emails (both golden campaigns, the flow list, the other list): the same plain text, sign by sign, and even the same HTML. Three of them ran under other circumstances: without any letters (`QT_QPA_FONTDIR` = an empty folder, Qt then knows 0 kinds of letters in the place of 199), at twice the size (`QT_FONT_DPI=192`) and at another scale (`QT_SCALE_FACTOR=1.5`). So the golden file does not hang on the letters or the screen of a PC |
| SP4 | `1010_…` comes before `101_…`, in all six programs, whether the files were made in the order of 9.3 or back to front: Windows lists this folder by name, without regard to capitals (`203_a.pdf` before `203_GSTR3B.pdf`). For the golden folder that happens to be the order of Python's `sorted()`; the checks sort all the same, because Windows promises nothing |

**The first working-out (Section 12, point 1).** The test writer typed the table and the texts of 9.3 anew and worked
the 20 entries out twice, by hand and with a small script of its own, from the rules in words alone (the audit's
Section 5, R1 to R27; the Brief). At that time it had read this plan, those rules and three files of the helpers, but
neither the app's code nor a fact sheet; the script loads nothing of the app and nothing of `tests/support`, only Qt's
own document for P12. Only then was the app asked, through the real window: **no difference in any of the 180 values**
(18 emails handed over with nine fields each, and two clients without an address). So nothing had to be corrected, and
no behaviour came up that no rule describes. The file in the project is that first answer, unchanged. The script
(`first_working_out.py`) and the answer as it was before the app was asked lie in `pieces/emails`. Whoever makes the
second working-out must not see them, nor `tests/golden/`, `tests/test_safety_net_golden_emails.py` and part C of
`Phase 0.1 shown able to fail.md`, which quote single values.

**Rulings:** where this part departs from the plan, corrects it or decides what it left open

| No. | Place | Ruling | Why |
|---|---|---|---|
| — | 10.7, `test_c8_save_cut_off_half_way_keeps_the_last_good_file[progress]` | This variant carries the marker `pins_today(gap="G71", closes_in="1.3")` (met in passing) | What the row wants to see there (the broken save answers nothing, and only the log knows) is G71 itself. When 1.3 lets the error out, the variant turns red (planted, seen); without the marker it would be missing from the work list of 1.3. The promise C8 in it stays |
| — | 10.7, the same row | Behind the row's own steps the check saves once more, with room on the disk again, and wants a new file in the place of the old one (its number on the disk, `st_ino`, has changed) | A save that copies its finished `.tmp` over the old file, for instance as a second try where Windows refuses the swap ([Check], Section 8), can be cut off by a crash as well. With the row as it stands all four variants stayed green with such a save (planted) |
| — | 10.7, `test_c2_workbook_and_client_files_stay_byte_for_byte` | Beside `os.remove`, `os.unlink` and `os.replace` the check also notes `os.rename` and `os.rmdir`. After the run it also puts the notice and one client's file in their own places, as it does with the workbook | C2 says "never changes, locks, moves, renames or deletes them", of the client files too |
| — | 10.7, the same row ("the replacing succeeds") | The check tries its own replacing for up to 5 seconds before it is red | Windows, or a virus scanner, can hold a file for a moment after it was written. An app that keeps it open keeps it for as long as the list is loaded, and the check is red with `Waited 5 seconds in vain for clients_flow.xlsx to be let go` |
| — | 10.6, `test_golden_file_is_complete` | It also looks that an email was handed exactly to those who have an address, that each subject names the client of its row, that the files stand in the order of `sorted()`, and that nothing is filled in for a client who got no email | Two entries that have changed places, or a value left behind, would otherwise be seen only as a difference with the app |
| — | 10.6, `test_inline_picture` | The whole temporary folder of the test is looked at, not only its `.png` files | A picture left behind under another ending would go unseen |

**Technical choices made while the tests were written**

- `null` of the golden file is compared with `NEVER_ASSIGNED` itself, never with an empty text or `None`: an app that
  sets an empty CC is noticed.
- A difference is told as `row 0 (Asha Traders), subject: stored '…', handed '…'`, all of them at once. `sent` and
  `displayed` stand among the fields, as `times sent` and `times displayed`.
- Each gap that a marker of `test_golden_emails` names was closed roughly, one after the other, and the check was red
  each time for that reason (`Phase 0.1 shown able to fail.md`): so the markers say what they should, and `or` stays
  green when only G4 or G12 is closed.
- A save is cut off by a small class in the place of the file that `open` gives (`CutOffFile` in
  `tests/test_safety_net_contracts.py`); only the modules that write get it, and reading goes on as always.
- The breaks of all three files stand in one list, `pb_work/breaks_emails.py`. `ONLY=golden`, `ONLY=contracts` or
  `ONLY=persistence` in front of `breaks.py table` prints the rows of one file.

**Assumptions** (each stands in the code as well)

- The temporary folder lies on a disk where every file has a number of its own, as on NTFS (`test_c8_…`).

**Limits**

- The golden file names files, not places: a file of the right name from another folder would go unnoticed there. The
  rows of 10.9 look at places.
- `test_c2_…` sees what is deleted, renamed or replaced through Python's module `os`, which is every way the app has
  today; a deletion by a call into Windows itself would be seen only inside the office's folder, by the fingerprint.

**Are the checks steady?** The three files were run 14 times, each time all 50 green: five times in a row, three times
back to front, three times in an order drawn by lot, and three times on one processor beside two programs that only
compute; all of it on a PC that many other test programs kept busy. No check waits for a time of its own.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part C: 115 breaks. `write_evidence.py` in `pieces/emails`
writes that part afresh, with the lines as they then stand, once the list has been planted again. **New faults of the
app:** none came to light in this part. **Disputes:** none. **Size:** 19 checks, 47 with their variants, and one
corrected test; with all others of that copy 373 passed (326 before). The three files together took 13 to 23 seconds
(32 to 43 beside the two programs that only compute).

### 16.12 Part D: reading Excel, T3 (28-12-2026, throwaway copies, this PC)

This is Section 10.8: `tests/test_safety_net_excel_reading.py`. Its 32 rows stand there under the names and variants of the
plan, and twelve checks more. All were green on version 1.8.0 as their rows are worded. No file of the app was changed, and
none that belongs to all.

**Rulings:** where the checks depart from this plan, correct it or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.8, `test_start_past_the_end_gives_an_empty_list` | A third variant, `first row past the end`: Apply with 10 and 1, where the list ends in row 9 of Excel. All three also look at the table on the tab and at the words about valid addresses: nothing of the list is left there | 50 lies far beyond the end. A slip by one at the border ends in an error box, and nobody noticed it; nor did anybody notice the old lines left standing in the table (both planted) |
| 10.8, `test_apply_reads_from_the_chosen_row_and_column` | It also looks that both boxes stand at 1 at first, and that they take 1 to 1000 and 1 to 100 | R10 names these numbers, and no row did |
| 10.8, `test_sheet_names_ignore_capitals` | The workbook is that of 9.4 (b) with a third sheet, which is in view; and both functions by which the app reads a workbook are asked (`load_file` and `load_file_with_offset`) | The flow list has one sheet: a reader that takes no notice of the name would pass. Apply reads by the second function, and so does Refresh from a later row |
| 10.8, `test_file_that_cannot_be_loaded` | "Only the text `8 rows` is gone" is taken at its word: all that the tab says of the list is compared with what stood there before, and every control can be used again. `clients.xls` is a good workbook, the other list, under that name. The file that another program holds is asked of Windows again and again until nobody else has it open | Not one of its variants noticed when the tab stayed greyed out after a failure (planted). The ending alone decides (R8), and what a slip lets through is then seen as other clients. A virus scanner may still be looking at a file that has just been written |
| 10.8, "no message", "no warning", "the only word is …" | Such a check compares the boxes that have come since that step (exactly those the row names) and, where the app writes one, the line at the bottom of the window word for word. Where the row speaks of a warning, no line of the app's log may be a WARNING or an ERROR | The fence sees a box nobody answered, but not what the app says elsewhere |
| 10.8, `test_validate_emails_button` | It also looks which addresses are marked in the table on the tab: that they have a hint and a colour of their own, not which colour | R4 says that the tab marks them. Colours themselves are left out on purpose (10.14) |
| 10.8, `test_error_cell_is_taken_as_text` and `test_validate_emails_names_the_wrong_excel_row` | Each first looks into its own workbook: the cell really is an error of Excel's kind, and Bharat really stands in row 6 | Otherwise a slip in the small list, or another version of openpyxl, would leave the check green about something else |
| 10.8, `test_blank_row_is_judged_by_the_columns_read`, its second break | "Take 0 and FALSE for empty" is seen at once, at `4 rows` after Browse…, before the kinds of the codes are compared. That comparison is shown able to fail by a break of its own: FALSE read as the number 0 | The break named in the row never gets there |
| 10.8, `test_short_row_without_a_used_range_note_says_missing` | The letter is written first, once for both lists | So both get the very same letter |
| 10.8, `test_new_session_during_a_load_brings_the_list_back` | As its row says, no list stands in the window before. So `No file selected` straight after New Session only says that the list was not there in between. That New Session empties the tab is shown by a check of its own (below) and by 10.10 | Otherwise somebody could take the check for more than it is |

**Twelve checks beside the 32 of the plan.** Some 460 small changes were planted in `core/excel_handler.py`, `ui/tab_excel.py`
and the two steps of `ui/main_window.py` that hand a list on: a border turned round, a call left out, a number one higher. Where
nobody noticed one that matters to a client or to the person at the window, a check was added:

- `test_cell_beside_the_list_does_not_stop_the_load`: a remark right of the last heading. The repairs of G25 and G68 touch this
  place.
- `test_every_word_of_the_guess_counts_in_its_order` (R14): the rows of 10.8 use five of the eleven words.
- `test_refresh_reads_the_same_sheet_from_the_same_start` (R10, R13): what Changes 11 and 12 must not lose. The rows of 10.8 show
  Refresh and Apply only where something goes wrong.
- `test_number_typed_but_not_applied_counts_at_refresh`: the other route of G49, which the repair named in the row of G49 leaves as
  it is. **Pin**: G49, Change 11, with the note `new question`, because neither Change 11 nor an answer says what Refresh
  does with a number that was typed and never applied.
- `test_worksheet_box_offers_the_sheets_of_this_workbook` (R13): those of the workbook before are gone.
- `test_tab_is_greyed_out_while_a_list_is_loading` (feature F1, C11): the existing test of this, one of the six weak ones of
  Section 15, looks at a window without a list, in which these buttons are greyed out anyway.
- `test_column_chosen_by_hand_counts_for_the_emails` (feature F2): each of the six choices, made alone in its own box, straight after
  Browse… and once more after a Refresh. The driver's `.load_list()` sets the columns by the app's function for restoring, so
  nobody noticed when the boxes themselves were joined to nothing.
- `test_refresh_keeps_every_column_choice` (feature F1), `-- None --` for Identifier 1 among them.
- `test_blank_template_is_read_as_it_is_meant` (feature F4, which has no row in Section 10).
- `test_new_session_leaves_nothing_on_the_excel_tab` (feature F20): all that the tab says is what it says in a new window. That Apply
  and Validate Emails can still be clicked then is G111, which stays unwritten on purpose (10.14).
- `test_headings_of_the_list_reach_the_compose_tab` (feature F5): the headings that are offered, and the line under the letter
  (`⚠ Missing columns: …`), which is all that warns of a wrong `{variable}` today.
- `test_recipients_tab_puts_the_chosen_columns_first` (features F2 and F13).

**Technical choices made while the checks were written**

- The small workbooks of 9.4 (b) and (c), the damaged one, and what stands on the Excel tab are helpers of this test file, because
  no other file needs them.
- `held_by_another_program()` asks Windows itself (`CreateFileW`, no sharing), through an object of its own, so that nothing is
  changed for anybody else who uses `ctypes`.
- The patterns that take a used-range note or a cell out of a sheet hold for both ways in which openpyxl writes it, with and
  without the package `lxml` (tried both ways).
- The small changes were made in one program, by exchanging the code of the loaded app's own functions, because a program for each
  of them would have taken hours beside the other writers. The tool lies in `pieces\excel\quick_mutants`, for the coverage
  pass if it is wanted; its head says what it cannot see.

**Assumptions**

- For Windows it is all the same whether the program that holds a file for itself alone is another one or this one.

**Limits**

- Every workbook here was written by openpyxl, some of them changed by hand afterwards; none was saved by Excel itself.
- `Permission denied - file may be open in another program` comes for a file that is held for one program alone. A workbook
  that is open in Excel is not held like that: the app reads it without a word (`test_excel_handler.py` shows the other
  direction, that the app holds nothing).

**What no check here would notice** (planted, each alone; most do no harm)

- `core/excel_handler.py`: the reader not emptied before it reads from a later row (`:205`, the other half of G29); what the reader
  notes for itself and nobody asks for (its own path and number of rows, the row numbers of wrong addresses); the copy in
  memory not closed.
- `ui/tab_excel.py`: the box of Validate Emails cut at another number than 20 lines (R46, left out on purpose); the words
  `Showing first 100 of … rows` left standing when a smaller list comes; the colours of the dark theme, and the colour of the
  letters of a wrong address; OR not put back where a session or a profile says OR (that is `test_c12_…[profile with OR]`); the
  button Next, and the widths of the two halves of the tab.
- `ui/main_window.py`: which codes are handed to the Attachments tab (that is 10.9); that the ticks stay when a column is chosen
  (that is `test_c13_…`); one of the two calls that put the `✓` into the title of the tab.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part D: 128 breaks. **New faults of the app:** none; what these checks
met has its number already. **Disputes:** none. **Size:** 44 checks, 73 with their variants (32 with 54 from the plan), in some 17
seconds; on one busy processor about 40.

### 16.13 Part D: matching (28-12-2026, throwaway copies, this PC)

This is `tests/test_safety_net_matching.py` (T4): the 33 rows of 10.9 with their 54 variants, and 15 checks the plan does not
name, with 21. No helper was changed, no name was added to `constants.py`, and no file of the app was touched. None of the
spikes belongs to this part.

**Rulings:** where the checks depart from this plan, correct it or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.9, `test_folder_chosen_during_a_read_is_never_read` | The flow list is loaded first; the row names no list | Which files are in use shows only in what the clients get |
| 10.9, `test_same_folder_chosen_again_during_a_read_…`, "`Found 5 files (…)`" | The whole line is compared. In its brackets stands the size of all eight files, not of the five | A new folder sets neither the number of files nor their size back ([Tabs], 3.1). It belongs to G63 and has no number of its own |
| 10.9, "a drop event made by the test, handed to the list's own `dropEvent`" (two rows) | The list is asked first, by the event Qt sends while the file is still held over it, whether it takes files | When G60 is repaired as the bug hunt proposes, the list of Test Matching takes no files any more. Handed to `dropEvent` alone, a drop would still have worked there, and the check of G60 would have stayed green |
| 10.9, `test_test_matching_box`, `test_remove_on_test_matching_…` | Enter is a press of the key, and the right click an event of the mouse on the line itself; no signal of the app is sent by the test | A key or a menu that is joined to nothing is noticed |
| 10.9, `test_every_kind_of_file_is_taken[lock file]` | The file is marked as hidden too, as Office leaves it; one more break leaves hidden files out | The bug hunt names both ways to repair G86. With either the check turns red |
| 10.9, `test_match_report[cannot be saved]` | "Another program" is the test itself, by Windows' own `CreateFileW` and without sharing; it asks again for up to 5 seconds. Afterwards the older report must still be there, unchanged | A virus scanner may have a file open that was written a moment ago |
| 10.9, three rows that see more than they say | `test_client_folder_with_a_long_path[on a server]`: a path that has the sign already gets no second one. `test_static_file_edits_…`: after each step the list on the screen names the same files as the emails. `test_size_warnings`: the warning goes when the files go | Found by going through some 340 small slips of this code by eye: nobody would have noticed these |

**The 15 checks the plan does not name.** The first eight write down what goes right today in an everyday story and could be
lost when the faults of this part are repaired (they carry no marker). The next six go further ways into known faults: the
entries of those faults mostly name these ways, but no row of the plan goes there, and a repair could forget them. The last
one writes down a fault nobody had written down.

| Check | What it holds |
|---|---|
| `test_another_folder_takes_the_place_of_the_first` | The folder of the next month, with the same codes: once it is chosen only its files go out, and a client who has no new file gets none |
| `test_match_line_follows_the_list` | A list that comes after the folder is counted anew: each code once, an empty cell not at all; the red line comes and goes with it |
| `test_client_file_gone_since_the_read_holds_its_email_back` | C1: a client whose own file was moved away since gets no email, never one without the file. A repair of G162 that only leaves missing files out would break this |
| `test_browse_cancelled_changes_nothing` | Cancel in the folder window |
| `test_folder_line_and_buttons_follow_the_reading` | What stands under the Folder box, and when Rescan and Generate Report can be clicked, before, during and after a reading; without a list the report says why it is not made |
| `test_new_session_forgets_the_files` | The counterpart of G64, with no reading going on: the next list gets nothing out of the old folder |
| `test_next_answer_of_test_matching_replaces_the_last` | No file of the code asked for before stays |
| `test_switches_grey_out_their_half` | What the two switches for files grey out, and what they bring back |
| `test_filler_beside_a_real_code[OR, AND]` | G59 in the second column. AND had not been run before (bug hunt): the client loses the own file as well, and the match line says 100% |
| `test_retry_and_test_email_during_a_folder_read_…[retry, test email]` | G65 by the other two buttons that send: question 3 of 1.1 is about them too |
| `test_a_look_during_a_rescan_takes_the_file_away[preview, test matching]` | G14 by one single look: whoever looks at a client in Preview, or asks Test Matching for its code, while the folder is read again takes the file away from this client alone. Holding back the Send tab during a reading would not cure these two |
| `test_folder_of_a_profile_during_a_read_is_never_read` | G63 when the second folder comes from a profile: its list, letter and file for everyone arrive, but none of its clients gets the own file |
| `test_closed_folder_keeps_the_old_files[browse, profile]` | G97 with a folder that is there, but closed to this person. From a profile it comes without any word (Change 4) |
| `test_file_whose_size_cannot_be_read_is_left_out[not ticked, ticked]` | G69, the third way to a reading that is not complete |
| `test_list_after_a_folder_without_files_is_not_counted[no list, another list]` | G207, new (Phase 0.1 test disputes) |

**Technical choices**

- What the clients get is compared for the whole list at once wherever a file could go to somebody else as well; only a few
  rows look at no more than the client they name. What was handed over is compared by the client's address, and each email
  must have gone out exactly once.
- The line under the Folder box is compared whole; the size in it is read from the disk. The made-up files are so small that
  it stays below 1 KB.
- `held_by_another_program()` stands in this file. The row `test_file_that_cannot_be_loaded[locked]` of 10.8 needs the same
  and is written at the same time by somebody else, so there may be two of them until somebody joins them.

**Assumptions** (each stands in the code as well)

- A folder that is closed to a person answers with a `PermissionError`, and a connection that is lost with an `OSError`: both
  are played by a function in the place of `os.scandir`, `os.listdir` or `os.path.getsize`. (A checker of the bug hunt saw the
  first come from a real rule of Windows: G97.)
- The folder pytest gives a test has a path of at most 238 characters.

**Limits**

- Not tried: a real server, a folder closed by a real rule of Windows, a real drag from Explorer, a PC on which Windows' long
  paths are switched off. The check with 241 characters writes and reads its file by the sign, so it should not matter there.
- The checks look at the names of the files, and where two have the same name at their places, not at what is in them.
- Not written down, because no file depends on it: the bar that moves during a reading, the words "… and N more" in View List
  (above 100 codes), Open File Location and Copy Path in the menu, Cancel in the window Save Match Report, that a folder
  dropped on Static Files is passed over, and what G119, G184, G204 and the new G208 leave on the tab (10.14; the checks go
  round it).

**What no check of this file would notice** (found by reading, not by planting):

- In the lines and the report: a size of 1 KB or more, because the made-up files are smaller; and `Recursive Search` in the
  report, which is compared only with subfolders left out.
- Preview's own copy of the rule which files a client gets (`core/email_builder.py:420-450`). Only one check here goes through
  it (`…_takes_the_file_away[preview]`); the rows of 10.6 and 10.7 compare it with the emails.
- OR with a file that both codes find, which must go once, and AND with other capitals than in the list: `test_c7_…` and
  `test_golden_emails` hold these two.
- The words for an error during the reading (`ui/tab_attachments.py:317-323`). They cannot come today: whatever goes wrong
  is swallowed before (G69). The change that repairs G69 must bring its own check of them.
- Eight functions the app never uses: `match_all_identifiers`, `get_unmatched_files` and `get_total_attachment_size` in
  `core/attachment_matcher.py`; `list_files_with_identifier`, `check_network_drive`, `is_valid_path`, and `check_path_length`
  with `get_path_length`, in `utils/file_utils.py`.

**Shown able to fail:** `Phase 0.1 shown able to fail.md`, part D, matching: 108 breaks, 142 results. **New faults of the
app:** two, G207 and G208, both LOW. **Disputes:** none (`Phase 0.1 test disputes.md`). **Size:** 48 checks, 75 with their
variants (33 with 54 from the plan); about 25 seconds alone on this PC, and about 100 on one processor beside two programs
that only compute. Seen green eight times in a row: four times as the file stands, twice backwards, twice in a mixed order,
two of the eight on that busy processor; and once more after three comments had been added. With the 326 tests that stood
in the copy before: 401 passed.

### 16.14 Part D: the saved state (28-12-2026, throwaway copies, this PC)

This is Section 10.10: `tests/test_safety_net_state.py` (T5). All 37 rows are written, 63 variants, and each was green on
version 1.8.0 exactly as its row says. 14 checks more (19 variants) stand beside them. No helper and no other file that
belongs to all was changed, and no spike belongs to this step.

**Rulings:** where these checks depart from the plan, correct it or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.10, `test_new_session_clears_the_first_four_tabs` ("Office ready, with a Universal BCC"; "no list, subject, … are left") | CC, AND and "Include subfolders" are chosen as well. Before the click the check looks that every part of the set-up differs from that of an empty window, noted at the beginning; after Yes the whole set-up has to be that one. Only the two switches for files are the same in both: New Session does not touch them (G119, which 10.14 leaves out). The Recipients tab has to say `No data loaded` as well | What is empty already proves nothing (10.1, "Kept, put back, reset"): with the row's own start a New Session that leaves AND chosen, or the subfolder tick set, would have stayed green. But once AND goes back to OR the ticks vanish by themselves (tried), so that a Recipients tab nobody has emptied is seen by its words alone |
| 10.10, `test_answer_no_leaves_the_file_until_the_next_save` ("nothing is brought back") | After No the whole set-up is compared with that of an empty window, not only the parts the row names | The same reason |
| 10.10, `test_saved_list_looks_at_the_whole_to_cell` | Nobody is ticked while Refresh is clicked, and everybody afterwards, before the saved list is loaded | Today Refresh ticks everyone (G19); from Change 2 on it will name a ticked client who is missing. Such a box would turn a check red that is about something else. And that nobody is ticked at the end can then come from Load alone |
| 10.10, `test_names_that_share_one_file[… 50 characters]` | The first 50 characters hold every kind of sign that is kept (letters, digits, spaces, `-`, `_`); the two names differ within the next ten | So a name that loses its `_` is noticed too, and the break "cut at 60" parts the two |
| 10.10, `test_window_size_and_last_folders_are_remembered` | It also looks at the smallest size of the window, 900 x 600 | R44 names it, and no other row holds R44 |
| 10.10, every "no box says so" | The titles of all boxes are compared one by one, in their order. Where boxes come anyway, their texts are searched as well for what they ought to speak of (`mailbox`, `account`, `@`; `subfolder` and the name of the file) | A box with the usual title and another text would otherwise go unnoticed |
| 10.10, `test_text_file_is_imported` | The made-up files have Windows' line ends, as Notepad writes them | So the check goes the way of the office's files |
| 10.10, the breaks | The break a row names was planted first, and it turned the check red each time. Where a row says more than its break touches (the time of a save, the three minutes of the timer, the red line of a missing file, the smallest size of the window), others stand beside it | Section 11: a check is worth what can turn it red |

**14 checks the plan does not name.** Eleven hold sound behaviour of the features F7, F8, F12, F14, F20 and F21 which no row
holds, in code that Changes 4, 8, 9 and 11 and the repairs of G56, G57, G105 and G106 will touch: nobody would notice if it
were lost on the way.

- `test_save_that_fails_is_told[session, saved list]`: another program holds the file; a box says that the save has failed.
- `test_saved_list_can_be_deleted`; `test_list_or_template_that_is_gone_is_told[saved list, template]`;
  `test_nobody_ticked_saves_no_list`; `test_delete_and_save_while_no_template_is_chosen`.
- `test_new_session_empties_the_search_box`: a text left there would decide who is ticked in the next campaign (G55).
- `test_older_file_without_the_switches_turns_them_on[session, profile]`: files from before the two switches existed.
- `test_text_file_goes_behind_the_letter_or_nowhere[no, cancel]`; `test_page_is_imported_and_a_pdf_refused[html, pdf]`.
- `test_profile_gets_its_ending`; `test_damaged_session_does_not_disturb_the_start`.

Three write down faults and carry a marker:

- `test_save_writes_over_the_chosen_template` (G91, not decided). 10.14 leaves G91 out; but Save on the Compose tab is a
  daily click, and no row looks at a Save that goes well (10.7 only at one that is cut off).
- `test_closed_while_the_saved_list_is_read_loses_it` (G53, Change 11). The bug hunt knew this way from reading alone.
- `test_save_without_outlook_forgets_the_mailbox` (G209, not decided): new, see the disputes.

That Load empties subject and letter without a question while no template is chosen (G127) is left out, as 10.14 says.

**Tried against rough versions of the later repairs.** Five were written for this alone, a few lines each, every one in a
throwaway copy of its own. They are not kept.

| Version | Turned red | Stayed green |
|---|---|---|
| 1.1: a Start saves the session | none | all 82 |
| Change 2: Refresh keeps the ticks, by address, and names who is missing | the two variants whose marker names Change 2 | the other 80 |
| Change 4: a profile replaces all it covers, takes its mailbox over, and stops when its workbook cannot be read | seven of the eight variants whose marker names Change 4; the eighth (`test_one_of_two_files_for_everyone_is_gone[profile]`) waits for a box that names the missing file, which the rough version did not have | the other 75 |
| Change 8: the last mailbox is remembered and chosen at the start | the one variant whose marker names Change 8 | the other 81 |
| Change 11: session and profile hold sheet and row; saved columns wait for the next list | the seven variants whose marker names Change 11 | the other 75 |

**Technical choices**

- What several checks need stands at the top of the file as small functions (the full set-up, the search box, Save As…,
  Import File…): no other part needs them, so nothing was added to the driver.
- Python's own words in a message (a JSON file that breaks off, `null` in a profile) are asked of Python in the check
  itself, so that another version of Python does not turn it red.
- The breaks stand in one list, `pb_work/breaks_state.py`: rows 1 to 37 are those of 10.10, from 38 on the checks the plan
  does not name, in the order of the file.
- Where a break changes several parts of one set-up, its pattern takes any of them: pytest lists the differing parts of two
  dictionaries in an order of chance, and cuts its report after 640 characters. A pattern for one certain part was right in
  one run and wrong in the next.

**Assumption** (it stands in the code as well)

- Windows lets nobody put a file in the place of one that a program holds open (`test_save_that_fails_is_told`).

**Limits**

- `test_two_windows_on_one_data_folder_share_everything` has both windows in one program. Two programs, or two PCs, can come
  to the files at other moments (G24, G36).
- `test_closed_while_the_saved_list_is_read_loses_it`: in the real app the program ends at the close, with the reading still
  going. What Windows shows then no check can say.
- A box that speaks of the forgotten mailbox, or of the third file, in quite other words than those looked for would go
  unnoticed in `test_restore_forgets_the_mailbox` and in `test_subfolder_tick_without_a_rescan_counts_after_the_next_load`,
  if it had the title of a box that comes there anyway.

**Shown able to fail:** 127 changes, looked at through 177 results: 147 red, and 30 green because they had to be. Every one
of the 82 variants has been red at least once. **New faults of the app:** one, G209. **Disputes:** none.
**Size:** 51 checks, 82 with their variants (37 with 63 from the plan), in 25 to 40 seconds.
**Steady:** since its last check was written the file ran 18 times, always green: in a row, backwards, in four orders thrown
at random, and four times on one processor beside two programs that only compute (there it takes 78 to 132 seconds).

### 16.15 Part E: the author's two tools (28-12-2026, throwaway copies, this PC)

This is Section 10.11: `tests/test_office_pc_smoke.py` (T7), `tests/manual/practice_window.py` with its two start files, and
`tests/test_safety_net_tools.py`. T7 was never started with its switch on, no start file was double-clicked, and the practice
window was seen off-screen alone, there also as pictures in both themes. No spike belongs to this part.

**Rulings:** where the tools depart from this plan or decide what it left open

| Place | Ruling | Why |
|---|---|---|
| 10.11, T7, step 1 ("wraps whatever `EnsureDispatch` and `Dispatch` hand out") | Guarded is what is asked for by a name, that is the application, and every email made through it by `CreateItem`. What pywin32 itself sends through `Dispatch` goes on untouched. `Send` and `CreateItem` are known in any capitals | Read in the source of pywin32 312 (never loaded): every object Outlook gives back goes through `win32com.client.Dispatch` too, and `EnsureDispatch` calls `Dispatch` by the program's name. A guard around all of them would stand between pywin32 and its own objects. An object pywin32 knows no names of ignores capitals |
| 10.11, T7, steps 2 to 4 | T7 also says in the black window what to look at, and the letter says the same four things. It says in plain words when Outlook cannot be reached or has no mailbox. Its made-up file is a text file, so a double-click on it opens something readable | The author is alone with it at his sitting |
| 10.11, `test_t7_is_skipped_and_says_why` | The run in the small copy asks for the marker `office_pc` (`-m office_pc`) | So the marker is proved as well |
| 10.11, `test_t7_opens_one_email_and_can_send_none` | At its end the patches are undone and the same email is sent once more: now it goes | The row says why the guard may not be set by plain assignment, but names no check of it |
| 10.11, the practice folder | Beside `data` and `office` lies one small file, `for_the_next_start.json`: whether "Outlook cannot be reached" stays, and whether the next start begins afresh. "Start afresh" empties that file too, so afterwards every switch is off | The plan does not say where the two are kept; in `data` a check allows nothing but the log |
| 10.11, "Start afresh next time" | The button stays pressed, and words beside it say what the next start will do; a second click takes it back. When something in the folder is still in use (a workbook open in Excel, a second practice window), a box says so and the wish stays: the next start goes on with it | A click by mistake would cost a sitting its data. Windows deletes no open file |
| 10.11, `--check`, `switches` | Four names: `clients_that_fail` (To lines), `save_fails`, `outlook_cannot_be_reached`, `start_afresh`, read from the window itself | Left open |
| 10.11, "a list of the clients whose email shall fail" | One line for each To line of the three made-up lists (flow, other, golden), with the names of its clients. The line is made by the app's own `EmailBuilder`. Two clients with one address fail together | The pretend Outlook refuses by the whole To line, and only the app knows how it makes one of a cell: it splits at the semicolon, but not at the comma. A splitting of the tool's own named a line for Deepak that never comes (tried) |
| 10.11, the list of what the pretend Outlook has taken or refused | An email has its line from its beginning; while it is in hand, `…` stands in the last column. An email whose file is not there counts as `refused`. A picture stands there as `a picture in the letter` | An email in hand is part of the stories of 1.2. The file of a picture has a random name |
| 10.11, the small window | Its X is greyed out; it can be made small, and it goes with the main window | Closed by mistake, the switches could not be brought back in the middle of a sitting |
| 10.11, "every error before the window is up, is shown in a message box" | The box, or the printed line, holds the error's own words alone. Where it happened goes to the error output, which a double-click does not have. Left out is an error so early that nothing can show a box yet (see the limits) | The row fixes the text. Whoever repairs it starts the same with `py` and `--check` |
| 10.11, `test_practice_ends_with_its_main_window` ("after 3 seconds") | 5 seconds (`WAIT_SECONDS`), counted from the moment both windows are shown | On a busy PC the building alone can take that long |
| 10.11, "It does what `main.py` does" | A check of its own compares the two just before Qt's loop would start: the windows and their size, the theme, the two settings for sharp drawing, and that the connection is begun after the window is shown | The steps of `main.py` stand in the tool once more. When a later version changes `main.py`, somebody must notice |

**Technical choices made while the tools were written**

- The checks click through the practice window with the driver of part B. The driver builds its window itself; here it is
  given the one that stands (`start_practice` in `tests/test_safety_net_tools.py`). So the pause between two emails is
  replaced (P8), and the end of each check is the driver's.
- The small window asks five times a second what the pretend Outlook holds. The emails come from worker threads, and those
  must not touch a window. Of each email it asks first what came of it, and then reads the rest. Asked last, a line could
  say `sent` for a moment while its file was still missing beside it. That was found by reading; by itself it did not happen
  in 180 emails, so a check makes the moment happen for certain.
- T7's guard is tried a second time beside a module that works like the real `win32com.client`: written from its source,
  with the pretend Outlook behind it. There the app must connect in its first way, and nothing may be sent.
- What the checks announce or compare of T7 stands in `constants.py`: the address, the subject, the file, T7's own words.
- A double-click on `Practice Window.bat` gives the program no output at all (`pyw`), so whatever writes into a black window
  by hand fails there, and a box that should come would not. Two checks therefore take the output away before they start the
  window: the one of the box, and the one that compares its start with that of the app. Once it was also started with
  `pythonw.exe` itself, off-screen in a small copy: it had no output, connected to the pretend Outlook and stayed.
- The Copy button is tried off-screen, where Qt has a clipboard of its own. The PC's clipboard stays as it is (tried: Windows
  counts every change, and the count was the same afterwards).
- 13 checks stand in the file beside the 9 of 10.11. Three are about T7: its body is nothing but its steps inside
  `real_outlook()`; the guard beside pywin32's way of working; its plain words, and that the guard stands before T7 tries to
  connect. Ten are about the practice window: it is started like the app; `--check` draws off-screen whatever the PC has
  set, prints any other error, and tells a real Outlook from the pretend one; a folder in use; the last session is offered
  at the next start; every client of the made-up office can be ticked; what came of each kind of email; no line that is
  finished too early; the small promises of the switches window.

**Assumptions** (each stands in the code as well)

- The app makes an email by `CreateItem`, its only way today. A version that takes another way changes T7's guard with it;
  `test_t7_opens_one_email_and_can_send_none` is red until then.
- When `main.py` gets another step that the window needs, the practice window gets it too.
- An error in the app once the windows are up is met as in the real app: there is no hook for it.

**Limits**

- Still not tried, and nobody but the author can: T7 with its switch on, the two start files, and the practice window on a
  real screen (its size there, the greyed-out X, Windows' own file windows). What pywin32 does was read, not run.
- T7 looks at the app's log, not at the window Outlook opens. That the square is seen, the file is attached and the right
  mailbox stands there, the author sees (Section 14, point 9).
- When Outlook is closed, T7 starts it, just as a click on its icon does: whatever already waits in its Outbox goes out then.
  T7 itself puts nothing there. So Outlook is best opened before the sitting.
- Two practice windows at the same time share one folder, as two windows of the app do.
- When PyQt5 itself or a file of `tests/support/` cannot be loaded, a double-click on `Practice Window.bat` still does
  nothing: there is nothing yet to show a box with. All checks are red then.
- The practice window is as slow as the app: a real pause of one second stands between two emails.
- Its list names the clients as the made-up lists are written. An address a person changes in a workbook does not come into it.

**What no check would notice** (each was tried, or follows from what the checks look at; none of them can send anything)

- T7 not looking at the answer of `send_email()`: an email that could not be opened leaves an error in the app's log, and
  there T7 looks as well.
- A mailbox whose name holds signs that mean something in a letter's code (`<`, `&`), if T7 did not make them safe.
- The practice window not making the app's folders itself: the app's log makes all of them when it begins
  (`utils/logger.py:39`).
- What is only looks: the size of the small window, that its list goes to its last line, that nobody can type into it.

**Size:** 22 checks with 29 variants in `tests/test_safety_net_tools.py`, about 42 seconds in one program, and T7, which is
skipped. The file was green as it stands, back to front, in two mixed orders, and twice on one processor beside two programs
that only compute (194 and 160 seconds). The whole suite: 355 passed, 1 skipped.
103 changes were planted, looked at through 132 results; every variant has been red (`Phase 0.1 shown able to fail.md`).

**Not explained:** `test_practice_switches_do_what_they_say[client fails]` was red once while these checks were being written,
on an overloaded PC and in a copy whose planted change cannot touch it. Its report was not kept, so nobody can say why. One
possible cause was found by reading and is closed since: what came of an email was asked last, so for a moment a line could
say `sent` without its file. After that the variant was green in every run, among them 20 in a row on one busy processor.

### 16.16 The seven checkers of the new checks, and the last small settling (28-12-2026)

Seven fresh checkers went through all checks of parts B to E: row by row, with rough versions of 1.1 to 1.3, and for
steadiness (nine whole runs in different orders, every check alone, one busy processor). They found no check that is green
for nothing, no row without its check and no red by chance but one (point 184), and 93 places where a check could look at a
little more (points 145 to 237). The author wants 0.1 kept lean (Decided 53). So the five points that matter and three small
ones are settled here, by a test writer of its own; what the plans of the repairs must know stands in Section 15; the other
68 stand in `Phase 0.1 points left open.md`, sorted by the repair that needs them.

Each was made to happen first, on the state as found. The 21 faults that points 174, 175, 185, 197 and 198 name were planted
one at a time: every check of the files concerned stayed green (but for that of point 207, which was red anyway). Now each of
them is noticed. No file of the app was changed.

| Point | In a few words | Ruling | What was done, and where |
|---|---|---|---|
| 174 with 197 | Once something else has happened in the middle of a run, nobody looks at Start and Cancel | repaired, one cure | `check_that_only_cancel_can_be_used()` in `tests/test_safety_net_send_flow.py`: of Start, Cancel, the mailbox, the delay and Preview mode only Cancel can be used, and the app knows that it is sending. One line behind each step a check of that file makes in the middle of a run: the Send tab opened again (`test_finished_run_is_not_offered_again`), No at the X (`test_closing_during_a_run[no]`), a test email (`test_test_email_during_a_run`, `test_run_begun_during_a_test_email`), Refresh (`test_refresh_during_a_run_…`), another set-up (`test_setup_replaced_during_a_run`), another letter and files (`test_letter_changed_after_start[during the run]`). For the ticks one line in `test_today_g78_…` of `tests/test_safety_net_record_of_a_run.py`. The first two have no marker, so the look stays when 1.1 replaces the others. No check of its own, as 174 proposes: the same steps would only run twice |
| 175 | No check clicks Retry twice | repaired | New check without a marker, `test_only_who_failed_again_is_retried_a_second_time` in `tests/test_safety_net_record_of_a_run.py`. Green under a rough 1.2 too (Retry goes on with the record of the run) |
| 184 | While a file is only being read, the practice window calls its email `refused`; `[client fails]` is red by chance | repaired | `_attach()` in `tests/support/fake_outlook.py` writes `file` down first, and `file refused` only when it is refused or cannot be opened. With every reading slowed to a quarter of a second the variant was red 15 of 20 times before, and is 0 of 20 times now; at normal speed 0 of 40 both times. It has no check of its own: the old order shows only by chance |
| 185 | A saved list that is written over: the addresses are never looked at | repaired | The two `saved list` variants of `test_names_that_share_one_file` (`tests/test_safety_net_state.py`) load the list at the end, after a new client was put on top of the workbook: exactly the two clients of the second saving are ticked |
| 198 | After a click on the X nobody looks whether the run is still recorded | repaired | At the end of `test_closing_during_a_run` (both variants) and of `test_refresh_during_a_run_…`: the record is closed and holds all eight |
| 204 | A check without a marker wants the line `Outlook connected` after a restart | repaired | The last line of `test_finished_run_is_not_offered_again` lets that line stand there or not, and no other. With a list that empties the progress list when it arrives, as from 1.1 on, the old line was red (`[] == ['✓ Outlook connected']`), and the new one is green |
| 205 | The marker of G206 says `not decided` | repaired | `closes_in="1.1", note="question 2"` (P22; question 2 of 1.1 names G206 since 28-12-2026). The list of 1.1 has 53 entries now, 52 before |
| 207 | `test_every_thread_prepares_itself_for_outlook` is red with the cure of point 111 | the check is dropped; this is the ruling that 10.1 asks for | Since point 111 the fence itself refuses every worker thread that has not called `CoInitialize()`, in every check, also a worker that 1.1 to 1.3 bring; `test_pretend_outlook_accepts_only_the_calls_of_today[no CoInitialize]` proves it. With the call left out before an email 46 of the 79 variants of the file are red, and 62 with it left out at the connection. Kept, the check could only have watched the window's own thread, and that one needs no such call (the assumption in 16.8) |

**Size now:** send flow 46 checks, 79 variants (one check less); record of a run 53 checks, 83 variants (one more); the others as
before. The whole suite: 852 passed, 1 skipped.

**What the documents and lists must follow** (left alone here)

- Plan 10.12: C11 loses the dropped check, C3 gains the new one. Plan 16.9: eleven checks beside the 35, nine of them sound; the
  point about `CoInitialize()` and the first limit are out of date; the size. Plan 16.10: five checks beside the 48; the size.
- Plan 16.15, "Not explained": point 184 explains it. Plan 15 and the disputes file, G206: the marker says 1.1 already.
- For the plan of 1.1: the checks that replace the pins of G40, G78, G103, G160 and G206 need the same look, and Resume, Retry
  and the test button then join it. They are left out today because of G43 and G40.
- Lists of breaks: `breaks_send_flow.py` loses 43a and 43b; in `breaks_support.py` the old text of 03d stands four spaces further
  to the right.

### 16.17 Codex's one pass and the answers (steps .5 to .8, 28-12-2026)

The report and the answers stand in `Phase 0.1 Codex code review.md`. Eight findings: seven are repaired, one (7) where it holds.
Eight new checks in `tests/test_breakit_0_1_client_mail.py`: all show today's behaviour, two were corrected, and neither of the two
that spoke of a new fault is one (a document put under a client's name is sent as it lies there, C7; a row number below 0 in a
damaged session is G82 by another way). Three checks and five variants came with the repairs: 865 tests pass, 1 is skipped.
