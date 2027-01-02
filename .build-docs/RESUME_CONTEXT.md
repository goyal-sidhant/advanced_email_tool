# RESUME_CONTEXT — Advanced Email Tool

> Read this first in a cold session, then CLAUDE.md, the Brief and the newest Decisions Log session.

## Where we are

- **Adoption done (Session 0, 03-11-2026).** The existing app (v1.8.0, `main` at `f5b9511`) is now
  under the template toolkit. Documentation only: no code file was changed, moved, reformatted or
  deleted.
- **Added, on branch `adopt-toolkit` (not merged into `main`):** `CLAUDE.md`;
  `.build-docs/PROJECT_AUDIT_advanced_email_tool.md`; `.build-docs/REBUILD_BRIEF_advanced_email_tool.md`;
  `.build-docs/DECISIONS_LOG.md`; this file; `.build-docs/readme_template.md`;
  `.build-docs/context/.gitkeep`.
- **Test suite:** 82 passed (Linux, Python 3.13, PyQt5 5.15.11 off-screen, Outlook faked) on
  03-11-2026. Also 82 passed on the author's own PC on 13-11-2026 (Windows 11, Python 3.14.10,
  PyQt5 5.15.11 off-screen), in a throwaway copy with Outlook blocked, and again on 26-12-2026. Not
  yet run on an office PC. They do not notice even grave faults
  (`Phase 0.1 facts - Check of 26-12-2026.md`, Section 2.1). **Since 28-12-2026: 865 passed, 1 skipped**
  (T7, which only the author runs): the 82, 110 of the fence, 194 of the helpers, 471 of the app and of the
  author's two tools, and 8 of Codex's, in about five minutes (two and a half in four parts side by side). With the fence the suite may run in
  the second working copy itself: `py -3.14 -B -m pytest` from its top. **Since 02-01-2027 (version 1.9.0): 1188 passed, 1 skipped**
  of 1189 (three whole runs side by side took nine minutes, one run in five parts takes two to three).
- **The Build Plan is approved** (`.build-docs/BUILD_PLAN.md`; the author's "Go ahead" on
  21-11-2026, Decided 43). **Sub-phase 0.1, the safety net, is closed (28-12-2026)**: its closing entry stands at
  the end of Session 2 in the Decisions Log. **1.1, safe buttons, the first sub-phase that changes the app, is built, checked and
  tried (02-01-2027, version 1.9.0), and closed with the author's yes on 02-01-2027**; its closing entry stands at the end of Session 3.
  The first repair is "the record of a run": Change 1 of the Brief, widened to points
  (a)-(l), 19 defects (G1-G3, G5, G43, G44-G48, G70, G71, G73-G76, G78, G116, G129), contracts
  C29-C33 added, the author's answers Q21-Q25. Four sub-phases: 0.1 the safety net (tests only), 1.1
  safe buttons, 1.2 the record of a run, 1.3 a failed save and a changed email.
- **A fresh check of the whole app was made on 26-12-2026** (the author asked for the code to be read
  and for the next step). `.build-docs/Phase 0.1 facts - Check of 26-12-2026.md` holds 55 new points,
  G144 to G198 (5 HIGH), 21 points for the plans of 0.1, 1.1 and 1.2 (its Section 2), the known ways
  something can reach the wrong person, and habits that hold until the repairs are in. Its Section 7
  holds six more, G199 to G204 (none HIGH), from Codex's check of the plan, and its Section 9 five more,
  G205 to G209, found while the checks were written. G210 stands in the plan of 1.1, Section 14. Repaired with version 1.9.0:
  G146, G160, G181, G206 and the Preview-mode case of G145; decided: G201, which Change 1 (h) covers. The bug hunt's index does not list
  these points.
- **The staff note is written (26-12-2026):** one page,
  `.build-docs/Staff note - sending client emails.docx`: how to send safely with version 1.8.0 until
  the repairs are in. The author hands it out. What the office in-charge answers when staff ask stands
  in the Decisions Log, Session 2, Message 5. **For version 1.9.0 there is a second one** (02-01-2027),
  `.build-docs/Staff note - sending client emails (version 1.9.0).docx`: it goes out with that release, not before. What changes in the
  in-charge's answers stands in Session 3, *The close of 1.1*.
- **Questions Q1-Q20 answered on 03-11-2026** (Brief Section 10; Decisions Log, Session 0, Decided
  11-33). In short:
  - the app runs from a shared folder on the office server, started from a desktop shortcut on each
    PC; the sharing of its `.app_data` was never tested (G24, G36 apply);
  - every sending PC uses classic Outlook; the mailboxes are a mix of Microsoft 365 and other
    providers, Gmail among them; the PCs run Windows 11 (26H2) and Python 3.14.9, with 1080p screens;
  - identifiers are client codes, chosen so that none hits another client's file (no overlap check:
    G11 accepted); session restore by row number stays as it is (G20 accepted);
  - the recipient lists are made in Excel by staff; some have duplicate headings or headings below
    row 1 (G26 and G23 apply: Changes 10 and 11); checking Q19 found gap G42 (the Worksheet
    drop-down can name another sheet than the one read): Change 12;
  - none of the audit's listed problems has been noticed in use (Q16). One new one has: emails sent
    with client files show twice in Sent. The app sends each email once (checked with a fake
    Outlook), so it is probably Outlook and Gmail each keeping a copy *(inferred — office-PC
    check 13)*;
  - the safety-net tests T1-T7 are approved (Q17); a future `[DOCS]` change may correct the README
    and the other user documents (Q15).
- **Decided — Changes 1-12** (Brief Section 5; contracts C4 extended and C15-C33). Built so far, with version 1.9.0: of Change 1 what
  sub-phase 1.1 takes (points (a), (c), (f), (g), (k), the first half of (h), the Preview part of (l), one piece of (d)), and the first half of Change 3. The
  others are not built:
  1. Resume and Retry ask first, refuse another file or other clients, and never count Preview mode
     as sent; widened on 21-11-2026 into "the record of a run" (points (a)-(l), 19 defects), the
     change the Build Plan above builds;
  2. Excel Refresh keeps the hand-picked ticks, by email address;
  3. the Universal BCC always applies, and Preview shows CC and BCC;
  4. loading a profile replaces everything it covers;
  5. sending is blocked while any `{MISSING}` remains, and `{variables}` ignore capitals;
  6. numbers and dates appear as Excel shows them;
  7. blank or invalid addresses are listed before sending and left out unless confirmed;
  8. the "Send from" account is remembered, and a refused account means not sent;
  9. the app's own data moves to `C:\Users\Public\Advanced Email Tool\` on each computer;
  10. a repeated heading keeps both columns: the later one becomes "Amount (2)", and `{Amount}`
      means the left-most column;
  11. sessions and profiles remember the sheet and the heading row; switching sheets keeps the row
      and column; the boxes always show what was read;
  12. a newly chosen workbook opens on its first sheet, and the drop-down always names the sheet
      read.
  The points marked "to confirm when planned" in the Brief are asked when that change's Change
  Request updates the Brief (Exact next action, step 5).
- **Parking Lot:** two ideas added by the author on 03-11-2026 — sending by signing in to the mail
  service (OAuth), and exporting and importing the app's settings (Brief Section 9). Not planned.
- **Open:** no business question asked so far is waiting; the questions listed in the Build Plan,
  Section 3, are asked at each sub-phase's step .1. The office-PC checks (Decisions Log, Session 0, *Open*:
  checks 1-13; check 8 answered, check 7 answered by Q1 except OneDrive); the "to confirm when
  planned" points in the Brief, asked when their change is planned;
  which of the bug hunt's other 86 defects (less the six that 1.1 has closed on top: G50, G61, G63, G64, G65 and half of G103)
  and of the 67 later points (less those repaired: above) to fix after the first repair, and in what order (its 29 questions were
  answered on 21-11-2026: see below); two facts the author still has to give for those answers
  (BH9: the length of the shortest client code; BH22: whether any email uses a picture from the
  firm's website); what the cells with the client codes hold, a number shown as 001 or text (G144);
  whether a client code also stands inside another code, a year or a date in the file names (a client
  202 gets every file with 2026 in its name; the staff note warns of it); and whether the toolkit's own
  `CLAUDE_TEMPLATE.md` gets the change of Build Loop models described below, so that future projects
  follow it (the author's call; it is not in this repository).
- **Gap G43 (found 03-11-2026 by the consistency check, reproduced):** clicking Resume Previous
  while a run is still going sent every email still pending a second time. Repaired with version 1.9.0, in
  sub-phase 1.1 (contract C30).
- **Claude's model: Opus 5.6 for everything (26-12-2026, the author; Decided 48).** Both Claude roles
  and every sub-agent run on Opus 5.6, in place of Fable 5.2 (the author's choice of 13-11-2026,
  Decided 35). CLAUDE.md names the roles by job: **the coder** (was "Opus") and **the test
  writer** (was "Fable"; always a separate sub-agent that starts with a clean slate). *Roles* and the
  nine-steps table therefore no longer match the toolkit's `CLAUDE_TEMPLATE.md` word for word
  (Decisions Log, Session 0, Decided 35, Assumptions J-M). What happens in each step is unchanged.
- **Bug hunt done (13-11-2026, at the author's request):** the whole app was read again, file by
  file, by ten Claude readers and by Codex, and the findings were re-checked on dummy data by
  independent checkers. Result: 100 further defects, **G44 to G143** (28 HIGH, 39 MEDIUM, 33 LOW),
  3 notes on weak tests, and one correction to the audit (G13 cannot happen through the window).
  Nothing built, no code changed. `BUG_HUNT_advanced_email_tool.md` holds the index, the author's
  29 questions with the answers given on 21-11-2026 ("Agree all", Decided 36; called BH1-BH29 in
  the Brief, Section 10) and a suggested order of repair;
  `BUG_HUNT_details_advanced_email_tool.md` holds the full entries;
  `BUG_HUNT_codex_reports_advanced_email_tool.md` holds Codex's reports word for word. The worst
  group is the record of a run: after a run stops, Resume Previous skips the clients whose emails
  failed and Retry Failed drops the clients not yet tried (G44, G45).

## Exact next action

1. **The Build Plan is approved** (21-11-2026, Decided 43). If the author later asks for a change
   to it, change the plan, its change log and the Decisions Log, and commit.
2. **1.1 (safe buttons) is closed (02-01-2027).** The project folder has been moved forward to version 1.9.0; from now on it follows after every commit that changes only documents and
   tests (`git -C "<project folder>" merge --ff-only record-of-a-run`, after looking that `git status` is clean there: P2). From the first change of an app file in 1.2 until the author's yes at
   its close it stays where it is again (P48). Never edit there. **Now, in this order:**
   - **The release of 1.9.0 (the author's yes of 02-01-2027, Decided 73).** It waits for steps A and B of `.build-docs/Release 1.9.0 - steps.docx`, which the author does. Everything lies in `C:\Apps-dev\Release 1.9.0`. When the
     author says that A and B are done: (1) look by name only whether `.app_data` was copied along; if so, tell them, and never open it; (2) compare `1 Old files from the server` with version 1.8.0 (commit f5b9511) by
     `coder/compare_folders.py` in the scratch folder: a file that differs was changed by hand, and is a question for the author; (3) read `Result of the check.txt` if they send it (expected: 1188 passed, 1 skipped);
     (4) make the third folder: `py -3.14 -B C:\Apps-dev\_claude-scratch\release\make_release.py server "C:\Apps-dev\Release 1.9.0\3 New files for the server"` (it takes what is saved in git), and compare it with the tested state;
     (5) write "go". **The author copies to the server; Claude never does.** After their step C: write the release into the Decisions Log, CLAUDE.md, the Brief and the Build Plan, and move `main` forward to the released commit (it
     shows what the office runs).
   - Then 1.2, step .1, with its questions (Build Plan, Section 3: the block of 1.2, broken into its nine steps).
   - **Pace:** in 1.1 Claude went on from step to step and stopped only for what the author alone can decide (Decided 67). Ask whether that holds for 1.2. Lean: no rounds of checkers beyond the nine
     steps (Decided 53). Codex on GPT-6.3-Astra at Ultra was the author's word for 1.1 (Decided 69) and for 0.1: `--model gpt-6.3-astra` in each job, as long as their settings name 6.2.
   - **Where the work is done:** in the second working copy, `C:\Apps-dev\advanced_email_tool` (a git worktree of this
     repository, branch `record-of-a-run`: P1). Tests run only there or in a throwaway copy,
     never in the project folder, and never more than about six test programs at once (lesson 21).
   - **How a test writer is started:** always a new sub-agent with a clean slate, on Opus 5.6 (state the model). The message
     that starts it names the step and the files to read (CLAUDE.md, the plan, the Brief, the fact sheets the plan cites)
     and retells nothing, also not the trials of the plan (P27). It works in a throwaway copy with Outlook blocked (lesson 14)
     and shows each check able to fail.
   - **Kept in `C:\Apps-dev\_claude-scratch`** (outside git): `for_1_1_to_1_3`, rough versions of 1.2 and 1.3 with planted
     mistakes, and the two made-up persons of lesson 25 (for the coder, never for a test writer), and the coder's tools (`tools`, `coder`, `gentle.py`, `make_from_commit.py`).
3. Then 1.2 and 1.3 in that order, each through the nine steps. At each step .1: read the full
   entries of that sub-phase's defects (G1 and G5 in the audit, Section 7; the others in
   `BUG_HUNT_details_advanced_email_tool.md`; their line numbers are for v1.8.0), and ask that sub-phase's
   questions from the Build Plan one at a time.
   Where a defect had a "Your call" question, the author's answer of 21-11-2026 is under it:
   confirm that answer with the author before that sub-phase's plan depends on it (BH1, BH2, BH13
   and BH14 at 1.2; BH12 at 1.3). Each sub-phase in the Build Plan also has a "For its plan" note
   with points the check of the plan found: read it before writing that plan.
4. Whenever the author is at an office PC: the office-PC checks listed in Session 0; write each
   result into the Brief and Session 0 of the Decisions Log. Check 1 has changed: the tests are run
   once, after sub-phase 1.1 is closed and before the first release (Decided 46), in a copy of the project on
   that PC's own disk, never in the live shared folder. Before the first release, three facts are needed from the server (Build
   Plan, Section 7).
5. A later change (another group of the bug hunt, or Changes 2-12) starts with a Change Request:
   first update the Brief, asking its "to confirm when planned" points, confirming the bug hunt
   answers it relies on, and asking for BH9's or BH22's missing fact if the change needs it; then
   add its sub-phases to the Build Plan.

## Step status

- 03-11-2026 | Adoption (Session 0) | done | Audit, CLAUDE.md, Brief, Decisions Log, RESUME_CONTEXT,
  README template copy and `context/` added on `adopt-toolkit`; no code changed; 82 tests passed (Linux).
- 03-11-2026 | Session 0 questions Q1-Q4 | done | Answers recorded in the Brief, CLAUDE.md and the
  Decisions Log; Change 1 (Resume and Retry) decided, not built.
- 03-11-2026 | Session 0 questions Q1a-Q3a, Q5, Q6 | done | Answers recorded; Changes 2 and 3
  decided, not built.
- 03-11-2026 | Session 0 questions Q7-Q17 | done | Answers recorded in the Brief, CLAUDE.md and the
  Decisions Log; Changes 4-9 decided, not built; Q18 and Q19 added; office-PC checks 12 and 13 added.
- 03-11-2026 | Session 0 questions Q18-Q20 | done | Answers recorded in the Brief, CLAUDE.md and the
  Decisions Log; Changes 10-12 decided, not built; gap G42 added to the audit.
- 13-11-2026 | Build Loop models | done | Both Claude roles now run on Fable 5.2: CLAUDE.md *Roles* and
  the nine-steps table name them "the coder" and "the test writer" (Decided 35); no code changed.
- 13-11-2026 | Bug hunt | done | The whole app read by Claude and by Codex, findings re-checked on
  dummy data: 100 further defects G44-G143 listed in three `BUG_HUNT_…` files; none decided; no code
  changed; 82 tests passed on Windows in a throwaway copy.
- 21-11-2026 | Bug hunt questions | done | The author answered all 29 ("Agree all", Decided 36):
  answers recorded in the two bug hunt files, the Brief (BH1-BH29), the Decisions Log, this file and
  CLAUDE.md; two facts still to come (BH9, BH22); no code changed.
- 21-11-2026 | Session 1, Step A | done | The first repair chosen: "the record of a run" (Decided
  37); Q21-Q25 answered (Decided 38-42); Change 1 widened in the Brief, contracts C29-C33 added.
- 21-11-2026 | Session 1, Step B | done — waiting for approval | `BUILD_PLAN.md` written: sub-phases
  0.1, 1.1, 1.2, 1.3 (Assumptions Q-Z); checked by four reviewers and four skeptics (88 points: 60
  applied, 16 true but left, 12 rejected) and committed; no code changed.
- 21-11-2026 | The Build Plan approved | done | The author's "Go ahead" (Decided 43).
- 21-11-2026 | 0.1.1 Plan + plan check | in progress | Session 2 opened; the three questions of 0.1
  are being asked.
- 21-11-2026 | 0.1.1 Plan + plan check | paused part-way | The three questions answered (Decided 44 to
  47); seven fact sheets and the core of the plan written; Section 10 and Codex's check still to do.
- 26-12-2026 | Claude's model | done | Opus 5.6 for all of Claude's work, sub-agents included
  (Decided 48); CLAUDE.md, this file and the plan of 0.1 changed to match; no code changed.
- 26-12-2026 | Fresh check of the whole app | done | 55 new points (G144 to G198) and 21 points for
  the plans, in `Phase 0.1 facts - Check of 26-12-2026.md`; none decided; no code changed; 82 tests
  passed in a throwaway copy. Next: the author's word to finish step .1 of 0.1.
- 26-12-2026 | 0.1.1 Plan + plan check | done | The plan is complete and approved for tests: 260
  checks, each tried on version 1.8.0; Codex's 68 points fixed or answered (its Section 16.3); six more
  faults of the app numbered (G199 to G204). The one-page staff note is written. No code changed.
  Waiting for the author's "next" (the two small files, then step .2, part A).
- 26-12-2026 | 0.1, before .2 | done | `pytest.ini` and `requirements-dev.txt` added, word for word from the
  plan's Section 6.2; the 82 tests passed under them in a throwaway copy with Outlook blocked.
- 26-12-2026 | 0.1.2 Tests first, part A (the fence) | in progress | The test writer (a new sub-agent with
  a clean slate) is writing it in a throwaway copy, `C:\Apps-dev\_claude-scratch\part_a`.
- 27-12-2026 | 0.1.2 Tests first, part A (the fence) | done | 55 new checks (101 with their
  variants), each seen red with a planted fault; 183 tests pass; no app file changed. Checked in four
  rounds by thirteen independent checkers (plan of 0.1, 16.4), and the last changes by two more, who left
  13 small points for the start of part B (16.6). Waiting for the author's word for part B, and for a yes
  or no to the one small file of 16.5.
- 27-12-2026 | 0.1.2 Tests first, part B | in progress | The author said yes to both, and asked Claude to go on
  without a stop between the steps for now (Decided 51 and 52). Two test writers are at work in throwaway copies
  in `C:\Apps-dev\_claude-scratch`; what runs and what comes next stands there in `night_log.md`.
- 28-12-2026 | 0.1.2 Tests first, part B, its beginning | done | The file `conftest.py` at the top of the project
  (16.5) and the 13 small points of 16.6, with three new checks; 186 tests pass; no app file changed.
- 28-12-2026 | 0.1.2 Tests first, part B, the helpers | done, not yet looked at by fresh eyes | The pretend Outlook,
  the made-up office, the driver of the window (plan, 16.7), with 54 checks (140 with their variants); 326 tests pass;
  no app file changed.
- 28-12-2026 | 0.1.2 Tests first, parts B to E, the checks | written, not yet looked at by fresh eyes | 283 checks (468
  with their variants) of the plan's Sections 10.4 to 10.11, two corrected tests, T7 and the practice window; 794 tests
  pass, 1 is skipped (T7); five new faults of the app written down (G205 to G209); no app file changed.
- 28-12-2026 | 0.1.2 Tests first | done | What eleven fresh checkers found is settled or left open on purpose (68 small
  points); 852 tests pass, 1 is skipped (T7); no app file changed. Next: .3, the gate.
- 28-12-2026 | 0.1.3 Code (here: the gate) | done | Three whole runs in a row, each 852 passed and 1 skipped; the run beside a
  decoy refused; the golden emails agree. Step .4 is skipped: no disputes.
- 28-12-2026 | 0.1.5 and .6, one pass by Codex | done | GPT-6.3-Astra at Ultra, as its session logs say: 8 findings (2 of
  them blocking), 8 new checks, all green.
- 28-12-2026 | 0.1.7 and .8, answers | done | All eight findings settled, and rebuilt by an independent checker; 865 tests pass, 1 is
  skipped; no new fault of the app; no app file changed.
- 28-12-2026 | 0.1.9 Close | done | The author ran T7 and tried the practice window ("both parts worked, nothing odd"); the ten points of
  the exit gate are met; the marked checks are listed in `Phase 0.1 marked checks.md`; no app file changed; version 1.8.0. Next: 1.1, step
  .1, its questions to the author.
- 28-12-2026 | 1.1.1 Plan + plan check | in progress | The twelve questions are answered, each as recommended (Decided 55 to 66); the
  words for the screen come next, then the plan and Codex's check of it.
- 02-01-2027 | 1.1.1 Plan + plan check | done | The 17 messages approved (Decided 68); the plan checked by Codex (19 points, settled) and approved
  for tests; no app file changed. Next: .2, tests first.
- 02-01-2027 | 1.1.2 Tests first | done | 86 new checks in five files (273 with variants), 18 proofs of the helpers; 24 older checks changed, 39 dropped.
  On the app as it is: 802 passed, 325 failed, 1 skipped of 1128, red only because 1.1 is not built. Next: .3, the code.
- 02-01-2027 | 1.1.3 Code | done | The code is written in the locked order; 230 faults planted in throwaway copies of it, each seen by its check; three small flaws
  repaired, each with a check (`tests/test_regressions_1_1.py`).
- 02-01-2027 | 1.1.4 Disputes | done | D1: the check was wrong in its last line, the code stays. The whole suite: 1134 passed, 1 skipped of 1135. Next: .5, Codex tries to break the code.
- 02-01-2027 | 1.1.5 Break-it tests | done | 14 checks by Codex, 10 of them red: two serious defects, six small ones, two cases the plan is silent on.
- 02-01-2027 | 1.1.6 Fixes + code review | done | All ten are repaired. Codex's review: nine findings, two blocking.
- 02-01-2027 | 1.1.7 Answers | done | Seven repaired, each with a check that was red first; an independent checker confirmed every repair, and its "random person" found nothing in 575 sittings.
- 02-01-2027 | 1.1.8 Settle | done | The whole suite: 1185 passed, 1 skipped of 1186. **Waiting for the author: is a second review by Codex wanted (.7b)?** Then .9, the author's sitting.
- 02-01-2027 | 1.1.9 Close | done, but for the author's yes | No second review (Decided 70); the sitting done by Claude on the author's screen, at their word (Decided 71); the gate is met: 1188 passed, 1 skipped of
  1189, three times side by side; version 1.9.0, its entry in `CHANGELOG.md` and its staff note are there; 1.2 is broken into nine steps. Waiting for the author's yes.
- 02-01-2027 | 1.1 closed | done | The author: "yes, close it and bring 1.9.0 into my project folder". The project folder is moved forward to version 1.9.0. Next: whether it goes to the office; then 1.2, step .1, its questions.
- 02-01-2027 | Release of 1.9.0 | in progress | The author: "yes, take 1.9.0 to the office now" (Decided 73). Everything is prepared in `C:\Apps-dev\Release 1.9.0`; waiting for the author's steps A and B.

## Hard-won lessons

From the git history (each was a real failure in use) and from the adoption audit:

1. **Outlook objects belong to the thread that made them.** Open a fresh connection in every thread
   and for every call (`6e824fa`, `a56ea66`, `f5b9511`); reusing one from the start-up thread gave
   "Object is not connected to server".
2. **Never hold the Excel file open.** Read it into memory first; otherwise Excel cannot save
   (WinError 32) while the tool is open (`fe04ce9`).
3. **The window comes first.** Excel loading, folder scanning, the Outlook connection, the test email
   and sending run in worker threads (`3cb4ca7`, `fe04ce9`); never read Qt widgets from another
   thread (the old auto-save did — `4a278bf`).
4. **An email must never go without its document.** A failed attachment blocks that email
   (`0c27360`).
5. **Link saved state to clients by email, not by row number.** Saved lists were fixed this way
   (`0c27360`); sessions and the send checkpoint still use row numbers (gaps G1, G20).
6. **State files are written atomically** (temporary file, then swap — `4a278bf`); templates and the
   theme setting are not yet.
7. **Two copies of the matching code** — `EmailBuilder.build_email` and `get_preview_data` — must be
   changed together.
8. **`ExcelHandler.close()` is defined twice**; Python uses the second one, which also clears the
   loaded data.
9. **openpyxl's read-only mode trusts the file's own "used range" note**: a workbook exported by other
   software can load only its first rows (G25).
10. **Without the fence of 0.1, running the tests creates `.app_data/` inside the project folder**
    (logs, templates; git ignores it). That holds for version 1.8.0 on `main`: run its tests only in a
    copy. Since part A of 0.1 (27-12-2026) a run writes nothing there and refuses to start beside such a
    folder.
11. **This cloud session cannot open the window, Outlook, Excel or the office share.** Anything that
    depends on them is an office-PC check; dummy data only, never real client files.
12. **One `Send()` per email.** `core/outlook_sender.py` hands each email to Outlook once; it goes
    again only when someone runs the batch again — Start Sending after a cancel, Resume or Retry
    (G1-G3, G5), including Resume clicked while a run is still going (G43). A double copy in Sent of
    every email sent with client files therefore starts with office-PC check 13, not with the app's
    code (Q16).
13. **A Send-tab button can come back in the middle of a run.** Entering the Send tab calls
    `set_emails()`, which shows Resume Previous whenever the checkpoint is "in progress" — also while
    a run is going — and nothing stops a second sender (G43). So it was until version 1.8.0; since 1.9.0 `_update_buttons()` in
    `ui/tab_send.py` is the one place that decides. Any change to the Send tab must keep one run at a time.
14. **On the author's PC the real Outlook is within reach.** `pywin32` and classic Outlook are
    installed there, and the project folder holds a real `.app_data`. Never run the app, the tests or
    an experiment in the project folder: copy the tracked files elsewhere (`git archive`), and put
    two small stand-in files at the root of the copy, `win32com/__init__.py` and `pythoncom.py`, each
    raising ImportError. Run from that root and they take the place of the real ones, so nothing can
    reach Outlook; the 82 tests pass that way. The bug hunt of 13-11-2026 worked like this. A script in a
    subfolder, started by its path, does not find them: set `PYTHONPATH` to that root as well (found on
    26-12-2026). Since part A of 0.1 the test suite itself may run in the second working copy; the app
    and every experiment still need such a copy.
15. **Give Codex a clean copy, not the project folder.** A copy made with `git archive` holds the
    tracked files only, so `.app_data` (real client addresses) is never within its reach. One copy
    per job lets several Codex jobs run at once.
16. **Codex's sign-in can run out.** A job then ends within 20 seconds with "Your access token could
    not be refreshed"; only the author can sign in again (`codex login`). The companion's `setup`
    check still said "not logged in" after the sign-in worked: start a real job to find out.
17. **The Send tab's list is built when the tab is opened, and three buttons act on it later.**
    Start, Resume Previous and Retry Failed all use that stored list and the stored row numbers
    (G44-G48, G74, G78). So it was until version 1.8.0. Since 1.9.0 the emails are put together afresh at the click; the
    row numbers stay until 1.2, which keeps one record of the run.
18. **The PC's temporary folder can be emptied while you work.** On 26-12-2026, at about noon, a
    clean-up from outside emptied it, with the scratch files of running helpers in it; the lost files
    had to be rebuilt from the session's own records. Keep scratch work that must last some hours in
    `C:\Apps-dev\_claude-scratch`, and delete it when the step is closed.
19. **Try a plan's checks before anybody writes them.** Of the first 194 drafted checks of 0.1, 122
    needed a correction once they were run on version 1.8.0, and several could not have failed at all.
    A check counts only when it was seen green on today's app and red with its break.
20. **Stop a Codex job from PowerShell, by its process number.** The companion's `cancel` fails from
    Git Bash (it calls `taskkill` with a path that Bash rewrites). Stop only your own.
21. **Never many test programs at once.** openpyxl loads numpy where that is installed, and numpy
    reserves memory for each of the PC's 22 processors: 702 MB in every test program, 27 MB with
    `OPENBLAS_NUM_THREADS=1` (which `tests/conftest.py` sets). On 26-12-2026 a helper started sixty at
    once to imitate a busy PC: the memory ran out, two of the author's other programs closed, and the
    helper's run was lost. At most about six at a time, all helpers together.
22. **Every quick try is written into `tests/`.** A test file beside the code has no fence: it would use the
    `.app_data` beside the code, with the real Outlook within its reach. Since 28-12-2026 the file `conftest.py`
    at the top refuses such a run (plan of 0.1, 16.4, point 1, and 16.5). A plain script has no fence at all:
    run it only in a copy with the two files of lesson 14.
23. **Let somebody else try to get past a protection, and look again after every repair.** The test writer
    had found and closed two holes in its own fence; five fresh checkers, each from another side, still
    found 45 points, three of them serious. After each round of repairs fresh eyes found something again (14
    points, then 12, 11 and 13, none serious): a small repair can open more than it closes. Give each checker
    one question and a copy of their own, let the writer settle the joined list and take a repair back where
    it opens more than it closes, and let somebody new look at the repairs alone. Stop when a round finds
    nothing that lets a test reach something real or be green for nothing; write the rest down for the next part.
24. **Go through every step you ask the author to do, before you ask it,** and name the buttons as they stand on the screen.
    "Load one of the lists it offers" cost the author a useless try: there was no such list. A window can be tried without
    showing anything on the author's screen: on a second Windows desktop, with the real windows and file windows
    (`C:\Apps-dev\_claude-scratch\coder\hidden_desktop.py`, with `sitting_drive.py` as an example).
25. **A made-up person finds what single checks do not.** One who clicks at random whatever can be clicked, beside a model that knows what must come of it (575 sittings), and one who does what the staff note
    says and nothing else (240 stories) tried the finished 1.1. Let both go again at the end of 1.2, and let the second one break each rule once: then it must fail. (Its first version never closed the app between two runs, and so
    missed that *Copy Log* came too late: a fresh reader of the code saw it.) They lie in
    `C:\Apps-dev\_claude-scratch\for_1_1_to_1_3\persons`.
26. **Never ask with a function that changes something.** The reason for "Resume Failed" was fetched from `resume_session()`: when a file was locked for a moment only, that second call took the run up without
    anybody's Yes. Look with a function that only looks; act after the Yes, and only if what was asked about is still so.
27. **The result of a worker comes late.** When it arrives, the list, the folder or the window it was made for may be gone: *New Session* while a workbook was being read ended the program. Every result is first compared
    with what is on the screen now.
28. **A program that clicks looks before its next click.** Windows names in a list only the entries in view, so a tick "set" by name on a hidden one is not set. After every click look at the state, as a person does
    (`coder\hand.ps1`, used for the sitting of 1.1 on the author's screen; only windows of the practice program).
