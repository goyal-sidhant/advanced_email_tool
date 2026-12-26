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
  (`Phase 0.1 facts - Check of 26-12-2026.md`, Section 2.1).
- **The Build Plan is approved** (`.build-docs/BUILD_PLAN.md`; the author's "Go ahead" on
  21-11-2026, Decided 43) **and sub-phase 0.1 is at step .1, paused part-way** (Decisions Log,
  Session 2; *Exact next action*, step 2).
  The first repair is "the record of a run": Change 1 of the Brief, widened to points
  (a)-(l), 19 defects (G1-G3, G5, G43, G44-G48, G70, G71, G73-G76, G78, G116, G129), contracts
  C29-C33 added, the author's answers Q21-Q25. Four sub-phases: 0.1 the safety net (tests only), 1.1
  safe buttons, 1.2 the record of a run, 1.3 a failed save and a changed email. No code changed.
- **A fresh check of the whole app was made on 26-12-2026** (the author asked for the code to be read
  and for the next step). `.build-docs/Phase 0.1 facts - Check of 26-12-2026.md` holds 55 new points,
  G144 to G198 (5 HIGH), 21 points for the plans of 0.1, 1.1 and 1.2 (its Section 2), the known ways
  something can reach the wrong person, and habits that hold until the repairs are in. Nothing in it
  is decided, and the bug hunt's index does not list these points yet.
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
- **Decided, not built — Changes 1-12** (Brief Section 5; contracts C4 extended and C15-C33):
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
  planned" points in the Brief, asked when their change is planned; the author's word to go on
  with 0.1; which of the bug hunt's other 86 defects and of the 55 new points to fix after the first
  repair, and in what order (its 29 questions were
  answered on 21-11-2026: see below); two facts the author still has to give for those answers
  (BH9: the length of the shortest client code; BH22: whether any email uses a picture from the
  firm's website); what the cells with the client codes hold, a number shown as 001 or text (G144);
  whether a one-page note of safe habits for staff is wanted; and whether the toolkit's own
  `CLAUDE_TEMPLATE.md` gets the change of Build Loop models described below, so that future projects
  follow it (the author's call; it is not in this repository).
- **Gap G43 (found 03-11-2026 by the consistency check, reproduced):** clicking Resume Previous
  while a run is still going sends every email still pending a second time. Decided 21-11-2026: it
  is repaired with Change 1, in sub-phase 1.1 of the Build Plan (contract C30).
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
2. **Now: sub-phase 0.1 (the safety net), step .1, PAUSED part-way on 21-11-2026** at the author's
   request (usage limit near). On 26-12-2026 the author was told that finishing it is the recommended
   next step: go on when they say so. Finish, do not restart (Build Loop rule 6):
   - **Done:** the three questions of 0.1 are answered (Decided 44-47). The branch
     `record-of-a-run` exists, and the work is done in a second working copy,
     `C:\Apps-dev\advanced_email_tool` (a git worktree of this repository: P1). After every commit
     there, the project folder inside OneDrive is moved forward to the same commit with
     `git merge --ff-only record-of-a-run` (P2), so both folders show the same documents. Seven
     read-only readers gathered the facts of v1.8.0; their sheets are saved as
     `.build-docs/Phase 0.1 facts - *.md` (seven files; three were re-checked by a second reader).
     The core of the plan is written: `.build-docs/Phase 0.1 Plan - Safety net.md`, Sections 1-9
     and 11-16 (status DRAFT).
   - **Next, in this order:** (0) read Section 2 of `Phase 0.1 facts - Check of 26-12-2026.md` and
     settle its points 1 to 11 in the plan (its points 12 to 21 belong to 1.1, 1.2 and the
     releases). (a) Fill Section 10 of that plan, "The checks, file by file": one
     table per test file of its Section 6.3 (the fence; the helpers' own checks; T6; the 19 marked
     checks; T2 with the golden list of Section 9.3; T1; T3; T4; T5; T7 and the practice window;
     the four corrected tests), each check with its name, what is done and what must be seen, the
     rule, contract or gap it writes down, and the one small break that must turn it red. Draft
     them with parallel sub-agents (Opus 5.6, stated each time), each reading its fact sheets in
     full plus the plan's Sections 5 to 9; the coder assembles and checks them. (b) Done
     already: the Build Plan's 0.1 step table was corrected for P11. (c) Have Codex check the plan
     read-only (from a clean copy; never pass a model or an effort), verify each point, fix or
     rebut it, and add the answers table. (d) Set the plan's status to "approved for tests",
     update the status lines, commit, report in plain English, and STOP for the author's "next".
   - No app file is changed in 0.1. Tests are run only in the second working copy, never in the
     project folder.
3. Then 1.1, 1.2 and 1.3 in that order, each through the nine steps. At each step .1: read the full
   entries of that sub-phase's defects in `BUG_HUNT_details_advanced_email_tool.md` (their line
   numbers are for v1.8.0), and ask that sub-phase's questions from the Build Plan one at a time.
   Where a defect had a "Your call" question, the author's answer of 21-11-2026 is under it:
   confirm that answer with the author before that sub-phase's plan depends on it (BH1, BH2, BH13
   and BH14 at 1.2; BH12 at 1.3). Each sub-phase in the Build Plan also has a "For its plan" note
   with points the check of the plan found: read it before writing that plan.
4. Whenever the author is at an office PC: the office-PC checks listed in Session 0; write each
   result into the Brief and Session 0 of the Decisions Log. Check 1 has changed: the tests are run
   only after sub-phase 0.1 is closed, in a copy of the project on that PC's own disk, never in the
   live shared folder. Before the first release, three facts are needed from the server (Build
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
10. **Running the tests creates `.app_data/` inside the project folder** (logs, templates). It is
    ignored by git; run them in a copy when the working folder must stay untouched.
11. **This cloud session cannot open the window, Outlook, Excel or the office share.** Anything that
    depends on them is an office-PC check; dummy data only, never real client files.
12. **One `Send()` per email.** `core/outlook_sender.py` hands each email to Outlook once; it goes
    again only when someone runs the batch again — Start Sending after a cancel, Resume or Retry
    (G1-G3, G5), including Resume clicked while a run is still going (G43). A double copy in Sent of
    every email sent with client files therefore starts with office-PC check 13, not with the app's
    code (Q16).
13. **A Send-tab button can come back in the middle of a run.** Entering the Send tab calls
    `set_emails()`, which shows Resume Previous whenever the checkpoint is "in progress" — also while
    a run is going — and nothing stops a second sender (G43). Any change to the Send tab must keep
    one run at a time.
14. **On the author's PC the real Outlook is within reach.** `pywin32` and classic Outlook are
    installed there, and the project folder holds a real `.app_data`. Never run the app, the tests or
    an experiment in the project folder: copy the tracked files elsewhere (`git archive`), and put
    two small stand-in files at the root of the copy, `win32com/__init__.py` and `pythoncom.py`, each
    raising ImportError. Run from that root and they take the place of the real ones, so nothing can
    reach Outlook; the 82 tests pass that way. The bug hunt of 13-11-2026 worked like this.
15. **Give Codex a clean copy, not the project folder.** A copy made with `git archive` holds the
    tracked files only, so `.app_data` (real client addresses) is never within its reach. One copy
    per job lets several Codex jobs run at once.
16. **Codex's sign-in can run out.** A job then ends within 20 seconds with "Your access token could
    not be refreshed"; only the author can sign in again (`codex login`). The companion's `setup`
    check still said "not logged in" after the sign-in worked: start a real job to find out.
17. **The Send tab's list is built when the tab is opened, and three buttons act on it later.**
    Start, Resume Previous and Retry Failed all use that stored list and the stored row numbers
    (G44-G48, G74, G78). Any repair there should build the list afresh at the click and keep one
    record of the run.
