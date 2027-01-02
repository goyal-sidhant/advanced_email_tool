# Build Plan: Advanced Email Tool

> **What is this file?** The plan for building changes to the app: which pieces of work there are,
> in what order, what each one closes, and where each stands. It is written and saved before any
> code (CLAUDE.md, *The Build Plan*). Every piece of work below ("sub-phase") then goes through the
> nine steps of the Build Loop in CLAUDE.md, one step per "next".
>
> **Status: approved by you on 21-11-2026 ("Go ahead"; Decisions Log, Decided 43). Sub-phase 0.1 is
> closed (28-12-2026), and so is 1.1 (02-01-2027, version 1.9.0); 1.2 comes next.
> Nothing has gone to the office yet.**
> Your approval covers the order of the work and the new files listed in Section 4. It does
> not approve any wording on screen or any of the questions in Section 3: each of those comes to you
> at the first step of its sub-phase. The questions there are short previews: where one holds two
> points (question 2 of 0.1, questions 2, 3 and 5 of 1.1, questions 13 and 14 of 1.2, question 1 of 1.3), each
> point is asked on its own, with what a Yes and a No lead to (Build Loop rule 3). The questions of 0.1 and
> 1.1 are answered.

---

## 1. Tracker

| Sub-phase | .1 Plan | .2 Tests | .3 Code | .4 Disputes | .5 Break-it | .6 Review | .7 Answers | .7b | .8 Settle | .9 Close |
|---|---|---|---|---|---|---|---|---|---|---|
| 0.1 The safety net | done 26-12-2026 | done 28-12-2026 | done 28-12-2026 (the gate) | skipped: no disputes | done 28-12-2026, one pass by Codex | with .5 | done 28-12-2026 | declined | with .7 | done 28-12-2026 |
| 1.1 Safe buttons | done 02-01-2027 | done 02-01-2027 | done 02-01-2027 | done 02-01-2027, one dispute | done 02-01-2027 | done 02-01-2027 | done 02-01-2027 | no: you left it to Claude | done 02-01-2027 | done 02-01-2027 |
| 1.2 The record of a run | — | — | — | — | — | — | — | — | — | — |
| 1.3 A failed save, a changed email | — | — | — | — | — | — | — | — | — | — |

"—" means not started. **0.1 is closed (28-12-2026):** a test run can no longer touch the office's data, the
real Outlook or another program; 865 checks pass; you have run T7 and tried the practice window ("both parts
worked, nothing odd"). **1.1 is closed (02-01-2027):** version 1.9.0, 1188 checks pass, and the
sitting was done by Claude on your own screen, as you asked. **Now:** 1.9.0 goes
to the office on its own (your yes of 02-01-2027; Section 7). Then 1.2 begins with its questions.

---

## 2. The change this plan builds

### 2.1 In plain words

The first repair you chose (21-11-2026) is **the record of a run**: everything that decides whether
each ticked client gets exactly one email when a run is started, stopped, resumed or retried. It is
Change 1 of the Brief, widened by your answers BH1, BH2, BH12 to BH14 and Q21 to Q25.

Today a run is remembered by row numbers in one small file, and the Send tab keeps a list of emails
it put together earlier. After this change a run is remembered client by client, the buttons can be
used only when it is safe, the emails are put together at the moment you click, and the words on
screen say what really happened.

### 2.2 The 19 defects it closes

Eleven are HIGH, six MEDIUM, two LOW. G1 to G43 are in the audit (Section 7); G44 to G143 are in
`BUG_HUNT_details_advanced_email_tool.md`.

| No. | What goes wrong today | How serious | Closed in |
|---|---|---|---|
| G1 | Resume sends to whatever rows sit at the old row numbers, also in another list | HIGH | 1.2 |
| G2 | Resume Previous and Retry Failed send at once, without a question | HIGH | 1.1 |
| G3 | A Preview-mode run counts as sent; a later Resume never sends those emails | HIGH | 1.1 |
| G5 | Start Sending after a stop emails the first clients again | MEDIUM | 1.2 |
| G43 | Resume Previous clicked during a run sends the waiting emails twice | HIGH | 1.1 |
| G44 | Resume Previous skips the clients whose emails failed, then says "Successfully sent" | HIGH | 1.2 |
| G45 | Retry Failed drops the clients not yet tried; they are never emailed | HIGH | 1.2 |
| G46 | Resume Previous works before Outlook is connected and marks waiting clients as failed | HIGH | 1.1 |
| G47 | An old "Retry N Failed" button sends to a new list | HIGH | 1.1 |
| G48 | After Load Profile with the Send tab open, Start Sending sends the previous campaign | HIGH | 1.1 |
| G70 | The session is not saved when a run starts; after a crash an older campaign continues | HIGH | 1.1 |
| G71 | A progress save that fails is hidden; Resume later sends the same emails again | HIGH | 1.3 |
| G73 | A Preview-mode run says "Sent to" and "Successfully sent" | MEDIUM | 1.1 |
| G74 | Resume sends only the waiting clients ticked now, closes the run and drops the rest | MEDIUM | 1.2 |
| G75 | Failed clients can be retried only until the app is closed | MEDIUM | 1.2 |
| G76 | With only failed emails left, Resume gives an untrue reason and never goes away | MEDIUM | 1.2 |
| G78 | Opening the Send tab again during a run replaces its list | MEDIUM | 1.1 |
| G116 | A cancelled or stopped run is logged as "Completed" | LOW | 1.2 |
| G129 | The end message and the Retry button name different numbers | LOW | 1.2 |

### 2.3 What it rests on

Every rule is in the Brief, Section 5, Change 1, points (a) to (l). Where each is built:

| Point of Change 1 | In short | Built in |
|---|---|---|
| (a) | Resume and Retry show the number of emails and ask first | 1.1 |
| (b) | Only for the same Excel file and the same clients, known by address plus client code | 1.2 |
| (c) | A Preview-mode run never counts as sent | 1.1 |
| (d) | Nobody falls out of a run: Resume and Retry each keep the other group waiting | 1.2 (from 1.1 on Resume keeps the failed clients on Retry Failed while the app is open) |
| (e) | Failed clients are remembered, also after the app is closed, and shown | 1.2 |
| (f) | One run at a time; Resume and Retry only when Outlook is connected | 1.1 |
| (g) | What is sent is what is on screen at the click; leftovers of a campaign are cleared | 1.1 |
| (h) | A changed email is sent as it is now, and the question says that it differs | 1.1 sends it; 1.3 says so |
| (i) | Start Sending asks when a run of the same list is unfinished | 1.2 |
| (j) | A progress save that fails stops the run and tells you | 1.3 |
| (k) | The session is saved when a run starts and when it ends | 1.1 |
| (l) | The words tell the truth | 1.1 (Preview mode), 1.2 (the end of a run) |

The promises (contracts) each sub-phase must keep, each with its own test: **C4 (extended)**,
**C16**, **C33** and the first half of **C30** (one run at a time) in 1.1; **C3**, **C15**,
**C29**, the rest of **C4 (extended)** and the second half of **C30** (at most one email for each
planned client in a run, which needs clients recognised by address and client code) in 1.2, except
after a failed save, which can still lead to a second email until **C32** closes that gap in 1.3;
**C31** in 1.1 (sent as on screen) and 1.3 (the app says when it differs). All the other
contracts, C1 to C14, must still hold after every sub-phase (C6 with the last-email exception of
point (l), from 1.2 on). Two limits to "at most one email" stay even after 1.3 (Section 9): the
one email in hand when the app dies or is closed, and, until Change 9, a second PC continuing the
same run.

### 2.4 What this change is not

- Not Changes 2 to 12 of the Brief, and not the other 86 defects of the bug hunt, but for what 1.1 closes on top by your answers
  (Section 3, block 1.1).
- No new look: the six tabs keep their screens. New questions, one small new window ("Who is
  left…", in 1.2) and new words come only where the rules above need them, and you approve every
  word before it is built.
- No move of the app's data folder (that is Change 9) and no new package that the app needs on any
  staff PC.

---

## 3. Phases and sub-phases

### Phase 0 — Before anything changes

#### 0.1 The safety net

- **What you have after it:** nothing new in the app. A set of automatic checks that writes down
  exactly how version 1.8.0 behaves today on a made-up client list: who gets which email with which
  files, what each button on the Send tab does, and the known faults too. From then on, a change to
  anything these checks describe shows up as a named, deliberate difference. What no check
  describes can still change unnoticed, which is why Codex hunts for such gaps at step .5 and why
  six known weak tests are listed in Section 8. Running the checks can no longer write into the
  office's real data folder or reach the real Outlook (T7 alone opens the real Outlook, and only
  when you switch it on).
- **Why first:** you approved it as the first step of the first change (Q17, Decided 28). And today
  the tests write into the real log and read the real saved lists (bug hunt, weak-test note T1).
- **What it contains:**
  - the fence: every test run uses a temporary data folder, Outlook is blocked for the whole test
    run, a message box nobody answered fails its test instead of freezing the run, and this is
    proved, not assumed;
  - the approved safety-net tests T1 to T7 (Decisions Log, Session 0), with one made-up office:
    about eight clients with client codes such as 101 and 1010, example.com addresses, a client
    folder and one file for everyone;
  - one marked check for today's behaviour of each of the 19 defects, so that 1.1 to 1.3 each
    replace a named check with a named rule;
  - the two tests that depend on timing made steady, and the checks for "Cancel during the pause"
    and "a save cut off half-way" made able to fail, that is, shown to turn red when that behaviour
    is broken (bug hunt, weak-test notes T2 and T3, as far as this change relies on them);
  - a practice window for your sittings: the real window with a stand-in for Outlook (a pretend
    Outlook that only notes what it is handed) and a temporary data folder, so you can click
    through every story with nothing sent, including a client's email that fails and a save of
    progress that fails (the window has a switch for each).
- **Closes:** no defect. **Released:** never: the tests are never copied into the office's server
  folder. They run on the development PC; the one exception is T7 with office-PC check 1, run once
  on one office PC, in a copy of the project in a folder of its own outside the shared folder, if
  you agree (question 2).
- **Size:** large. Its heavy steps are split, with a commit and a stop between (Build Loop rule 8).
- **Questions for you at its step .1** (each with the recommended answer). **All answered on
  21-11-2026, each with the recommended answer (Decisions Log, Session 2, Decided 44 to 47):**
  1. May building and testing be done in a second copy of the project outside OneDrive, with no
     data folder at all (for example `C:\Apps-dev\advanced_email_tool`)? (Recommended: yes.)
     **Answered: yes, at `C:\Apps-dev\advanced_email_tool`.**
  2. Test T7 opens one made-up email in your real Outlook and never sends it. Will you run it
     yourself at the close, and once on an office PC before the first release? (Recommended: yes;
     nobody but you ever runs it.) The office PC then needs the test tool installed (from
     `requirements-dev.txt`) and a copy of the project outside the shared folder; you will be told
     exactly what to install and the one line to run. **Answered: yes to both.**
  3. Do you want the practice window? (Recommended: yes.) **Answered: yes.**
- **Risks:** a check can write down a wrong expectation as if it were right, so the expected emails
  are worked out from the Brief's rules by the test writer, not copied from the app unread. A check
  that is red (failing) on today's code may be a newly found defect: it comes to you with a new
  number and is never repaired inside 0.1.
- **For its plan (points from the check of this plan):** a check found red on today's code, the test
  writer's or Codex's, is either corrected by the test writer or re-marked by the test writer as a
  check of today's behaviour under the new G number, so 0.1 closes green and the coder never edits
  it. The second working-out of the expected emails is done by a clean-slate sub-agent that has
  seen neither the app's code nor `tests/golden/`; the coder only runs the comparison, and the plan
  names the evidence file. Once question 1 is answered, the plan records that the second copy is a
  working folder of this same repository on branch `record-of-a-run`, with no `.app_data`, where
  the coder, the test writer and every commit work. The plan says exactly how T7 is switched on.

**0.1 step by step** (the nine steps of CLAUDE.md, as they apply to a sub-phase that writes only
tests; Assumption S):

| Step | What happens in 0.1 |
|---|---|
| .1 Plan + plan check | The plan lists every check (what is clicked, what must be seen, which rule or gap it writes down), the fence, the made-up data and the two small files. Codex checks it for behaviour left unwritten. |
| .2 Tests first | The test writer writes the fence, the helpers and T1 to T7, in parts with a commit and a stop after each. No code is missing, so every new test must pass on today's code, and each one is shown able to fail by breaking that behaviour in a throwaway copy. |
| .3 Code | No app file is changed. (The coder's two small files, `pytest.ini` and `requirements-dev.txt`, are added before step .2, so that every test is written and proved under the settings it will always run with: plan of 0.1, P11.) The expected emails of the made-up list are worked out a second time, independently, by a sub-agent that has seen neither the app's code nor the first answer, and compared (the evidence is saved). |
| .4 Disputes | Only if a check and today's app, or a check and the Brief, disagree. The test writer corrects the check, or re-marks it as a check of today's behaviour under a new G number that comes to you. The app is never repaired here. A way past the fence, or a fault in a helper, is repaired and never marked (plan of 0.1, Section 13). |
| .5 Break-it tests | Codex looks for behaviour of today that no check writes down, and adds checks for it (new files only, passing on today's code). |
| .6 Fixes + code review | Codex reviews the test code. You are asked whether you want the second, adversarial review. |
| .7 Answers, .8 Settle | As in CLAUDE.md, if there is anything to answer or settle. Everything reviewed in 0.1 is test code, so each fix to it is made by the test writer. |
| .9 Close | The proof that the fence holds; you run T7 if you agreed; the records are brought up to date. |

### Phase 1 — The record of a run

#### 1.1 Safe buttons: one run at a time, asked first, sent from what is on screen

- **What you have after it:** in one open window of the app, a second run can no longer start on
  top of one that is going (two PCs: see *What stays unsafe* below). Resume Previous and Retry
  Failed can be clicked only when Start Sending can, and each first shows how many emails and asks.
  All three buttons, and Send Test Email First, put the emails together at the moment of the click,
  from the list, ticks, subject, body and attachments on screen then, so an earlier campaign can no
  longer go out by mistake; the Pre-Send Summary is brought up to date each time the emails are put
  together, so the tab never tests or counts an earlier campaign. While a workbook is still
  loading, these buttons do not start anything, and say why. New Session, another Excel file or a
  loaded profile clears the Send tab's leftover buttons and progress lines. A Preview-mode run is
  no longer counted, or described, as sent. The session is saved when a run starts and when it ends.
  **By your answers of 28-12-2026** the buttons also wait until the client folder has been read, so that
  nobody's own files are missing; the Universal BCC box counts as it stands at the click; only one thing
  goes out at a time, a test email included; during a run the list is held back, tab 1 says that another list has to wait,
  and tabs 2 to 5 that changes do not reach the run; closing the app finishes the email in hand first; and before another list,
  a profile or a new session the app says whose email failed, and asks.
- **Closes:** G2, G3, G43, G46, G47, G48, G70, G73, G78 — nine defects, seven of them HIGH. **By your answers
  of 28-12-2026 also** G65, G14, G50 and G61 (HIGH), G4, G10, G40, G103 (during a run), G160 and G206; and with them G146, G181,
  the Preview-mode case of G145, and G63 and G64 (HIGH, the same lines as G14: Assumption AM).
- **Builds:** Change 1 (a), (c), (f), (g), the first half of (h) (a changed email is sent as it is
  now), (k) and the Preview-mode part of (l); contracts C4 (extended), C16, the first half of C30,
  C31 (sent as on screen), C33, and C18 (the first half of Change 3).
- **Why it comes first:** it does not change the form of any saved file, so it can go to the office
  on its own, even while a run is unfinished, and it is the quickest protection. One thing the new
  version cannot mend: a run left unfinished by version 1.8.0 that was started with Preview mode
  ticked still has its displayed emails noted as sent, and nothing in the file says so. So 1.9.0 is best
  released when no run is unfinished in the office (Section 7), and its staff note says: *Resume Previous* is on tab 6
  before you have sent anything (an older sending, a colleague's, only a Preview)? Click neither it nor Start Sending: ask.
- **Files touched:** `ui/tab_send.py`, `ui/main_window.py`, `ui/tab_excel.py` (one small addition,
  so that the Send tab can tell whether a workbook is still loading, and the list held back during a run),
  `ui/tab_attachments.py` and `core/attachment_matcher.py` (is the client folder still being read? and nothing
  remembered from a half-read folder: Q30), `ui/components/progress_log.py`, `core/outlook_sender.py`,
  `config.py`, `CHANGELOG.md`. **New:** `ui/send_texts.py`.
- **Depends on:** 0.1. **Size:** medium. **Version when closed:** 1.9.0.
- **Live sitting at its close:** yes (words and buttons change).
- **Questions for you at its step .1. All answered on 28-12-2026, each with the recommended answer**
  (Decisions Log, Session 3, Decided 55 to 66; in the Brief they are Q26 to Q37; the exact words, number 9,
  come to you as a list):
  1. While emails are going out, should New Session, Load Profile and choosing another Excel file
     be held back with a short message? (Recommended: yes.)
  2. Should "Send Test Email First" and the Refresh beside "Send from" also be switched off during a
     run? They are G40 and half of G103, outside the 19, in the same place in the code.
     (Recommended: yes.) *Added 28-12-2026:* and the other way round: may Start Sending, Resume Previous
     and Retry Failed be clicked while a test email is still going out (G206)? (Recommended: no.)
  3. Should a run refuse to start while the client folder is still being read, as it will while a
     workbook is still loading? That is G65 (HIGH), outside the 19. (Recommended: yes.) *Added
     28-12-2026:* the same for Resume Previous, Retry Failed and Send Test Email First, which do not
     wait for it either.
  4. Closing the window during a run (G10, outside the 19): should the app first finish and note
     the email in hand, then close? (Recommended: yes.)
  5. With the Preview-mode box ticked, should Resume Previous and Retry Failed also only display
     their emails, and should the question say that emails you send by hand from those Outlook
     windows are not noted by the app? (Recommended: yes to both.)
  6. If the session cannot be saved when a run is about to start: should the run not start, and say
     why? (Recommended: do not start, the same rule as your answer BH12.)
  7. After Load Profile, should the app go back to tab 1, as New Session does? (Recommended: yes.)
  8. Does choosing another worksheet of the same workbook count as another list, so that the Send
     tab's leftovers are cleared? (Recommended: yes; a Refresh of the same sheet keeps them.)
  9. The word sheet: every new question, reason and message, beside today's words.
- **What stays unsafe after 1.1:** Resume Previous and Retry Failed still go by row number, so with
  another list loaded, or rows added or sorted, they can reach the wrong clients; each now asks
  first, which is your chance to stop it (G1). Start Sending after a stop still emails the first
  clients again (G5). After a stop that left both failed clients and clients not yet tried, Retry
  Failed still loses the ones not yet tried (G45); Resume Previous keeps the failed ones on Retry
  Failed until the app is closed, but still says "Successfully sent" (G44); a waiting client who is
  no longer ticked is counted in the question, and then still dropped (G74); failed
  clients are still forgotten once the app is closed (G75); and with only failed emails left,
  Resume Previous still gives an untrue reason (G76). All of these wait for 1.2. A progress save
  that fails is still hidden (G71); that waits for 1.3.
  **Two PCs:** the app on one PC cannot see that another PC is sending, because all PCs read the
  one data folder on the server (G24). A second person who opens the app during a run is still
  offered Resume Previous for it, and one Yes sends the waiting emails a second time. Nothing in
  this change stops that; until the data folder moves to each PC (Change 9), the safe habit is one
  person having the app open at a time: every open window also saves its own list over the one saved session.
- **For its plan (points from the check of this plan):** if question 3 is answered yes,
  `ui/tab_attachments.py` joins the files touched (it answers "is the client folder still being
  read?"); if question 1 is answered yes, `ui/tab_excel.py` also holds back Browse, the Worksheet
  list, Refresh and Apply during a run. The plan says how the wait is shown while the emails are
  put together at the click (G95, Section 8). *Added 26-12-2026:* it also settles points 12 to 17
  of Section 2.3 in `Phase 0.1 facts - Check of 26-12-2026.md`. Point 12 matters most: clearing the
  Send tab's leftovers when another list is opened would lose failed clients sooner than today (answered: the
  app asks first, Q34).
  Point 15 is one more question for you, beside question 1: what happens to a letter, files or ticks
  that somebody corrects while a run is going (G160). *Added 28-12-2026:* and a document that is saved again
  under its own name during a run: today it goes out to those who are still waiting, and nothing says
  so. Should that stay? (Recommended: yes; a corrected document then reaches everybody it still can.)
  *Added at the close of 0.1:* Section 15 of `Phase 0.1 Plan - Safety net.md` says which checks 1.1 must bring
  itself, what else turns red, and what changes in the helpers; `Phase 0.1 points left open.md` has the rows that
  name 1.1 (point 238 is the button that loads the made-up list in the practice window).

**1.1 step by step** (the nine steps of CLAUDE.md, broken down at the close of 0.1; all gone through by 02-01-2027):

| Step | What happens in 1.1 |
|---|---|
| .1 Plan + plan check | First your questions, one at a time: the nine above, the two under *For its plan* (G160; a document that is saved again during a run), and what becomes of the failed clients when another list is opened. Then the plan, `Phase 1.1 Plan - Safe buttons.md`, with the word sheet, which you approve. Before anything else it settles how app code that nobody has reviewed yet stays out of your usual project folder, beside the real data and the real Outlook (P2). Codex checks it. |
| .2 Tests first | A test writer writes the checks of the new rules, red because the code is missing, and rewrites the checks of today's behaviour that 1.1 replaces: the 53 lines under "1.1" in `Phase 0.1 marked checks.md` and the three tests that Section 15 of the plan of 0.1 names. The practice window gets its new button. |
| .3 Code | The coder writes `ui/send_texts.py` and changes the files named above, in the order the plan fixes, until every check is green. The golden emails stay as they are, but for the BCC of the campaign `and` (Q31): 1.1 changes when an email is put together, and nothing else that stands in it. No real client file is needed. |
| .4 Disputes | Only if the coder holds a check for wrong: the test writer decides. |
| .5 Break-it tests | Codex asks how the new code could fail without a word, and adds checks of its own (new files only). |
| .6 Fixes + code review | The coder repairs what .5 has found; Codex reviews the code. You are asked whether you want the second, adversarial review. |
| .7 Answers, .8 Settle | As in CLAUDE.md, with one independent checker. |
| .9 Close | Your sitting with the practice window; version 1.9.0; `CHANGELOG.md`; the staff note brought up to date. You decide whether 1.1 goes to the office on its own. Before that: office-PC check 1, and the three facts from the server (Section 7). |

#### 1.2 The record of a run: nobody falls out

- **What you have after it:** a run is remembered client by client (email address plus client
  code), one record for each list, instead of by row number. After a stop, Resume Previous sends
  the clients not yet tried and Retry Failed the failed ones, and neither loses the other group.
  "Complete" appears only when everyone is sent or dropped by you. Failed clients are still on offer
  after the app is closed and opened again with the same list, and a small "Who is left…" window
  shows them by name. Resume and Retry refuse, and say why, when another list or other clients are
  loaded. Start Sending asks when a run of the same list is unfinished: continue it, or start again
  for everyone.
- **Closes:** G1, G5, G44, G45, G74, G75, G76, G116, G129 — nine defects, three of them HIGH.
- **Builds:** Change 1 (b), (d), (e), (i) and the rest of (l); contracts C3, C15, C29, the rest of
  C4 (extended) and the second half of C30.
- **Files touched:** `ui/tab_send.py`, `ui/main_window.py`, `ui/send_texts.py`,
  `ui/components/progress_log.py`, `core/outlook_sender.py`, `data/__init__.py`, `config.py`,
  `CHANGELOG.md`. **New:** `core/client_key.py`, `core/run_planner.py`, `data/run_record.py`,
  `ui/components/run_clients_dialog.py`. `data/checkpoint.py` is **not** changed: it stays as the
  reader of a progress file of the old, row-number kind, as written by version 1.8.0 and by 1.9.0
  (1.1 does not change it).
- **Depends on:** 0.1 and 1.1. **Size:** large. **Version when closed:** 1.10.0.
- **Live sitting at its close:** yes.
- **Release:** the only release that changes the form of a saved file, so it goes out only when no
  run is unfinished in the office.
- **Kept for 1.3:** from its first version the record keeps a note of the email as it stood at
  Start (what counts is your answer to question 15), so that 1.3 can say when the email differs
  without changing the saved record again.
- **What stays unsafe after 1.2:** a progress save that fails is still hidden, now for the new
  record too, and the run carries on, so a later Resume can send the same emails again (G71, HIGH);
  and a changed email goes to the waiting clients without the app saying that it differs. Both
  wait for 1.3. **Two PCs:** as after 1.1. Two PCs with the same list open can both continue the
  same unfinished run, so those clients would get the email twice; question 13 (who started the
  run, on which PC and when) is the only guard until Change 9.
- **Questions for you at its step .1:**
  1. An unfinished run saved by version 1.8.0 or 1.9.0 knows only row numbers. Should the new
     version never continue it, say once what it knows and ask you to finish it by hand?
     (Recommended: yes.)
  2. How do you dismiss failed clients, or close a run you do not want to continue? (Recommended:
     the "Who is left…" window lists the waiting and failed clients with the reason, and lets you
     drop them, asking once and naming them; every drop is written in the log.)
  3. A waiting client is no longer ticked (your answer BH13). Are the choices "Drop them and send
     the others" and "Cancel, I will tick them again"? (Recommended: these two.)
  4. Clients ticked now who were not part of the stopped run: should Resume leave them out and name
     them? (Recommended: yes; a run stays the clients planned at Start.)
  5. What makes it "the same Excel file": its whole location, or its name? The same file can be
     `Z:\Lists\nov.xlsx` on one PC and `\\server\Lists\nov.xlsx` on another. (Recommended: the
     name. Two different files can carry the same name, so the app then compares the clients and
     refuses if they differ; and the question before Resume or Retry always shows the file's full
     location.)
  6. "Start again for everyone": the earlier run is closed as given up, its unsent clients are named
     in the log, and the question says how many clients will get the email a second time. Agreed?
     (Recommended: yes.)
  7. "Continue it" sends only the clients not yet tried and leaves the failed ones for Retry Failed.
     Agreed? (Recommended: yes, to match BH2.)
  8. A client's email failed because the address was wrong, and you correct it in Excel. When that
     client code is in the list exactly once, should the app treat it as the same client and say
     "the address changed from X to Y"? (Recommended: yes.)
  9. If the app dies or is closed at the very moment an email is going out, it cannot know whether
     that one client got it. On Resume, should it ask you about that client by name instead of
     sending again without a word? (Recommended: ask.)
  10. Two ticked rows that cannot be told apart (the same address and the same client code): take
      them in the order they stand in the list, and refuse, naming them, if there are now more or
      fewer such rows than when the run started? (Recommended: yes.)
  11. A record that cannot be read: say so, keep the file aside, and offer no Resume or Retry for
      that list? (Recommended: yes.)
  12. Until Change 9 the record, with addresses and client codes, sits in the shared data folder, as
      the log does today, and is removed when the run is closed. Acceptable? (Recommended: yes.)
  13. Should the question before Resume or Retry say who started the run, on which PC and when, and
      say so when "Send from" differs from the account the run started with? (Recommended: yes,
      as information only.)
  14. The word sheet, including: "Complete" only when everyone is sent or dropped; a run that
      reached its end with failures says "Finished: N sent, M failed"; earlier progress lines stay
      on screen when a run is resumed; the three-failure stop message names Retry Failed for the
      failed clients and Resume Previous for those not yet tried.
  15. What counts as "the email was changed"? (Recommended: the subject, the body, the files sent
      to everyone, the client folder and the two attachment switches; not the Universal BCC, and
      not a change in one client's own row.) It is asked here, not at 1.3, because its answer
      decides what the record must note.
  16. A run of one list is unfinished and another list is loaded. Should the Send tab still show
      that run in one line, naming its file, with Resume Previous refusing and saying why, or show
      nothing until that list is loaded again? (Recommended: show it in one line, so an unfinished
      run is not forgotten.)
  17. A run reached its end with a few failed clients you never retried or dropped, so by your
      answer BH1 it stays open. When you later click Start Sending for that list (next month's
      letter, say), should the app ask "continue, or start again?" then too, or only name the
      failed clients still on Retry Failed and let you start? (Recommended: the second; "continue"
      would send to nobody.)
- **Risks:** the move from today's progress file to the new record. The new record is kept in new
  files, today's file is never rewritten, and an unfinished run of version 1.8.0 or 1.9.0 is never
  continued by guesswork.
- **For its plan (points from the check of this plan):** `data/__init__.py` need not be touched: new
  modules are imported by their full path (Standard 9). The plan decides whether the record's own
  two rules of C32 (a run never starts unless its first save worked; one run's progress never goes
  into another run's record) are built with the record. With a record that cannot be read
  (question 11) the only button left is Start Sending, which emails everyone again, so the plan
  says how the user is warned. Question 3 has a third possible choice, "Send the others and keep
  that client waiting"; it is shown when the question is asked (not recommended: the run then stays
  unfinished). When question 6 is answered as recommended, C29 and point (d) of the Brief gain "or
  you chose 'start again for everyone', which ends the earlier run". The plan says what to do if
  the office must go back to an older version while a run is unfinished (Section 7). It also says
  what becomes of today's progress file if it is still marked "in progress" on the day 1.2 arrives
  (a run cancelled and never continued leaves it so): 1.2 never rewrites that file, so an older
  version put back later would offer Resume Previous for that old run, by row number, on whatever
  list is loaded (G1), and version 1.8.0 would send without asking first (G2). *Added 26-12-2026:*
  it also settles points 17 to 20 of Section 2.3 in `Phase 0.1 facts - Check of 26-12-2026.md`.
  Point 18 needs one more question for you: after a stopped run, sending anything else makes the
  app forget the clients still waiting (G145). *Added 02-01-2027:* the question of 1.1 before another
  list is opened ("the app can no longer offer them for Retry") is not true any more once the app
  remembers them, so the plan of 1.2 names that question, its words in *New Session* and *Load
  Profile*, and their checks. Question 11 also has to tell a file that another program holds for a
  moment from a damaged one: today, when that happens just as the Send tab is opened, nothing says that a
  run is unfinished, and Start Sending emails the first clients again (G210, found at 1.1). *From the
  sitting of 1.1:* for the word sheet (question 14), "Successfully sent 1 emails!", and the line that Outlook's
  error brings, "then use Resume to continue", also in Preview mode. `Phase 0.1 points left open.md` has the rows that name 1.2.

**1.2 step by step** (the nine steps of CLAUDE.md, broken down at the close of 1.1; not started):

| Step | What happens in 1.2 |
|---|---|
| .1 Plan + plan check | First your questions: the 17 above and the one of *For its plan* (G145), one at a time on question cards, each with a recommended answer; BH1, BH2, BH13 and BH14 are confirmed with them. Then a rough trial of the repair in a throwaway copy, which showed in 1.1 where the plan was wrong before anybody had written a check. Then the plan, `Phase 1.2 Plan - The record of a run.md`, with the word sheet, which you approve. Codex checks it. |
| .2 Tests first | A test writer writes the checks of the new rules, red because the code is missing, and rewrites the checks of today's behaviour that 1.2 replaces (54 carry its mark). First the helpers: the run stands in another file from here on, and one place of theirs reads it (plan of 0.1, P30). |
| .3 Code | The new files first, `core/client_key.py`, `data/run_record.py`, `core/run_planner.py`, `ui/components/run_clients_dialog.py`, then the files named above, in the order the plan fixes. The golden emails stay as they are. No real client file is needed. |
| .4 Disputes | Only if the coder holds a check for wrong: the test writer decides. |
| .5 Break-it tests | Codex asks how the new code could fail without a word, and adds checks of its own (new files only). |
| .6 Fixes + code review | The coder repairs what .5 has found; Codex reviews the code. You are asked whether you want the second, adversarial review. |
| .7 Answers, .8 Settle | As in CLAUDE.md, with one independent checker, who lets the two made-up persons of 1.1 go again: one clicks at random, one does what the staff note says (RESUME_CONTEXT, lesson 25). |
| .9 Close | Your sitting with the practice window, or Claude's on your computer if you ask for it again; version 1.10.0; `CHANGELOG.md`; the staff note, which then loses most of its last part. Released only when no run is unfinished in the office. |

#### 1.3 A failed save stops the run; a changed email is announced

- **What you have after it:** when the app cannot save its progress, the run stops after the email
  in hand and tells you, instead of carrying on unrecorded; a run never starts unless its first
  save worked. After such a stop, Resume Previous and Retry Failed go by what the app itself
  knows, saved again first, never by an older saved file. And the question before Resume Previous,
  Retry Failed or "continue it" (Start Sending with an unfinished run) says plainly when the email
  differs from the one the first clients received.
- **Closes:** G71 (HIGH). **Builds:** Change 1 (j) and the second half of (h); contracts C32 and
  the rest of C31.
- **Files touched:** `data/run_record.py`, `core/run_planner.py`, `ui/tab_send.py`,
  `ui/send_texts.py`, `config.py`, `CHANGELOG.md`. **New:** none.
- **Depends on:** 1.2. **Size:** medium. **Version when closed:** 1.11.0.
- **Live sitting at its close:** yes.
- **Questions for you at its step .1:**
  1. After a failed save has stopped the run, should the message offer "Try saving again", with
     Resume Previous and Retry Failed switched off until a save has worked? (Recommended: yes.)
  2. (What counts as "the email was changed" is asked at 1.2, question 15, because the record has
     to note it.)
  3. The word sheet.
- **For its plan (a point from the check of this plan):** a stop caused by a failed save must not be
  written in the log as "cancelled by user", so `core/outlook_sender.py` probably joins the files
  touched.

---

## 4. Files

The app keeps its layout: `config.py`, `core/`, `data/`, `ui/`, `utils/`, `tests/`. No file is
renamed, moved or deleted. New files, for your approval with this plan (Standard 1):

| New file | What it is for | Sub-phase |
|---|---|---|
| `pytest.ini` | Tells the test tool where the tests are | 0.1 |
| `requirements-dev.txt` | The test tool with its exact version. For the development PC, and for the one office PC where you run T7 and office-PC check 1: you install it there yourself (the plan of 0.1 gives the one command). The app itself never needs it | 0.1 |
| `conftest.py` (at the top of the project) | Refuses a test run that asks for a file outside the folder `tests`, because only there does the fence keep it away from real data and the real Outlook. The app never uses it, and a release leaves it out. Your yes: 27-12-2026 (Decided 51) | 0.1 |
| `tests/support/` (helpers) | The stand-in for Outlook, the made-up office, and the helper that drives the real window | 0.1 |
| `tests/test_safety_net_*.py`, `tests/golden/` | The safety-net tests T1 to T6 and the expected emails of the made-up list | 0.1 |
| `tests/test_office_pc_smoke.py` | T7: opens one made-up email in the real Outlook, never sends; only when you switch it on | 0.1 |
| `tests/manual/` (practice window) | The real window with a stand-in for Outlook, for your sittings; never released | 0.1 |
| `ui/send_texts.py` | Every new question, message and progress line of the Send tab, in one place | 1.1 |
| `core/client_key.py` | How one client is recognised: email address plus client code | 1.2 |
| `data/run_record.py` | The record of a run: who is waiting, sent, failed or dropped | 1.2 |
| `core/run_planner.py` | Compares a record with the list on screen and says who is sent now, who is missing, who is no longer ticked | 1.2 |
| `ui/components/run_clients_dialog.py` | The small "Who is left…" window | 1.2 |

Each sub-phase also adds its own test files, Codex's break-it tests
(`tests/test_breakit_<phase>_*.py`), the tests for anything a review found
(`tests/test_regressions_<phase>.py`) and its `.build-docs/Phase <N> …` documents. The exact names
of test files are fixed in each sub-phase plan.

---

## 5. What you will be able to see

| After | Version | What you can try in two minutes |
|---|---|---|
| 0.1 | 1.8.0 (unchanged) | Nothing new in the app. The practice window; the count of tests; the proof that a test run leaves the real data folder untouched; T7 opening one made-up email in your Outlook. |
| 1.1 | 1.9.0 | Resume Previous shows the number of emails and asks before sending. During a run Start Sending, Resume Previous and Retry Failed cannot be clicked (Cancel can), and coming back to the Send tab changes nothing. After Load Profile the Send tab has no leftovers. A Preview-mode run ends by saying that the emails were displayed and nothing was sent (the exact words are yours to approve). |
| 1.2 | 1.10.0 | In the practice window, with one client's email made to fail: after a stop, Resume sends the clients not yet tried and Retry the failed ones, and "Who is left…" names them. Close the app, open it with the same list: Retry is still offered. Start Sending with an unfinished run asks "continue, or start again?". With another list loaded, Resume Previous does not send and says why (how that is shown is question 16 of 1.2). |
| 1.3 | 1.11.0 | In the practice window, with the save of progress made to fail: the run stops and says so. The question before Resume says when the email differs from the one the first clients got. |

---

## 6. How the work is kept safe

- **Where tests run.** Never in the project folder, which holds real data and sits beside the real
  Outlook, and never in the office's server folder. Always in a copy outside OneDrive, with Outlook
  blocked (RESUME_CONTEXT, lesson 14). The fence of 0.1 makes this certain for every later test.
  The one exception is T7: it opens (never sends) one made-up email in the real Outlook, is skipped
  unless switched on, and only you switch it on (question 2 of 0.1); no sub-agent, Codex job or
  step of the Build Loop ever does. The plan of 0.1 says exactly how.
- **Codex** always works on a clean copy of the tracked files (the files git keeps a history of;
  `.app_data` is not one of them), one copy per job (lesson 15).
- **Who may change tests.** From 0.1 on the coder changes no file under `tests/`, the 82 existing
  tests included, with one exception: its own regression tests,
  `tests/test_regressions_<phase>.py` (step .7). Codex adds its break-it tests as new files only
  (step .5). Every other change under `tests/` is the test writer's. Each sub-phase plan lists the
  checks it replaces, with their G numbers; every other check must stay green (passing).
- **The branch.** A branch is a separate line of saved versions of the project, so unfinished work
  never mixes with the version the office runs; `main` is the line that stands for the released
  app. The work is done on a new branch, `record-of-a-run`, started from `adopt-toolkit`. `main`
  is moved only to a version that is on the server, so from the first release on `main` shows what
  the office runs (whether the server holds exactly version 1.8.0 today is still to be checked:
  Section 7). *(02-01-2027: you bring the server's folder up to date by a pull from `main`. So `main` moves at the
  release itself, just before that pull: Decided 74.)*
- **Standards.** New files follow the coding standards in full. In existing files only the
  functions a sub-phase touches get them; nothing else is reformatted or moved.

---

## 7. Releases to the office

A release is made by you, never by a step of the Build Loop, and only after a sub-phase is closed
and its live sitting is done. 0.1 is never released. You decide at each close whether 1.1, 1.2 and
1.3 go out one by one (recommended: 1.1 on its own first, as a small rehearsal of the steps).

- **Before the first release, three facts are needed from the server:** (1) how the shared copy
  was made, (2) whether OneDrive syncs that folder on any PC, and (3) whether its code files are
  exactly version 1.8.0. The second is what is left of office-PC check 7. The third cannot be seen
  by eye: copy the server's app folder, without `.app_data`, to a folder on your PC, and Claude
  compares it file by file with version 1.8.0. If any file there differs, someone changed it by
  hand, and a release would overwrite that change. *(26-12-2026: the third is better settled
  early, because 0.1 writes down version 1.8.0 as what the office has.)* *(02-01-2027: the first is answered. The
  folder is a git copy of this project, so the third is seen there by `git status`, and nothing has to be copied.)*
- **Since 02-01-2027 a release goes by pull (Decided 74).** With your yes Claude moves `main` on GitHub to the closed version. You
  then do your steps (for 1.9.0: `Release 1.9.0 - steps.docx`): the check on one office PC, a look at the server's folder, the pull, three
  looks at the app, and the word "released". The pull leaves `.app_data` alone and refuses when somebody has changed a file there by
  hand. It brings the working papers and the checks along, which do no harm there (P74). The way back is one line, `git checkout` with the
  number of the version before. The next two points describe the way by a release folder, for a place without git.
- **How:** Claude prepares the release folder when you ask: a clean copy of the closed version
  exactly as it is saved in git (so never `.app_data`), in an empty folder outside OneDrive,
  without `.build-docs`, `tests`, `CLAUDE.md`, `conftest.py`, `pytest.ini` and `requirements-dev.txt`. You then do
  three things, when nobody has the app open (for 1.1 best, and for 1.2 only, when no run is unfinished either): keep a copy
  of the server's current app files, which is your way back; copy the release folder's files over
  them; and, in the server's app folder, run one line once, `py -3.14 -m compileall -q .`, which
  prepares the files so that the app starts quickly (Standard 13). *(Since 1.9.0 the release folder brings
  these prepared files along, so the line is not needed: P72. Your steps for 1.9.0, one by one:
  `Release 1.9.0 - steps.docx`.)*
- **Going back:** if a release misbehaves, copy the kept files back, again only when nobody has the
  app open, and run the same one line again. After 1.2 has been in use, go back only when no run is
  unfinished: an older version does not know the new record of a run, so for a run left unfinished
  by the newer version it would offer no Resume or Retry, and plain Start Sending would email
  everyone again without asking. What to do if a run is unfinished then, or if the older version
  shows Resume Previous for an old run from before 1.2, is written into the plan of 1.2.
- **Never:** the server's `.app_data` is not copied over, moved or deleted, and nothing is released
  from an uncommitted folder.
- **With each release:** the version in the window title, an entry in `CHANGELOG.md`, and the
  staff note of that version, which replaces the page before (for 1.9.0: `Staff note - sending client emails
  (version 1.9.0).docx`; until that release the staff go by the other one).

---

## 8. Touching this change, but not part of it

| Item | What is done now |
|---|---|
| G10 (closing the window during a run), G40 (test email during a run), G65 (emails put together while the client folder is being read), G103 (Refresh during a run) | Outside the 19. You answered yes to each on 28-12-2026, and to G14, G50, G160 and G206 beside them: they are built with 1.1. |
| Change 3, G4 and G61 (the Universal BCC box) | Your yes of 28-12-2026: 1.1 reads the box at the click. What stays for Change 3 is Preview showing CC and BCC. Otherwise today's way of putting an email together is kept exactly. |
| Change 7, G6 (blank or invalid addresses) | No address rule is changed. 1.2 makes dropping a client easy, and leaves a place for "left out before the run". |
| Change 8, G7, G104 (the "Send from" account) | The account is stored in the record and shown in the question (if you agree in 1.2). Remembering and enforcing it is Change 8. |
| Change 9, G24, G36 (the shared data folder) | Every path is reached through `config.py`, so Change 9 moves the record with the rest. Nothing is built now that stops two PCs sending at the same moment: the app on one PC cannot see a run going on another. |
| Change 2, BH6, BH8 (ticks and saved lists) | `core/client_key.py` is built so those changes can use it unchanged. Refresh, Apply and saved lists are not changed now. |
| Change 4, G77 (loading a profile) | Only what 1.1 needs: the Send tab is cleared. The rest is Change 4. |
| G9 (the same address on two ticked rows) | Both rows still get their email, as today; no duplicate check is added. |
| G95 (a large picture in the body freezes the window) | Not repaired here. Putting the emails together at each click adds that wait once more per run when the body holds a large picture and the list is long (it still happens when the tab is opened, for the Pre-Send Summary). The plan of 1.1 says how the wait is shown. |
| The other six weak tests (bug hunt, weak-test note T2) | Carried forward, to be repaired before or with Changes 4, 9 and 11. |
| Office-PC check 1 (run the tests on an office PC) | Reworded in the Decisions Log: never in the live shared folder; once, after 1.1 is closed and before the first release (Decided 46), in a copy of the project's files as they stand then, in a folder of its own on that PC. That PC needs the test tool. |
| Office-PC check 13 (two copies in Sent) | Worth doing again after 1.1 is released: with G43 closed, a "2" that remains points at Outlook and Gmail, not the app. |

---

## 9. Assumptions

Technical choices made in writing this plan. They stand unless you object (Decisions Log, Session
1, Assumptions Q to Z).

- **Q.** Four sub-phases (0.1, 1.1, 1.2, 1.3), merged from three independent proposals that agreed
  on this order.
- **R.** The work is done on a new branch, `record-of-a-run`; `main` moves only to a released
  version.
- **S.** In 0.1 the nine steps apply as in the table in Section 3: new tests pass on today's code
  and are each shown able to fail; no app file is changed.
- **T.** From 0.1 on the coder changes no file under `tests/` except its own regression tests
  (step .7); Codex adds break-it tests as new files only (step .5); every other change there is
  the test writer's.
- **U.** Tests and experiments run only in a copy outside the project folder with Outlook blocked;
  T7 is the one exception, run only by the author.
- **V.** The app's layout is kept; `data/checkpoint.py` is not changed and from 1.2 only reads a
  progress file of the old kind (written by version 1.8.0 or 1.9.0).
- **W.** One record per list, in new files beside today's progress file (follows BH14; fixed in the
  plan of 1.2).
- **X.** A Preview-mode run records nothing (follows C16; fixed in the plan of 1.1).
- **Y.** Versions: 1.9.0 after 1.1, 1.10.0 after 1.2, 1.11.0 after 1.3; none for 0.1.
- **Z.** Every new word of the Send tab lives in `ui/send_texts.py` and is approved by you as a
  word sheet before the tests are written.

One limit to know: the promise "each planned client gets at most one email per run" cannot cover
the single email in hand at the moment the app dies or is closed, because nobody can know whether
that one went. Question 9 of 1.2 decides what Resume does about that one client.

A second limit, until Change 9: "one run at a time" holds inside one open window of the app. The
app on one PC cannot see a run going on another PC, because all PCs share one data folder (G24).

---

## 10. Change log of this plan

| Date | Change | Why |
|---|---|---|
| 21-11-2026 | Written: Phase 0 (0.1) and Phase 1 (1.1 to 1.3), for the first repair, "the record of a run" | You chose it as the first repair and answered Q21 to Q25 (Decisions Log, Session 1) |
| 21-11-2026 | Checked before approval and corrected: what each sub-phase leaves unsafe is now said in plain words (two PCs included); the test email and a workbook still loading are named in 1.1; question 2 of 1.3 moved to 1.2 as question 15, and questions 16 and 17 added; who may change tests, T7 and the office-PC test run, releases and going back made exact; "For its plan" notes added under each sub-phase | Four independent reviewers, each followed by a skeptic: 88 points, 60 confirmed and applied (most here and in the Brief; a few in the Decisions Log, RESUME_CONTEXT and the bug hunt summary), 16 true but left as they are, 12 rejected. A second check then found all 60 applied and four small leftovers, corrected too (Decisions Log, Session 1, *Consistency check*) |
| 21-11-2026 | Approved; sub-phase 0.1 started at step .1 | Your reply "Go ahead" (Decisions Log, Decided 43) |
| 26-12-2026 | Only the note under the tracker brought up to date | You answered the three questions of 0.1 on 21-11-2026. The points a fresh check found for this plan stand in `Phase 0.1 facts - Check of 26-12-2026.md`, Section 2.3, and wait for you |
| 26-12-2026 | Step .1 of 0.1 done. G145 and G146 join the 19 faults as marked checks; pointers to the fresh check added to the notes of 1.1 and 1.2; one more question named for 1.1 (G160); a way past the fence is never marked as today's behaviour | Your "go ahead, finish the plan and write the staff note" (Decisions Log, Decided 49 and 50), and Codex's check of the plan of 0.1 (its Section 16.3) |
| 27-12-2026 | Only the tracker and the note under it brought up to date: step .2 of 0.1, part A (the fence) done | Your "go ahead with the next step" (Decisions Log, Session 2, Message 6) |
| 27-12-2026 | One new file in Section 4, `conftest.py` at the top of the project, and Section 7 says that a release leaves it out; part B of step .2 begun; no stop between the parts for now | Your "go ahead" and "keep running the phases" (Decisions Log, Session 2, Message 9, Decided 51 and 52) |
| 28-12-2026 | The tracker and the note under it: parts B to E of step .2 written. Questions 2 and 3 of 1.1 made wider (a run during a test email, G206; Resume, Retry and the test email during a reading of the client folder) | Found while the checks were written (plan of 0.1, 16.9 and 16.13) |
| 28-12-2026 | Step .2 of 0.1 done. For 0.1 one pass by Codex in the place of .5 and .6, and no second review | You: "Hope we aren't over-engineering things" and "okay shorten it" (Decisions Log, Decided 53 and 54) |
| 28-12-2026 | The twelve questions of 1.1 answered: its block says what it closes on top and which files are touched; Section 8 follows | Decisions Log, Session 3, Decided 55 to 66 |
| 28-12-2026 | 0.1 closed: the tracker, the note under it, a pointer in 1.1 to what 0.1 has found for it, and 1.1 broken into its nine steps | Your word after the sitting: "both parts worked, nothing odd, go ahead" (Decisions Log, Session 2, Message 13) |
| 02-01-2027 | 1.1 gone through its nine steps: the tracker, the notes under it, its block; 1.2 broken into its nine steps, with what 1.1 has found for it; Section 7 says when 1.9.0 is best released and which staff note goes with it | The close of 1.1 (Decisions Log, Session 3, Decided 68 to 71) |
| 02-01-2027 | 1.1 closed: the tracker and the notes at the top | Your word: "yes, close it and bring 1.9.0 into my project folder" (Decisions Log, Session 3, Decided 72) |
| 02-01-2027 | Section 7 and the note under the tracker: 1.9.0 goes to the office on its own, and the release folder brings its compiled files | Your word: "yes, take 1.9.0 to the office now" (Decisions Log, Session 3, Decided 73) |
| 02-01-2027 | Sections 6 and 7: a release goes by `main` on GitHub and a pull on the server | Your words: "If we push it to main, I can also get the files to get up to date using the pull latest repo in the server" (Decisions Log, Session 3, Decided 74) |
