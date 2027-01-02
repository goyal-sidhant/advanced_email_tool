# Rebuild Brief: Advanced Email Tool
# Date: 03-11-2026
# Author: Adv. Sidhant Goyal

---

> **What kind of Brief this is.** An **adoption** Brief, not a rebuild: the app is kept and every
> future change happens in this repository. It records the app **as it worked at adoption** (v1.8.0,
> commit `f5b9511`), so that any change is made on purpose; what is built since stands at the top of *Rules to CHANGE*
> (Section 5), and the lines it changes say so. Every later change starts by updating this Brief
> (pipeline Part 3, Template 2 — Change Request).
>
> **How it was filled.** Claude drafted it from the code, the repository's own documents, the git
> history and test runs on dummy data (`PROJECT_AUDIT_advanced_email_tool.md`, cited as "audit").
> The decisions are yours: check every line.
>
> **Marking.** Everything **not** marked *(inferred)* was read in the code, the repository's
> documents or the git history, or was checked by running the code on dummy data. *(inferred)* marks
> my reading of intent or of how the office uses the app — please confirm or correct it.
>
> Numbers used below: features **F1–F25** (audit Section 3), rules **R1–R46** (audit Section 5), gaps
> **G1–G43** (audit Section 7; G42 and G43 were added on 03-11-2026) and **G44–G143** (the bug hunt of
> 13-11-2026), Contracts **C1–C33** (Section 5 below; "C4 extended" and C15-C33 came later, and which of
> them are built stands there), questions **Q1–Q37** and **BH1–BH29** (end).

---

## 1. WHAT THIS TOOL DOES (in my own words)

*Draft from the code — please rewrite it in your own words; any difference from your understanding
is worth noting.*

The tool sends one personalised email per client through classic Outlook. It takes the client list
from an Excel sheet, fills the client's details (name, period, amounts …) into a saved subject and
letter, attaches the common documents plus each client's own files — found in a folder because the
file name contains the client's PAN, code or name — and sends them one by one from the office
mailbox, keeping track so an interrupted run can continue.

---

## 2. WHO USES THIS AND HOW

- **Primary user:** *(inferred)* you and your office staff. `ROADMAP.md:232` says "Target: GST
  practitioners, tax professionals".
- **Technical comfort:** *(inferred)* non-coders. They start the app from a desktop shortcut
  (your answer to Q1a), not by typing a command; README and QUICKSTART still say `python main.py`.
- **Frequency of use:** "~50-100 emails every 10 days" (`ROADMAP.md:233`).
- **Environment:** Windows 10/11 with classic Outlook desktop (`README.md:28-30`). Recipient
  workbooks and attachment folders on local disks, OneDrive *(inferred from commit messages
  `fe04ce9`, `4a278bf`)* and network shares *(inferred from the network-path code)*.
- **Where the app runs (your answer to Q1, 03-11-2026):** from **a shared folder on the office
  server**. So every user shares the one `.app_data` folder inside it — the session, the send
  checkpoint, templates, saved lists, preferences and the log. Sharing it has **never been tested**
  (gaps G24, G36).
- **How staff start it (your answer to Q1a, 03-11-2026):** from **a desktop shortcut** on each PC.
  What the shortcut runs — `python.exe` or `pythonw.exe` with `main.py` — is not recorded (office-PC
  check 11).
- **Mail program (your answer to Q2, 03-11-2026):** every PC that sends uses **classic Outlook**.
  The mailboxes are **a mix**: some on Microsoft 365, some on other providers (your answer to Q2a,
  03-11-2026), Gmail among them (Q16). Today this changes nothing (the app sends through Outlook whatever the service); it
  would matter only if Outlook had to be replaced — Microsoft Graph for the Microsoft 365
  mailboxes, the provider's own mail server (SMTP) for the others (Standard 12).
- **The sending PCs (your answer to Q14, 03-11-2026):** Windows 11 (26H2), Python 3.14.9, 1080p screens.
- **The recipient lists (your answers to Q13, 03-11-2026):** made in Excel by staff; a list that comes
  from another program or a download is re-saved in Excel only *sometimes*; some columns used in
  emails hold **formulas**; some lists have **two columns with the same heading**, and some have their
  **headings below row 1**.

---

## 3. FEATURE DECISIONS

Every feature is **KEEP AS-IS** for now — the adoption default, not a decision you have made —
except where your answers decided a change (marked KEEP BUT IMPROVE, with the Change number). The
notes name the gaps that are still candidates; each needs your decision.

| Feature | Audit Ref | Decision | Notes |
|---------|-----------|----------|-------|
| Load the recipient Excel file | F1 | KEEP BUT IMPROVE | Never locks or changes the file. **Decided (Q18): Change 10** — a repeated heading keeps both columns, the later one renamed "(2)" (G26). **Decided (Q19): Change 11** — the sheet and the heading row are remembered by sessions and profiles and kept when switching sheets (G23). **Decided (Q20): Change 12** — a newly chosen workbook opens on its first sheet, and the drop-down always shows the sheet read (G42). Not yet built. Possible: G25, G27, G29 |
| Map columns (To, CC, BCC, Identifier 1/2, AND/OR) | F2 | KEEP AS-IS | Gap: G28 (auto-detection can pick the wrong column) |
| Check email addresses | F3 | KEEP BUT IMPROVE | **Decided (Q10): Change 7** — blank and invalid addresses listed before sending and left out unless you confirm (G6). Not yet built |
| Export a blank Excel template | F4 | KEEP AS-IS | — |
| Compose with `{Column}` variables | F5 | KEEP BUT IMPROVE | **Decided (Q8): Change 5** — nothing is sent while `{MISSING}` remains; variable names ignore capitals (G31). **Decided (Q9): Change 6** — numbers and dates as Excel shows them (G32). Both not yet built. Still open: G33 |
| Paste Excel tables, insert images | F6 | KEEP AS-IS | Gap: G34 |
| Import body from .docx/.txt/.html | F7 | KEEP AS-IS | Paragraph text only |
| Email templates | F8 | KEEP AS-IS | Names that differ only in symbols share one file |
| Universal BCC | F9 | KEEP BUT IMPROVE | **Decided (Q6): Change 3** — whatever is in the BCC box applies (G4). Built with version 1.9.0 (Q31); Preview's CC and BCC are not |
| Static attachments | F10 | KEEP AS-IS | — |
| Variable attachments by identifier | F11 | KEEP AS-IS | "Contains" matching kept by your decision (Q3): identifiers are chosen so none hits another client's file (G11 accepted). G14 is repaired with version 1.9.0. Still open: G12, G13, G15-G17 |
| Attachment on/off switches | F12 | KEEP AS-IS | Gap: G41 |
| Choose recipients | F13 | KEEP BUT IMPROVE | **Decided (Q5): Change 2** — Excel Refresh keeps the hand-picked clients ticked, matched by email (G19). Not yet built |
| Saved recipient lists | F14 | KEEP AS-IS | Follow clients by email (C9) |
| Preview each email | F15 | KEEP BUT IMPROVE | **Decided (Q6): Change 3** — Preview shows each email's CC and BCC. Not yet built |
| Connect to Outlook | F16 | KEEP AS-IS | Classic Outlook only (G37, Q2) |
| Send the batch | F17 | KEEP BUT IMPROVE | **Decided: Change 7 (Q10)** — blank rows never stop the batch; **Change 8 (Q11)** — the chosen account is remembered and never swapped (G6, G7). Not yet built. **Decided (Q22): Change 1** — Start Sending asks when a run of the same list is unfinished (G5); being planned (sub-phase 1.2). Still open: G8, G9, G41 |
| Test email to yourself | F18 | KEEP BUT IMPROVE | Clears CC/BCC, so it cannot show the BCC. **Change 1 (g)** — the test email is put together at its click, from what is on screen then, and does not start while a workbook is still loading (G48; C31). Built with version 1.9.0 |
| Checkpoint, Resume, Retry failed | F19 | KEEP BUT IMPROVE | **Decided (Q4): Change 1** — Resume/Retry ask first; Resume and Retry only on the same file and clients (by email address plus client code, Q23); Preview mode never counts as sent (G1-G3). **Widened 21-11-2026 into "the record of a run"**, the first repair chosen from the bug hunt: with G5, G43, G44-G48, G70, G71, G73-G76, G78, G116 and G129 (19 defects). The first part is built with version 1.9.0 (G2, G3, G43, G46, G47, G48, G70, G73, G78); the rest is planned in `BUILD_PLAN.md`, 1.2 and 1.3 |
| Session auto-save and restore | F20 | KEEP BUT IMPROVE | G20 (ticks restored by row number) kept by your decision (Q5); the session moves to each computer — **Change 9 (Q12)**, not yet built (G24); the sheet and heading row are remembered — **Change 11 (Q19)**, not yet built (G23); the session is also saved when a run starts and when it ends — **Change 1 (k)**, built with version 1.9.0 (G70); still open: G21 |
| Profiles | F21 | KEEP BUT IMPROVE | **Decided (Q7): Change 4** — a profile replaces everything it covers (G22). **Decided (Q19): Change 11** — a profile also remembers the sheet and the heading row (G23). Not yet built |
| Remembered folders and window | F22 | KEEP BUT IMPROVE | Preferences move to each computer — **Change 9 (Q12)**; the Send from account is remembered too — **Change 8 (Q11)**. Not yet built |
| Theme (system / light / dark) | F23 | KEEP AS-IS | Old look kept (Standard 14 exception for apps kept on PyQt5) |
| Log file | F24 | KEEP BUT IMPROVE | Contains client addresses; moves out of the shared folder to each computer — **Change 9 (Q12)** (G36). Not yet built |
| Navigation, shortcuts, checkmarks | F25 | KEEP AS-IS | — |

---

## 4. NEW FEATURES TO ADD

None requested at adoption.

| New Feature | What it should do | Why I need it | Priority |
|-------------|-------------------|---------------|----------|
| — | — | — | — |

---

## 5. BUSINESS RULES — KEEP / CHANGE / ADD

### Rules to KEEP exactly as-is:
Every rule below is how version 1.8.0 works; where version 1.9.0 has changed one, the rule says so. Rules flagged ⚠ have a gap
whose fix would change them — those marked "to change" are decided (Changes 1-12, Section 5); the
others (R5 for identifier columns, R14, R23) are still for you to decide.

**Recipients and addresses**
- R1 — An address must match `name@domain.tld` (letters, digits and `._%+-` before "@"; a dot and at
  least two letters at the end) — (Audit: `core/validators.py`, line 33)
- R2 — Several addresses in one cell are separated by ";" only; each part must be valid — (Audit:
  `core/validators.py`, lines 64-74; `core/email_builder.py`, lines 315-332)
- R3 — Typo suggestions for 17 common misspelt domains (gmial.com → gmail.com …) — (Audit:
  `config.py`, lines 65-83)
- ⚠ R4 — Invalid addresses are marked on the Excel tab (red cells, "⚠ N invalid email(s)"); blank ones
  are not — the tab can still say "✓ All N emails valid" — and only the Validate Emails button lists
  them; neither is blocked (G6) — **to change: Change 7 (Q10)** — (Audit: `ui/tab_excel.py`, lines
  600, 611-620; `core/excel_handler.py`, line 424; `ui/tab_send.py`, lines 582-614)
- ⚠ R5 — To, CC and BCC column names are matched ignoring case; identifier columns and `{variables}`
  are case-sensitive (G13, G31) — **`{variables}` to change: Change 5 (Q8)**; identifier columns stay
  case-sensitive for now (G13) — (Audit: `core/email_builder.py`, lines 221-236 and 270-276;
  `core/template_engine.py`, line 80)
- ⚠ R6 — Universal BCC is added to every email unless already in that row's BCC — but an address
  typed in the box after the subject and body is ignored (G4) — **changed with version 1.9.0 (Q31)** — (Audit:
  `core/email_builder.py`, lines 238-243)
- R7 — The test email goes to the sending account's own address, subject "[TEST] …", CC and BCC
  removed, attachments kept — (Audit: `ui/tab_send.py`, lines 553-559)

**Excel**
- R8 — Only `.xlsx` and `.xlsm` — (Audit: `core/excel_handler.py`, lines 101-102)
- R9 — Read from an in-memory copy, read-only, using the values Excel last saved — (Audit:
  `core/excel_handler.py`, lines 45-59)
- ⚠ R10 — Headers in "Data starts at Row" (default 1), data from "Column" (default 1). Only Apply and
  Refresh use these boxes: choosing a file, switching sheets, a restore and a profile read from row 1
  of the sheet, even while the boxes show another row (G23) — **to change: Change 11 (Q19)** —
  (Audit: `core/excel_handler.py`, lines 150-168; `ui/tab_excel.py`, lines 387, 471, 694-715, 870-890,
  1003)
- R11, R12 — Empty header → `Column_N`; blank rows skipped; empty cells → blank — (Audit:
  `core/excel_handler.py`, lines 160-177)
- ⚠ R11 (repeated headings) — when two columns share a heading, each row keeps only the right-hand
  column's value, with no message (G26) — **to change: Change 10 (Q18)** — (Audit:
  `core/excel_handler.py`, lines 158-177)
- ⚠ R13 — Sheets matched ignoring case; without a choice, the workbook's active sheet (the one in view
  when it was last saved in Excel), while the Worksheet drop-down shows the first sheet; Apply and
  Refresh then read the sheet the drop-down shows (G42) — **to change: Change 12 (Q20)** — (Audit:
  `core/excel_handler.py`, lines 61-69, 108-114; `ui/tab_excel.py`, lines 447-463)
- ⚠ R14 — Auto-detection tries the words in this order, and the first word found in any heading
  decides (so "Email" beats an earlier "Mail ID" or "To Address"): To = the column containing
  "email"/"e-mail"/"mail"/"to"/"recipient"; Identifier 1 = the column containing
  "identifier"/"id"/"code"/"pan"/"gstin"/"client" (G28) — (Audit: `ui/tab_excel.py`, lines 520-546)

**Templates**
- R16 — A variable is `{` + text without `{ } : ;` + `}` — (Audit: `core/template_engine.py`, line 28)
- ⚠ R17 — Values are inserted as plain text of the stored value: 150000, 0.18, 2026-04-01 00:00:00
  (G32) — **to change: Change 6 (Q9)** — (Audit: `core/template_engine.py`, lines 80-85)
- ⚠ R18 — An unknown variable becomes the text `{MISSING}` and the email still goes (G31) — **to
  change: Change 5 (Q8)** — (Audit: `core/template_engine.py`, lines 56 and 86-88)
- R21 — Template and list names keep only letters, digits, space, "-", "_" (50 characters) — (Audit:
  `data/template_storage.py`, lines 49-52)

**Attachments**
- R22 — A file belongs to a client if its **file name contains** the identifier, ignoring case; the
  folder name does not count. **Kept by your decision (Q3, 03-11-2026):** identifiers are chosen so
  that none can hit another client's file; no overlap check (G11 accepted). The identifiers are
  **client codes** (Q3a), so the safeguard holds only as long as no code appears anywhere in another
  client's file name — inside a longer code (`101` in `1010`) or in any other part of the name, such
  as a year: codes of the same length are not enough (`202` and `024` both pick up
  `101_GSTR3B_2024.pdf`, checked on dummy data, 03-11-2026) — (Audit:
  `core/attachment_matcher.py`, lines 122-134)
- ⚠ R23 — OR by default; AND (both in one name) only when the row has both identifiers, otherwise
  the one present is used (G12) — (Audit: `core/email_builder.py`, lines 279-284)
- R24 — Subfolders only when ticked; all file types — (Audit: `utils/file_utils.py`, lines 266-322)
- R25 — Static files first, then every matching file — (Audit: `core/email_builder.py`, lines 257-289)
- R26 — Size warning at 25 MB (warning only) — (Audit: `config.py`, line 47)
- R27 — An email whose attachment cannot be added is not sent — (Audit: `core/outlook_sender.py`,
  lines 340-356)

**Sending**
- ⚠ R29 — Start Sending asks for confirmation; Resume and Retry Failed do not (G2) — **changed with
  version 1.9.0 (Change 1, Q4): all three ask** — (Audit: `ui/tab_send.py`, lines 592-600, 667-696, 777-800)
- R30 — Delay between emails: default 1 s, choice 1-30 s — (Audit: `ui/tab_send.py`, lines 224-226)
- R31 — Cancel never asks; stops within about 0.1 s — (Audit: `ui/tab_send.py`, lines 653-665)
- R32 — The batch stops after 3 failures in a row; blank addresses will no longer count (Change 7);
  when the third failure is the last email of the run, the run has reached its end with its
  failures instead (Change 1 (l)) — (Audit: `core/outlook_sender.py`, line 438)
- ⚠ R33 — A cancelled or self-stopped run stays resumable; a finished run is closed even with
  failures (G44, G75) — **to change: Change 1 (d), (e)**: a run is closed only when every planned
  client is sent or dropped by you (C29) — (Audit: `ui/tab_send.py`, lines 728-733)
- ⚠ R34 — Resume sends planned rows not marked sent or failed, matched **by row number** (G1);
  Retry resends only failed rows — **to change: Change 1 (Q4)** — (Audit: `data/checkpoint.py`,
  lines 273-292)
- ⚠ R35 — Preview mode opens each email in Outlook and is recorded as if sent (G3) — **changed with
  version 1.9.0 (Change 1, Q4): it is not recorded** — (Audit: `ui/tab_send.py`, lines 65-73)
- ⚠ R36 — Sends from the account chosen in "Send from"; at each start the first Outlook account; if
  setting it fails, the default account is used with only a log warning (G7) — **to change: Change 8
  (Q11)** — (Audit:
  `core/outlook_sender.py`, lines 177-179 and 309-318)

**Saving state**
- R39 — Auto-save every 3 minutes (not while sending) and on close; since version 1.9.0 the session is also saved
  when a run starts and when it ends (Change 1 (k)) — (Audit: `config.py`, line 56)
- R41 — Session, checkpoint, lists and preferences are written atomically — (Audit:
  `utils/file_utils.py`, lines 16-29)
- ⚠ R42 — All user data in `.app_data` inside the app's folder (G24, G36, Q1) — **to change: Change 9
  (Q12)** — (Audit:
  `config.py`, lines 20-31)

The full list (R1-R46, including window sizes and message limits) is in audit Section 5.

### Rules to CHANGE:
**Decided** (built only when you ask for the change; the Build Plan comes then). **Built so far, with version 1.9.0**
(sub-phase 1.1, 02-01-2027): of Change 1 the points (a), (c), (f), (g) and (k), the first half of (h) (a changed email goes
out as it is now), the Preview part of (l), and of (d) one piece: a Resume leaves the failed clients on Retry Failed as long as the app
is open; of Change 3 the first half (the Universal BCC as it stands at the click). Nothing else is built yet.

- **Change 1 — Resume and Retry made safe: the record of a run** (your answer to Q4, 03-11-2026:
  "Fix all three"; widened on 21-11-2026, when you chose it as the first repair from the bug hunt,
  by your answers BH1, BH2, BH12-BH14 and Q21-Q25). **The first part is built (above); the rest: `BUILD_PLAN.md`, 1.2 and 1.3.**
  - **Old rule:** Start Sending asks for confirmation, but Resume Previous and Retry Failed send at
    once (R29); Resume picks the remaining emails by **row number** only, so after another Excel file
    is loaded it sends to that file's rows (R34); a Preview-mode run is recorded as sent, so a later
    real Resume skips those clients for good (R35). And, as the bug hunt found: after a run stops,
    Resume Previous leaves out the clients whose emails failed and Retry Failed drops the clients not
    yet tried, and either then says "Successfully sent" (G44, G45); a second run can start on top of
    a running one (G43, G46); an old "Retry N Failed" button, or emails put together for an earlier
    campaign, can go to a new list (G47, G48); Start Sending after a stop emails the first clients
    again (G5); and a progress save that fails is hidden (G71).
  - **New rule, as first decided (Q4):** (a) Resume and Retry Failed show the number of emails and
    ask before anything is sent, like Start Sending; (b) Resume and Retry Failed go ahead only when
    the same Excel file and the same clients are loaded, and otherwise refuse and say why (Retry
    Failed, too, picks its rows by row number today); (c) a Preview-mode run never counts as sent:
    its clients stay pending for a real send.
  - **Added on 21-11-2026:**
    - (b) made exact — a client is recognised by email address **plus client code (Identifier 1)**,
      by the address alone when no identifier column is chosen, never by row number (Q23). A waiting
      client who is no longer in the list makes Resume refuse and name that client. A waiting client
      who is in the list but no longer ticked is asked about by name: drop that client from the run,
      or not (BH13).
    - (d) **Nobody falls out of a run.** Resume Previous sends the clients not yet tried and leaves
      the failed ones for Retry Failed; Retry Failed sends the failed ones and leaves the clients
      not yet tried for Resume Previous (BH1, BH2). "Complete" is never shown, and a run is never
      closed, while a planned client is neither sent nor dropped by you.
    - (e) **Failed clients are remembered.** They stay on offer under Retry Failed, and the app
      shows who they are, also after the app is closed and opened again with the same list, until
      they are sent or you dismiss them (BH1, BH14).
    - (f) **One run at a time.** No second run can start while one is going, and opening the Send
      tab again during a run changes nothing (G43, G78). Resume Previous and Retry Failed can be
      clicked only when Start Sending can: Outlook connected and no run going. If Outlook is not
      connected when a run is about to start, nothing is recorded against any client (G46).
    - (g) **What is sent is what is on screen at the click.** Start Sending, Resume Previous and
      Retry Failed put the emails together afresh when clicked, from the list, ticks, subject, body
      and attachments on screen then, never from an earlier visit to the Send tab or an earlier
      campaign (G47, G48; Q25). Send Test Email First is put together at its click in the same way:
      the test is the first email as it stands then. While a workbook is still loading, none of
      these buttons starts anything, and the app says why. New Session, another Excel file or a
      loaded profile clears the Send tab's buttons and progress lines.
    - (h) **A changed email is sent as it is now, and the app says so.** If the subject, body or
      attachments were changed after a run stopped, Resume Previous, Retry Failed and "continue it"
      under Start Sending (point (i)) send the email as it stands, and the question before each says
      that it differs from the one the first clients received (Q24).
    - (i) **Start Sending asks when a run of the same list is unfinished:** continue it, or start
      again for everyone; nothing is sent until you choose (Q22; G5).
    - (j) **A progress save that fails stops the run** after the email in hand and tells you. A run
      never starts unless its first save worked, and one run's progress is never written into
      another run's record. After such a stop, Resume Previous and Retry Failed go by what the app
      itself knows, saved again first, never by the older saved file, so the email just sent is not
      sent again (BH12; G71).
    - (k) **The session is saved when a run starts and when it ends,** so a restore after a crash
      brings back what was being sent (G70).
    - (l) **The words tell the truth.** A Preview-mode run says "displayed, not sent" on screen and
      in the log; a cancelled or stopped run is not reported as "Completed", and its summary counts
      against the clients planned ("3 of 10"), not only those tried; the message at the
      three-failure stop names the right buttons, Retry Failed for the clients whose emails failed
      and Resume Previous for the clients not yet tried (G44); when the three-failure stop falls on
      the last email, nobody is left waiting, so the run has reached its end with failures: it says
      so, not "stopped, use Resume", says how many were sent and how many failed, and offers Retry
      Failed, but under (d) it is not called "Complete" and it stays open until those clients are
      sent or dropped by you; Resume Previous is on offer only while a client is still waiting, and
      says so if it is ever clicked with nobody waiting; the end message and the Retry button count
      the same clients (G44, G73, G76, G116, G129).
  - **Your answers of 28-12-2026 for sub-phase 1.1 (Q26 to Q37) widen these points:**
    - **(f)** During a run New Session, Load Profile, another Excel file and another worksheet are held
      back, with a short message (Q26). On the Send tab only one thing goes out at a time: during a run
      only Cancel can be clicked, and while a test email is going out Start Sending, Resume Previous and
      Retry Failed wait (Q29; G40, G103, G206). The letter, the files and the ticks can still be changed
      during a run; tabs 2 to 5 then say in one line that this run does not use the change, and how to
      correct it, and tab 1 that another list has to wait (Q27; G160). A document that is saved again under its own name during a run goes out as
      it is then, as today (Q28). Closing the app during a run first finishes and notes the email in hand
      (Q32; G10).
    - **(g)** The four send buttons also wait while the client folder is still being read, and what was
      looked up during a reading is never remembered (Q30; G65, G14, G50). The Universal BCC box is read
      at the click as well: the first half of Change 3 is built here (Q31; G4, G61). Another worksheet
      counts as another list, a Refresh of the same sheet does not (Q35). When clients whose emails
      failed are left and another list is opened, the app asks first (Q34). After Load Profile the app
      goes back to tab 1 (Q36).
    - **(k)** When the session cannot be saved at the start of a run, the run does not start, and the app
      says why (Q33).
    - **(c), (l)** The question before a Preview-mode run says that nothing is sent, and that emails you
      send yourself from Outlook's windows are not noted by the app (Q37). As today, Resume Previous and
      Retry Failed then only open their emails too.
  - **Still to settle, each asked at the first step of its sub-phase, before that plan depends on
    it:** the questions listed under sub-phases 1.2 and 1.3 in `BUILD_PLAN.md` (Section 3). (The exact
    words of 1.1 you approved on 02-01-2027: Decided 68.)
    Among them: what happens to an unfinished run saved by version 1.8.0 or 1.9.0; how you dismiss
    failed clients; what counts as "the same Excel file" and as "a changed email"; and the exact
    words of each question and message. Each answer is written back here.
  - **Why:** gaps G1-G3, each reproduced on dummy data — another file's clients emailed, clients never
    emailed, and no chance to stop — and, with the bug hunt, G5, G43, G44-G48, G70, G71, G73-G76, G78,
    G116 and G129: 19 defects in all, 11 of them HIGH.

- **Change 2 — Excel Refresh keeps your hand-picked recipients** (your answers to Q5 and its
  follow-up, 03-11-2026: "Only fix Refresh", "By email address")
  - **Old rule:** clicking Refresh on the Excel tab ticks every recipient again, even when the file did
    not change (G19).
  - **New rule:** after Refresh the same clients stay ticked, found again **by email address** wherever
    their rows moved (as saved lists do); anyone ticked who is no longer in the file is listed for you.
    Session restore at start-up is **not** changed: it still re-ticks by row number (G20, kept by your
    decision).
  - **Why:** G19 reproduced on dummy data — clients you had unticked came back into the send.

- **Change 3 — The Universal BCC always applies, and Preview shows CC and BCC** (your answer to Q6,
  03-11-2026: "Fix both")
  - **Old rule:** the Universal BCC box is read only when the subject or body changes, so an address
    typed there last is ignored (G4); the Preview tab never shows CC or BCC, and the test email
    removes them, so the missing copy cannot be seen.
  - **New rule:** whatever is in the Universal BCC box when the emails are built goes on every email
    (unless that row's own BCC already has it), and the Preview tab shows each email's To, CC and BCC
    exactly as they will be sent.
  - **Why:** G4 reproduced on dummy data — emails were built with no BCC copy.
  - **Since 28-12-2026 (Q31):** the first half, the box as it stands at the click (C18), is built with
    sub-phase 1.1 of the first repair. What stays here is Preview showing To, CC and BCC (C19).

- **Change 4 — Loading a profile replaces everything it covers** (your answer to Q7, 03-11-2026:
  "Replace everything")
  - **Old rule:** a profile replaces the static attachments only if at least one of its files still
    exists, and the attachments folder only if it has one, so the previous campaign's files and folder
    stay behind (G22); the sending account saved in a profile is never applied (G7).
  - **New rule:** a profile replaces every setting it covers: no static files in the profile empties the
    list, no folder clears the folder, and every listed file that is missing is shown to you; the other
    settings it covers (mapping, subject, body, BCC, switches, account) come from the profile too.
    *To confirm when the change is planned: what happens when the profile names no Excel file.* (A
    profile whose Excel file cannot be found or opened: stop and change nothing — your answer BH15,
    21-11-2026.)
  - **Why:** G22 reproduced on dummy data — last month's notice stayed attached for every recipient.

- **Change 5 — No `{MISSING}` ever reaches a client; variable names ignore capitals** (your answer
  to Q8, 03-11-2026: "Block, ignore case")
  - **Old rules:** a `{variable}` must match its column name exactly, capitals included (R5); an
    unmatched one is sent as the text `{MISSING}`, and the warning line under the editor never stops
    the send (R18, G31).
  - **New rules:** `{name}` matches a column "Name" — capital letters are ignored, as they already are
    for the To/CC/BCC columns; and while any email would still contain `{MISSING}`, nothing goes to
    clients — Start Sending, Resume and Retry are blocked, with the emails and variables listed.
    *To confirm when the change is planned: the test email to yourself stays allowed, so you can see
    the problem.*
  - **Why:** G31 reproduced on dummy data — "Dear {MISSING}".

- **Change 6 — Numbers and dates appear as Excel shows them** (your answer to Q9, 03-11-2026:
  "As shown in Excel")
  - **Old rule:** a `{Column}` holding a number or date is inserted as its raw stored value — 150000,
    0.18, 2026-04-01 00:00:00, even 1234.5600000000002 (R17, G32).
  - **New rule:** every value appears exactly as its cell displays it in Excel — 1,50,000.00 · 18% ·
    01-04-2026 — so the look is set in the workbook. *To settle when the change is planned (a technical
    detail): a cell format the app cannot reproduce exactly is listed for you to decide, never guessed.*
  - **Why:** G32 reproduced on dummy data.

- **Change 7 — Blank or invalid addresses are listed before sending and left out** (Q10: you took the
  recommended answer, 03-11-2026)
  - **Old rules:** invalid addresses are only marked on the Excel tab and still go to Outlook, and
    blank ones are listed only by the Validate Emails button (R4); in a run, each blank one fails
    ("No recipients specified"), and three in a row stop the whole batch with "Outlook may be
    unavailable" (R32, G6);
    "a@x.com, b@x.com" (a comma instead of ";") goes to Outlook as one address.
  - **New rule:** before a run (Start, Resume, Retry), every selected row with a blank or invalid
    address — commas instead of ";" included — is listed; those rows are left out of the run unless you
    confirm them; a blank address never counts towards the "3 failures in a row" stop.
  - **Why:** G6 reproduced on dummy data.

- **Change 8 — The "Send from" account is remembered and never silently swapped** (Q11: you took the
  recommended answer, 03-11-2026)
  - **Old rule:** each start selects the first Outlook account; if Outlook refuses the chosen account,
    the email goes from the default account with only a note in the log (R36, G7).
  - **New rule:** the app remembers the last "Send from" account and selects it at start; if Outlook
    refuses the chosen account, that email is not sent and fails with a clear message — it is never
    sent from another account.
  - **Why:** G7 — a client could get the email from the wrong mailbox without anyone noticing.

- **Change 9 — The app's own data moves to each computer: `C:\Users\Public\Advanced Email Tool\`**
  (your answer to Q12, 03-11-2026)
  - **Old rule:** sessions, the send checkpoint, templates, saved lists, preferences and the log live in
    `.app_data` inside the app's folder — the shared server folder — so every user shares them, never
    tested (R42, G24, G36).
  - **New rule:** the app keeps them in `C:\Users\Public\Advanced Email Tool\` on each computer — a folder
    every Windows user of that PC can reach — and no longer writes them into the shared server folder.
    *To confirm when the change is planned: (a) whether templates and saved recipient lists move too
    (each PC then has its own) or stay shared in the server folder; (b) what happens to the data
    already in `.app_data`.*
  - **Note:** Standard 13's default is each Windows user's own folder (`%LOCALAPPDATA%`); your choice
    is one folder per computer, so people who share a PC also share its session and checkpoint.
  - **Why:** G24, G36 — the shared data was never tested, and one user could be offered another
    user's run to resume.

- **Change 10 — A repeated heading keeps both columns** (your answer to Q18, 03-11-2026: "Keep both,
  rename one")
  - **Old rule:** when two columns have the same heading, each row keeps only the right-hand column's
    value under it; the left-hand column's values vanish, although the drop-downs offer the heading
    twice, and nothing is said (R11, G26 — on a dummy list with two "Amount" columns, `{Amount}`
    gave the right-hand 2700, never the left-hand 15000).
  - **New rule:** every column is kept. The first (left-most) keeps its heading; each later repeat is
    renamed with a number — "Amount (2)", "Amount (3)" — and when the list loads a message lists
    every renamed heading and its column. `{Amount}` and the drop-downs then mean the left-most
    column — a change from today, and the message says so. This includes To, CC and BCC: if a list
    ever has two "Email" columns, the emails go to the left-most one's addresses.
    *To confirm when the change is planned: (a) whether headings that differ only in spaces
    ("Amount", "Amount ") count as repeats — those that differ only in capitals ("Email", "EMAIL")
    do, by your answer BH10 (21-11-2026), since `{variables}` will ignore capitals (Change 5);
    (b) what a saved session, profile or template that names a repeated heading should do.*
  - **Why:** G26 — a whole column of client data could vanish without anyone noticing.

- **Change 11 — The heading row and the sheet are remembered, and the boxes always tell the truth**
  (your answer to Q19, 03-11-2026: "Remember, keep on switch" — the recommended answer)
  - **Old rule:** only Apply and Refresh use the "Data starts at Row / Column" boxes. Choosing a file,
    switching sheets, restoring a session and loading a profile read the headings from row 1 (a
    restore or a profile also goes back to the workbook's active sheet), while the boxes can still
    show another row (R10, R13, G23 — verified on a dummy list with headings in row 3).
  - **New rule:** sessions and profiles remember the sheet and the "Data starts at" row and column,
    and a restore or a profile reads the list with them. Switching sheets keeps the row and column.
    A newly chosen file starts at row 1, column 1, as today. The boxes always show the row and column
    the list was actually read from.
    *To confirm when the change is planned: what a restore or a profile does when its remembered
    sheet is no longer in the workbook.*
  - **Why:** G23 — after a restore, a profile or a sheet switch, the list could be read from the
    wrong row or sheet while the boxes showed something else.

- **Change 12 — A newly chosen workbook opens on its first sheet, and the drop-down always names the
  sheet read** (your answer to Q20, 03-11-2026: "Always the first sheet"; the recommended answer was
  the sheet in view)
  - **Old rule:** choosing a workbook reads the sheet that was in view when it was last saved in Excel,
    but the Worksheet drop-down shows the first sheet; Apply and Refresh then read the sheet the
    drop-down shows, so the list changes to another sheet's clients without a message (R13, G42 —
    verified on a dummy workbook saved with its second sheet "Feb" in view: the drop-down said "Jan"
    while Feb's clients were listed, and Apply switched to Jan's).
  - **New rule:** a newly chosen workbook (Browse…, or dropped on the tab) always opens on its first
    (left-most) sheet, whatever was in view in Excel, and the drop-down shows it. The drop-down always
    names the sheet actually read (stated on the question card as a plain fix), so Apply and Refresh
    never change sheets. A restore or a profile opens the sheet it remembered (Change 11).
  - **Why:** G42 — the list could change to another sheet's clients without a word, while the
    drop-down named a different sheet.

**Bug hunt answers that widen these changes** (21-11-2026; Section 10, BH1-BH29). Each is written
into its change's rule and contract when that change is planned:

- **Change 1:** BH1, BH2 (Resume and Retry Failed each keep the other group waiting; "Complete" is
  never shown while anyone is left), BH12 (a progress save that fails stops the run), BH13 (a
  waiting client who is no longer ticked is asked about), BH14 (failed clients can still be retried
  after the app is closed). **Written into Change 1 on 21-11-2026** — its points (b), (d), (e) and
  (j) above, contracts C15, C29 and C32.
- **Change 2:** BH8 — Apply and a sheet round trip keep the ticks too, found again by address plus
  Identifier 1, the rule BH6 sets for saved lists. *To confirm when planned: whether Refresh uses
  that rule too, instead of the address alone.* (Change 1's check of "the same clients" does: your
  answer Q23, 21-11-2026.)
- **Change 4:** BH15. **Change 10:** BH10 (both above).
- **Changes 5 and 7, the same kind of block:** BH3 (any unfilled curly-bracket text blocks the run),
  BH16 (so does a blank subject or body), BH20 (CC, BCC and the Universal BCC are checked like the
  To address).
- **Change 9:** BH12, and BH27 (the log becomes the office's record of each run).
- **Change 11:** BH4, BH5, BH17 (column choices are kept, or you are asked to choose again).
- **Change 12:** BH29 (hidden sheets and chart sheets are left out of the Worksheet list).

The other candidate changes are the remaining ⚠ rules above — R5 for identifier columns (G13), R14
(G28) and R23 (G12): none has been asked yet; each is still for you to decide, and stays as it is
until you do.

### Rules to ADD (not in original):
None decided yet.

### Contracts — promises the rebuild must always keep:
Numbered promises that hold on every run, whatever the input. Each one gets
a contract test, and every sub-phase plan names the contracts it relies on.

*For this app: the promises the code keeps **today**, taken from what it does. A change may alter a
contract only after you approve it here first.*

- **C1** — An email whose attachment cannot be added is never sent: it is reported as failed, naming
  the files, and can be retried. (`core/outlook_sender.py:340-356`; test
  `test_outlook_sender_attachments.py`)
- **C2** — The app only reads the user's Excel workbook and attachment files: it never changes,
  locks, moves, renames or deletes them. The only files it deletes are its own (`.app_data` entries
  it manages, its temporary image files). (`core/excel_handler.py:45-59`; every `os.remove`,
  `os.unlink` and `os.replace` call targets `.app_data` or a temporary file; test
  `test_excel_handler.py` for "not locked")
- **C3** — Within one run each selected row gets at most one email, and Resume never sends a row the
  checkpoint has marked sent or failed, even after several interruptions. (`data/checkpoint.py:273-292`;
  tests `test_checkpoint.py`, `test_tab_send_resume.py`) — *Not kept by version 1.8.0 when Resume Previous
  was clicked while a run was still going (G43); kept since version 1.9.0 (Change 1 (f); see C30).*
- **C4** — Start Sending shows the number of emails and asks for confirmation before anything is sent
  or displayed. (`ui/tab_send.py:589-600`; tests `test_c4_…` since 0.1) — *Since version 1.9.0 Resume and Retry
  Failed ask as well (G2, Q4): see "C4 (extended)" below.*
- **C5** — Cancel never asks, takes effect before the next email (within about 0.1 s of a pause), and
  a cancelled or self-stopped run stays resumable. (`ui/tab_send.py:653-665, 728-733`; tests
  `test_send_batch.py`, `test_send_ux.py`, `test_tab_send_resume.py`)
- **C6** — The batch stops itself after 3 failures in a row and says why. (`core/outlook_sender.py:436-438,
  511-518`; test `test_send_batch.py`) — *Change 1 (l), decided 21-11-2026: when the third failure
  is the last email of the run, the run has reached its end with failures and offers Retry Failed
  instead (G76).*
- **C7** — A recipient's attachments are exactly: the static files (when switched on) plus every
  indexed file whose **name contains** the recipient's identifier, ignoring case — OR across the two
  identifiers, AND only when the row has both. Nothing else is attached. (`core/attachment_matcher.py:107-229`;
  `core/email_builder.py:257-289`; tests `test_c7_…` since 0.1) — *Q3: "contains" stays; identifiers
  are chosen so that none hits another client's file. Not kept by version 1.8.0 after a Rescan (G14): files
  looked up for a client while the scan was still running were remembered after it had ended, so that client
  could miss some or all of their own files. Kept since version 1.9.0 (Q30).*
- **C8** — The session, the send checkpoint, saved recipient lists and preferences are written so a
  crash never leaves them half-written. (`utils/file_utils.py:16-29`; test `test_persistence.py`)
- **C9** — A saved recipient list selects the same clients by email after rows move in Excel, and
  lists any saved client no longer in the file. (`data/recipient_lists.py:146-189`; test
  `test_recipient_lists.py`)
- **C10** — Address checking covers every row, not only the 100 shown, and never drops a row.
  (`ui/tab_excel.py:611-620`; test `test_polish.py`)
- **C11** — Slow work never freezes the window: Excel loading, folder scanning, the Outlook
  connection, the test email and the batch run in worker threads. (tests
  `test_tab_excel_async_load.py`, `test_tab_send_startup.py`, `test_tab_send_test_email.py`)
- **C12** — Restoring a session or a profile brings back the whole column mapping, including
  Identifier 2 and AND/OR. (`ui/tab_excel.py:717-791`; test `test_tab_excel_mapping.py`) — *Today
  only when the same headings are read again: a restore or a profile reads row 1 of the workbook's
  active sheet (G23), so a mapping saved for headings below row 1 is not found, and the auto-detected
  columns stay with no message (checked on a dummy list, 03-11-2026). Change 11 (Q19): see C27.*
- **C13** — Changing a column mapping never changes a hand-picked selection while the rows are the
  same. (`ui/tab_recipients.py:292-296`; test `test_recipient_selection.py`) — *Excel Refresh does
  re-select everyone today (G19); Change 2 (Q5) keeps the ticks: see C17.*
- **C14** — The test email goes only to the sending account's own address, from the account chosen in
  "Send from", with CC and BCC removed. (`ui/tab_send.py:519-567`; test `test_tab_send_test_email.py`)

**Decided later** (the Changes above). They take effect with the change that builds them;
until then the safety-net tests pin today's behaviour, and the Change Request replaces those tests. **In force since version
1.9.0:** C4 (extended) but for its last sentence, C16, C18, C33, and the first halves of C30 (one thing at a time) and C31 (what is on
screen is what goes out; one exception, G62: what somebody types in the HTML view of the letter counts only after *Hide HTML*). The
others are not built yet:
- **C4 (extended)** — Start Sending, Resume Previous and Retry Failed all show the number of emails and
  ask before anything is sent or displayed. When a run of the same list is unfinished, Start Sending
  also asks whether to continue it or start again for everyone (Q22).
- **C15** — Resume sends only when the Excel file and the clients match the interrupted run, and Retry
  Failed only when they match the run whose failures it retries; otherwise nothing is sent and the
  app says why. For Resume, "the clients match" means that every client still waiting is in the
  list: one who is missing makes Resume refuse and name that client; one who is in the list but no
  longer ticked is asked about by name, to drop that client from the run or not (BH13). A client is
  recognised by email address plus Identifier 1 (by the address alone when no identifier column is
  chosen), never by row number (Q23).
- **C16** — A Preview-mode run never counts as sent: every client it only displayed stays pending for a
  real send, and nothing on screen or in the log calls it sent. *(C4 extended, C15, C16: Change 1.)*
- **C29** — A run is closed only when every planned client has been sent or dropped by you. Until then
  the clients not yet tried stay on Resume Previous and the failed ones on Retry Failed — also after
  the app is closed and opened again with the same list — and the app shows who they are.
  *(Change 1 (b), (d), (e); BH1, BH2, BH13, BH14.)*
- **C30** — Only one run goes at a time: no second run can start while one is going, and opening the
  Send tab again during a run changes nothing. With C3, each planned client gets at most one email
  per run, however often it is stopped, resumed or retried. On the Send tab a test email counts as well:
  only one thing goes out at a time (Q29). *(Change 1 (f).)* *One limit: the single
  email in hand at the moment the app dies cannot be known to have gone or not; what
  Resume does about that one client is asked in the plan of sub-phase 1.2. (Closing the app during a run
  finishes and notes that email first: Q32.)* *A second limit, until
  Change 9: the promise holds inside one open window of the app; it cannot see a run that is going
  on another PC, because all PCs share one data folder (G24).*
- **C31** — Start Sending, Resume Previous and Retry Failed send what is on screen at the click — the
  list, ticks, subject, body and attachments as they stand then — never emails put together earlier
  or for another campaign. Send Test Email First puts its one email together the same way. While a
  workbook is still loading, or the client folder is still being read (Q30), none of these buttons
  starts anything. When the subject, body or
  attachments were changed after a run stopped, the question before Resume Previous, Retry Failed
  or "continue it" under Start Sending says that the email differs from the one the first clients
  received. *(Change 1 (g), (h); Q24, Q25.)*
- **C32** — Progress that cannot be saved is never hidden: the run stops after the email in hand and
  says so; a run never starts unless its first save worked; one run's progress is never written into
  another run's record. After such a stop, Resume Previous and Retry Failed go by what the app
  itself knows, saved again first, never by the older saved file. *(Change 1 (j); BH12.)*
- **C33** — The saved session matches a run in progress: it is saved when a run starts and when it
  ends, and a run whose session cannot be saved at the start does not start (Q33). *(Change 1 (k).)* *One
  limit, until Change 9: all PCs share one saved session, so another PC's automatic save can replace it.*
- **C17** — Excel Refresh never changes which clients are ticked: the same clients stay ticked, matched
  by email address, and any ticked client no longer in the file is listed. *(Change 2.)*
- **C18** — Every email carries the Universal BCC exactly as it stands in the box when the emails are
  built (unless that row's own BCC already has it). *(Change 3; built with sub-phase 1.1: Q31.)*
- **C19** — Preview shows each email's To, CC and BCC exactly as they will be sent. *(Change 3.)*
- **C20** — After a profile is loaded, the static attachments and the attachments folder are exactly
  the profile's (an empty list or no folder clears them); nothing is kept from the previous campaign,
  and missing files are listed. *(Change 4.)*
- **C21** — No email goes to a client while any email of the run would contain `{MISSING}`; a
  `{variable}` matches its column whatever the capital letters. *(Change 5.)*
- **C22** — Every number, percentage and date inserted into an email appears as its cell displays it in
  Excel. *(Change 6.)*
- **C23** — Before a run, every selected row with a blank or invalid address is listed and left out
  unless you confirm it; a blank address never stops the batch. *(Change 7.)*
- **C24** — Every email goes from the "Send from" account chosen for the run, or is not sent at all; the
  last choice is remembered. *(Change 8.)*
- **C25** — Sessions, the send checkpoint, preferences and the log are kept only in
  `C:\Users\Public\Advanced Email Tool\` on each computer — never in the shared server folder
  (templates and saved lists: as settled when the change is planned). *(Change 9.)*
- **C26** — No column of a list is ever dropped: when headings repeat, the first keeps its name, each
  later one is renamed "(2)", "(3)", …, and the renamed headings are listed when the list loads.
  *(Change 10.)*
- **C27** — The list on screen is always read with the sheet, row and column the Excel tab shows —
  after choosing a file, switching sheets, Apply, Refresh, a restore or a profile — and sessions and
  profiles bring back the sheet, row and column they saved. *(Changes 11 and 12: the drop-down naming
  the sheet read is Change 12's — G42.)*
- **C28** — A newly chosen workbook opens on its first (left-most) sheet, and Apply and Refresh never
  change the sheet. *(Change 12; C27 covers the drop-down always naming the sheet read.)*

---

## 6. EDGE CASES — LESSONS FROM THE AUDIT

Reference audit Sections 6 and 7.

### Must handle (were handled in original — keep):
- The workbook open in Excel while the tool reads it; Refresh picks up saved changes.
- Big or slow (OneDrive, network) workbooks and folders: worker threads, controls disabled meanwhile.
- Missing, wrong-type, damaged or locked workbook: plain-English message.
- Headers not in row 1 / data not in column A; empty header cells; blank rows; empty cells.
- Several addresses in one cell (";"); typos in common domains; invalid addresses beyond row 100.
- Qt's own CSS in the body is never treated as a variable.
- Attachment that cannot be added (open, moved, renamed): that email is not sent, retryable.
- Outlook not running, not installed, or New Outlook: the window still opens; clear message; Refresh
  reconnects.
- Outlook objects dying with their thread: fresh connection per call and per thread.
- Outlook stuck mid-batch: stop after 3 failures in a row, resumable.
- Cancel during a long pause: within 0.1 s.
- Crash or power cut while saving: atomic writes (session, checkpoint, lists, preferences).
- Interrupted run: resume continues the same checkpoint without re-sending.
- Rows moved in Excel: saved lists follow clients by email.
- Search filter active: Select All / None / Invert act on the visible rows only.
- Folder content changed: Rescan clears old results.
- Report file open in Excel: honest "not saved" message.
- Long paths (over 240 characters) in attachment folders.
- Text files in UTF-8, UTF-8-BOM, cp1252 or Latin-1.

### Must handle (were NOT handled — gaps from Section 7 that bit you):
*Found by the audit (each one's severity is in audit Section 7). Asked which have actually happened
(Q16, 03-11-2026, four cards of three problems each): none that anyone has noticed. Several of them
fail silently (G14, G22, G26, G41), so "not noticed" does not prove "never happened". The one problem
seen in use is new: see "Seen in use" after this list. The gaps below not marked "decided" are still
for you to decide.*
- G1-G3 — Resume/Retry without confirmation; Resume can hit another file's rows; Preview mode
  counts as sent — **decided: Change 1 (Q4)**. G2 (the confirmation) and G3 (Preview mode) are repaired with version 1.9.0;
  G1 (another file's rows) waits for sub-phase 1.2.
- G43 — clicking Resume Previous while a run is still going (the button comes back when the Send tab
  is opened again during the run) sends every email still pending a second time — found 03-11-2026 by
  the consistency check and reproduced (dummy data, fake Outlook: 3 of 5 clients got two emails). It
  breaks contract C3. **Decided 21-11-2026: it goes in with Change 1** (point (f): no second run may
  start while one is going; contract C30). Repaired with version 1.9.0.
- G4 — Universal BCC typed last is ignored — **decided: Change 3 (Q6)**; this half is repaired with
  version 1.9.0 (Q31).
- G14 — stale "no files" after a Rescan — **decided (Q30)**, repaired with version 1.9.0. G41 —
  missing client files hidden by static files.
- G19 — Refresh re-selects everyone — **decided: Change 2 (Q5)**, not yet built.
- G22 — a profile keeps the previous campaign's static files — **decided: Change 4 (Q7)**, not yet
  built.
- G26 — two columns with the same heading: the earlier one's values vanish — **known to apply**
  (Q13), though no missing column has been noticed (Q16) — **decided: Change 10 (Q18)**, not yet
  built.
- G23 — the heading row ("Data starts at Row") and the sheet are not remembered by sessions and
  profiles — **known to apply** (Q13) — **decided: Change 11 (Q19)**, not yet built.
- G42 — the Worksheet drop-down can name a different sheet from the one read, and Apply and Refresh
  then switch to another sheet's clients without a word (found 03-11-2026 while checking Q19) —
  **decided: Change 12 (Q20)**, not yet built.
- G25, G27 — a list that was never saved by Excel can load only its first rows, and its formulas read
  as blank: possible, because such lists are re-saved in Excel only sometimes (Q13).
- G31 — `{MISSING}` sent to clients — **decided: Change 5 (Q8)**, not yet built.
- G32 — numbers and dates lose Excel's formatting — **decided: Change 6 (Q9)**, not yet built.
- G24, G36 — shared `.app_data`: known to apply (Q1), though no one has yet been offered another
  person's work (Q16) — **decided: Change 9 (Q12)**, not yet built.
- G6 — blank or invalid addresses reach Outlook — **decided: Change 7 (Q10)**, not yet built.
- G7 — the Send from account forgotten or silently swapped — **decided: Change 8 (Q11)**, not yet
  built.
- G37 — classic Outlook only: every sending PC uses it today (Q2), so this is a future risk — it
  would bite only if a PC moved to New Outlook.
- G44-G143 — found on 13-11-2026 by the bug hunt (the whole app read again, file by file, by Claude
  and by Codex): 100 further defects, 28 of them HIGH. As they were worded on 13-11-2026, Changes 1-12
  would have repaired one of them fully (G61, by Change 3) and 26 partly; Change 1 as widened on
  21-11-2026 takes 14 in full (below). 29 needed a decision from you
  first: you gave all 29 on 21-11-2026 (Section 10, BH1-BH29). **The first repair is chosen
  (21-11-2026): the record of a run** — G44-G48, G70, G71, G73-G76, G78, G116 and G129, with known
  gaps G1-G3, G5 and G43, as Change 1 (Section 5); planned in `BUILD_PLAN.md`; nine of these 19 are repaired with version 1.9.0. Of
  the other 86 version 1.9.0 has repaired G50, G61, G63, G64, G65 and half of G103 as well; which of the rest to fix, and when, is not decided yet — the index, your questions and answers, and a
  suggested order of repair are in `BUG_HUNT_advanced_email_tool.md`, the full entries in
  `BUG_HUNT_details_advanced_email_tool.md`.
- G144-G198 — found on 26-12-2026 by a fresh check of the whole app: 55 further points, 5 of them
  HIGH (G144 a client code shown as 001 but kept as the number 1 brings other clients' files; G145
  after a stopped run, sending anything else makes the app forget the clients still waiting; G146 a
  Preview-mode run continued after a restart really sends; G147 `#N/A` goes out as text; G148 merged
  cells). None was decided then; for those repaired since see below. Index and full entries: `Phase 0.1 facts - Check of 26-12-2026.md`.
- G199-G204 — six more, found on 26-12-2026 while Codex's check of the plan of 0.1 was worked through
  (2 MEDIUM, 4 LOW): among them a Refresh beside "Send from" that fails and leaves the wrong mailbox
  in use (G200), and a faulty profile file that is taken over by half (G202). None is decided, but
  G201 is covered by Change 1 (h). Same file, Section 7.
- G205-G209 — five more, found on 28-12-2026 while the checks of 0.1 were written (1 MEDIUM, 4 LOW). Same
  file, Section 9.
- G210 — found on 02-01-2027 at the end of sub-phase 1.1, older than it: another program holds the progress file at the
  moment the Send tab is opened, and nothing says that a run is unfinished. For 1.2 (plan of 1.1, Section 14).
- **Decided on 28-12-2026 with the questions of sub-phase 1.1, repaired with version 1.9.0:** G10 (Q32), G14, G50 and
  G65 (Q30), G40, G206 and the half of G103 during a run (Q29; the other half is Change 8), G61 (Q31), G160 (Q27); and G146 closes with Change 1 (c). By the
  same repair, as Claude's reading of Q30 (Assumption AM): G63 and G64; and with the emails put together
  afresh: G181.

*Seen in use (Q16, 03-11-2026) — not one of the audit's gaps, and probably not the app:*
- **Emails sent with client files show twice in Sent.** A "2" appears beside each one, and opening
  it shows two identical copies, although the Outbox held it once. No client has ever said they got
  two. Gmail is one of the accounts set up in classic Outlook. The app hands each email to Outlook
  once: one `Send()` per email; it goes again only when someone runs the batch again — Start
  Sending after a cancel, Resume or Retry (G1-G3, G5). Code read: `core/outlook_sender.py`, line
  363; checked with a fake Outlook on 03-11-2026 — 3 emails, 3 items created, 3 sends.
  *(inferred, not confirmed)* The likely causes, most likely first: Outlook and
  the Gmail account each keep a copy (Gmail's server files every email it sends in "Sent Mail",
  and classic Outlook can upload its own copy to the same folder); a Universal BCC or CC to the
  sending mailbox itself, which Gmail shows in the same conversation; or Outlook's conversation
  view counting two items. Office-PC check 13 (Decisions Log, Session 0) settles it. If the app
  turns out to be the cause, it comes back to you as a question.

### Not worth handling (over-engineering for my use case):
- **G11 — one client's identifier picking up another client's files** (`101` also attaches
  `1010_ITR.pdf` and `C101_GST.pdf`; `202` picks up `101_GSTR3B_2024.pdf` through the year): decided
  not worth a check (Q3, 03-11-2026) — "the identifiers are selected so that it doesn't hit other
  client's file".
- **G20 — session restore re-ticks rows by number**: kept as it is (Q5, 03-11-2026).

*Still for you to decide.* Candidates: G9 (duplicate addresses), G17 (subfolder tick needs a
Rescan), G18 (emails over 25 MB only warned about), G30 (`.xls`/`.csv`), G34 (unusual picture
formats), G35 (an unexpected error can close the app without a message — office-PC check 11), G38
(package versions not pinned), G39 (shared log rollover).

---

## 7. DESIGN PREFERENCES

- **Framework:** Keep PyQt5 as it is.
- **Interface style:** one window with six numbered tabs in workflow order (Excel → Compose →
  Attachments → Recipients → Preview → Send), Previous/Next at the bottom, checkmarks on finished
  steps — as today.
- **Output format:** emails in classic Outlook (sent, or opened on screen in Preview mode); optional
  Excel match report; JSON profiles and templates.
- **File handling:** Browse… everywhere; drag-and-drop as an extra for the Excel file and static
  attachments — already both, as Standard 14 requires.
- **Error display:** message boxes for errors and confirmations, the status bar for routine
  successes, a coloured log on the Send tab — as today.

### Screens (Claude draws the new ones in Claude Design before the build)
- **Old screens:** all six tabs and their dialogs **kept as they are**, with their old look (light and
  dark themes) — Standard 14's exception for an app kept on PyQt5. Audit Section 10 describes them.
- **Screens:** unchanged — 1. Excel (Browse…), 2. Compose (Save), 3. Attachments (Browse… for the
  folder), 4. Recipients (Select All), 5. Preview (Next →), 6. Send (▶ Start Sending).
- **States to draw:** none (no new design).
- **Change 1 (21-11-2026):** the six tabs keep their screens and their old look. The change adds new
  questions and messages on the Send tab, one line above the tabs during a run and, if you agree at sub-phase 1.2, one small new window
  ("Who is left…"). None has a drawn design: each is built from this Brief in the old look, you
  approve its words on a word sheet at the first step of its sub-phase, and you see it at that
  sub-phase's live sitting (`BUILD_PLAN.md`).
- **Words:** the app's own words — Identifier, Static / Variable attachments, Recipients, Profile,
  Resume Previous, Retry Failed.
- **PCs:** Windows 11 (26H2) with 1080p (1920 × 1080) screens (your answer to Q14); the Windows display
  scale was not stated. The window needs at least 900 × 600 and opens at 1100 × 750 — at 150 % scale
  a 1080p screen leaves only about 640 px of height, so check that the whole window fits (office-PC
  check 12).
- **Sample data for the design:** dummy data only, in `.build-docs/context/`.
- **Animations:** none.
- **Approved design:** Screens unchanged: no design.

---

## 8. WHAT I LEARNED (from reading the audit)

*[For you to write after reading the audit — 3 to 5 sentences.]* Suggested reading order: audit
Section 1, then Section 7 (G1-G4, G11, G14, G19-G22, G25, G31, G41 first), then Section 5.

---

## 9. PARKING LOT

Ideas already parked in the app's own `ROADMAP.md` (lines 185-196 and 222), carried over unchanged, and
the ideas you have parked since.

| Idea | When it came up | Priority | Status |
|------|----------------|----------|--------|
| Correct `README.md`, `QUICKSTART.md`, `CHANGELOG.md`, `ROADMAP.md` (audit 7.9) | 03-11-2026 (Q15) | — | **Approved** — a `[DOCS]` change, done when you ask |
| Create a standalone .exe (PyInstaller) | January 2026 (`ROADMAP.md:131-151`) | — | Parked by you (`ROADMAP.md:222`) |
| Dynamic images per recipient | January 2026 | Maybe someday | "No current use case" |
| Merge several Excel sheets | January 2026 | Maybe someday | "Not requested" |
| Email scheduling (send later) | January 2026 | Maybe someday | Parked |
| CC/BCC from a separate file | January 2026 | Maybe someday | Parked |
| Signature management | January 2026 | Maybe someday | "Usually handled by Outlook" |
| Graph API (New Outlook) | January 2026 | Maybe someday | "Major rewrite, avoid if possible" — see G37, Q2. The mailboxes are a mix (Q2a), so a replacement would need Graph *and* SMTP |
| Mac support | January 2026 | Maybe someday | Parked |
| Gmail/SMTP support | January 2026 | Maybe someday | Parked |
| Send emails by signing in to the mail service itself (OAuth), as a setting, instead of only through Outlook | 03-11-2026 (you) | — (not set) | Parked by you. Today every email goes through classic Outlook, which signs in by itself; the app never handles a password or a sign-in. **When picked up** (Standard 12, Email; Standard 13): the Microsoft 365 mailboxes through Microsoft Graph, which needs a one-time app registration in Microsoft Entra that you do; the Gmail mailboxes through Google's own sign-in, which needs a Google Cloud project and possibly Google's review of the app *(to check then)*; sign-in tokens kept per Windows user, encrypted, under `%LOCALAPPDATA%` — never in the shared folder or in `C:\Users\Public` (Change 9); a copy of every email in Sent. It would also free the app from classic Outlook (G37). *Questions then: which mailboxes first; does Outlook stay as the other choice; are the Gmail mailboxes company (Google Workspace) or personal accounts?* Joins the "Graph API (New Outlook)" and "Gmail/SMTP support" ideas above |
| Export the app's settings to a file to share with a colleague or friend, and import such a file — not only the profile, but also the Compose tab's subject, body and the like (your words: "not only profile, even the mail compose subject body and things") | 03-11-2026 (you) | — (not set) | Parked by you. **Partly there today:** Profile › Save Profile… writes a file you can share, and Load Profile… reads it (F21; Change 4: loading replaces everything). That file already holds the Compose tab's subject, body and Universal BCC as they stand, plus the Excel file's location and column mapping, the static files, the attachments folder, the on/off switches and the Send-from account (saved, but not brought back on load: G7). Pictures pasted into the body are kept inside the body itself, so they should travel with it *(inferred from the code — to check then)*. Not exportable from the app today: the saved email templates (Compose › Save As…, kept in `.app_data`), the saved recipient lists and the preferences. **When picked up:** whether one email (subject and body) can be exported on its own, without the profile's file locations; which other parts go in; what happens on import when a template or list of the same name exists (replace, keep both, ask); locations that do not exist on the other PC; client data — saved recipient lists hold client email addresses (recommended then: leave them out unless chosen, above all for someone outside the office); never a password or sign-in token (Standard 13). It would also be the way to copy templates and lists between PCs if Change 9 gives each PC its own |

---

## 10. QUESTIONS ONLY YOU CAN ANSWER

Business questions are asked one at a time, in plain English, with a recommended default (Build Loop
rule 3). Each answer is written back into this Brief — as a rule, a contract or an edge case — and
into the Decisions Log. **Asked first:** Q1-Q4 — answered on 03-11-2026; Q5-Q20 were answered the
same day (Q18 and Q19 came from the answer to Q13; Q20 was found while checking Q19). The bug hunt's
29 questions, BH1-BH29, were answered on 21-11-2026 (after the table), and so were Q21-Q25, asked that
day when you chose the first repair. Q26-Q37 are the questions of sub-phase 1.1, answered on 28-12-2026.
**No question asked so far is open**; two
facts are still to come from you, for BH9 and BH22. The questions of the first repair that are
still to be asked are listed in `BUILD_PLAN.md`, Section 3, under each sub-phase; each is asked at
that sub-phase's first step. The points marked "to confirm when planned" in Section 5 are asked when that change is
planned. Smaller gaps that are still for you to decide (Sections 4 and 6) need no
answer until a change touches them, or until you want them fixed.

| # | Question | Why it matters | Recommended default |
|---|---|---|---|
| Q1 | Where does the app's folder live, and how do staff start it today — each PC's own copy, one shared office folder, OneDrive, or only your PC? | All users of one folder share `.app_data` (sessions, the send checkpoint, templates, the log) — G24, G36; it also decides the launcher later (Standard 13) | **Answered 03-11-2026:** a shared folder on the office server; sharing of the app data never tested. **Q1a (03-11-2026):** staff start it from a desktop shortcut. |
| Q2 | Do all PCs that send use **classic** Outlook? Any on New Outlook? Are the mailboxes Microsoft 365 or another provider? | The app cannot work with New Outlook (G37) | **Answered 03-11-2026:** classic Outlook on all sending PCs. **Q2a (03-11-2026):** the mailboxes are a mix of Microsoft 365 and other providers. |
| Q3 | What do your identifiers look like (full PAN/GSTIN, numeric client codes, client names)? Should a future change stop before sending when one file matches more than one selected client? | "Contains" matching lets `101` pick up `1010_…` and `Ram` pick up `Shriram …` — another client's documents (G11) | **Answered 03-11-2026:** leave as is — "the identifiers are selected so that it doesn't hit other client's file". No overlap check. G11 is an accepted risk, covered by how identifiers are chosen. **Q3a (03-11-2026):** the identifiers are client codes. |
| Q4 | Should Resume and Retry Failed ask before sending, refuse when the Excel file or recipients differ from the interrupted run, and never treat Preview mode as sent? | Today they send at once, by row number, and Preview-mode emails count as sent (G1-G3) | **Answered 03-11-2026:** fix all three → Change 1 (Section 5), contracts C4 (extended), C15, C16. Built with version 1.9.0: asking first, and Preview mode; refusing another file (C15) comes with 1.2 |
| Q5 | When you click Excel Refresh, or restore a session, should your hand-picked selection be kept by client (email), like saved lists? | Today Refresh ticks everyone again and restore ticks by row number (G19, G20) | **Answered 03-11-2026:** only fix Refresh, matching by email address → Change 2, contract C17. Session restore stays as it is (G20). Not yet built |
| Q6 | Should the Universal BCC always apply exactly as typed, and should Preview show CC and BCC? | A BCC typed last is silently ignored (G4) | **Answered 03-11-2026:** fix both → Change 3, contracts C18, C19. C18 is built with version 1.9.0, C19 (Preview) is not |
| Q7 | When you load a profile, should it replace every setting it covers — clearing static files and the folder when the profile has none? | Today the previous campaign's static files stay (G22) | **Answered 03-11-2026:** replace everything → Change 4, contract C20. Not yet built |
| Q8 | Should Start Sending be blocked while any email still contains `{MISSING}`? Should `{name}` match a column "Name" (ignore case)? | Clients can receive `{MISSING}` (G31) | **Answered 03-11-2026:** block, ignore case → Change 5, contract C21. Not yet built |
| Q9 | Do your templates use amounts, percentages or dates? How should they appear (e.g. 1,50,000.00; 18%; 01-04-2026)? | Today: 150000, 0.18, 2026-04-01 00:00:00 (G32) | **Answered 03-11-2026:** as shown in Excel → Change 6, contract C22. Not yet built |
| Q10 | Rows with a blank or invalid address: list them before sending and leave them out, or send anyway? | Today they reach Outlook; three blank rows in a row stop the batch (G6) | **Answered 03-11-2026 (recommended answer taken):** list them and leave them out unless you confirm → Change 7, contract C23. Not yet built |
| Q11 | Should the app remember the last "Send from" account, and stop (rather than use the default account) if Outlook refuses it? | Today each start picks the first account; a refused account falls back silently (G7) | **Answered 03-11-2026 (recommended answer taken):** remember it; stop if refused → Change 8, contract C24. Not yet built |
| Q12 | Keep user data in `.app_data` inside the app's folder, or move it to each user's own folder (Standard 13)? | The folder is shared (Q1), so all users share one session, checkpoint and log (G24, G36) | **Answered 03-11-2026:** move it to `C:\Users\Public\Advanced Email Tool` on each computer → Change 9, contract C25. Not yet built. *To confirm when planned: templates and saved lists; the data already in `.app_data`* |
| Q13 | Are the recipient workbooks always saved by Excel itself, or exported from other software (Tally, the portal, a bank, a CRM)? | Some exported files load only their first rows (G25) | **Answered 03-11-2026:** made in Excel by staff; lists from other programs re-saved in Excel only sometimes; some formulas; duplicate headings and headings below row 1 both happen → G26 and G23 apply (new questions Q18, Q19); G25 and G27 stay possible |
| Q14 | Which Windows version, Python version and screen size/scale do the sending PCs have? | Tests, launcher and window size | **Answered 03-11-2026:** Windows 11 (26H2), Python 3.14.9, 1080p screens. *The Windows display scale was not stated (office-PC check 12)* |
| Q15 | May a future `[DOCS]` change correct `README.md`, `QUICKSTART.md`, `CHANGELOG.md` and `ROADMAP.md` (audit 7.9)? | They contradict the code in places | **Answered 03-11-2026 (recommended answer taken):** yes — a `[DOCS]` change, done when you ask (Parking Lot) |
| Q16 | Which of the audit's gaps have actually happened to you? | Goes into Section 6 above | **Answered 03-11-2026 (four cards):** none of the twelve problems listed has been noticed. One new problem seen: emails sent with client files show twice in Sent, though no client has reported two → Section 6, *Seen in use*; office-PC check 13. The app sends each email once *(checked with a fake Outlook)*; the second copy is probably Outlook and Gmail each keeping one *(inferred)* |
| Q17 | Approve the proposed safety-net tests (Decisions Log, Session 0, *Safety-net tests*) so they are written before the first change? | They pin today's behaviour so a change cannot alter it unnoticed | **Answered 03-11-2026 (recommended answer taken):** approved — written as the first step of the first change |
| Q18 | Some lists have two columns with the same heading (Q13). Today the app silently keeps only the later column. What should happen? | A whole column of client data can vanish without notice (G26) | Recommended: refuse such a list and name the repeated heading. **Answered 03-11-2026:** keep both, rename one — each later repeat becomes "Amount (2)", and a message lists the renamed headings → Change 10, contract C26. Not yet built |
| Q19 | Some lists have their headings below row 1 (Q13). Should sessions and profiles remember the sheet and the "Data starts at Row / Column" setting, and should switching sheets keep it? | Today a restore or a profile reads the active sheet with headings in row 1 (G23) | Recommended: yes — remember both, and keep the setting when switching sheets. **Answered 03-11-2026 (recommended answer):** remember them; switching sheets keeps the row and column; a newly chosen file starts at row 1, column 1; the boxes always show what was read → Change 11, contract C27. Not yet built |
| Q20 | Which sheet should a newly chosen workbook open on? (Found while checking Q19.) | Today the app reads the sheet that was in view when the workbook was last saved, but the drop-down shows the first sheet; Apply and Refresh then switch to it (G42) | Recommended: the sheet in view, shown in the drop-down. **Answered 03-11-2026:** always the first sheet; the drop-down always names the sheet read → Change 12, contract C28. Not yet built |
| Q21 | Five more defects sit in the same code as the first repair, "the record of a run" (G47, G73, G78, G116, G129). Should the repair take them too? | Change 1 already half-covers three of them; left out, they would stay half-repaired | **Answered 21-11-2026 (recommended answer):** include all five → Change 1 (f), (g), (l) |
| Q22 | A run stopped part-way. What should Start Sending do when a run of the same list is unfinished? | Today it emails everyone again, so the clients already sent get the email twice (G5) | **Answered 21-11-2026 (recommended answer):** ask first — continue the earlier run, or start again for everyone; nothing is sent until you choose → Change 1 (i), C4 (extended) |
| Q23 | For Resume Previous and Retry Failed, what recognises "the same client": the email address alone, or the address together with the client code (Identifier 1)? | Two rows can share one address; by the address alone the app could not say which of them was already sent | **Answered 21-11-2026 (recommended answer):** address plus client code; the address alone when no identifier column is chosen → Change 1 (b), C15 |
| Q24 | The subject, body or attachments were changed after a run stopped. What should the clients still waiting receive? | Correcting a mistake is a common reason to stop a run | **Answered 21-11-2026 (recommended answer):** the email as it is now, and the question before sending says that it differs from the one the first clients received → Change 1 (h), C31 |
| Q25 | Should the first repair also close G48 (after Load Profile with the Send tab open, Start Sending sends the previous campaign again)? | Putting the emails together afresh at the click, which this repair needs anyway, closes it | **Answered 21-11-2026 (recommended answer):** yes → Change 1 (g), C31 |
| Q26 | While emails are going out, should New Session, Load Profile and opening another Excel file or worksheet be held back? | The list on the screen could change under a run that goes on with the old one | **Answered 28-12-2026 (recommended answer):** yes, with a short message → Change 1 (f) |
| Q27 | While emails are going out somebody corrects the letter, the files or the ticks. What should the app do? | The remaining clients still get the old version, and nothing says so (G160) | **Answered 28-12-2026 (recommended answer):** say so in one line on tabs 1 to 5; nothing is locked → Change 1 (f) |
| Q28 | A document is saved again under its own name during a run: the clients still waiting get the new version. Should that stay? | Nothing says so today | **Answered 28-12-2026 (recommended answer):** yes, it stays as it is |
| Q29 | Should only one thing go out at a time on tab 6? | A test email can go out in the middle of a run, a run can start during a test email, and Refresh can move the rest of a run to another mailbox (G40, G206, G103) | **Answered 28-12-2026 (recommended answer):** yes; during a run only Cancel can be clicked → Change 1 (f), C30 |
| Q30 | Should the app wait until the client folder has been read to the end before it sends? | Clients can go without their own files, and nothing warns of it (G65; after a Rescan G14; after a profile G50) | **Answered 28-12-2026 (recommended answer):** yes, and G14 and G50 are closed with it → Change 1 (g), C31, C7 |
| Q31 | May the Universal BCC box be repaired now, with the safe buttons? | An address that was removed or changed still gets every email (G4, G61); the repair was decided for Change 3 | **Answered 28-12-2026 (recommended answer):** yes, now; Preview's CC and BCC stay in Change 3 → C18 |
| Q32 | Closing the app during a run: should it first finish and note the email in hand? | Otherwise that client may get the email a second time later (G10) | **Answered 28-12-2026 (recommended answer):** yes, then it closes → Change 1 (f), C30 |
| Q33 | The session cannot be saved when a run starts. What then? | After a crash an older campaign would come back (G70) | **Answered 28-12-2026 (recommended answer):** the run does not start, and the app says why → Change 1 (k), C33 |
| Q34 | Emails of a run failed, and another list, a profile or a new session is opened. Should the app ask first? | The Retry button has to go then, and until 1.2 the failed clients are noted nowhere else | **Answered 28-12-2026 (recommended answer):** yes, it says how many clients have no email yet and asks → Change 1 (g) |
| Q35 | Does another worksheet of the same Excel file count as another list? | Retry Failed could reach other clients (G47) | **Answered 28-12-2026 (recommended answer):** yes; a Refresh of the same sheet keeps everything → Change 1 (g) |
| Q36 | After Load Profile, back to tab 1? | Otherwise you stand on tab 6 with a campaign you have not looked at (G48) | **Answered 28-12-2026 (recommended answer):** yes, as after New Session → Change 1 (g) |
| Q37 | Should the question before a Preview-mode run say that emails you send yourself from Outlook's windows are not noted? | The app cannot notice them | **Answered 28-12-2026 (recommended answer):** yes → Change 1 (c), (l) |

**The bug hunt's questions BH1-BH29 — answered 21-11-2026: "Agree all".** The bug hunt of 13-11-2026 asked 29 questions (`BUG_HUNT_advanced_email_tool.md`, Section 5, where they are numbered 1-29; here BH1-BH29, so they are not mixed up with Q1-Q25). You took the recommended answer to each, with the four points Claude added (Decisions Log, Session 0, Message 25; Decided 36): BH7 refuses old lists instead of asking, BH8 finds the ticks by address plus Identifier 1, and BH9 and BH22 each wait for one fact from you. They decide *how* each defect is repaired, not *whether* or *when*: nothing is built until you ask for the change, and each answer is written into its change's rule and contract when that change is planned.

| # | Defect | Your answer |
|---|---|---|
| BH1 | G44 — Resume Previous skips the clients whose emails failed | Resume does not retry the clients whose emails failed: they stay on 'Retry Failed', which stays on offer, also after the app is closed, until they are sent or you dismiss them; 'Complete' is never shown while any are left. |
| BH2 | G45 — 'Retry N Failed' drops the clients not yet tried | Two buttons stay, each keeping the other group waiting: Retry Failed leaves the clients not yet tried for Resume Previous, and Resume Previous leaves the failed ones for Retry Failed. (Not one 'Continue' button: emails that fail again could stop the run before the clients not yet tried get theirs.) |
| BH3 | G52 — A {variable} the app cannot fill in is sent as typed | Yes: any curly-bracket text the app could not fill in, such as {Tax: Due} or {Name }, blocks the run, with the emails and the unfilled text listed, exactly as for {MISSING}. |
| BH4 | G53 — Workbook not found: saved column choices and ticks dropped | After 'Excel File Not Found' and Browse, the saved column choices are put back and the app says so; the saved ticks are put back only after asking you, and otherwise everyone is ticked and the app says the saved ticks were not used. The same for a profile. |
| BH5 | G54 — A sheet switch or Apply resets the Column Mapping | Yes: a sheet switch or Apply keeps the column choices (To Email, CC, BCC, Identifier 1 and 2) wherever the same headings exist, and one message names any that could not be kept. |
| BH6 | G56 — A saved list ticks every row that shares an address | Yes: a saved list ticks only the rows whose address and Identifier 1 value (such as the client code) were saved with it; rows it still cannot tell apart are left unticked and listed for you to tick by hand. |
| BH7 | G57 — Lists saved before 5 July 2026 tick by old row numbers | Refuse such a list: say that it was saved by row number before July 2026, and ask you to tick the clients again and save a fresh list. (Claude's suggestion in the Decisions Log, Session 0, Message 25, taken with 'Agree all'; the bug hunt had recommended showing the names and ticking them after you confirm. Both are safe.) |
| BH8 | G58 — Apply and a sheet round trip tick everyone again | Yes: Apply, and going to another sheet and back, keep the clients you ticked by hand, found again by address plus Identifier 1 (the same rule as BH6), instead of ticking everyone; when you switch to a sheet with other clients, the app says your earlier ticks do not apply there. |
| BH9 | G59 — A filler in the identifier cell attaches other clients' files | 0, '-', '.', 'NA', 'N/A', 'NIL' and anything made only of punctuation count as 'no code': no client files are attached for that row, and the row is listed before sending. *Still to give: the length of the office's shortest real client code; if none is shorter than 3 characters, anything shorter counts as 'no code' too.* |
| BH10 | G67 — Headings 'Email' and 'EMAIL' in one list | Headings that differ only in capitals, such as Email and EMAIL, count as a repeated heading: the left one is kept, the right one is renamed 'EMAIL (2)' and the message says so, as in Change 10. The plain repair, that the email goes where the drop-down and Preview say, does not wait for this. |
| BH11 | G69 — A folder read that fails part-way looks normal | Warn: name the sub-folders that could not be read, and ask before sending. |
| BH12 | G71 — A failed progress save is only logged | Stop after the email in hand and tell you. |
| BH13 | G74 — Resume sends only the waiting clients ticked now | (c) Ask, naming the client, whether to drop that client from the run. |
| BH14 | G75 — Failed clients forgotten once the app is closed | Offer 'Retry the N clients that failed last time' again when the same list is loaded, and show who failed. |
| BH15 | G77 — A profile's missing Excel file leaves the previous list in place | Stop and change nothing. What a profile that names no Excel file should do stays open under Change 4. |
| BH16 | G80 — Blank subject or empty body sent with no warning | Refuse to send, Start Sending and the test email alike, until the subject and the body are filled in. |
| BH17 | G81 — A saved column whose heading has gone is silently swapped | Stop and make you choose that column again. |
| BH18 | G84 — Rows hidden or filtered out in Excel are loaded and ticked | Load them unticked, with a message saying how many rows are hidden in Excel. |
| BH19 | G85 — The second Select All / Clear Selection pair acts only on rows shown | Only the rows shown, with '(N shown)' in the caption, like the small buttons under the table. |
| BH20 | G89 — CC, BCC and Universal BCC addresses never checked | Yes: an invalid CC or BCC address is treated like an invalid To address under Change 7 (the row is listed and left out unless you confirm), and no run starts while the Universal BCC is invalid. |
| BH21 | G93 — 'No' to Restore Previous Session throws the session away | Keep the saved session, so it can still be brought back later (for example from the File menu), until real new work replaces it. |
| BH22 | G94 — Pasted pictures go out as links, not pictures | Turn a picture that is only a link into a real inline picture when its file is on this PC, and refuse to send, the test email included, while any picture is still only a link. *Still to give: whether any email uses a picture from the firm's website on purpose; such pictures would then get a warning instead of a block.* |
| BH23 | G96 — Import File: Word tables left out silently | Keep importing text only, but name what was left out (such as tables) before importing. |
| BH24 | G105 — Two template names can share one file | Keep both as separate templates. |
| BH25 | G106 — Two saved-list names can share one file | Keep both as separate lists. |
| BH26 | G110 — A body picture that cannot be embedded does not stop the email | Hold that email back and show it as failed, so it can be retried, as already happens when an attachment cannot be added. |
| BH27 | G112 — What the log holds, and for what | The log is the office's record of each run: it keeps the client's address and adds the subject, the files sent and the user's name, and it is kept only on each PC, as Change 9 plans. |
| BH28 | G114 — Body sent at 10 point while the box shows 11 | The body stays at 10 point, so emails keep the look they have today, and the box shows 10. |
| BH29 | G121 — Hidden and chart sheets offered in the Worksheet list | Yes: hidden sheets and chart sheets are left out of the Worksheet list. |
