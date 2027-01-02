# Decisions Log: Advanced Email Tool

> **What is this file?** This is your project's memory. After EVERY message
> exchange during the build, Claude Code appends a 2-3 line summary below.
> When a chat session ends and the history is gone, this file preserves
> what happened — what was discussed, what was decided, and what's still open.
>
> **How it is organised:**
> - **Session 0** — what we decided while discussing the project, before the
>   build. Claude pre-fills it from that discussion.
> - **Session 1** — Steps A and B of the Build Prompt: confirming understanding
>   and writing the Build Plan.
> - **Session 2 onwards** — one session per sub-phase of the Build Plan (the
>   Build Loop in CLAUDE.md), laid out as in *Format for each sub-phase session*
>   below.
>
> **Rules:**
> - Auto-maintained by Claude Code — do not edit manually unless correcting an error
> - Claude Code appends after EVERY response, no exceptions
> - Each new sub-phase gets a new session header — not each new chat or usage window
> - The "Open" field carries forward unresolved questions
> - P-flags (technical choices Claude made without asking) are numbered across the
>   whole project — P1, P2, … — so continue from the last number used in this log
> - Lettered assumptions (A, B, C…) are for technical choices only; they stand
>   unless the author objects — silence = consent. Business questions are always asked.
>
> **For this app:** it is an existing app adopted into the toolkit (no rebuild). Session 0 is the
> adoption; Session 1 is the Build Plan of the first change the author asks for. This repository is
> on GitHub: never write real client names, client email addresses, server names or share paths here.

---

## Format for each sub-phase session

Copy this layout when a sub-phase starts. Add a step status line as each step
ends, an exchange entry after every response, and the session entry at .9 Close.

~~~markdown
## Session [N] — Sub-phase [N.M] [name] — [DATE]

### Step status
- [DATE] | [N.M].[K] [step name] | [done / skipped — why] | [one line]

### Exchanges
#### [DATE] | Session [N] | Message [N]
- **Discussed:** [What we talked about in this exchange]
- **Decided/Built:** [What was decided or what code was written]
- **Open:** [Any unresolved question or next step]

### Session entry (written at [N.M].9 Close)
- **Built:** [What now exists that did not before]
- **Decisions:** [What was decided, and why]
- **P-flags:** [From the plan and the coders' saved choices]
- **Assumptions:** [Lettered — A, B, C…]
- **Disputes:** [Each dispute, with the test writer's ruling]
- **Break-it tests:** [What Codex's tests found, and what was done]
- **Code review:** [Codex's findings, and the answers]
- **Adversarial review:** [Findings and answers — or "declined"]
- **Superseded:** [Earlier decisions this sub-phase replaced]
- **Open items:** [Carried forward]
- **Status:** [Suite count, e.g. "412 passed, 3 skipped"] · version [x.y]
~~~

---

## Session 0 — Adoption of the existing app into the toolkit — 03-11-2026

> Pre-filled by Claude from the author's adoption request and the audit, before any change.

- **Discussed:**
  - The author asked to bring this working PyQt5 app, used regularly in the office, under the
    template toolkit so future changes go smoothly — not to rebuild it, and not to make a new
    repository.
  - Claude read the six toolkit files named by the author in full (and the toolkit's own decisions
    index), then every file of this repository (63 tracked files plus `.gitignore`) and all 28
    commits, before writing anything.
  - The audit (`PROJECT_AUDIT_advanced_email_tool.md`) describes 25 features, 46 rules and 41 gaps
    (G42 was added later in this session: Decided 33).
    The app's 82 tests pass (Linux, Outlook faked). The most serious gaps, each reproduced on dummy
    data: an identifier picks up other clients' files when one is contained in another (G11);
    Resume and Retry send without asking, Resume can hit another file's rows, and a Preview-mode run
    counts as sent (G1-G3); a Universal BCC typed last is ignored (G4); Excel Refresh and session
    restore change the hand-picked recipients (G19, G20); a profile keeps the previous campaign's
    static attachments (G22); some exported workbooks load only their first rows (G25); `{MISSING}`
    can reach clients (G31).
  - Not possible in this cloud session: opening the window, Outlook, Excel or the office share.
    What needs an office PC is listed under *Open*.
- **Decided** (all by the author: 1-10 in the adoption request, 11-33 answering Q1-Q20, 34-36 later):
  1. Keep the app as it is: no rebuild, no new repository; all future changes happen in this one.
  2. This session adds documentation files only: no existing code file is changed, moved,
     reformatted or deleted.
  3. Window toolkit: PyQt5 — an existing app kept as it is.
  4. Shared portable Python: NO.
  5. Before the coding standards, CLAUDE.md carries the author's rule, word for word: "This is an
     existing app. The coding standards apply to new code and to the parts a change touches.
     Existing code is never rewritten just to meet them: ask me first."
  6. *How We Build* and the coding standards are copied word for word from `CLAUDE_TEMPLATE.md`.
     (Since 13-11-2026 the Build Loop's *Roles* and nine-steps table differ from it: see 35.)
  7. No Build Plan now: one is written when the author asks for a change.
  8. `.build-docs/context/` is for dummy sample files only; never real client data in this repository.
  9. Safety-net tests that pin today's behaviour are proposed now (below), written later, and run
     before any future change.
  10. The work is committed on a new branch, `adopt-toolkit`, not on `main`.
  11. **Q1 answered (author, 03-11-2026):** the app's folder is in a shared folder on the office
      server; the sharing of the app data has never been tested. So every user shares one
      `.app_data` (session, send checkpoint, templates, lists, preferences, log): gaps G24 and G36
      apply. How staff start the app: see 15.
  12. **Q2 answered (author, 03-11-2026):** every PC that sends uses classic Outlook. G37 (New
      Outlook cannot be automated) stays a future risk only. Mailbox provider: see 16.
  13. **Q3 answered (author, 03-11-2026):** "the identifiers are selected so that it doesn't hit
      other client's file". So "contains" matching stays as it is and no overlap check is added;
      G11 is an accepted risk, covered by how the office chooses identifiers. Rule R22 and Contract
      C7 unchanged. Not affected by this answer, still open: G12 (AND with one identifier blank),
      G14 (stale results after a Rescan), G15 (statistics in AND mode), G41 (missing client files
      hidden by static files).
  14. **Q4 answered (author, 03-11-2026): "Fix all three"** — Change 1 in the Brief: Resume and
      Retry Failed ask first; each goes ahead only when the same Excel file and the same clients
      (checked by email) are loaded; a Preview-mode run never counts as sent. New or extended
      contracts C4, C15, C16 — decided, **not yet built**: it is built only when the author asks for
      the change, through a Change Request and a Build Plan. Until then the proposed safety-net test
      T6 pins today's behaviour; the change replaces those pins with tests of the new rule.
  15. **Q1a answered (author, 03-11-2026):** staff start the app from a desktop shortcut on each
      PC. What the shortcut runs (`python.exe` or `pythonw.exe` with `main.py`) is not recorded —
      office-PC check 11. Recorded in the Brief (Section 2, Q1) and CLAUDE.md (Tech Stack).
  16. **Q2a answered (author, 03-11-2026):** the Outlook mailboxes are a mix — some on Microsoft
      365, some on other providers. Nothing changes today; if Outlook ever had to be replaced, both
      Microsoft Graph and SMTP would be needed (Standard 12). Recorded in the Brief (Section 2, Q2,
      Parking Lot) and CLAUDE.md (Tech Stack).
  17. **Q3a answered (author, 03-11-2026):** the identifiers are client codes. With codes, the Q3
      safeguard holds only as long as no code appears anywhere in another client's file name — inside
      a longer code (`101` in `1010`) or elsewhere, such as a year: equal length is not enough (`202`
      and `024` both pick up `101_GSTR3B_2024.pdf`, checked on dummy data); recorded
      next to rule R22 in the Brief. Where the audit inferred that client names are used as
      identifiers (Section 8, commit `bc73127`), the Brief now wins: client codes. Safety-net test
      T2 will use dummy client codes.
  18. **Q5 answered (author, 03-11-2026):** "Only fix Refresh"; follow-up: "By email address". Change 2
      in the Brief: after Excel Refresh the same clients stay ticked, matched by email address, and
      ticked clients no longer in the file are listed (contract C17 — decided, **not yet built**).
      Session restore keeps re-ticking by row number (G20 accepted).
  19. **Q6 answered (author, 03-11-2026): "Fix both"** — Change 3 in the Brief: whatever is in the
      Universal BCC box when the emails are built goes on every email, and Preview shows each email's
      To, CC and BCC. Contracts C18, C19 — decided, **not yet built**.
  20. **Q7 answered (author, 03-11-2026): "Replace everything"** — Change 4 in the Brief: a profile
      replaces every setting it covers (no static files → list emptied; no folder → folder cleared;
      missing files listed; account and other settings from the profile). Contract C20 — decided,
      **not yet built**. To confirm when the change is planned: a profile that names no Excel file.
  21. **Q8 answered (author, 03-11-2026): "Block, ignore case"** — Change 5 in the Brief: `{variable}`
      names match columns ignoring capitals, and nothing goes to clients (Start, Resume, Retry) while
      any email would contain `{MISSING}`. Contract C21 — decided, **not yet built**. To confirm when
      the change is planned: the test email to yourself stays allowed.
  22. **Q9 answered (author, 03-11-2026): "As shown in Excel"** — Change 6 in the Brief: every number,
      percentage and date in an email appears as its cell displays it in Excel. Contract C22 —
      decided, **not yet built**. Technical detail for planning: a format the app cannot reproduce
      exactly is listed for the author, never guessed.
  23. **Q10 — the author took the recommended answer (03-11-2026):** Change 7 in the Brief — before a run,
      rows with a blank or invalid address (commas included) are listed and left out unless confirmed;
      blank addresses never stop the batch. Contract C23 — decided, **not yet built**.
  24. **Q11 — the author took the recommended answer (03-11-2026):** Change 8 — the last "Send from"
      account is remembered; if Outlook refuses it, the email is not sent (never sent from another
      account). Contract C24 — decided, **not yet built**.
  25. **Q12 answered (author, 03-11-2026): "Computer's Users/Public/Advanced Email Tool"** — Change 9:
      the app's own data moves from `.app_data` in the shared server folder to
      `C:\Users\Public\Advanced Email Tool\` on each computer. Contract C25 — decided, **not yet
      built**. This differs from Standard 13's per-user default (`%LOCALAPPDATA%`): the author's choice
      is one folder per computer. To confirm when planned: templates and saved lists (move, or stay
      shared on the server?) and the data already in `.app_data`.
  26. **Q14 answered (author, 03-11-2026):** the sending PCs run Windows 11 (26H2) and Python 3.14.9,
      with 1080p screens; the display scale was not stated (office-PC check 12). Recorded in the Brief
      (Sections 2 and 7) and CLAUDE.md (Runtime).
  27. **Q15 — the author took the recommended answer (03-11-2026):** a future `[DOCS]` change may correct
      `README.md`, `QUICKSTART.md`, `CHANGELOG.md` and `ROADMAP.md` (audit 7.9); in the Brief's
      Parking Lot, done when the author asks.
  28. **Q17 — the author took the recommended answer (03-11-2026):** the safety-net tests T1-T7 are
      approved, to be written as the first step of the first change. The `pytest.ini` and a
      development requirements list for `pytest` will be proposed in that Build Plan.
  29. **Q13 answered (author, 03-11-2026, four cards):** the lists are made in Excel by staff; a list from
      another program or a download is re-saved in Excel only sometimes; some columns used in emails
      hold formulas; some lists have duplicate headings, and some have headings below row 1. So G26
      (a duplicate heading's earlier column vanishes) and G23 (the heading row and sheet are not
      remembered by sessions and profiles) apply today — new business questions Q18 and Q19 in the
      Brief; G25 and G27 stay possible for lists not re-saved in Excel.
  30. **Q16 answered (author, 03-11-2026, four cards):** none of the twelve problems listed has been
      noticed — wrong or re-ticked recipients, Resume or Retry mistakes; another client's file, a
      client's own file missing, an old file re-sent; a missing BCC copy, `{MISSING}` or raw values,
      the wrong sender account; missing rows or columns, a crash or freeze, another person's work
      offered. One new problem seen: emails sent with client files show twice in Sent ("2" beside
      each; two identical copies when opened), although the Outbox held each once and no client has
      said they got two; Gmail is set up in classic Outlook. Claude read the send code and ran it
      with a fake Outlook (3 emails → 3 items created, 3 sends): the app hands each email to Outlook
      once. *(inferred)* The second copy most likely comes from Outlook and Gmail each keeping one;
      a Universal BCC or CC to the sending mailbox, or Outlook's conversation view, are the other
      candidates. Office-PC check 13 settles it. Recorded in the Brief (Sections 2 and 6, Q16).
  31. **Q18 answered (author, 03-11-2026): "Keep both, rename one"** — not the recommended answer
      (refuse the list). Change 10 in the Brief: when two columns share a heading, both are kept; each
      later repeat is renamed "Amount (2)", "Amount (3)", and a message lists the renamed headings
      when the list loads. `{Amount}` and the drop-downs then mean the left-most column — a change from
      today, where the right-hand column's values win (G26; verified on a dummy list: `{Amount}` gave
      the right-hand 2700). New contract C26. To confirm when planned: whether headings that differ
      only in capitals or spaces count as repeats; what a saved session, profile or template naming a
      repeated heading should do. For that plan: a repeated To, CC or BCC heading means the emails go
      to the left-most column's addresses after the change. Not built.
  32. **Q19 answered (author, 03-11-2026): "Remember, keep on switch"** (the recommended answer) —
      Change 11 in the Brief: sessions and profiles remember the sheet and the "Data starts at" row and
      column, and a restore or a profile reads the list with them; switching sheets keeps the row and
      column; a newly chosen file starts at row 1, column 1, as today; the boxes always show the row
      and column the list was actually read from (stated on the card as a plain display fix). Today
      only Apply and Refresh use the boxes (G23; verified on a dummy list with headings in row 3).
      New contract C27. To confirm when planned: a remembered sheet that is no longer in the workbook.
      Not built.
  33. **Q20 answered (author, 03-11-2026): "Always the first sheet"** — not the recommended answer (the
      sheet in view). Q20 is new: while checking Q19, Claude found a gap, now G42 in the audit. Choosing
      a workbook reads the sheet that was in view when it was last saved, but the Worksheet drop-down
      shows the first sheet, and Apply and Refresh then read the sheet the drop-down shows — verified
      on a dummy workbook saved with "Feb" in view (the drop-down said "Jan" while Feb's clients
      were listed; Apply switched to Jan's). Change 12 in the Brief: a newly chosen workbook always
      opens on its first sheet, and the drop-down always names the sheet read (stated on the card as
      a plain fix), so Apply and Refresh never change sheets. Rule R13 changes; new contract C28.
      Not built.
  34. **Two ideas parked (author, 03-11-2026):** (1) make the app able to send by signing in to the
      mail service itself (OAuth), as a setting, instead of only through Outlook; (2) export the app's
      settings to a file to share with a colleague or friend, and import such a file. Added to the
      Brief's Parking Lot (Section 9) with what each needs when picked up; nothing decided about how,
      nothing built. Profiles (F21) already cover part of (2): Profile › Save Profile… writes a
      shareable file of the campaign settings. The author then widened (2), the same day: "not only
      profile, even the mail compose subject body and things" — the export also covers the Compose
      tab's subject, body and the like; whether the saved email templates go in too is Claude's
      reading *(inferred — to confirm when picked up)*. (A profile already carries the current
      subject, body and Universal BCC; the saved templates, saved lists and preferences cannot be
      exported today.)
  35. **The Build Loop's models changed (author, 13-11-2026):** "change the sub-phases models where
      Opus 5.5 for coding to Fable 5.2 and where Fable 5.1 is there change it to Fable 5.2". Both Claude
      roles of the Build Loop now run on Fable 5.2, the only Claude model used, sub-agents included;
      Codex is unchanged. CLAUDE.md named the two roles after their models ("Opus" and "Fable", with no
      version numbers), so with one model in both they are now named after their jobs: **the coder**
      (was "Opus": plans, codes, answers reviews) and **the test writer** (was "Fable": writes the tests
      first, settles disputes) — in CLAUDE.md's *Roles* and nine-steps table, and in this log's session
      format. Two sentences of *Roles* no longer held: one was reworded and one removed. The new names
      and that wording are Claude's (Assumptions J-M). This replaces Decided 6 for *Roles* and the
      nine-steps table: they no longer match `CLAUDE_TEMPLATE.md` word for word. The toolkit's own
      template is not in this repository and was not changed. What happens in each of the nine steps is
      unchanged; no code changed.
  36. **The bug hunt's 29 questions answered (author, 21-11-2026): "Agree all"** — the reply to
      Message 25, where Claude gave a suggested answer to each. Taken as the bug hunt's recommended
      answer to each question, with Claude's four points: **BH7** (G57) a list saved by row number
      before 5 July 2026 is refused, not shown for confirmation (Claude's suggestion; Message 25
      offered both as safe and left the pick to the author, so "Agree all" is read as taking
      Claude's — *the author may still choose the other*); **BH8** (G58) the ticks are found again
      by address plus Identifier 1, as BH6 (G56) sets for saved lists; **BH9** (G59) whether a
      minimum length counts as "no code" waits for the length of the office's shortest client code;
      **BH22** (G94) whether pictures from the firm's website get a warning instead of a block waits
      for the author to say whether any email uses one. The questions are numbered 1-29 in the bug
      hunt file and BH1-BH29 in the Brief. Recorded under each question in
      `BUG_HUNT_advanced_email_tool.md` (Section 5), under each entry in
      `BUG_HUNT_details_advanced_email_tool.md`, and in the Brief (Section 10 table; Section 5, the
      changes they widen; Section 6). The answers settle how each defect is repaired, not whether or
      when: which defects to fix, and in what order, is still the author's call. Two "to confirm
      when planned" points of the Brief are settled in part: Change 4 (a profile whose Excel file
      cannot be found or opened: stop and change nothing, BH15) and Change 10 (a) (headings that
      differ only in capitals are repeats, BH10; spaces still open). One is added to Change 2:
      whether Refresh, and Change 1's check of "the same clients", also match by address plus
      Identifier 1. Nothing built.
- **Assumptions** (technical only — they stand unless the author objects):
  - A. The project tag in file names is `advanced_email_tool` (the repository's name).
  - B. The audit and the Brief describe `main` at commit `f5b9511` (v1.8.0).
  - C. The audit's checks ran on Linux: Python 3.13, PyQt5 5.15.11 (Qt 5.15.14) drawing off-screen,
    openpyxl 3.1.5, Outlook replaced by a fake. Anything that needs Windows, Outlook or Excel is
    marked "needs an office PC" and listed under *Open*.
  - D. The empty `context/` folder holds one empty `.gitkeep` file, because git does not store
    empty folders.
  - E. `readme_template.md` is copied byte for byte; the app's own `README.md` is left untouched.
  - F. In the Brief every feature is KEEP AS-IS by default, because no change has been requested.
  - G. In CLAUDE.md the author's rule is a short section of its own ("THIS IS AN EXISTING APP")
    directly before "CODING STANDARDS"; the Tech Stack gained "Mail" and "User data" lines; the
    Reference Documents gained the `readme_template.md` line; the `screens/` line was deleted, as the
    template says to when there is no design and no old screenshots.
  - H. Answers to the open questions are recorded in this Session 0 until Session 1 starts.
  - I. Markdown files use LF line endings (toolkit D23).
  - J. (13-11-2026, Decided 35) The two Claude roles are named after their jobs, "the coder" and "the
    test writer", because one model's name can no longer tell them apart. The ban on changing the test
    writer's and Codex's tests named a model ("Opus"), so it also held for every sub-agent on that model;
    a second sentence now says the same for every sub-agent the coder starts, except the test writer.
  - K. (13-11-2026, Decided 35) The test writer is always a separate sub-agent (a second copy of Claude
    that starts with a clean slate) and works from the written files, never from the coder's
    conversation: the message the coder starts it with names the step and the files to read, and never
    retells or explains them. With the same model in both roles, this is what keeps the tests
    independent of the coder; it replaces "A different model writes the tests, so a misreading the coder
    shares gets caught." A blind spot the two share is left for Codex, a different model, to catch.
  - L. (13-11-2026, Decided 35) "Keep its role narrow: it costs more and hits usage limits sooner" was
    removed from *Roles*: Fable 5.2 now does all the Claude work, so the sentence no longer fits. By
    its own reasoning, usage limits may now be reached sooner (Build Loop rule 6 says what to do then).
  - M. (13-11-2026, Decided 35) The coder states the model each time it starts a sub-agent. Checked in
    the Claude Code installed here (2.1.318 and 2.1.323): its read-only search helper runs on Opus when
    the session runs Fable, and the codex-rescue helper's own file names Sonnet, so the line "the only
    Claude model used, sub-agents included" needs this.
  - N. (13-11-2026, the bug hunt) The defects found by the bug hunt continue the audit's gap numbers
    (G44-G143) but are kept in three new files, `BUG_HUNT_…`, with a short pointer in the audit
    (Section 7.10) and in the Brief (Section 6): the audit keeps describing the app at adoption.
  - O. (13-11-2026, the bug hunt) "Share it with Codex" was taken to mean the tracked files only:
    Codex worked on clean copies without `.app_data`, which holds real client addresses. Every
    experiment, Claude's too, ran in a throwaway copy with Outlook blocked and made-up clients.
  - P. (13-11-2026, the bug hunt) The small scripts that reproduced the defects were not added to
    this repository; each entry gives the steps. They are lost with the session unless the author
    asks for them to be saved.
- **Safety-net tests — approved by the author on 03-11-2026 (Q17, recommended answer taken;
  Decided 28); written as the first step of the first change.** Tests that pin what the app does **today**,
  written before the first change and run on every change. Dummy data only (made-up clients, PANs
  such as `AAAPA1111A`, `example.com` addresses), generated by the tests in temporary folders; the
  same dummy files can also be saved in `.build-docs/context/` for the office-PC checks. Outlook is
  replaced by a recording fake, as in the existing tests. A test that pins a known gap says so ("pins
  today's behaviour — G#; change only through the Brief").
  - **T1 `tests/test_safety_net_contracts.py`** — the Contracts with no test, or only part-tested:
    C2 (the workbook and the attachment files are byte-for-byte unchanged, and nothing outside
    `.app_data` and the temporary folder is deleted, after load, Refresh, scan, build, a fake send
    and a report); C3 end to end (a full fake run cancelled, resumed and retried sends each address
    exactly once — today only the checkpoint pieces are tested); C4 (Start Sending shows the count
    and sends nothing on "No"); C7 (exact attachment lists for OR, AND, the on/off switches and
    static files). C1, C5, C6 and C8-C14 already have tests (Brief Section 5).
  - **T2 `tests/test_safety_net_golden_emails.py`** — a "golden" set: a dummy workbook of about eight
    clients identified by dummy client codes — the kind the office uses (Q3a) — including `101` and
    `1010` to pin today's "contains" matching, an amount of 150000, 1234.56, a date, a percentage, a blank address, a ";" pair and a
    "," pair), a dummy attachments folder, a template with variables (one with the wrong case), a
    Universal BCC and one static file. All emails are built through the main window (off-screen) and
    compared — To, CC, BCC, subject, body text and attachment names — with a stored expected file,
    e.g. `tests/golden/emails_v1_8_0.json`. Pins R2, R5, R17-R19, R22-R25, including G4, G11, G12 and
    G31-G33 as today's behaviour.
  - **T3 `tests/test_safety_net_excel_reading.py`** — header and column offsets, blank rows, empty
    and zero headers, numeric headers, duplicate headers (G26), a formula with no saved value (G27), a
    wrong used-range note (G25), the active sheet on restore (G23), `.xls` refused.
  - **T4 `tests/test_safety_net_matching.py`** — contains-matching ignoring case, folder names
    ignored, the subfolder setting, the AND fallback, statistics in AND mode (G15), the stale cache
    during a rescan (G14).
  - **T5 `tests/test_safety_net_state.py`** — the session prompt's wrong keys (G21), restore by row
    number (G20), account and sheet not restored (G7, G23), a profile keeping static files and folder
    (G22), Refresh re-selecting everyone (G19), template-name clashes (R21), the two preference
    writers keeping each other's keys.
  - **T6 `tests/test_safety_net_send_flow.py`** — Resume and Retry without confirmation (G2), Resume
    onto another file's rows (G1), Preview mode counted as sent (G3), three blank addresses stopping
    the batch (G6), Start after a cancel re-sending (G5), the account fallback logged only as a
    warning (G7).
  - **T7 `tests/test_office_pc_smoke.py`** (Windows only, skipped unless switched on) — connect to
    the real classic Outlook, list the accounts, and *open* (never send) one dummy email with a dummy
    attachment and an inline picture.
  - Possibly with them (each touches a file outside `.build-docs`, so only with the author's
    approval): a `pytest.ini` (`pythonpath = .`, `testpaths = tests`, as Standard 13 expects) and
    `pytest` in a development requirements list.
- **Open:**
  - Business questions — the full list, with recommended defaults, is at the end of the Brief.
    Q1-Q20 answered 03-11-2026 (Decided 11-33): Q18 and Q19 came from the Q13 answer, Q20 from
    checking Q19. No business question is open; the points marked "to confirm when planned" in the
    Brief are asked when their change is planned. The bug hunt's 29 questions (BH1-BH29) were
    answered on 21-11-2026 (Decided 36); two facts are still to come from the author: BH9 (the
    length of the shortest client code) and BH22 (whether any email uses a picture from the firm's
    website).
  - **Needs an office PC** (cannot be checked in the cloud):
    1. **Done on 02-01-2027 (author: passed), with version 1.9.0, before the first release.** Run the app's tests there (`py -m pytest` in the app folder; expect 82 passed) and note the
       Windows, Python, PyQt5, pywin32 and openpyxl versions (`py -m pip list`). **Changed
       21-11-2026: do not run the tests in the live shared folder.** Until sub-phase 0.1 of the Build
       Plan is closed, a test run writes into the office's real log and reads the real saved lists
       (bug hunt, weak-test note T1). Run this check only after sub-phase 1.1 is closed (Decided 46), and in a
       copy of the project's tracked files as they stand then, in a folder of its own on that PC's own
       disk, outside the shared folder and outside OneDrive (not a copy of the server's app folder:
       that copy has no fence, would carry the real `.app_data`, and 0.1's tests are never released
       there). That PC needs the test tool (`requirements-dev.txt`), which the author installs.
       Expect the count recorded at the close of 1.1, no longer 82. Noting the versions
       (`py -m pip list`) can be done at any time.
    2. Start the app the usual way: Send tab shows "✓ Online"; every mailbox is in "Send from".
    3. With dummy data and Preview mode on, open one email in Outlook and check From, To, CC, BCC
       (type a Universal BCC last — G4), the attachments, the inline picture and the subject; close it
       without sending.
    4. Send the test email to yourself: it arrives, the picture shows, Sent Items has a copy, and it
       came from the chosen account (G7).
    5. On a dummy run to your own address, close Outlook midway: the run stops after 3 failures and
       Resume continues it.
    6. Keep the dummy workbook open in Excel, change and save it, click Refresh: the change appears
       (C2), and note that every recipient is ticked again (G19).
    7. ~~Where the app's folder and its `.app_data` live, and whether several users share them (G24,
       G36).~~ Answered by the author (Q1): a shared folder on the office server, so every user shares
       one `.app_data` (check 10 tests what that does). Still to note: whether OneDrive syncs that
       folder on any PC (G36).
    8. ~~Whether any sending PC has New Outlook switched on (G37).~~ Answered by the author (Q2):
       classic Outlook on all sending PCs.
    9. A dummy copy of a workbook exported by your other software loads all its rows (G25).
    10. Because the app runs from the shared server folder (Q1): with dummy data only, open it on two
        PCs at once and note what each sees — the "Restore Previous Session?" prompt and the
        "Resume Previous" button may show the *other* person's work (G24).
    11. Open one desktop shortcut's Properties and note its Target: `python.exe` (a black window
        stays open beside the app) or `pythonw.exe` (no black window — and then an unexpected error
        closes the app without any message, G35).
    12. Note the Windows display scale on a sending PC (Settings › System › Display › Scale) and
        check that the whole app window fits on the 1080p screen (Q14).
    13. **Two copies in Sent (Q16).** With dummy data, send one app email with one dummy client file
        to a colleague's address, from the usual account, and note: (a) where the "2" shows —
        Outlook's Sent Items, or Gmail in a browser or on a phone; (b) whether the colleague got one
        copy or two (if two, note whether Resume Previous was clicked during the run: G43); (c) whether the Universal BCC or CC holds the sending mailbox's own address;
        (d) whether an email typed by hand in Outlook, with an attachment, from the same account,
        also shows "2"; (e) whether one app email with no attachment, and one from a Microsoft 365
        mailbox, show "2". One copy in (b) and a "2" in (d) mean Outlook and Gmail, not the app.
- **Exchanges:**

#### 03-11-2026 | Session 0 | Message 1
- **Discussed:** The adoption request: audit the existing app, create CLAUDE.md, the Brief, this log,
  RESUME_CONTEXT, the README template copy and `context/`, propose safety-net tests, list the open
  questions, commit on `adopt-toolkit`.
- **Decided/Built:** Audit (12 sections + self-review), CLAUDE.md, Brief with Contracts C1-C14 and
  questions Q1-Q17, this log, RESUME_CONTEXT, `readme_template.md` copy, `context/.gitkeep`. No code
  file changed.
- **Open:** Q1-Q4 asked next, one at a time; the remaining questions and the office-PC checks above.

#### 03-11-2026 | Session 0 | Message 2
- **Discussed:** Q1 — where the app's folder lives.
- **Decided/Built:** Answer recorded (shared folder on the office server; sharing of `.app_data`
  never tested) in the Brief (Section 2, Q1, Q12, Section 6), CLAUDE.md (Tech Stack) and here;
  office-PC check 10 added.
- **Open:** how staff start the app; Q2-Q4 next.

#### 03-11-2026 | Session 0 | Message 3
- **Discussed:** Q2 — which Outlook the sending PCs use.
- **Decided/Built:** Answer recorded (classic Outlook on all sending PCs) in the Brief (Section 2,
  Q2, Section 6), CLAUDE.md (Tech Stack) and here; office-PC check 8 closed.
- **Open:** the mailbox provider; Q3-Q4 next.

#### 03-11-2026 | Session 0 | Message 4
- **Discussed:** Q3 — identifiers that are contained in other identifiers (wrong-client files).
- **Decided/Built:** Leave as is; identifiers are chosen so none hits another client's file. Recorded
  in the Brief (Sections 3, 5 and 6, Q3) and here (Decided 13); G11 moved to "not worth handling".
- **Open:** the kinds of identifier in use; Q4 next.

#### 03-11-2026 | Session 0 | Message 5
- **Discussed:** Q4 — Resume and Retry safety (G1-G3).
- **Decided/Built:** "Fix all three" recorded as Change 1 in the Brief (Section 5, contracts C4
  extended, C15, C16; F19 now KEEP BUT IMPROVE) and here (Decided 14). Not built.
- **Open:** Q5-Q17 when the author is ready; office-PC checks; approval of safety-net tests (Q17).

#### 03-11-2026 | Session 0 | Message 6
- **Discussed:** Q1a — how staff start the app.
- **Decided/Built:** A desktop shortcut on each PC (Decided 15); Brief, CLAUDE.md and office-PC check
  11 updated.
- **Open:** Q2a (mailbox provider) next.

#### 03-11-2026 | Session 0 | Message 7
- **Discussed:** Q2a — which mail service the mailboxes are on.
- **Decided/Built:** A mix of Microsoft 365 and other providers (Decided 16); Brief and CLAUDE.md
  updated.
- **Open:** Q3a (kinds of identifier) next.

#### 03-11-2026 | Session 0 | Message 8
- **Discussed:** Q3a — kinds of identifier.
- **Decided/Built:** Client codes (Decided 17); Brief (R22, Q3) and the T2 test-data note updated.
- **Open:** Q5 next.

#### 03-11-2026 | Session 0 | Message 9
- **Discussed:** Q5 — keeping hand-picked recipients on Refresh and session restore; follow-up on how
  to match the clients.
- **Decided/Built:** Change 2 (Refresh keeps the ticks, by email; C17); restore unchanged (G20
  accepted) — Decided 18.
- **Open:** Q6 next.

#### 03-11-2026 | Session 0 | Message 10
- **Discussed:** Q6 — the Universal BCC typed last is ignored; Preview hides CC/BCC (G4).
- **Decided/Built:** Change 3 (C18, C19) recorded in the Brief and here (Decided 19). Not built.
- **Open:** Q7 next. (The session's worker restarted before this answer; all earlier edits were
  checked and found intact.)

#### 03-11-2026 | Session 0 | Message 11
- **Discussed:** Q7 — a loaded profile keeps the previous campaign's static files and folder (G22).
- **Decided/Built:** Change 4 (C20) recorded in the Brief and here (Decided 20). Not built.
- **Open:** Q8 next.

#### 03-11-2026 | Session 0 | Message 12
- **Discussed:** Q8 — `{MISSING}` reaching clients; case-sensitive variable names (G31).
- **Decided/Built:** Change 5 (C21) recorded in the Brief and here (Decided 21). Not built.
- **Open:** Q9 next.

#### 03-11-2026 | Session 0 | Message 13
- **Discussed:** Q9 — raw numbers and dates in emails (G32).
- **Decided/Built:** Change 6 (C22) recorded in the Brief and here (Decided 22). Not built.
- **Open:** Q10 next.

#### 03-11-2026 | Session 0 | Message 14
- **Discussed:** The author's message: take the recommended answers for Q10, Q11, Q15 and Q17;
  Q12 = the computer's Users/Public/Advanced Email Tool folder; Q14 = Windows 11 (26H2), Python 3.14.9,
  1080p screens; ask Q13 and Q16 in detail as question cards.
- **Decided/Built:** Changes 7-9 (contracts C23-C25), Q14 facts, Q15 docs approval and Q17 test
  approval recorded in the Brief, CLAUDE.md and here (Decided 23-28); office-PC check 12 added.
- **Open:** Q13 and Q16, asked next as detailed cards.

#### 03-11-2026 | Session 0 | Message 15
- **Discussed:** Q13 in detail (sources, re-saving, formulas, headings).
- **Decided/Built:** Answers recorded in the Brief (Sections 2, 3, 6, Q13) and here (Decided 29);
  new questions Q18 (duplicate headings) and Q19 (heading row and sheet remembered) added.
- **Open:** Q16 next, as detailed cards; then Q18 and Q19.

#### 03-11-2026 | Session 0 | Message 16
- **Discussed:** Q16 in detail (four cards: recipients, attachments, content and sender, other). The
  author described emails showing twice in Sent and asked whether Outlook, the app or Gmail causes it.
- **Decided/Built:** Answer recorded in the Brief (Sections 2 and 6, Q16), CLAUDE.md (Tech Stack) and
  here (Decided 30); the send code checked with a fake Outlook (one send per email); office-PC check
  13 added; CLAUDE.md *Current Phase* and RESUME_CONTEXT brought up to date.
- **Open:** Q18 and Q19 (from the Q13 answer); the office-PC checks.

#### 03-11-2026 | Session 0 | Message 17
- **Discussed:** The author's "ask": Q18 and Q19, one card each, after Claude checked both on dummy
  data. Checking Q19 turned up a new gap (G42: the Worksheet drop-down can name another sheet than the
  one read), asked as Q20.
- **Decided/Built:** Q18 → Change 10 (C26), Q19 → Change 11 (C27), Q20 → Change 12 (C28), recorded in
  the Brief and here (Decided 31-33); G42 added to the audit; CLAUDE.md *Current Phase* and
  RESUME_CONTEXT brought up to date. Not built.
- **Open:** the office-PC checks; the "to confirm when planned" points in the Brief.

#### 03-11-2026 | Session 0 | Message 18
- **Discussed:** Two Parking Lot ideas from the author: sending through OAuth sign-in, and exporting
  and importing the settings file.
- **Decided/Built:** Both parked in the Brief (Section 9) with notes, and here (Decided 34); Claude
  checked what a profile already holds (`ui/main_window.py:700-729`). Not planned, not built.
- **Open:** the office-PC checks; the "to confirm when planned" points in the Brief.

#### 03-11-2026 | Session 0 | Message 19
- **Discussed:** The author widened Parking Lot idea (2): "not only profile, even the mail compose
  subject body and things".
- **Decided/Built:** The Parking Lot row and Decided 34 updated: the export covers the Compose tab's
  subject, body and the like (with pasted pictures — to check then), as well as the profile
  settings; whether the saved email templates go in too is Claude's reading *(inferred — to confirm
  when picked up)*. Not planned, not built.
- **Open:** the office-PC checks; the "to confirm when planned" points in the Brief.

#### 03-11-2026 | Session 0 | Consistency check (after Message 19)
- **Discussed:** Claude had the adoption documents read by three independent readers (numbering and
  cross-references; facts against the code; faithfulness to the author's answers), each finding then
  tested by a skeptic: 39 confirmed (several found twice), 14 rejected.
- **Decided/Built:** Fixed in the Brief, this log, RESUME_CONTEXT, CLAUDE.md (lines 1-78 only) and
  the audit. Corrections to what had been recorded: Q4's refusal covers Retry Failed as well as
  Resume (Decided 14, Change 1, C15, F19); the Q3 safeguard needs codes that appear nowhere in
  another client's file name — equal length is not enough (Decided 17, R22, G11); blank addresses
  are not marked on the Excel tab and fail before Outlook (R4, Change 7); Decided 34 and Message 19
  no longer present Claude's reading of "and things" as the author's; RESUME_CONTEXT's next action
  now writes the Build Plan before the safety-net tests (CLAUDE.md: the Build Plan comes before any
  code). New gap G43, reproduced by Claude: Resume Previous clicked during a run sends the emails
  still pending twice (audit 7.1; Brief C3, F19, Section 6). Office-PC check 7 marked answered by
  Q1, except OneDrive.
- **Open:** whether and when to fix G43 (the fix itself needs no business choice); the office-PC
  checks.

#### 13-11-2026 | Session 0 | Message 20
- **Discussed:** The author's request: "change the sub-phases models where Opus 5.5 for coding to
  Fable 5.2 and where Fable 5.1 is there change it to Fable 5.2". Claude searched the repository: the
  words "Opus 5.5" and "Fable 5.1" were in none of its files; the Build Loop in CLAUDE.md named its
  two Claude roles "Opus" and "Fable", without version numbers (36 mentions — 21 and 15 — all in
  *Roles* and the nine-steps table).
- **Decided/Built:** Decided 35 and Assumptions J-L. Updated: CLAUDE.md (*Roles* and the nine-steps
  table), the session format above (the *Disputes* line) and RESUME_CONTEXT. Documentation only: no
  code file changed. Committed when the author said "commit it".
- **Open:** whether the toolkit's own `CLAUDE_TEMPLATE.md` gets the same change, so that future
  projects follow it (the author's call; it is not in this repository); whether and when to fix G43;
  the office-PC checks; the "to confirm when planned" points in the Brief.

#### 13-11-2026 | Session 0 | Consistency check (after Message 20)
- **Discussed:** Claude had the change of Build Loop models read by four independent readers (a cold
  reader; faithfulness to the old text and to the request; consistency across the documents; whether
  the method still works with one model in both roles), each finding then tested by a skeptic: of 30
  findings, 5 confirmed, 13 true but left as they are (to tell the author), 12 rejected.
- **Decided/Built:** The 5 confirmed ones fixed in CLAUDE.md (*Roles*), here and in RESUME_CONTEXT:
  the ban on changing the test writer's and Codex's tests again covers every sub-agent the coder
  starts (Assumption J); the message that starts the test writer names the step and the files and
  never retells them (Assumption K); the coder states the model for every sub-agent (new Assumption
  M); Decided 35 names the two parts that left the template; RESUME_CONTEXT's *Open* names the
  toolkit question. Documentation only: no code file changed.
- **Open — told to the author as consequences of Decided 35, nothing changed for them:** the first
  tests, the re-count on real data and every ruling on a dispute now come from the same model as the
  code, and Codex is the only different model left; if Codex ever runs on the wrong model or effort,
  the break-it tests fall to that same model too; Fable 5.2's list price is twice Opus 5.5's ($8 and
  $40 against $4 and $20 per million tokens, Claude Code's own price list of 03-11-2026), so usage
  limits may be reached sooner; "Coder" and "Codex" differ by one letter in the *Who* column
  (Assumption J leaves the names to the author); CLAUDE.md now names a version, "Fable 5.2", which
  will need updating at the next release; the toolkit's other files may name the old roles too.

#### 13-11-2026 | Session 0 | Message 21
- **Discussed:** The author's request: "Now read all the files and share it too with Codex and find
  out the bugs and list them for fixing". A bug hunt over the whole app, with nothing changed in it:
  ten Claude readers (Fable 5.2) read every code file, 217 findings; Codex read every code file in
  three read-only jobs, 60 findings (model gpt-6-astra, effort ultra, as set in its config and
  checked in its session logs; a first attempt failed because its sign-in had expired, and it ran
  after the author signed in again); 26 independent checkers then tried to refute 58 of the claims
  and re-ran them on dummy data: 55 reproduced, 1 confirmed by reading the code, 2 narrower than
  claimed, none refuted. The existing tests were run first in a throwaway copy: 82 passed (Windows
  11, Python 3.14.10), the first run on Windows.
- **Decided/Built:** Three new files in `.build-docs`: `BUG_HUNT_advanced_email_tool.md` (summary,
  index, the author's questions, a suggested order of repair),
  `BUG_HUNT_details_advanced_email_tool.md` (the full entries) and
  `BUG_HUNT_codex_reports_advanced_email_tool.md` (Codex's reports word for word). 100 further
  defects, G44-G143: 28 HIGH, 39 MEDIUM, 33 LOW; 77 new and 23 that extend a known gap; 3 notes on
  weak tests; one correction to the audit (G13 cannot happen through the window). Pointers added to
  the audit (7.10), the Brief (Section 6), CLAUDE.md and RESUME_CONTEXT (with lessons 14-17).
  Assumptions N, O and P. Documentation only: no code file changed, nothing decided, nothing built.
- **Open:** which of G44-G143 to fix and in what order (the author's call; a suggested order is in
  the bug-hunt file, Section 7); the 29 questions in its Section 5, asked again one at a time when
  a change is planned; whether the reproduction scripts should be saved (Assumption P); whether and
  when to fix G43; the office-PC checks; the "to confirm when planned" points in the Brief.

#### 13-11-2026 | Session 0 | Message 22
- **Discussed:** The author's reply to the bug list: "atleast commit them so that it is not lost. if
  you want to branch out from here, your wish".
- **Decided/Built:** The bug hunt's three files and its pointers committed as one documentation
  change on `adopt-toolkit`. No new branch (Claude's choice, left to it by the author): these are
  documents of the same kind as the rest of this branch; a branch of its own is worth making when
  the first repair starts, because that is when code changes. Not pushed to GitHub.
- **Open:** as in Message 21; and whether to push the branch to GitHub (the author's call: the
  files list the app's weak points, which matters if the repository can be seen by others).

#### 21-11-2026 | Session 0 | Message 23
- **Discussed:** The author asked whether any workflow had failed because of a usage limit, and to
  continue it if so.
- **Decided/Built:** Claude checked the records of all five multi-agent runs of 13-11-2026 (54
  helpers): every helper returned its result, and none stopped on a usage limit. Two short
  connection drops in one checking run recovered by themselves. Codex's first attempt had failed on
  its expired sign-in, not on a limit, and was then run in full. Nothing to continue; nothing
  changed. Two facts noted: the session's temporary folder no longer exists, so the reproduction
  scripts and the readers' raw findings are gone (Assumption P; the committed entries give the
  steps); and `adopt-toolkit` was pushed to GitHub on 13-11-2026 (not by Claude), so the three
  commits of that day are there.
- **Open:** as in Message 21, without the two points this settles (the scripts and the push).

#### 21-11-2026 | Session 0 | Message 24
- **Discussed:** The author asked what to do now.
- **Decided/Built:** Nothing decided. Claude listed the next steps: choose the first group of
  repairs (suggested: the record of a run, G44-G46, G70, G71 and G74-G76, with G1-G3, G5, G43 and
  Change 1); run the office-PC checks when at an office PC; answer the small open points. Claude
  also gave working habits for the office until repairs are built (for G44-G48, G51, G54, G55, G59
  and G61).
- **Open:** as in Message 23.

#### 21-11-2026 | Session 0 | Message 25
- **Discussed:** The author asked for the bug hunt in short and for help answering its 29
  questions. Claude read the bug hunt summary and the full entries behind the 29 questions, then
  gave a short summary and a suggested answer for each question, grouped by subject.
- **Decided/Built:** Nothing decided and nothing changed in the app. Claude agreed with the bug hunt
  file's recommended answers, with four changes or additions: Q7 (G57) Claude would rather refuse
  lists saved by row number before 5 July 2026 than offer to confirm them, because they are at least
  four months old and a confirm box invites a quick "Yes" (either answer is safe; the author's
  pick); Q8 (G58) the ticks should be found again by address plus Identifier 1, the same rule as Q6
  (G56), not by address alone; Q9 (G59) Claude asked how short the office's shortest real client
  code is, to decide whether a minimum length is added; Q22 (G94) Claude asked whether any email
  uses a picture from the firm's website on purpose, which would get a warning instead of a block.
  Claude also gave the reason for keeping two buttons in Q1-Q2 (G44, G45): with a single "Continue"
  button, emails that fail again could stop the run before the clients not yet tried get theirs.
- **Open:** the author's answers to the 29 questions; the rest as in Message 23.

#### 21-11-2026 | Session 0 | Message 26
- **Discussed:** The author's reply to Message 25: "Agree all."
- **Decided/Built:** Decided 36. The 29 answers written into the bug hunt summary (under each
  question in Section 5; "answered" in the index; Sections 1 and 7), under each full entry, into the
  Brief (Sections 5, 6 and 10), RESUME_CONTEXT and CLAUDE.md *Current Phase*. One script wrote the
  answers into the three bug hunt and Brief copies, so the wording is the same in each. No code
  changed.
- **Open:** two facts from the author (BH9: the length of the shortest client code; BH22: whether
  any email uses a picture from the firm's website); which defects to fix first (suggested: the
  record of a run); whether and when to fix G43; the office-PC checks.

---

## Session 1 — Build Plan (Steps A and B) — 21-11-2026

### Step status

- 21-11-2026 | Step A (the change understood and confirmed) | done | The author chose the first
  repair, "the record of a run", and answered Q21-Q25; Change 1 widened in the Brief; contracts
  C29-C33 added.
- 21-11-2026 | Step B (the Build Plan saved) | done — waiting for the author's approval |
  `.build-docs/BUILD_PLAN.md` written, checked (88 points: 60 applied) and committed: sub-phases
  0.1, 1.1, 1.2, 1.3. No code changed.
- 21-11-2026 | The Build Plan approved | done | The author's reply "Go ahead" (Decided 43). Session
  1 is closed; Session 2 (sub-phase 0.1) follows.

### Decided (all by the author, 21-11-2026; numbers continue from Session 0)

  37. **The first repair is "the record of a run"** — chosen from four options on a question card
      (the others: stale campaigns and overlapping jobs; `{variables}` never filled in; not yet). It
      is Change 1 of the Brief, widened: G44-G46, G70, G71, G74-G76 with known gaps G1-G3, G5 and
      G43.
  38. **Q21 — "Include all five"** (the recommended answer): G47, G73, G78, G116 and G129, which
      sit in the same code, are part of this repair.
  39. **Q22 — "Ask first"** (recommended): when a run of the same list is unfinished, Start Sending
      asks whether to continue it or start again for everyone; nothing is sent until the author
      chooses (G5). Change 1 (i); C4 (extended).
  40. **Q23 — "Address + client code"** (recommended): for Resume Previous and Retry Failed a client
      is recognised by email address plus Identifier 1, by the address alone when no identifier
      column is chosen. Change 1 (b); C15.
  41. **Q24 — "The email as it is now"** (recommended): if the subject, body or attachments were
      changed after a run stopped, the clients still waiting get the email as it stands, and the
      question before sending says that it differs. Change 1 (h); C31.
  42. **Q25 — "Yes, include G48"** (recommended): the emails are put together afresh at the click,
      which also closes G48. The repair covers 19 defects, 11 of them HIGH. Change 1 (g); C31.
  43. **The Build Plan is approved** — the author's reply "Go ahead" to the plan as committed
      (`95f3785`) and to the eight points told with it. The approval covers the order of the work
      (0.1, 1.1, 1.2, 1.3) and the new files of the plan's Section 4. It does not cover any wording
      on screen or any of the questions listed under each sub-phase: each is asked at that
      sub-phase's step .1.

### Assumptions (technical only — they stand unless the author objects; letters continue from P)

  - Q. The Build Plan has four sub-phases (0.1 the safety net; 1.1 safe buttons; 1.2 the record of
    a run; 1.3 a failed save and a changed email), merged from three independent proposals (risk
    first, technical order first, what the office sees first) that agreed on this order.
  - R. The work is done on a new branch, `record-of-a-run`, started from `adopt-toolkit`; `main`
    moves only to a version that is on the server.
  - S. In sub-phase 0.1, which writes only tests, the nine steps apply as the Build Plan's table
    says: new tests must pass on today's code and each is shown able to fail; no app file changes;
    Codex looks for behaviour no check writes down and reviews the test code.
  - T. From 0.1 on the coder changes no file under `tests/` except its own regression tests (step
    .7); Codex adds break-it tests as new files only (step .5); every other change there is the
    test writer's, the 82 existing tests included.
  - U. Tests and experiments run only in a copy outside the project folder with Outlook blocked; T7
    is the one exception, run only by the author.
  - V. The app's layout is kept; `data/checkpoint.py` is not changed and from 1.2 only reads the old
    progress file written by version 1.8.0 or 1.9.0.
  - W. One record of a run per list, in new files beside today's progress file (follows BH14).
  - X. A Preview-mode run records nothing (follows C16).
  - Y. Versions: 1.9.0 after 1.1, 1.10.0 after 1.2, 1.11.0 after 1.3; none for 0.1.
  - Z. Every new word of the Send tab lives in one new file, `ui/send_texts.py`, and is approved by
    the author as a word sheet before its tests are written.

### Exchanges

#### 21-11-2026 | Session 1 | Message 1
- **Discussed:** The author's message "answered all the questions...". Claude asked which repair to
  plan first (Decided 37), read the Brief, the recorded answers and the full entries of the group,
  and then asked five points, one question card each (Q21-Q25, Decided 38-42).
- **Decided/Built:** The change request written into the Brief: Change 1 widened to points (a)-(l);
  contracts C3, C4 (extended), C15 and C16 updated and C29-C33 added; Section 3 (F17, F19), Section
  6 (G43, G44-G143) and Section 10 (Q21-Q25) brought up to date. Three independent planners then
  proposed how to split the work; Claude merged their proposals into `.build-docs/BUILD_PLAN.md`
  (Assumptions Q-Z). Office-PC check 1 changed: the tests are never run in the live shared folder.
  One limit noted on C30: the single email in hand when the app dies cannot be known. No code
  changed.
- **Open:** the author's approval of the Build Plan; then sub-phase 0.1, step .1. The questions
  listed under each sub-phase in the Build Plan are asked at that sub-phase's step .1, one at a
  time. Also open: the author's confirmation of BH1, BH2 and BH12-BH14 as written into Change 1,
  asked at step .1 of 1.2 (BH1, BH2, BH13, BH14) and of 1.3 (BH12), because the bug hunt file,
  Section 5, promised it. Still open from Session 0: two facts (BH9, BH22); the office-PC checks;
  the toolkit's own template.

#### 21-11-2026 | Session 1 | Message 2
- **Discussed:** The author's messages "sorry. continue" (after stopping a set of edits by accident)
  and "re-run the agents if failed...". Claude checked the records of both multi-agent runs of the
  day: the three planners and the eight reviewers (four reviewers, each followed by a skeptic) all
  returned their results in full, so nothing had to be run again.
- **Decided/Built:** The consistency check below, applied to the Build Plan, the Brief, this log,
  RESUME_CONTEXT and the bug hunt summary; then the Build Plan and its documents committed as one
  documentation change on `adopt-toolkit`. Nothing decided by the author; no code changed.
- **Open:** as in Message 1, and the eight points told to the author (below).

#### 21-11-2026 | Session 1 | Consistency check of the Build Plan
- **How:** four independent reviewers read the Build Plan and the documents changed with it, each
  from one side: is anything of the 19 defects' repairs dropped; does the plan fit the Build Loop
  and the code; do the documents agree with each other; can a non-programmer follow it. A skeptic
  then tried to refute each reviewer's points against the files and the code.
- **Result:** 88 points; 60 confirmed and applied, 16 true but left as they are, 12 rejected.
- **Applied, in the Brief:** Change 1 (g) and C31 now name Send Test Email First and a workbook
  still loading (both are in G48's own repair text); (h) and C31 carry the second half of Q24 (the
  question says that the email differs), also for "continue it"; (j) and C32 say that after a
  failed save Resume and Retry go by what the app itself knows; (l) no longer says a run with
  failures "ends as complete" (it contradicted (d), C29 and BH1), and gains the stop message that
  names the right buttons (G44), the count against the clients planned (G116) and Resume Previous
  offered only while a client is waiting (G76); C15 says what "the clients match" means (BH13);
  R33 is flagged "to change"; R32, R39 and C6 carry their notes; C30 gains its second limit (one
  open window, until Change 9); rows F18, F19 and F20, Sections 6, 7 and 10 and "Still to settle"
  brought up to date.
- **Applied, in the Build Plan:** "What stays unsafe" after 1.1 and after 1.2 in plain words, with
  two PCs; C30 split between 1.1 and 1.2; the first half of (h) in 1.1's list; the record keeps a
  note of the email from 1.2 on, so 1.3 changes no saved file, and "what counts as a changed
  email" moved from 1.3 to 1.2 (question 15); questions 16 (an unfinished run of another list) and
  17 (BH1 and Q22 taken together) added to 1.2; who may change tests (Assumption T), T7 as the one
  exception to "Outlook blocked" (Assumption U), the old progress file of 1.8.0 or 1.9.0
  (Assumption V); the test tool on one office PC; releases, the three facts from the server and
  going back; G95; "For its plan" notes under each sub-phase.
- **Applied elsewhere:** office-PC check 1 (above, in Session 0); RESUME_CONTEXT (contracts
  C15-C33, Change 1 as widened, the pointers to the next steps, the confirmation of the bug hunt
  answers); the bug hunt summary (what was already decided is marked as the position on
  13-11-2026).
- **True but left, told to the author (8):** (1) BH1 and Q22 together: a run with failed clients
  never retried stays open, so a later Start Sending for that list keeps asking; now question 17 of
  1.2. (2) "One run at a time" holds inside one open window until Change 9. (3) A price of Q23: a
  corrected address is recognised only through the client code. (4) Until 1.1 is released the
  office runs 1.8.0 with all 19 defects; an "until then" note for staff can be written with no
  code. (5) An earlier protection against G1 is possible in 1.1 (note the Excel file at Start);
  the plan is right without it. (6) The name "the record of a run" stands for the whole repair, for
  Phase 1 and for sub-phase 1.2. (7) Question 3 of 1.2 has a third possible choice. (8) After 1.9.0
  `ROADMAP.md` will still say 1.8.0 and `CHANGELOG.md` jumps from 1.6.0: part of the clean-up of
  Q15.
- **True but left, kept for the sub-phase plans (8):** written under each sub-phase in the Build
  Plan as "For its plan": red checks in 0.1; who does the second working-out of the expected
  emails; what the second copy of the project is; `ui/tab_attachments.py` and `ui/tab_excel.py` in
  1.1; `data/__init__.py`, an unreadable record and C29 with "start again for everyone" in 1.2;
  `core/outlook_sender.py` in 1.3.
- **Rejected (12):** points the skeptics refuted against the files, or that repeated another point.
- **Second check, of the applied fixes:** five read-only checkers (one for each reviewer's points,
  one reading the documents cold against each other), each followed by a skeptic. All 60 confirmed
  points were found applied and all 16 others recorded. Four small leftovers were confirmed and
  corrected: row F18 of the Brief (the test email is now marked as changed by Change 1 (g)); the
  words "the last way to a second email" in Section 2.3 of the Build Plan (two limits stay after
  1.3: the one email in hand, and a second PC); "Going back" in Section 7 (an older version put
  back could still offer Resume Previous for an old run from before 1.2; noted for the plan of
  1.2); and the wording of the Build Plan's change log.

#### 21-11-2026 | Session 1 | Message 3
- **Discussed:** Claude reported the plan as checked and committed (`95f3785`), with the eight points
  the check had left for the author. The author replied "Go ahead".
- **Decided/Built:** Decided 43: the Build Plan is approved. The plan's status and tracker, this
  log, RESUME_CONTEXT and CLAUDE.md *Current Phase* brought up to date. No code changed.
- **Open:** none for Session 1. The eight points told to the author stay as they were told (none
  needed an answer now; points 3 and 7 come back as questions of 1.2). Carried into Session 2: the
  three questions of 0.1; two facts (BH9, BH22); the office-PC checks; the toolkit's own template;
  whether an "until then" note for staff is wanted.

---

## Session 2 — Sub-phase 0.1 The safety net — 21-11-2026

### Step status

- 21-11-2026 | 0.1.1 Plan + plan check | in progress | The three questions of 0.1 are being asked,
  one at a time; then the plan is written and Codex checks it.
- 26-12-2026 | 0.1.1 Plan + plan check | paused part-way since 21-11-2026 | The three questions are
  answered (Decided 44 to 47) and the core of the plan is written; its Section 10 and Codex's check
  of it are still to do, and wait for the author's word.
- 26-12-2026 | 0.1.1 Plan + plan check | done | The plan is complete, tried on version 1.8.0, checked by
  Codex (68 points, all fixed or answered) and approved for tests; the staff note is written. Next, at
  the author's word: the two small files, then step .2, part A.
- 26-12-2026 | 0.1, before .2 | done | The two small files added; 82 tests passed under them.
- 26-12-2026 | 0.1.2 Tests first, part A | in progress | The test writer is writing the fence.
- 27-12-2026 | 0.1.2 Tests first, part A | done | The fence stands: 55 new checks (101 with their
  variants), 183 tests pass, no app file changed. Next, at the author's word: part B.
- 27-12-2026 | 0.1.2 Tests first, part B | in progress | The author's word is there (Message 9), also to go
  on from step to step without a stop for now.
- 28-12-2026 | 0.1.2 Tests first, part B, its beginning | done | The file `conftest.py` at the top of the project and
  the 13 small points of 16.6; 186 tests pass, no app file changed.
- 28-12-2026 | 0.1.2 Tests first, part B, the helpers | done | The pretend Outlook, the made-up office and the driver
  of the window; 326 tests pass, no app file changed.
- 28-12-2026 | 0.1.2 Tests first, parts B to E, the checks | written | 794 tests pass, 1 is skipped (T7); fresh checkers
  and the last settling still to come; no app file changed.
- 28-12-2026 | 0.1.2 Tests first | done | 852 tests pass, 1 is skipped (T7); 68 small points left open on purpose; no app
  file changed. Next: .3, the gate.
- 28-12-2026 | 0.1.3 Code (here: the gate) | done | Three whole runs in a row and the run beside a decoy; the golden emails
  agree in all 180 values. Step .4 skipped: no disputes.
- 28-12-2026 | 0.1.5 and .6, one pass by Codex | done | GPT-6.3-Astra at Ultra: 8 findings (2 blocking), 8 new checks.
- 28-12-2026 | 0.1.7 and .8, answers | done | An independent checker has rebuilt all eight cases; 865 tests pass, 1 is skipped.
- 28-12-2026 | 0.1.9 Close | done | The author ran T7 and tried the practice window: "both parts worked, nothing odd"; all ten points
  of the exit gate are met. No app file changed; version 1.8.0; nothing released.

### Exchanges

#### 21-11-2026 | Session 2 | Message 1
- **Discussed:** The start of sub-phase 0.1 after the author's "Go ahead".
- **Decided/Built:** Session 2 opened. Nothing built yet; no code changed.
- **Open:** the three questions of 0.1 (Build Plan, Section 3): where the work is done; who runs
  T7 and where; whether the practice window is wanted.

#### 21-11-2026 | Session 2 | Message 2
- **Discussed:** The three questions of 0.1, asked one at a time on four question cards (question 2
  holds two points, each asked on its own). The author took the recommended answer to each.
- **Decided/Built:** (numbers continue from Session 1)
  44. **Where the work is done — "Yes, C:\Apps-dev":** building and testing happen in a second
      working copy of the project at `C:\Apps-dev\advanced_email_tool`, outside OneDrive, with no
      data folder at all. The author's usual project folder stays as it is, and its documents are
      brought up to date after every step.
  45. **T7 on this PC — "Yes, I run it":** the author runs T7 in person at the close of 0.1. It opens
      one made-up email in the real Outlook and never sends it. Nobody and nothing else ever runs
      it.
  46. **T7 and the tests on one office PC — "Yes, on one office PC":** once, before the first
      release (after sub-phase 1.1). The author installs the test tool on that one PC and copies
      the project into a folder of its own on that PC's disk, never the shared server folder; Claude
      gives the command and the lines to run, word for word. This is office-PC check 1.
  47. **The practice window — "Yes, build it":** the real window with a pretend Outlook and a
      temporary data folder, its title saying that it is the practice window, with a switch to make
      one client's email fail and one to make a save of progress fail. Never released.
  The branch `record-of-a-run` was made from `adopt-toolkit` (Assumption R), and the second working
  copy created from it. These four answers are about how the work is done, not about what the app
  does with client work, so they are recorded here and in the Build Plan, not as numbered questions
  in the Brief.
- **P-flags** (technical choices made without asking; the first of the project):
  - **P1.** The second copy is a second working folder of this same repository (a git "worktree":
    one history, two folders), checked out on branch `record-of-a-run`. The coder, the test writer
    and every commit work there. It holds only the files git keeps, so it has no `.app_data`.
  - **P2.** After every commit there, the author's project folder (which stays on branch
    `adopt-toolkit`) is moved forward to the same commit, so CLAUDE.md, RESUME_CONTEXT and every
    document a cold session reads first are current where that session starts. In 0.1 this brings
    documents and test files only, because 0.1 changes no app file. From 1.1 on it would also bring
    app code that is not yet reviewed into a folder that sits beside the real data and the real
    Outlook: the plan of 1.1 must settle that before any app file changes (carried forward).
- **Open:** the plan of 0.1 (being written from the facts seven read-only readers are collecting
  in the second copy); then Codex's check of it.

#### 21-11-2026 | Session 2 | Message 3
- **Discussed:** The author's message while the plan was being written: "pause after drafting the
  core... usage limit approaching limit...".
- **Decided/Built:** The seven readers finished (ten agents with the three re-checks; none failed).
  Their fact sheets are saved as `.build-docs/Phase 0.1 facts - *.md`. The core of
  `.build-docs/Phase 0.1 Plan - Safety net.md` is written (Sections 1-9 and 11-16, status DRAFT),
  with technical choices P3 to P20 in its Section 5. Among them: a test run refuses to start
  beside a real data folder (P4); the add-on pytest-qt is switched off for every run so that a run
  means the same on every PC (P7); the coder's two small files are added before step .2, not at
  .3 (P11; the Build Plan's table corrected). Work paused there, as asked. No code changed; no
  test written.
- **Open:** Section 10 of the plan (the checks, file by file); then Codex's check of the plan; then
  the report and the stop for the author's "next". The exact order is in RESUME_CONTEXT, *Exact
  next action*, step 2.

#### 26-12-2026 | Session 2 | Message 4
- **Discussed:** The author asked Claude to read the whole code base and the bug hunt files, and
  asked for the next step: "This program is functional but wanted it to smoothen out and make it
  work flawlessly." Claude read them and started four helpers for a second look, on Fable 5.2, the
  model CLAUDE.md named. The author: "No no. Keep it Opus 5.6 for everything". Claude stopped the
  four before any had finished and started the check again on Opus 5.6.
- **Decided/Built:** (numbers continue)
  48. **Opus 5.6 does all of Claude's work (author, 26-12-2026):** the coder, the test writer, and
      every sub-agent and workflow helper. It replaces Fable 5.2 as the model (Decided 35); the
      role names, the test writer's clean slate and the nine steps stay as they are. CLAUDE.md,
      RESUME_CONTEXT and the plan of 0.1 are changed to match; records of work done on Fable 5.2
      keep that name.
- **Assumption AA** (Claude's reading, told to the author): "everything" means all of Claude's work.
  Codex is another company's model and keeps the model and effort set in its own file.
- **The check:** eight sub-agents on Opus 5.6, none failed. 55 new points, G144 to G198 (5 HIGH, 20
  MEDIUM, 30 LOW), and 21 points for the plans of 0.1, 1.1 and 1.2, all in
  `.build-docs/Phase 0.1 facts - Check of 26-12-2026.md`. Grave faults planted in throwaway copies
  (every client gets every client's files; every email goes to one stranger; sending after a No)
  went unnoticed by the 82 tests. No code changed, and nothing in that sheet is decided.
- **Recommended to the author:** finish the plan of 0.1 with the new sheet's points in it, have Codex
  check it, and go on in the approved order as far as 1.1; at the close of 1.1 decide whether "the
  right files to the right client" comes before 1.2.
- **Open:** the author's word to go on with step .1 of 0.1; what the cells with the client codes hold
  (a number shown as 001, or text: G144), together with BH9; BH22; whether a one-page note of safe
  habits for staff is wanted; the office-PC checks.

#### 26-12-2026 | Session 2 | Message 5
- **Discussed:** The author's word to go on: "go ahead, finish the plan and write the staff note".
- **Decided/Built:** (numbers continue)
  49. **Finish the plan of 0.1 (author, 26-12-2026)**, with the points of the fresh check in it. So
      G145 and G146 join the 19 faults of the first repair as marked checks. 0.1 repairs nothing.
  50. **A one-page note of safe habits for the staff (author, 26-12-2026)**, to be used until the
      repairs are in: `.build-docs/Staff note - sending client emails.docx`.
- **The plan** (`Phase 0.1 Plan - Safety net.md`, status "approved for tests"): 260 checks in its
  Section 10 (469 with their variants), and T7. Eight helpers tried the first draft on version
  1.8.0, each check green as it stands and red with one small planted fault: 122 of 194 rows needed a
  correction (its 16.2). Then Codex checked it: 68 points, 23 of them blocking. Seven helpers made
  them happen; 53 were right, 13 in part, 2 were right but left as they are; all are answered in its
  16.3. Four fresh readers then read the merged plan from end to end: 25 more points, all worked in.
- **Codex** ran read-only in three clean copies, with the model and effort of its own settings
  (`gpt-6.2-astra`, `ultra`), checked in its session logs. Its reports, word for word:
  `Phase 0.1 Codex plan check.md`.
- **P-flags** P21 to P37 (the plan, Section 5). Those with the most weight: every add-on of pytest is
  switched off (P7, made wider); the real Outlook stays blocked in every run but while T7 itself works
  (P18); a marker names the fault, what closes it and, if need be, the question it hangs on (P22);
  where Codex asked for more than a risk is worth, the smallest rule that closes it was taken (P37).
- **Assumption AB** (told to the author): "the office in-charge" in the staff note is the person staff
  ask when something goes wrong.
- **Six more faults of the app:** G199 to G204, none HIGH, none decided (`Phase 0.1 facts - Check of
  26-12-2026.md`, Section 7).
- **The staff note:** its statements were tried on version 1.8.0 with a pretend Outlook (33 planned
  ways a sending can end, and 550 random ones: following the note, nobody was emailed twice and nobody
  was left out without a word); four readers who knew only the note looked for lines that could be
  misread, and what was changed after the last of them only sharpens the words. **What the office
  in-charge answers when staff ask** (not in the note):
  - *Excel shows 001, tab 4 shows 1:* add a column `File Code` with `=IF(A2="","",TEXT(A2,"000"))` (A is
    the column of the codes; as many zeros as digits), save, Refresh, choose it as Identifier 1, Rescan,
    set the ticks again.
  - *A code also stands in other clients' file names (202 in 2026):* add a column with the sign that
    follows the code in the file names, `=IF(A2="","",A2&"_")`, and choose it as Identifier 1. It does not
    help where another code ends in the same digits (2101 beside 101): send to that client alone, from a
    folder that holds only their files.
  - *Wrong clients or wrong list, Cancel clicked:* do not resume. Copy Log; tick only those who should
    get the email and have no "Sent to" line; Start Sending.
  - *Some clients got a wrong letter or file before Cancel:* first let the others be finished (Resume
    Previous, then Retry), because any new start makes the app forget who is waiting. Only then tick those
    few, say in the subject that this is a correction, and Start Sending.
  - *The app closed while sending:* look into Outlook's Sent Items and Outbox, tick only the others,
    Start Sending; never Resume Previous. (Not tried in full.)
  - *The same clients fail again:* correct the address in Excel, Refresh, Clear Selection, tick only
    them, Start Sending.
  - *"Resume Failed" after a stop:* everybody had been tried. When the number on Retry … Failed is the
    number of clients marked "Failed" in the copied log, click it.
- **An incident:** at about noon a clean-up from outside emptied the PC's temporary folder, with this
  session's scratch files in it. Nothing in the project was touched; the lost files were rebuilt.
  Scratch work then moved to `C:\Apps-dev\_claude-scratch`, deleted at the end of this step.
- **No code changed; no test written; nothing pushed.**
- **Open:** the author's "next" (the two small files, then step .2, part A); whether a client code also
  stands inside another code, a year or a date in the file names; what the cells with the client codes
  hold (G144), with BH9; BH22; which repair comes second; the office-PC checks.

#### 26-12-2026 | Session 2 | Message 6
- **Discussed:** The author's word: "go ahead with the next step", in answer to the question whether to
  add the two small files, run the 82 tests with them, and let the test writer write the fence (step .2,
  part A).
- **Decided/Built:** `pytest.ini` and `requirements-dev.txt` added, taken word for word out of the plan
  (Section 6.2). The 82 existing tests passed under them in a throwaway copy with Outlook blocked, with no
  add-on of pytest loaded.
- **Step .2, part A, the fence** (the test writer; done 27-12-2026): `tests/support/` with `constants.py`,
  `fence.py`, `dialog_guard.py` and `small_copy.py`; `tests/conftest.py` changed;
  `tests/test_safety_net_fence.py`; the two tests that hung on timing corrected (plan, 10.13). 183 tests
  pass: the 82 existing ones and 101 new ones (55 checks with their variants). Each new check was
  seen red with a planted fault, 182 faults in all (`Phase 0.1 shown able to fail.md`). Spikes SP1 and
  SP2: yes to both. No dispute, no new fault of the app, no app file changed.
- **What the fence does:** a test run cannot touch the office's data folder, the real Outlook, another
  program or the screen. A test that tries it, or leaves a box unanswered, is red and says why; a run
  that stands still or dies says where.
- **An incident (26-12-2026, 15:03 to 15:06).** To imitate a busy PC a helper started sixty test programs
  at once. The PC's memory ran out, two of the author's other programs closed, and the helper's run was
  lost; the author was told. Its files were safe, and a new test writer finished from them. Since then at
  most about six test programs run at the same time (RESUME_CONTEXT, lesson 21). A smaller one: on
  27-12-2026, about 12:20, a trial very probably left a message box of Qt on the author's screen for some
  minutes. It touched nothing; checkers now never take the off-screen setting away.
- **How it was checked,** in four rounds, each by fresh checkers and each settled by the test writer (plan,
  16.4). *Five*, each from another side, found 45 points. Three were serious: a test file outside `tests/`
  runs without the fence; a test could take the stand-ins for Outlook away without notice; a program
  started by its path in a small copy found the PC's own pywin32. Of the 39 points about the tests 33 were
  repaired, 2 in part, and 4 left with a reason; for the others the coder corrected the plan's own
  sentences (Sections 5, 7, 8, 10, 13 and 15). *Three more* looked at the repaired fence and found 16
  smaller points, 14 of them about the tests: 11 repaired, 3 named among the limits. *Three others* rebuilt
  50 of the points on the old and on the finished version: 45 held, five held but for one case each. These
  five and seven minor ones (points 62 to 73) were settled too: 8 repaired, 2 in part, 2 named among the
  limits. *Two more* looked at these repairs alone. Nothing was serious, but several had opened something
  new (points 74 to 84): five were taken back wholly or in part, 9 of the 11 points repaired, 2 named among
  the limits. *Two last ones* looked at what this had changed: 9 of the 11 hold, two but for single cases.
  They left 13 small points (85 to 97). None lets a test reach anything real, so part A was not opened again:
  the points stand in the plan (16.6), and part B begins with them. One, a sentence of the plan about part B,
  is corrected already.
- **P-flags** P38 to P44 (plan, Section 5): the guard for other programs lies beneath every way Python has
  to start one; the records of the fence are emptied only by looking at them, and nothing that becomes of
  a test hides a finding (no test may expect to fail); a run that is cut short is red and says why; nothing
  is left between two tests, such as a copied text, a window or another current folder;
  `OPENBLAS_NUM_THREADS=1`, and no more than about six test programs at once; the Qt application of the
  run is made before the app is loaded, as in `main.py`; a sending run or other worker that a test has left at
  work gets up to 5 seconds, and what comes of it counts for that test.
- **Assumptions** (technical; they stand unless the author objects):
  - **AC.** Neither pytest nor the app's libraries start another program during a test run, and nobody
    starts one through Qt's `QProcess` or by a call straight into Windows. None did when a whole run was
    watched, and the app's code holds no such call.
  - **AD.** The fence is loaded before anything moves the app's setting for its data folder.
  - **AE.** The practice window (part E) makes its Qt application before it asks for its fence, as `main.py`
    makes one before it builds the window.
  - **AF.** A sending run, or another worker thread, is started by its own `start()`, as everywhere in the
    app; the fence does not see one that a test starts in another way.
- **Found on the way:** Windows itself now and then refuses a save of the progress file, so G71 can happen
  without another fault (`Phase 0.1 facts - Check of 26-12-2026.md`, Section 8). Carried into the plan of 1.3.
- **Open:** the author's word for part B; and a yes or no to one small file, `conftest.py`, at the top of
  the project: it refuses a test run that asks for a file outside `tests/`, where there is no fence
  (plan, 16.5). It is a new file, so only the author can allow it (Standard 1).

#### 26-12-2026 | Session 2 | Message 7
- **Discussed:** The author, while part A was being made: "what is the next step? I am confused!"
- **Decided/Built:** Nothing had to be decided. Claude said where the work stands, what comes next and
  what is needed from the author: nothing for part A, and two looks into Excel before the staff note is
  handed out. From now on every report begins with these three things, in short plain sentences; the
  technical detail stays in the documents.

#### 27-12-2026 | Session 2 | Message 8
- **Discussed:** The author: "Continue from where you left off."
- **Decided/Built:** Part A finished as said under Message 6: its last repairs settled and looked at once
  more, the files brought into the second working copy, the whole suite run there (183 passed), the records
  brought up to date. Nothing new had to be decided.
- **GitHub:** `adopt-toolkit` was pushed on 27-12-2026 at 17:36, up to commit 1e93f67 (not by Claude).
- **Scratch work:** of `C:\Apps-dev\_claude-scratch` only what part B needs is kept (plan, 16.6).
- **Open:** as under Message 6.

#### 27-12-2026 | Session 2 | Message 9
- **Discussed:** The author's answer to the two questions at the end of part A (may part B begin; may the
  small file `conftest.py` be added at the top of the project): "go ahead / I am keeping the laptop on and
  going to sleep". A few minutes later: "keep running the phases... / If anything needs my attention, i will
  ask in the morning... / good night".
- **Decided/Built:** (numbers continue)
  51. **The file `conftest.py` at the top of the project is allowed (author, 27-12-2026)** (plan of 0.1,
      16.5): it refuses a test run that asks for a file outside `tests/`.
  52. **No stop between the steps for now (author, 27-12-2026).** Claude goes on from part to part and from
      step to step of 0.1 without waiting for a "next". Each still ends with a commit, its status lines and
      its entry here. Claude's reading of it, told to the author: what only the author can decide or do
      waits for the morning, that is, a question about what the app does with client work, T7 and the sitting
      of .9, the second review (.7b), a push and a release; and no file of the app is changed in 0.1 anyway.
- **GitHub:** the author pushed the branch on 27-12-2026 at 22:22; `origin/adopt-toolkit` then stood at
  commit c069714, the last of part A.
- **Open:** two looks into Excel before the staff note is handed out (a code shown as 001; a code inside
  another code, a year or a date); whether "the office in-charge" is right (Assumption AB); BH9, BH22; which
  repair comes second; the office-PC checks.

#### 28-12-2026 | Session 2 | After Message 9: the beginning of part B
- **Discussed:** nothing; the author sleeps, and Claude goes on as Decided 52 says.
- **Built (the test writer):** the file `conftest.py` at the top of the project, word for word as the author allowed
  it (plan of 0.1, 16.5), and the 13 small points that the last look at part A had left (16.6). Each point was made to
  happen first. Eleven are repaired; one was a sentence of the plan and stood right already; one is left as it is, with
  its reason and a limit written down. One more was found on the way (point 98) and repaired. Three new checks, 104 with
  their variants for the whole fence; with the 82 existing tests 186 pass. All 202 planted faults were seen again in
  the finished code. No dispute, no new fault of the app, no app file changed.
- **P-flags** (plan, Section 5): P39 and P44 changed (the records are looked at five times for each test; a sending run
  that a test has left at work gets half a second, then up to 5 seconds more, and one that needs more than the half
  second is told). **P45**, new: when a person stops a run, the fence waits for nobody and tells nothing of the test
  that was interrupted.
- **Assumption AG** (technical; it stands unless the author objects): a worker thread whose work is done comes to its
  end within half a second, also on a busy PC. No right test has needed more when it was tried on one busy processor.
- **Open:** a fresh look at these changes, together with the helpers of part B.

#### 28-12-2026 | Session 2 | After Message 9: the helpers of part B
- **Built (another test writer):** `tests/support/hold.py`, `fake_outlook.py`, `dummy_office.py` and `app_harness.py`,
  the fixtures `outlook`, `office` and `app`, and `tests/test_safety_net_support.py`: 54 checks, 140 with their
  variants. In the whole suite 326 tests pass: the 82 existing ones, 104 of the fence, 140 of the helpers. 162 planted
  faults, each planted twice. Spike SP5: yes. No dispute, no new fault of the app, no app file changed.
- **What this is, in plain words:** a pretend Outlook that writes down every email the app hands it and can refuse or hold
  one; a made-up office with made-up clients and files; and a driver that uses the real window as a person does.
- **P-flags** (plan, Section 5; the rulings stand in 16.7): **P46**, a worker of a window that has ended is turned away
  wherever it asks next; **P47**, the driver lets the window's timer for the letter fire at once in the place of waiting.
- **Assumption AH** (technical; it stands unless the author objects), four small ones of the helpers: the window's own
  thread is the main thread of the program; the letter is read as plain text in that thread; the app never looks into a
  file it attaches, so the made-up files need not be real documents; whether a worker has ended is asked by Qt's
  `isRunning()`.
- **The two writers' files were joined by the coder line by line**; where both had added something at the same spot both
  texts stay, one after the other.
- **Open:** a fresh look at the helpers and at the last repairs of the fence (four checkers); the checks of 10.4 to
  10.11 (seven test writers, side by side).

#### 28-12-2026 | Session 2 | After Message 9: the checks of parts B to E
- **Built (seven test writers, side by side, each with a clean slate and a copy of its own):** the checks of the plan's
  Sections 10.4 to 10.11, "Cancel during the pause" and "a save cut off half-way" of 10.13, T7, and the practice window with
  its two start files. All 213 rows of these sections stand, and 70 checks more where sound behaviour or a known fault stood
  under no row: 468 with their variants. With what was there 794 tests pass and 1 is skipped: T7, which nobody but the author
  runs. Each check was seen red with a planted fault (the evidence file). The two spikes that were left, SP3 and SP4: yes.
- **The golden emails, first working-out:** 20 entries, worked out from the rules in words before the app was asked; the app
  agreed in all 180 values. The second working-out was made in the evening of 27-12-2026 by another sub-agent, which had seen
  only the four texts the plan names; its answer is sealed and compared at step .3.
- **No dispute; no question for the author that is needed now.** Two questions for later stand where they will be asked: the
  other half of G40 (1.1, question 2) and a number that is typed into "Data starts at" but never applied (Change 11).
- **Five new faults of the app,** written down and not repaired: G205 (MEDIUM), G206 to G209 (LOW)
  (`Phase 0.1 facts - Check of 26-12-2026.md`, Section 9).
- **What it means for the plans of the repairs** stands in the plan of 0.1, Section 15, and in the Build Plan, 1.1, questions 2
  and 3. The most important: Retry Failed and Send Test Email First do not wait for the reading of the client folder either.
- **How the parts were joined:** the coder joined the files line by line, gave the new faults their final numbers (the writers
  had worked with numbers for the time being) and put the writers' records behind each other (plan, 16.9 to 16.15). No other
  word of a test was changed.
- **Four fresh checkers looked at the helpers and at the last repairs of the fence:** 46 points (99 to 144), two of which must be
  repaired: the pretend Outlook answers a worker that has forgotten a step the real one insists on, a fault the app has had
  before; and a run whose test computes without end does not end at its time limit. Two test writers are settling them.
- **Assumptions** (technical; they stand unless the author objects), one for each file that has some:
  - **AI.** Nobody sets the PC's clock back during a run of the tests; the checks run on Windows, with Python 3.13 or later.
  - **AJ.** Whatever the app will one day say about a save that fails holds "save", "saved" or "saving".
  - **AK.** For Windows it is the same whether another program or this one holds a file open; the temporary folder lies on a
    disk like that of every Windows PC (NTFS), and a test's folder there has a path of at most 238 characters.
  - **AL.** The app makes an email by one single way (`CreateItem`), as today; whoever changes that changes T7's guard with it.
- **Open:** seven fresh checkers go through the new checks row by row; their points and what is left of the 46 are settled; then
  every planted fault is planted once more in the finished files.

#### 28-12-2026 | Session 2 | Message 10
- **Discussed:** The author, back in the morning: "what's the status? I saw that we haven't got any forward from last
  night... Hope we aren't over-engineering things". Claude: the app has not changed, because 0.1 only builds the safety net;
  the net was finished at about 4:15; and yes, towards the end it was too much: the checks are twice as long as the app, and
  Claude had just set six helpers on 93 points of which five matter. Claude stopped that round before it had changed a file.
- **Done in the night, after the checks were written:** seven fresh checkers went through them and four through the helpers
  and the fence (plan of 0.1, 16.8 and 16.16). No check is green for nothing. Two test writers settled the 46 points about the
  helpers; the most important: the pretend Outlook now refuses a worker that has forgotten a step the real one insists on, and a
  run whose test computes without end is ended by its time limit. The two had worked in the same files at the same time; the
  coder joined them line by line, and no word was made up.
- **Settled in the morning, by one test writer:** the five points that matter and three small ones (16.16). 852 tests pass, 1 is
  skipped (T7). The other 68 are listed in `Phase 0.1 points left open.md`, sorted by the repair that needs them. What the
  plans of 1.1 to 1.3 must bring themselves stands in the plan of 0.1, Section 15.
- **Open:** the answer to: one pass by Codex in the place of two?

#### 28-12-2026 | Session 2 | Message 11
- **Discussed:** "okay shorten it. but use GPT 6.3 Astra at Ultra mode or the highest mode available".
- **Decided:** (numbers continue)
  53. **Lean (author, 28-12-2026).** For 0.1, whose app files do not change, Codex makes one pass in the place of steps .5 and .6:
      a review and at most ten new checks; no second review (.7b). For the real repairs both steps stay as they are. Claude's own
      reading, told to the author: no more rounds of checkers beyond the nine steps.
  54. **Codex on GPT-6.3-Astra at Ultra (author, 28-12-2026)** for this pass. The author's Codex settings name GPT-6.2-Astra at
      Ultra; Claude asks for 6.3 in this one job and leaves the settings alone. So the rule "never pass `--model`" (CLAUDE.md,
      *Roles*) has this one exception, at the author's word. Whether 6.3 becomes the standard is the author's to say.

#### 28-12-2026 | Session 2 | After Message 11: step .3, the gate
- **Built:** nothing; step .3 of 0.1 changes no app file. On commit 3b55063, in a clean copy, the whole suite ran three times in a
  row: each time 852 passed and 1 skipped (T7), nothing new, gone or changed. The run beside a made-up data folder refused with
  exit code 4 and left that folder as it was (`Phase 0.1 fence proof.md`).
- **The golden emails:** the first working-out, the second one (made by another helper from four texts alone, and sealed until
  now) and the app agree in all 180 values. 22 of them no rule in words settles; there today's behaviour is written down
  (`Phase 0.1 golden re-count.md`, with the second helper's script beside it).
- **Step .4 is skipped:** no dispute.
- **Codex** began its one pass (Decided 53) on a clean copy of the same commit. Its own session log names `gpt-6.3-astra` and
  `ultra` (Decided 54).

#### 28-12-2026 | Session 2 | After Message 11: Codex's one pass and the answers (steps .5 to .8)
- **Codex** needed 15 minutes; its four session logs all name `gpt-6.3-astra` at `ultra`. Its verdict: 0.1 may go to the author's
  sitting once two blocking points are settled. Report and answers: `Phase 0.1 Codex code review.md`.
- **The eight findings, in plain words:** after an unusual step inside a test a later one could have reached the real Outlook; the
  practice window's "Start afresh" could have emptied a wrong folder if somebody had put a link in the place of its own; a run
  inside a program with a window of its own could have drawn on the screen; the made-up office could have been told to write
  outside its folder; seven checks looked for too little in a report; T7's lock was looked at only after the connection; some checks
  did not tell "shown" from "sent"; and the practice window's list could stand on "…". All are repaired by the test writer (the one
  about sending where it holds: "sent twice" was seen before too).
- **The eight new checks** all show what version 1.8.0 does today. Neither of the two that spoke of a new fault is one.
- **One more question for the author,** kept for 1.1: a document that is saved again under its name during a run goes out to those
  who are still waiting, and nothing says so. Should that stay? (Recommended: yes.)
- 865 tests pass, 1 is skipped (T7). No app file changed.
- **The independent checker of step .7** rebuilt the eight cases on the old and the new state: none happens any more. For the
  one about reports it found a rest, which the test writer closed with one line (`Phase 0.1 Codex code review.md`, at its end).
- **Open:** .9: the runs of the gate once more, and the author's sitting.

#### 28-12-2026 | Session 2 | Message 12
- **Discussed:** The author, in the evening, at the sitting: "I am not able to do the Part 2 test..." (the practice window).
  The window had started and connected (its own log, 21:29 to 21:35), but no list was ever loaded. The mistake was Claude's:
  the instruction said "Load one of the lists it offers", and the window offers none. The made-up lists lie in the practice
  folder; tab 4 even has a box "Select Saved List", which is empty there.
- **Done:** Claude went through the right way click by click, on a second, invisible Windows desktop, from the state the
  author's window had left and with the real file window: Profile, Load Profile..., `audit.json`, Yes, OK; tab 6, Start Sending,
  Yes: five emails `sent`; then a tick at Indus Mills in the small window and Start Sending again: 4 sent, 1 failed, `refused`
  in the list. These steps went to the author.
- **The runs of the gate for .9** were made on commit a874af2: three times 865 passed and 1 skipped (T7), nothing new, gone or
  changed; the run beside a made-up data folder refused with exit code 4 (`Phase 0.1 fence proof.md`).
- **Kept for 1.1:** a button in the small window that loads the made-up list, letter and files with one click, because the
  sittings of 1.1 to 1.3 use this window too (point 238 of `Phase 0.1 points left open.md`).
- **Open:** the author's word about T7 (the four things in the email) and about the practice window; then the close of 0.1.

#### 28-12-2026 | Session 2 | Message 13
- **Discussed:** The author, at the end of the sitting: "both parts worked, nothing odd, go ahead". Claude had asked about the four
  things in the email (the mailbox, nobody@example.com, the blue square, the attached file) and takes this as a yes to all four.
- **Decided/Built:** Sub-phase 0.1 is closed; the session entry stands below. "Go ahead" is also the author's word for 1.1.
- **Open:** the questions of 1.1, one at a time.

### Session entry (written at 0.1.9 Close, 28-12-2026)
- **Built:** a safety net, and nothing in the app. The fence (a test run cannot touch the office's data folder, the real Outlook,
  another program or the screen); a pretend Outlook, a made-up office and a driver that uses the real window as a person does; the
  checks of the whole app as version 1.8.0 behaves, faults included; the golden emails; T7; the practice window; `pytest.ini`,
  `requirements-dev.txt` and the `conftest.py` at the top of the project.
- **The exit gate** (plan of 0.1, Section 14), point by point:
  1. three whole runs in a row on commit a874af2: each 865 passed, 1 skipped (T7); the 82 tests of version 1.8.0 are among them;
  2. the decoy proof and the check of a fence with a hole are green; the run beside a made-up data folder refused, exit code 4, and
     left the folder as it was; 3. nothing was left behind in the copy (points 1 to 3: `Phase 0.1 fence proof.md`);
  4. each of the 424 new check functions has its line in `Phase 0.1 shown able to fail.md` (compared by a script);
  5. both workings-out of the golden emails and the app agree in all 180 values (`Phase 0.1 golden re-count.md`);
  6. the list of the marked checks is saved in `Phase 0.1 marked checks.md`; its numbers stand below;
  7. each contract C1 to C14 has its check (plan of 0.1, 10.12; every name in that table exists);
  8. no file of the app differs from version 1.8.0, and nothing lies there that git does not know;
  9. the sitting, 28-12-2026: T7 at 21:25, with Outlook open. The four things (mailbox, address, blue square, attached file) were as they
     should be, and the steps, the last of which is to close the email without sending it, were followed: so Claude reads the
     author's answer (Message 13). The practice window at 22:05: five emails `sent`, then four `sent` and one refused, as its own
     log says too;
  10. nothing was released; the version is 1.8.0.
- **Decisions:** Decided 44 to 54.
- **P-flags:** P1 and P2 (Message 2), P3 to P47 (plan of 0.1, Section 5).
- **Assumptions:** AA to AL.
- **Disputes:** none.
- **Break-it tests and code review:** one pass by Codex in the place of both (Decided 53 and 54): 8 findings, 2 of them blocking, all
  settled; 8 new checks, all green; an independent checker rebuilt the eight cases. **Adversarial review:** declined.
- **New faults of the app,** written down and not repaired: G199 to G209 (`Phase 0.1 facts - Check of 26-12-2026.md`, Sections 7 and 9).
- **Superseded:** Fable 5.2 as Claude's model (Decided 35, by Decided 48); steps .5 and .6 as two passes, for 0.1 alone (Decided 53).
- **The marked checks, by what closes them:**

  | Closed by | Lines | Faults |
  |---|---|---|
  | 1.1 | 53 | G2, G3, G10, G40, G43, G46, G47, G48, G65, G70, G73, G78, G103, G145, G146, G160, G206 |
  | 1.2 | 40 | G1, G5, G7, G10, G44, G45, G74, G75, G76, G116, G129, G143, G145 |
  | 1.3 | 12 | G71, G201 |
  | Change 2 | 4 | G19, G55, G58 |
  | Change 3 | 7 | G4, G61 |
  | Change 4 | 9 | G7, G22, G77, G97 |
  | Change 5 | 5 | G31, G52, G68 |
  | Change 6 | 3 | G32 |
  | Change 7 | 5 | G6, G89 |
  | Change 8 | 8 | G7, G103, G104, G200, G205 |
  | Change 9 | 3 | G24, G36, G112 |
  | Change 10 | 2 | G26, G67 |
  | Change 11 | 19 | G23, G49, G53, G54, G81 |
  | Change 12 | 4 | G42 |
  | decided (your answer BH… says how; no change of the Brief builds it yet) | 20 | G56, G57, G59, G69, G84, G93, G105, G106, G110 |
  | accepted (you have accepted it (G11, G20)) | 4 | G11, G20 |
  | not decided (nothing is decided yet) | 88 | G8, G9, G12, G14, G15, G16, G17, G21, G24, G25, G27, G28, G29, G33, G41, G50, G55, G60, G62, G63, G64, G66, G82, G83, G86, G90, G91, G96, G97, G98, G102, G109, G115, G118, G130, G144, G147, G148, G149, G152, G154, G155, G159, G161, G162, G164, G177, G178, G179, G181, G202, G203, G207, G209 |

- **Open items, carried forward:** what 1.1, 1.2, 1.3 and the Changes must know (plan of 0.1, Section 15); the 69 points of `Phase 0.1
  points left open.md`; P2, to be settled by the plan of 1.1 before any app file changes; office-PC check 1, after 1.1; the author's
  two looks into Excel before the staff note is handed out; BH9 and BH22; which repair comes second; whether GPT-6.3-Astra becomes the
  standard in the author's Codex settings; the push to GitHub, with the author's own button.
- **Status:** 865 passed, 1 skipped · version 1.8.0, unchanged.

---

## Session 3 — Sub-phase 1.1 Safe buttons — 28-12-2026

### Step status

- 28-12-2026 | 1.1.1 Plan + plan check | in progress | The twelve questions are answered (Decided 55 to 66); the words for the screen
  come next, then the plan and Codex's check of it.
- 02-01-2027 | 1.1.1 Plan + plan check | done | The words are approved (Decided 68); the plan is written, tried once in a throwaway copy,
  checked by Codex (19 points, 8 blocking; all settled but one that is left on purpose: G62) and approved for tests. No app file changed.
- 02-01-2027 | 1.1.2 Tests first | done | Six test writers wrote 86 new checks in five files (273 with their variants) and 18 proofs of the helpers;
  24 older checks hold a new rule, 39 are gone because a new one says more. The whole suite on the app as it is: 802 passed, 325 failed, 1 skipped of
  1128, each red one only because 1.1 is not built yet. Evidence: `Phase 1.1 shown able to fail.md`. No app file changed.
- 02-01-2027 | 1.1.3 Code | in progress | .3a, the code, is written in the locked order, each file's checks green before the next. The whole suite: 1124 passed,
  3 failed, 1 skipped of 1128; the three are one dispute (D1, `Phase 1.1 test disputes.md`). Still to do, .3b: the faults of the evidence file are planted in the
  finished code.
- 02-01-2027 | 1.1.3 Code | done | .3b: 230 faults were planted one at a time in throwaway copies of the finished code; each one that its check
  should see was seen (`Phase 1.1 shown able to fail.md`). Three small flaws came to light and are repaired, each with a check (`tests/test_regressions_1_1.py`).
- 02-01-2027 | 1.1.4 Disputes | done | One dispute (D1), ruled by the test writer: the check was wrong in its last line, the code stays. After a Resume in which nobody
  fails, a client whose email had failed before it stays behind *Retry Failed* (BH1). The whole suite: 1134 passed, 1 skipped of 1135.
- 02-01-2027 | 1.1.5 Break-it tests | done | Codex wrote 14 checks (`tests/test_breakit_1_1_client_mail.py`); 10 failed: eight real defects, two of them serious, and two
  cases on which the plan is silent. Report word for word, with each failure sorted: `Phase 1.1 Codex break-it checks.md`.
- 02-01-2027 | 1.1.6 Fixes + code review | done | All ten are repaired (P66, P67). Codex's review of all code of 1.1 (`Phase 1.1 Codex code review.md`): nine findings, two of
  them blocking: an answer of Outlook during the last log line of a forced end was lost, and *New Session* while a workbook is being read could end the program.
- 02-01-2027 | 1.1.7 Answers | done | Seven findings are repaired, each with a check that was red first (P68, P69); one went to the test writer, one is left with its
  reason. An independent checker rebuilt all nineteen points on the old and the new code: every repair holds. Its "random person" used the app in 575 sittings: no email
  twice, no wrong letter or file, nobody lost, no crash. Four tiny points of it are repaired; G210 and a second face of G98 are noted for later.
- 02-01-2027 | 1.1.8 Settle | done | The test writer made the check of finding 8 stronger, held the new words, and gave P68 a check it did not have; 36 planted faults,
  each noticed. The whole suite: 1185 passed, 1 skipped of 1186. Next: the question to the author whether a second review by Codex is wanted (.7b).
- 02-01-2027 | 1.1.9 Close | in progress | The version is raised to 1.9.0 and `CHANGELOG.md` has its entry, so that the author sees the new number in the sitting. The coder has gone through
  every step of the sitting with real windows on an invisible desktop. Waiting for the author: a second review (.7b), and the sitting.
  Meanwhile, tests and documents only: three checks for rules that no check had held (the coder's own sweep), and a line for each of the coder's checks in the evidence file.
- 02-01-2027 | 1.1.9 Close | done, but for the author's yes | No second review (Decided 70). The sitting is done, by Claude on the author's own screen and at the author's
  word (Decided 71): every step went as planned. The nine points of the gate are met (plan of 1.1, Section 17): 1188 passed, 1 skipped of 1189, three times, side by side in
  three clean copies. The staff note for version 1.9.0 is written and tried. Waiting for the author's yes.
- 02-01-2027 | 1.1 closed | done | The author's yes: "yes, close it and bring 1.9.0 into my project folder". The project folder is moved forward to version 1.9.0.

### Exchanges

#### 28-12-2026 | Session 3 | Message 1
- **Discussed:** The questions of 1.1, asked one at a time on question cards: those of the Build Plan, and three that the check of
  26-12-2026 and the checks of 0.1 had added. The author took the recommended answer to each.
- **Decided:** (numbers continue; in the Brief they are Q26 to Q37)
  55. **Another list during a run (Q26):** New Session, Load Profile, another Excel file and another worksheet are held back until the
      run has ended, with a short message.
  56. **Corrections during a run (Q27; G160):** one line on tabs 1 to 5 says that this run does not use them, and how to correct it.
      Nothing is locked.
  57. **A document saved again during a run (Q28):** it goes out as it is then, as today.
  58. **One thing at a time on tab 6 (Q29; G40, G103, G206):** during a run only Cancel can be clicked; while a test email is going out
      Start Sending, Resume Previous and Retry Failed wait.
  59. **The client folder (Q30; G65, G14, G50):** the four send buttons wait until it has been read to the end, and nothing that was
      looked up during a reading is remembered.
  60. **The Universal BCC box (Q31; G4, G61):** it is read at the click, now, with 1.1. Preview's CC and BCC stay in Change 3.
  61. **Closing during a run (Q32; G10):** the email in hand is finished and noted first, then the app closes.
  62. **The session cannot be saved when a run starts (Q33):** the run does not start, and the app says why.
  63. **Clients whose emails failed, and another list is opened (Q34):** the app says how many have no email yet, and asks first.
  64. **Another worksheet (Q35)** counts as another list; a Refresh of the same sheet keeps everything.
  65. **After Load Profile (Q36)** the app goes back to tab 1.
  66. **The question before a Preview-mode run (Q37)** says that emails sent by hand from Outlook's windows are not noted.
  67. **The pace of 1.1:** "Go on, with three stops". Claude goes on from step to step without a "next" and stops for what only the
      author can decide: the words on the screen, whether a second Codex review is wanted (.7b), and the sitting at the end. Decided
      52 had covered 0.1 only. Claude's promise with it: nothing reaches the office or the author's usual project folder without them.
- **Kept as today, and told to the author:** with Preview mode ticked, Resume Previous and Retry Failed also only open their emails.
- **P-flag P48** (settles P2, which the plan of 0.1 had handed on): as long as only documents and tests change, the project folder is moved
  forward after every commit, as before. From the first change of an app file until the author's yes at the close of 1.1 it stays where
  it is, and its CLAUDE.md says that the current documents stand in the second working copy. So no code that nobody has reviewed lies
  beside the real data and the real Outlook. The commits themselves lie in the same history, which OneDrive keeps.
- **The consistency critic of the close of 0.1** (step .9) found ten contradictions, all real, all corrected: the pace of 1.1 (now
  Decided 67); office-PC check 1 comes after 1.1; where the faults G2, G3 and G43 stand in full; what the closing entry says about the four things
  of T7; a time in the proof of the fence; 66 new points, not 61; which questions hold two points; ten marked checks of G71, not nine;
  what a run leaves in the temporary folder; two rows of the open points that were settled already.
- **Open:** the words for the screen, for the author's yes; then the plan.

#### 02-01-2027 | Session 3 | Message 2
- **Discussed:** The author, about the list of 17 messages: "What answers do you want from me for this?" Claude: only one, whether the
  wording is fine. Claude also corrected a sentence of its own: on 28-12-2026 it had said that it goes on with the plan meanwhile, and
  did not; its work had stopped with that message. Then, about Codex, the author: "6.3".
- **Decided:** (numbers continue)
  68. **The words for the screen (author, 02-01-2027):** all 17 as proposed; they stand word for word in the plan of 1.1, Section 7.1.
  69. **Codex on GPT-6.3-Astra at Ultra for 1.1 as well (author, 02-01-2027: "6.3").** The author's Codex settings still name
      GPT-6.2-Astra at Ultra, and Claude leaves them alone: it asks for 6.3 in each job. So this exception to "never pass `--model`"
      (CLAUDE.md, *Roles*) stands for 1.1 too.
- **The plan** (`Phase 1.1 Plan - Safe buttons.md`) was tried once in a throwaway copy before it was written down: with the repair
  built roughly, 777 of the 865 checks stayed green, and each of the 88 that turned red is one the plan replaces or changes. Closing the
  real window during a run was tried on an invisible desktop: the program ends cleanly, also when Outlook does not answer.
- **P-flags** P49 to P59 (the plan, Section 5). Those with the most weight: what counts as another list (P50); closing waits without
  freezing the window, at most 30 seconds (P51); one reading of a client folder counts as a whole (P52).
- **Assumptions** (they stand unless the author objects; told to them):
  - **AM.** Two more faults of the same kind are closed in the same lines: another folder chosen while one is being read (G63), and New Session
    during a reading (G64). Question Q30 had named only the Rescan and the profile.
  - **AN.** Words that follow from the approved ones (one email instead of several, a run in Preview mode, a cancelled one) are not asked about one by
    one; the author sees them in the practice window (the plan, Section 7.2).
- **Codex's check of the plan** (GPT-6.3-Astra at Ultra, seen in its session log): 19 points, 8 of them blocking; report word for word in
  `Phase 1.1 Codex plan check.md`, answers in the plan, Section 15. The weightiest: *File › Save Session* during a run would have put another
  campaign in the place of the one being sent (now message 11, **P60**); and closing after 30 seconds could have cut off the noting down of an
  email that had just gone. **P61:** a thread that is only just ending is waited for. P54 is withdrawn.
- **Left on purpose:** G62. What somebody types in the HTML view of the letter counts only after *Hide HTML*, as today. It is an older fault of the
  letter box that nobody has decided yet.
- **Open:** nothing for the author. Next: .2, the checks, before any code.

#### 02-01-2027 | Session 3 | Step .2, the checks
- **Who and how:** six sub-agents on Opus 5.6 (seen in each transcript), none of them told about the coder's trials: one for the helpers, four side by side
  for the files, one who joined them and looked for gaps with 148 small planted faults. None failed.
- **Rulings with weight** (all of them in the evidence file and in the plan, Section 15.1):
  - *Whom Retry reaches:* the last real run is the run together with the Resumes that went on with it. A client whose email failed before a Resume stays
    behind Retry, also when this client was not ticked at that Resume.
  - *The names the checks hold on to* stand in the plan, Section 8.9. Changing one is a dispute, not a choice of the coder.
  - *The golden emails* stand in `tests/golden/emails.json` now (until then `emails_v1_8_0.json`). Only the BCC of the campaign `and` is different: the
    Universal BCC as it stands at the click (C18).
- **13 places of the plan** were wrong, unclear or silent; all are corrected. None was a question for the author.
- **A slip without harm:** a failed command of one test writer once started the test program in the author's own project folder. The fence refused it at
  once. The coder looked: nothing there was written, and the data folder is as it was.
- **Open:** nothing for the author. Next: .3, the code. From its first commit on the project folder stays where it is (P48).

#### 02-01-2027 | Session 3 | Message 3
- **Discussed:** The author's two answers: "1. Your call" (is a second review by Codex wanted?) and "2. Take access of my computer and do the testing as you
  expect me to do" (the sitting).
- **Decided:** (numbers continue)
  70. **No second review by Codex for 1.1 (.7b).** The author left it to Claude; Claude had advised against it. The first review is answered point by point, an
      independent checker has rebuilt every repair, the test writer has settled the rest, and a made-up person who clicks at random found nothing in 575
      sittings. The author wants it lean (Decided 53).
  71. **The sitting of 1.1 was done by Claude, on the author's computer, at the author's word.** The author has not gone through the steps in person; they were
      sent one picture with the new messages as they stood on their screen, and can open the practice window at any time.
- **How:** the practice window was started by its own file, `tests\manual\Practice Window.bat` of the second working copy, with made-up clients and the pretend
  Outlook. Real mouse clicks; only windows of the practice program were clicked and photographed. Nothing else on the computer was opened or changed.
- **What was seen (15:37 to 15:41), each message word for word as approved:** Start asks; during the run only Cancel can be clicked, the other tabs say that changes do not
  reach the run, the time left is right; Cancel, then Resume ("Sent so far: 1 of 5", four emails); Preview mode ("5 emails were opened in Outlook. Nothing was sent.");
  one email fails, Load Profile names that client and asks, Retry sends it; closing the app during a run finishes the email in hand, and the program ends; opened again,
  Restore and Resume send the other four, nobody twice; without a run the app closes without a question.
- **A slip of Claude's own script** in the seventh step: it had ticked no client to fail, so all five emails "went" to the pretend Outlook; the step was done again. The app
  did nothing wrong.
- **Small things seen, all older than 1.1,** left for later: "Completed" after a Cancel (G116, 1.2); "Recipients: 0 selected" in the restore question although the ticks come back
  (G21); "Successfully sent 1 emails!"; "10 seconds" cut off in the box for the delay (like G117).

#### 02-01-2027 | Session 3 | The close of 1.1
- **Built (version 1.9.0):** *Resume Previous* and *Retry Failed* ask first; every button sends what is on the screen at the click, the Universal BCC included, and waits until the
  list and the client folder have been read; one thing goes out at a time; the session is saved before a run begins; Preview mode never counts as sent and never says so; closing during a
  run finishes and notes the email in hand; before another list, a profile or a new session the app says whose email failed, and asks (closing the app or a new *Start Sending* still forgets them: G75, 1.2). New file: `ui/send_texts.py`. Changed: `config.py`,
  `core/attachment_matcher.py`, `core/outlook_sender.py`, `ui/components/progress_log.py`, `ui/main_window.py`, `ui/tab_attachments.py`, `ui/tab_excel.py`, `ui/tab_send.py`,
  `CHANGELOG.md`. No saved file has another form.
- **Closed:** G2, G3, G43, G46, G47, G48, G70, G73, G78; by the answers of 28-12-2026 also G4 (the box; Preview still does not show CC and BCC), G10, G14, G40, G50, G61, G65, G103 (during a run; the rest is Change 8), G160, G206; and with them
  G63, G64, G146, G181 and the Preview-mode case of G145.
- **Decisions:** 55 to 71. **P-flags:** P48 to P71 (plan, Sections 5 and 16, and below; P54 withdrawn). **Assumptions:** AM, AN.
- **Dispute:** one (D1): the check was wrong in its last line. **Break-it checks:** 14 by Codex, 10 of them red, all repaired. **Review:** nine findings, two blocking: seven repaired, one
  handed to the test writer, one left with its reason. **Adversarial review:** none (Decided 70).
- **The staff note for 1.9.0** (`Staff note - sending client emails (version 1.9.0).docx`, one page, 19 points; the other note stays right as long as the office has 1.8.0). Its first version was corrected by others:
  - The consistency critic: every new run empties the list on tab 6. So *Copy Log* has to come before each click on *Resume Previous* and *Retry*, not only before the app is closed: else the copied text names one of
    three failed clients (tried both ways).
  - A reader with the code beside it: **rows added, deleted or sorted in Excel** before *Resume Previous* or *Retry* bring the email to the wrong clients (G1, until 1.2), and nothing on the page forbade it; **a next letter begun during a run**
    goes to those who are still waiting, because both buttons now send what is on the screen; after *Browse* letter and files of the last campaign are still there; a campaign that has gone out stands there as "Ready"
    the next day (G165); "sent" means handed to Outlook, so the Outbox has to be empty (G8). All five are on the page now.
  - Because 1.9.0 lets people close the app during a run, and every open window of the app saves its own list over the one saved session, the page is stricter than the first one in one thing: **only one person has the app open at
    a time** (until Change 9), not only "sends".
  - Two readers who knew only the page, and after the last rewriting two fresh ones, said for 26 and 27 situations what they would do; what they could misread is worded anew.
- **Tried on the app:** a made-up person who does what the page says, and nothing else, went through 240 stories with 1111 runs, while the pretend Outlook refused emails, runs were cancelled, closed, cut off or died, the app was
  closed between two runs, and clients lost their tick. Nobody was emailed twice, nobody was left out, and every email carried the letter of its click and that client's own file. Counter-checks: whoever clicks *Retry* before *Resume
  Previous* goes wrong in 14 of 40 stories, and whoever says Yes to an "Attention" in 5 of 40.
- **What the office in-charge answers with 1.9.0** (the other answers stay as under Session 2, Message 5; they, too, go by the texts that staff copy before each click):
  - *The app ended by itself, or was closed although Outlook had not finished:* open it, Restore, click *Resume Previous*. One client is in doubt: the one named first behind "Next" in its question. Look for
    their email in Outlook's Sent Items and Outbox. **Not there:** Yes. **There, and others are still waiting:** No; take this client's tick off (tab 4) and click *Resume Previous* again at once; "Attention" is right this
    time, so Yes. **There, and nobody else is waiting:** No, and leave that button alone; it goes away with the next *Start Sending*. Is somebody left who failed before (Notepad, Sent Items)? Tick only these, *Start
    Sending*. (Do not close the app in between: with nobody ticked it comes back with everybody ticked, G83. With 1.8.0 the answer was: never Resume.)
  - *No Resume Previous after that, and somebody has no email:* Sent Items says who has it; tick only the others, *Start Sending*.
  - *The app had to be closed while Retry … Failed was still there:* the Notepad names them; whoever is marked "Failed" and has no "Sent to" line after it has no email. Tick only these, *Start Sending*.
    (Is *Resume Previous* there as well? Then that first: it brings *Retry* back.)
  - *The same clients fail again:* correct the address in Excel without adding, deleting or sorting rows, Refresh, then *Retry … Failed*: the question must show the corrected address.
  - *"Attention", and the missing client is not to get the email:* Yes. This client then falls out of the run (G74, until 1.2).
  - *The question names somebody who has the email already:* rows were added, deleted or sorted in Excel since the run began (G1). No; tick only those without a "Sent to" line (Notepad, Sent Items), *Start Sending*.
  - *After Restore it is another person's list, or an older one:* open the right Excel file with Browse, set columns, letter and files as they were, then *Resume Previous*: the names in its question must be the right ones. In
    doubt tick only those without the email (Sent Items), *Start Sending*.
  - *A run left over from version 1.8.0 in Preview mode:* never *Resume Previous*; begin it again with *Start Sending*.
- **P71** (technical; it stands unless the author objects): P48 holds for every sub-phase that changes the app. From the first change of an app file in 1.2 until the author's yes at its close the project folder
  stays where it is, as in 1.1.
- **The consistency critic** (Opus 5.6, read-only) found 19 points, 16 of them sure; all are worked in. The weightiest beside the staff note: three papers promised more about failed clients than the app does; G103 was called
  repaired, but only its half during a run is; the Brief still described version 1.8.0 as today in nine places.
- **What stays unsafe until 1.2 and 1.3:** plan of 1.1, Section 14. New there: **G210** (another program holds the progress file at the moment the Send tab is opened: nothing says that a run is unfinished).
- **Status:** 1188 passed, 1 skipped (T7) of 1189. Version 1.9.0, not released.
- **Open, for the author:** the yes to close 1.1; then whether 1.9.0 goes to the office on its own (advised, as a small rehearsal), for which office-PC check 1 and the three facts from the server
  are needed (Build Plan, Section 7); two looks into Excel before a staff note is handed out (does a code such as 001 show as 1 on tab 4; does a code also stand in other
  clients' file names, in a year or a date); whether "the office in-charge" is right (Assumption AB); BH9, BH22.

#### 02-01-2027 | Session 3 | Message 4
- **Discussed:** Whether 1.1 may be closed and version 1.9.0 brought into the usual project folder. The author: "yes, close it and bring 1.9.0 into my project folder".
- **Decided:** (numbers continue)
  72. **1.1 is closed, and version 1.9.0 goes into the usual project folder (author, 02-01-2027).** P48 has done its work for 1.1; it holds again from the first change of an app file in 1.2.
- **Open, for the author:** as under *The close of 1.1*, but for the yes.

#### 02-01-2027 | Session 3 | Message 5
- **Discussed:** Whether 1.9.0 goes to the office now, before the next repair. The author: "yes, take 1.9.0 to the office now".
- **Decided:** (numbers continue)
  73. **Version 1.9.0 goes to the office on its own, before 1.2 (author, 02-01-2027).** As agreed, the author makes the release; Claude prepares it, compares the old files, and says when it can go ahead.
- **Prepared by Claude,** in `C:\Apps-dev\Release 1.9.0` (outside git and outside OneDrive): an empty folder for the old files from the server; a folder with everything for the check on one office PC (Decided 46), started by a
  double-click; and the author's steps on one page (`Release 1.9.0 - steps.docx`, here in `.build-docs` as well). The folder with the new files is added only when the old files have been compared and the check is green, so
  that nothing can be copied too early.
- **Tried:** the check, by its own start file, in a folder with spaces in its name; the new files byte by byte against the tested state (commit dcb4e36; only `CHANGELOG.md` and `ROADMAP.md` differ, by the close); the app started from a
  copy of the new files with Outlook refused: its window opens as version 1.9.0 and closes cleanly.
- **P72** (technical): the folder with the new files brings its compiled files along. So the one line of the Build Plan, Section 7 (`py -3.14 -m compileall -q .` on the server), is not needed: fewer things to do by hand there.
- **P73** (technical): the check installs nothing but the test tool itself (`pytest` 9.1.1), after asking, and not the whole list of `requirements-dev.txt`: an office PC that lacks something the app needs is to be noticed, not mended
  by the check.
- **Open, for the author:** steps A and B of the page: the old files from the server without `.app_data`; how the app got onto the server; whether OneDrive syncs that folder; the check on one office PC.

#### 02-01-2027 | Session 3 | Message 6
- **Discussed:** The author: "are we not merging it in the main flow in GitHub?" Claude: yes, when the office has the version, because `main` is to show what the office runs (Build Plan, Section 6). GitHub holds all the
  work already, in `adopt-toolkit`.

#### 02-01-2027 | Session 3 | Message 7
- **Discussed:** The author: "If we push it to main, I can also get the files to get up to date using the pull latest repo in the server", and what they have to do to confirm the release.
- **Learned,** the first of the three facts about the server: the app's folder there is a git copy of this repository, brought up to date by a pull.
- **Decided:** (numbers continue)
  74. **The release goes by `main` on GitHub and a pull on the server (the author's way, 02-01-2027),** not by copying a folder. So `main` moves at the release itself, just before the pull, and no longer only
      afterwards (this changes Build Plan, Section 6).
- **Rehearsed** with a made-up GitHub and a made-up server folder that had version 1.8.0 and a data folder: after the pull it holds version 1.9.0, and the data folder is the same, byte by byte; `git checkout f5b9511` brings version
  1.8.0 back, again without touching the data; and when a file there was changed by hand, git refuses the pull and changes nothing. So the old files need not be copied and compared any more: `git status` on the server shows the same.
- **P74** (technical; told to the author): the pull also brings the working papers (`.build-docs`, `CLAUDE.md`) and the checks (`tests` and its settings) into the app's folder on the server. They hold no client data and do no harm there:
  neither a test run nor the practice window nor T7 starts beside a data folder (P4). If staff are not to see them, git can leave them out of that folder. P72 is not needed on this way.
- **The author's steps are rewritten** (`Release 1.9.0 - steps.docx`): the check on one office PC; a look at the server folder; the pull; three things to look at; then the word "released" confirms it.
- **Open:** the author's yes to put version 1.9.0 into `main` on GitHub; then their steps.

#### 02-01-2027 | Session 3 | Message 8
- **Discussed:** The author's results: "1. Passed / 2. Passed". Claude had named five steps and asked whether it may put version 1.9.0 into `main` and push it to GitHub.
- **How Claude read it, and said so:** step 1, the check on one office PC with both its parts (the automatic checks, and one made-up email in the real Outlook), and step 2, the look at the server's folder, have passed. So office-PC
  check 1 is done (Decided 46). With the author's words before ("yes, take 1.9.0 to the office now"; "If we push it to main, I can also get the files to get up to date using the pull latest repo in the server") that is the go
  for `main`.
- **Done by Claude:** `main` moved forward from version 1.8.0 (f5b9511) to this state, version 1.9.0, without any merge work, and pushed to GitHub. Nothing of it reaches the office before the author pulls on the server.
- **Open, for the author:** the pull; the three looks at the app; the new staff page; the word "released".
