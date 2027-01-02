# Phase 1.1 Plan — Safe buttons: one run at a time, asked first, sent from what is on screen

> **What this file is.** The plan of sub-phase 1.1 of the Build Plan (`BUILD_PLAN.md`, Section 3), the first one that changes the
> app: what is built, in which order, with which words, and how we know it is right. The test writer writes the checks from this
> file and from the Brief, before any code, so it is long and exact on purpose (Build Loop rule 4).
>
> **Status: DRAFT (02-01-2027), waiting for Codex's check.**
>
> **For the author, in six lines.** Resume Previous and Retry Failed ask before they send. Every button sends what is on the screen
> at the click, and waits until the list and the client folder have been read. Only one thing goes out at a time. Preview mode
> never counts as sent, and never says so. Closing the app during a run finishes the email in hand first. Nobody whose email
> failed is left behind without a question. Sections 1 to 4, 7 and 13 are written for you; the others are the working detail.

---

## 1. Proof of reading

Read to the last line by the coder on 28-12-2026 and 02-01-2027:

| Document | What was taken from it |
|---|---|
| `CLAUDE.md` | The Build Loop, Standards 1 to 14, *This is an existing app* |
| `REBUILD_BRIEF_advanced_email_tool.md` | Change 1 with its points (a) to (l) and the answers Q26 to Q37, Change 3, contracts C1 to C33, rules R1 to R42 |
| `DECISIONS_LOG.md` | Session 2 from its closing entry, Session 3: Decided 55 to 68, P48 |
| `RESUME_CONTEXT.md` | The exact next action, lessons 1 to 24 |
| `BUILD_PLAN.md` | The block of 1.1 with its "For its plan" notes; Sections 4, 6, 7, 8 |
| `PROJECT_AUDIT_advanced_email_tool.md`, Section 7 | G2, G3, G4, G10, G14, G40, G43 in full |
| `BUG_HUNT_details_advanced_email_tool.md` | G46, G47, G48, G50, G61, G63, G64, G65, G70, G73, G78, G95, G103 in full |
| `Phase 0.1 facts - Check of 26-12-2026.md` | Section 2.3, points 12 to 17; G145, G146, G160, G181, G206 in full |
| `Phase 0.1 Plan - Safety net.md` | Section 8 (the helpers), Section 15 (what 1.1 must bring itself) |
| `Phase 0.1 points left open.md` | Every row that names 1.1 |
| `Phase 0.1 marked checks.md` | The 53 lines under "1.1", and those of G4, G14, G50, G61, G63, G64, G181 |
| The code | `config.py`, `ui/main_window.py`, `ui/tab_send.py`, `ui/tab_excel.py`, `ui/tab_attachments.py`, `ui/components/progress_log.py`, `ui/components/dialogs.py`, `core/attachment_matcher.py`, `core/outlook_sender.py`, `core/email_builder.py`, `core/excel_handler.py`, `data/checkpoint.py`, `data/session_manager.py`, `utils/file_utils.py` |

There are no reference notes (`.build-docs/context/` holds only `.gitkeep`).

---

## 2. In plain words, and what it is not

Today the Send tab puts the emails together when it is opened, and five buttons act on them later, each by its own rules. So an
earlier campaign can go out, a second run can start on top of the first, and a look in Preview mode counts as sent. After 1.1 there
is one place that says which button can be clicked, and every click begins in the same way: is something else going, is something
still being read, put the emails together now, ask, save the session, go.

**It is not:**

- **Not the record of a run (1.2).** Resume Previous and Retry Failed still find their clients by row number, in today's progress
  file, which keeps its form. So with another list, or with rows that have moved, they can still reach the wrong client (G1);
  Start Sending after a stop still emails the first clients again (G5, G145); and after a stop that left both groups each button still
  loses the other one (G44, G45). The questions are the chance to notice it: they name the first addresses.
- **Not the failed save (1.3).** A save of the progress that fails is still passed over (G71).
- **Not Changes 2 to 12**, but for the first half of Change 3: the Universal BCC box as it stands at the click (Q31). Preview still does
  not show CC and BCC (G4, second half).
- **No new look.** One line above the tabs during a run, and new words in boxes of the usual kind. No screen had a design to follow
  (Standard 14: an app kept on PyQt5 keeps its old look).
- **No release.** That is the author's, after the close.

---

## 3. Before it begins, and the questions

- **Needed:** 0.1 closed (it is: 865 checks green). No spike is open.
- **Questions:** all answered by the author. The twelve of 28-12-2026 are Q26 to Q37 in the Brief; the words of Section 7.1 were approved on
  02-01-2027 (Decided 68).
- **The project folder (P48, which settles P2).** While only documents and tests change, the author's usual project folder is moved
  forward after every commit, as before. From the first change of an app file (step .3) until the author's yes at the close it stays
  where it is, and its `CLAUDE.md` and `RESUME_CONTEXT.md` say that the current documents stand in `C:\Apps-dev\advanced_email_tool`.

---

## 4. The promises (contracts) it builds and relies on

| Contract | Here |
|---|---|
| **C4 (extended)** | Built, but for its last sentence (an unfinished run asked about by Start Sending: 1.2) |
| **C16** | Built: a Preview-mode run never counts as sent, on screen, in the record or in the log |
| **C18** | Built: the Universal BCC as it stands in the box at the click |
| **C30** | Built, first half: one thing at a time in one window, a test email included; coming back to the Send tab during a run changes nothing; closing finishes the email in hand |
| **C31** | Built, first half: what is on screen at the click; nothing starts while the list or the client folder is being read. That the question says when the email differs is 1.3 |
| **C33** | Built: the session is saved when a run starts and when it ends; without the first save the run does not start |
| **C7** | Repaired: its known gap after a Rescan (G14) and its relatives (G50, G63, G64) |
| C1 to C3, C5, C6, C8 to C14 | Must hold as they do today. C3's known gap (G43) closes here. Their checks from 0.1 stay green, changed only where Section 11 says so |

---

## 5. Technical choices (P-flags) and assumptions

| No. | Choice | Why |
|---|---|---|
| **P49** | On tab 1 *Browse…*, *Worksheet*, *Refresh* and *Apply* are greyed out during a run, and the line above the tabs says why. New Session, Load Profile and a file dropped onto the tab bring message 11 | A greyed-out button prevents a click that leads nowhere; a menu and a dropped file cannot be greyed out next to a reason |
| **P50** | **What counts as another list:** a file chosen with *Browse…* or dropped, always; a list read from another sheet, another heading row or another first column than the one on the screen, by whatever way. *Refresh* and *Apply* that read the same place again are the same list | The row numbers belong to that place. *Refresh* after G42 or with a number typed but not applied reads another place, and is caught by the same rule |
| **P51** | **Closing during a run** does not block the window: the app refuses the close, cancels the run, greys itself out, and closes by itself when the run has ended. After `config.CLOSE_WAIT_SECONDS` (30) it asks (message 13). If the person then closes anyway while Outlook still has not answered, everything is saved and the program ends at once | Waiting inside the close would freeze the window. The usual way out destroys the waiting thread, and Qt then ends the program with an error report |
| **P52** | **One reading of a client folder counts as a whole.** `read_folder()` collects the files in the worker thread and changes nothing; `take_over()` exchanges them in the window's thread. A reading nobody wants any more stops at its next file, and its end begins the one that is wanted | It cures G14, G50, G63, G64 and G65 at their one root, and leaves no moment in which two threads use the same list |
| **P53** | The emails are still put together when the Send tab is opened (for its numbers), and once more at each click of the four send buttons. Meanwhile the pointer shows that the app is busy | The Build Plan asks how that wait is shown (G95). Building them only once would bring back G47 and G48 |
| **P54** | The client folder is waited for only while "client files" are switched on | Without them no email needs it |
| **P55** | The save of the session at the end of a run only writes into the app's log when it fails | Nothing hangs on it any more, and the automatic save tries again within three minutes. 1.3 is about saves that matter |
| **P56** | *Retry Failed* clicked while none of these clients is ticked says so and keeps its button. Today it says "No failed recipients found." and disappears | The button is the only note of these clients until 1.2 |
| **P57** | The Send tab is given three functions by the main window (`connect_to_window`); it does not know the other tabs | The layout of the app stays as it is: the main window joins the tabs |
| **P58** | When a reading ends while tab 5 or tab 6 is in front, that tab is made anew | Otherwise it goes on showing what was there during the reading (G65, G181) |
| **P59** | Numbers that several files need stand in `config.py`, where this app keeps them; the words stand in `ui/send_texts.py` (Build Plan, Section 4) | Standard 6, in the place this app has |

**Assumptions** (they stand unless the author objects):

- **AM.** G63 and G64 (another folder chosen, or New Session, while a folder is still being read) are closed too, although question Q30
  named only the Rescan and the profile: it is the same gap in the same lines, and with the old files going out it is the worse half of it.
- **AN.** The words of Section 7.2 follow from the approved ones (one email instead of several, a run in Preview mode, the end of a
  cancelled one) and are not asked about one by one. The author sees them in the practice window.

---

## 6. The locked order

Each file's checks are green before the next one begins. "driver" means the changed helpers of Section 10.1.

| No. | File | ← Checks |
|---|---|---|
| 1 | `config.py` (three numbers) and `ui/send_texts.py` (new) | `tests/test_send_texts.py` |
| 2 | `core/attachment_matcher.py` | `tests/test_client_folder_reading.py`, its checks without a window; `tests/test_attachment_matcher.py` |
| 3 | `ui/tab_attachments.py` | `tests/test_client_folder_reading.py`, its checks with a window that need no Send button |
| 4 | `core/outlook_sender.py`, `ui/components/progress_log.py` | `tests/test_safe_buttons.py`: `test_log_line_of_a_preview_batch`, `test_progress_list_at_the_end_of_a_preview_run` |
| 5 | `ui/tab_send.py`, `ui/tab_excel.py`, `ui/main_window.py`, in this order | `tests/test_safe_buttons.py`, the rest of `tests/test_client_folder_reading.py`, and every check of Section 11 |
| 6 | `CHANGELOG.md`, `config.APP_VERSION` = `"1.9.0"` | at the close (.9) |

The three files of No. 5 are green together: each of them needs the other two.

---

## 7. The words

All of them stand in `ui/send_texts.py`. `\n` is a new line. Numbers and addresses in the tables are examples.

### 7.1 Approved by the author on 02-01-2027

| No. | Title of the box | Text |
|---|---|---|
| 1 | `Confirm Resume` | `Send 6 emails to the clients who are still waiting?\n\nThis run was started on 28-12-2026 at 22:08. Sent so far: 2 of 8.\nNext: chandra@example.com, deepak@example.com, eshan@example.com and 3 more` |
| 2 | the same box, a third paragraph | `Attention: 6 clients are still waiting, but only 4 of them are ticked in the list on the screen. The other 2 would get no email.` |
| 3 | `Confirm Retry` | `Send 2 emails again, to the clients whose email failed?\n\nbharat@example.com, eshan@example.com` |
| 4 | `Confirm Display` (as today) | `Open 8 emails in Outlook? Nothing is sent.\n\nIf you send some of them yourself from Outlook, this app does not note it.` |
| 5 | `Confirm Resume` / `Confirm Retry` | `Open 6 emails in Outlook, for the clients who are still waiting? Nothing is sent, and they stay waiting.\n\n` + the last sentence of 4; for Retry `… for the clients whose email failed? …` |
| 6 | `Please Wait` | `The Excel file is still being read. Please try again in a moment.` |
| 7 | `Please Wait` | `The client folder is still being read. Please try again in a moment, so that no client's file is missing.` |
| 8 | `Not Started` | `Nothing was sent. The app could not save your work (list, letter, files and ticks), so the run was not started.\n\nPlease check that the disk is not full, then try again.` |
| 9 | the line above tabs 2 to 5 | `Emails are going out. Changes made here do not change this run. To correct it: Cancel on the Send tab, correct, then Resume Previous.` |
| 10 | the line above tab 1 | `Emails are going out. Another list can be opened when the run has ended.` |
| 11 | `Sending in Progress` | `Emails are going out. Please wait until the run has ended, or click Cancel on the Send tab first.` |
| 12 | `Sending in Progress` (as today) | `Emails are still being sent. Are you sure you want to exit?\n\nThe email being sent now is finished first. You can continue with the other clients later: open the app again and click Resume Previous.` |
| 13 | `Sending in Progress` | `Outlook has not finished the last email yet (to chandra@example.com). Close the app anyway?\n\nThe app then cannot know whether this client got it.` |
| 14 | `Failed Emails Left` | `2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\nIf you open another list, the app can no longer offer them for Retry. Open it anyway?` |
| 15 | a line in the progress list | `Opened in Outlook, not sent: asha@example.com` |
| 16 | `Preview Finished`; also the last progress line and the status line | `8 emails were opened in Outlook. Nothing was sent.` |
| 17 | `Preview Stopped` | `Three emails in a row could not be opened, so the app stopped. Perhaps Outlook is not available. Nothing was sent.\n\nPlease check Outlook, then click Start Sending again.` |

### 7.2 What follows from them (Assumption AN)

| Where | Text |
|---|---|
| One instead of several | `Send 1 email to the client who is still waiting?` · `Send 1 email again, to the client whose email failed?` · `Open 1 email in Outlook? Nothing is sent.` · `Open 1 email in Outlook, for the client who is still waiting? Nothing is sent, and this client stays waiting.` (Retry: `… for the client whose email failed? …`) · `… but only 1 of them is ticked …` · `The other one would get no email.` · `1 client of the last run has no email yet, because it failed:` · `1 email was opened in Outlook. Nothing was sent.` |
| 1, when the moment of the start is not known | The sentence `This run was started on … at ….` is left out; the rest stays |
| A client without an address | `(no address)` |
| 2, for Retry | `Attention: the emails of 2 clients failed, but only 1 of them is ticked in the list on the screen. The other one would get no email.` |
| `Nothing to Retry` (title as today) | `None of the clients whose email failed is ticked in the list on the screen.\n\nTick them on the Recipients tab, then click Retry again.` |
| 9 to 11 during a run in Preview mode | `Emails are being opened in Outlook.` in the place of `Emails are going out.`; 9 then ends after `do not change this run.`, because such a run leaves nothing to resume |
| 12 during a run in Preview mode | `Emails are still being opened in Outlook. Are you sure you want to exit?` |
| The line at the bottom while the app waits to close | `Finishing the email being sent, then the app closes…` |
| 14, added to the questions `New Session?` and `Load Profile?` | After their own text and a blank line: `2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\nIf you go on, the app can no longer offer them for Retry.` |
| The status line while the list or the folder is being read and the Send tab is open | The first sentence of 6 or 7: `The Excel file is still being read.` / `The client folder is still being read.` |
| The status line during a run in Preview mode | `Opening the email to asha@example.com (1/8)…` and `Opening: 3/8 — about 5s left` (the time as today; without it `Opening: 3/8`) |
| 16 with failures, title `Preview Finished with Errors` | `6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.` |
| 16 after Cancel, no box | `2 emails were opened in Outlook before you clicked Cancel. Nothing was sent.`; with failures `2 emails were opened in Outlook before you clicked Cancel, 1 could not be opened. Nothing was sent.` |
| 17, in the progress list | `Three emails in a row could not be opened, so the app stopped.` |
| Above the progress list after a run in Preview mode | `Opened: 8/8` (opened / opened and failed) |
| The app's log | `Batch complete: 8 displayed, none sent, 0 failed, cancelled=False`; the stop: `Stopped after 3 consecutive failures — Outlook may be unavailable. Nothing was sent.` |

Every other word of the app stays as it is, among them `Are you sure you want to send 8 emails?`, `Starting: Displaying emails`, every
word of a real run and its end, and `Found incomplete session: 2/8 sent` (1.2).

---

## 8. The files: what each one offers, and its rules

New functions are described in full, as in Standard 4. In the old files only what a change touches gets that form.

### 8.1 `config.py`

| Name | Value | Meaning |
|---|---|---|
| `CLOSE_WAIT_SECONDS` | `30` | So long closing waits for the email in hand before it asks (message 13) |
| `WORKER_END_WAIT_MS` | `2000` | So long the window waits for a thread that has told its result and is only just ending |
| `ADDRESSES_NAMED` | `3` | So many addresses a question names before "and N more" |

### 8.2 `ui/send_texts.py` (new)

Titles: `TITLE_CONFIRM_RESUME`, `TITLE_CONFIRM_RETRY`, `TITLE_PLEASE_WAIT`, `TITLE_NOT_STARTED`, `TITLE_NOTHING_TO_RETRY`,
`TITLE_SENDING_IN_PROGRESS`, `TITLE_FAILED_EMAILS_LEFT`, `TITLE_PREVIEW_FINISHED`, `TITLE_PREVIEW_FINISHED_WITH_ERRORS`,
`TITLE_PREVIEW_STOPPED`, each with the words of Section 7. Messages without a number: `EXCEL_IS_BEING_READ` (first sentence of 6),
`EXCEL_IS_BEING_READ_MESSAGE` (6), `FOLDER_IS_BEING_READ`, `FOLDER_IS_BEING_READ_MESSAGE` (7), `SESSION_NOT_SAVED` (8),
`NOBODY_TICKED_TO_RETRY`, `FINISHING_LAST_EMAIL`, `PREVIEW_STOPPED_LINE`, `PREVIEW_STOPPED` (17), `NO_ADDRESS`. Whose emails:
`STILL_WAITING`, `EMAIL_FAILED`.

| Function | Gives |
|---|---|
| `name_addresses(addresses: list[str]) -> str` | The first three, and `and N more`; an empty address is `(no address)`; `""` for an empty list |
| `format_start(started_at: str \| None) -> str` | `28-12-2026 at 22:08` from the saved moment; `""` when it is missing or cannot be read |
| `ask_to_resume(addresses, waiting_count: int, sent_count: int, planned_count: int, started_at: str \| None) -> str` | 1, with 2 when `waiting_count` is more than the number of addresses |
| `ask_to_retry(addresses, failed_count: int) -> str` | 3, with its "Attention" when `failed_count` is more than the number of addresses |
| `ask_to_open(count: int, whose: str = "") -> str` | 4; 5 with `STILL_WAITING` or `EMAIL_FAILED` |
| `wait_for_the_run(is_preview: bool) -> str` | 11 |
| `describe_running_run(is_excel_tab: bool, is_preview: bool) -> str` | 10 or 9 |
| `ask_to_close(is_preview: bool) -> str` · `ask_to_close_anyway(address: str) -> str` | 12 · 13 |
| `ask_before_another_list(addresses) -> str` · `note_failed_clients(addresses) -> str` | 14 · its form for the other two questions |
| `describe_opened_email(address) -> str` · `describe_email_being_opened(address, current, total) -> str` · `describe_opening(current, total, time_left: str) -> str` | 15 · the two status lines |
| `describe_preview_end(opened_count: int, fail_count: int, is_cancelled: bool) -> str` | 16 in its four forms |

### 8.3 `core/attachment_matcher.py`

| Offers | Rule |
|---|---|
| `FolderReading` (a dataclass): `files: list[tuple[str, str, int]]`, `total_size: int`, `error: str` | What one reading has found |
| `read_folder(directory: str, recursive: bool, extensions: list[str] \| None = None, is_given_up: Callable[[], bool] \| None = None) -> FolderReading` | Reads the folder through `scan_directory()` and **changes nothing in the matcher**. Asks `is_given_up()` before each file and stops when it says yes. After an error in the middle: what was found until then, and `Error scanning: …` in `error`. Writes `Scanning directory: …` into the log |
| `take_over(reading: FolderReading) -> tuple[int, str]` | From now on these files count, as a whole; every remembered answer is forgotten; the count, the size and the time are those of this reading. Gives the number and `Found 5 files (315 B)`, which also goes into the log; after an error `0` and the error |
| `scan(extensions=None) -> tuple[int, str]` | As today for whoever calls it: reads the folder that is set, and takes it over. Without a folder `0, "No directory set"`, and nothing changes |
| `set_directory(directory, recursive=False)` | As today; also sets `total_files` and `total_size` to 0, for they belong to the folder before |

During a **Rescan** of the same folder the files read before go on counting until the new reading is complete.

### 8.4 `ui/tab_attachments.py`

| Offers | Rule |
|---|---|
| `reading_ended` (signal) | A folder has been read, or could not be, or is not wanted any more; the statistics and the emails know it already |
| `is_reading_folder() -> bool` | From the request until the files are taken over (longer than the thread runs). False when no folder is chosen |
| `ScanWorker.give_up()`, `.is_given_up()`, `.reading` | See P52 |

- **Every request ends with a reading of the folder that is shown.** *Browse…*, a profile, a restore or *Rescan* while a reading goes: that reading
  is given up, and its end begins the new one. This holds for the same folder chosen once more, too.
- **New Session during a reading:** the reading is given up at once, the moving bar goes, the tab says `No folder selected`, *Rescan* stays grey, and no
  file of the old folder ever counts.
- A folder that cannot be opened is as today (G97): the box shows it, the old files stay. A reading that breaks off is as today (G69).

### 8.5 `core/outlook_sender.py` and `ui/components/progress_log.py`

- `send_emails_batch(…, display_only=True)`: the two log lines of 7.2, and `aborted_reason` with `Nothing was sent.` in the place of `Fix the problem,
  then use Resume to continue.` A real batch is unchanged to the letter.
- `ProgressLog.end_preview(message: str, opened_count: int, fail_count: int) -> None`: one line (`ℹ`, with failures `⚠`), the summary `Opened: …`, and the bar goes.

### 8.6 `ui/tab_send.py`

| Offers | Rule |
|---|---|
| `connect_to_window(put_emails_together, get_reason_to_wait, save_session) -> None` | The three functions of P57. Never called (the tab alone): the emails of `set_emails()` are used, nothing waits, and there is no session to save |
| `run_ended` (signal) | No email goes out any more, however the run ended; the box about it has not come yet |
| `run_told` (signal) | That box, if there was one, has been closed. `send_completed(dict)` stays as it is |
| `is_preview_run() -> bool`, `get_address_in_hand() -> str` | About the newest run |
| `cancel_run() -> None` | As the Cancel button |
| `wait_for_run_thread() -> None` | Waits up to `WORKER_END_WAIT_MS` for the thread of the newest run |
| `get_failed_clients() -> list[str]` | The addresses behind *Retry Failed*, in the order of the list |
| `clear_leftovers() -> None` | The emails, both buttons, the progress list and the numbers of the campaign before go; the status line says `Ready`. The record of an unfinished run stays |

**Which button can be clicked** is decided in one place, `_update_buttons()`:

| Button | Can be clicked when |
|---|---|
| Start Sending, Resume Previous, Retry Failed | Outlook is connected, no attempt to connect is going, no run and no test email is going |
| Send Test Email First, Refresh beside "Send from" | no run and no test email is going |
| Cancel | a run is going and has not been cancelled |

"A run is going" lasts until its end has been handled, also after Cancel while an email is still in hand. Which buttons are *shown* stays as today:
Resume when the record is unfinished, Retry while clients of the last real run have no email yet; both are hidden while a run goes.

**Every click on one of the four send buttons**, in this order; whatever stops it changes nothing that came before:

1. Something goes already → nothing happens.
2. The list, or else the client folder (P54), is still being read → box 6 or 7.
3. The emails are put together from what is on the screen, and the Pre-Send Summary follows. The status line stays.
4. Nobody to send to → today's boxes (`No emails to send.`, `No emails to test.`, `Resume Failed` with its two texts), or `Nothing to Retry` with its new text (P56).
5. The question: Start as today, in Preview mode 4; Resume 1 (with 2) or 5; Retry 3 or 5; the test email as today. **No:** the record, the buttons, the
   lines and the saved session are as before.
6. (Not for the test email.) The session is saved. It fails → box 8, and nothing else happens.
7. The mailbox chosen in "Send from" is taken, as today. A real run opens its record (Start, Retry) or goes on with the one there is (Resume). **A run in
   Preview mode opens, changes and closes no record.**
8. The run begins.

- **Resume** reads the record only, until the Yes. **Retry** sends to the clients of the last real run whose email failed and who are ticked now.
- **The end of any run:** the buttons can be used again, the session is saved (P55), `run_ended`; then lines and box; then `run_told`.
- **The end of a run in Preview mode:** the line, the status line and the box say how many emails were opened and that nothing was sent. What stood there
  before comes back: Resume when the record is unfinished, Retry when clients are left. Cancelled → no box, like a real one. Three failures in a row → 17.
- **`set_emails()`** (the tab is opened, or a reading has ended): while something is being read the status line says that; while a test email is going out
  it stays as it is.

### 8.7 `ui/tab_excel.py`

| Offers | Rule |
|---|---|
| `is_reading_list() -> bool` | From the request until the rows, columns and ticks stand in the window |
| `reading_ended` (signal) | After that moment; also when the file could not be read, after its box |
| `another_list_opened` (signal) | A list has been read that is another one (P50); told before its rows come into the window. Not for the first list of a window or after New Session |
| `may_leave_list` (a function, set by the main window) | Asked before another list is opened (P50): after the file was chosen or dropped, at a change of the Worksheet box, at *Apply* and *Refresh* when they would read another place. Not asked while a workbook is being read (that request is passed over, as today: G66) |
| `hold_back(reason: str) -> None` | P49. `""` lets everything go again. *Validate Emails*, the column boxes and *Export Blank Template* stay usable |

- A **No** leaves everything: the list, the ticks, and the Worksheet box names the sheet on the screen again.
- A file that **cannot be opened** leaves the list and the leftovers of the Send tab, as `another_list_opened` is not told.

### 8.8 `ui/main_window.py`

- `run_line`: a label above the tabs, shown during a run on tabs 1 to 5 (10 on tab 1, 9 on the others), hidden on tab 6 and as soon as the run has ended.
- **Putting the emails together** (`_put_emails_together() -> list[Email]`): what waits in the letter box is taken over, as today; the pictures, as today; **the Universal
  BCC box as it stands** (also when it is empty); one email for each ticked client, in the order of the list.
- **The Send tab is opened during a run:** nothing in it changes.
- **The reason to wait** (`_get_reason_to_wait() -> str`): 6 before 7; 7 only while client files are switched on.
- **New Session and Load Profile** during a run: 11, before any question or file window. Otherwise their question, with the clients who have no email yet below it.
  After the Yes the leftovers of the Send tab go; after Load Profile tab 1 is in front.
- **Another list:** `may_leave_list` asks 14 when `get_failed_clients()` names somebody; `another_list_opened` clears the leftovers.
- **Closing** (`closeEvent`): no run → as today. A run: 12. No → everything goes on. Yes → the run is cancelled, the tabs and the menus are greyed out, the line
  at the bottom says what it waits for, and when `run_told` comes the window closes by itself. A second click on the X does nothing. If the run has ended
  while the question stood open, the window closes at once. The thread of the run is waited for before the window goes.
- **Outlook does not answer** within 30 seconds of the Yes: everything can be used again, and 13 is asked. No → the app stays open; the run ends as cancelled when Outlook
  answers, and Resume offers the others. Yes → when the email has been finished meanwhile the window closes as usual; otherwise the log says
  `Closed while Outlook was still busy with the email to …: nobody knows whether it went`, the session and the place of the window are saved, and the program
  ends at once (`_end_program()`).
- The clock of these 30 seconds stops when the run ends, so a box about the run that nobody has closed yet does not bring 13.

---

## 9. The edge cases it owns

| Case | What must happen | Check |
|---|---|---|
| Resume or Retry answered with No | Nothing has changed, nothing was saved | `test_no_changes_nothing` |
| Some of the waiting or failed clients are not ticked | The question says how many would get no email | `test_question_says_who_is_not_ticked` |
| None of the failed clients is ticked | A box, and the button stays | `test_retry_with_nobody_ticked_keeps_its_button` |
| The start of the saved run is missing or damaged | The question comes without it | `test_start_is_written_as_people_do` |
| Cancel while an email is in hand | Nothing can start before the run has really ended | `test_nothing_starts_until_a_cancelled_run_has_ended` |
| A look in Preview mode in the middle of a stopped run, or after failures | Record and buttons as before | `test_preview_run_leaves_every_record_alone` |
| The Send tab was opened while something was being read | Its numbers follow when the reading ends; a click meanwhile says why it waits | `test_numbers_follow_the_reading`, `test_send_buttons_wait` |
| Client files switched off while a folder is being read | Nobody waits | `test_switched_off_client_files_need_no_waiting` |
| Another folder, the same folder, a profile's folder or New Session while a folder is being read | The folder that is shown is read to its end; no old file counts | `test_folder_chosen_during_a_reading_is_read`, `test_new_session_during_a_reading_leaves_no_file` |
| The session cannot be saved at the start | Nothing was sent, no record was opened | `test_run_does_not_start_when_the_session_cannot_be_saved` |
| The app dies during a run | The restored session is the one being sent | `test_crash_brings_back_what_was_being_sent` |
| The last email of the run is in hand when the app is closed | Its box comes, then the app closes | `test_closing_with_the_last_email_in_hand` |
| Outlook hangs while the app is being closed | After 30 seconds a question; both answers work | `test_outlook_does_not_finish_the_last_email` |
| Another list cannot be opened | Nothing is lost | `test_list_that_cannot_be_opened_leaves_everything` |
| No to message 14 at the Worksheet box | The box names the old sheet again | `test_asks_before_failed_clients_are_left` |
| *Refresh* reads another sheet than the one on the screen (G42), or with a number typed but not applied | It counts as another list | `test_refresh_that_reads_another_place_is_another_list` |

---

## 10. The checks

They use the driver, the made-up office and the pretend Outlook of 0.1 (plan of 0.1, Sections 8 and 9), and follow its rules (its 10.1): a check names its rule or gap,
looks at the whole end state, waits by the driver's own names, and is seen red with the break named here before it counts (`Phase 1.1 shown able to fail.md`).
S-CANCEL2, S-STOP3 and S-ERRORS2 are the standard starts of 0.1. "Waiting" is a run cancelled after 2; "failed" a run in which rows 1 and 4 failed.

### 10.1 What changes in the helpers (first of all)

- `click_resume(answer)` announces `Confirm Resume`, `click_retry(answer)` `Confirm Retry`. `answer=None`: no question comes, because the click ends in another box.
- New titles in `constants.py`, each with the words of Section 7; `TITLE_COMPLETE_IN_PREVIEW_MODE` becomes `Preview Finished`.
- `close_normally()` and `restart()`: after a Yes during a run the window has not closed yet when `close()` comes back. The driver then lets go whoever of this window stands at a hold,
  as an Outlook that answers would, and waits until the window has closed.
- The steps that open another list, a profile or a new session can answer message 14, or the longer question.
- Three proofs of the helpers look at the emails while a folder is half read (`test_readings_wait_at_their_hold` in two variants, `test_held_folder_hands_out_its_files_by_name`). From now on nothing counts before the reading has
  ended: they look at where the reading stands, not at the emails.
- `tests/manual/practice_window.py` (point 238): in the small window, above the list of clients, a button `Load a made-up list, letter and files`, and beside it `Then open 6. Send in the big window and click Start Sending.`
  A click lets the app load the made-up profile `audit.json` in its own way, without a file window, and puts tab 1 in front; during a run it does nothing.

### 10.2 `tests/test_send_texts.py`

Each text is typed in full in the check, as Section 7 has it, and never taken from the file under test.

| Check | What is done | The break |
|---|---|---|
| `test_question_before_resume[6 clients, 1 client, start not known, 4 of 6 ticked, 1 of 2 ticked, no address]` | `ask_to_resume()` with these values | Leave the "Attention" out; separately, name all addresses |
| `test_question_before_retry[2 clients, 1 client, 5 clients, 1 of 2 ticked]` | `ask_to_retry()` | The same |
| `test_question_before_a_preview_run[start, resume, retry; 1 and 8 emails]` | `ask_to_open()` | Leave the sentence about emails sent by hand out |
| `test_messages_word_for_word` | Every title and every message without a number, in one table | Change one word |
| `test_words_during_a_run[tab 1, other tabs, message; real, preview]` | `describe_running_run()`, `wait_for_the_run()`, `ask_to_close()`, `ask_to_close_anyway()` with and without an address | Say "going out" in Preview mode |
| `test_words_about_failed_clients[1, 2, 5 clients]` | `ask_before_another_list()`, `note_failed_clients()` | Name all addresses |
| `test_words_of_a_preview_run[all opened, one opened, with failures, cancelled, cancelled with failures]` | `describe_preview_end()`, and the three lines while it goes | Say "sent" |
| `test_start_is_written_as_people_do[as saved, none, empty, damaged]` | `format_start()` | Let the error through |

### 10.3 `tests/test_client_folder_reading.py`

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_reading_changes_nothing_until_it_is_taken_over` | The matcher alone: folder A scanned, a code asked; `read_folder()` of a fuller folder; the code asked again; `take_over()`; asked again | The old answer until the takeover, then the new one; count and size of the new reading | Fill `file_index` while reading |
| `test_take_over_forgets_every_answer` | Answers for codes with and without a file, one code and two with AND; then a reading with other files | Every answer is that of the new files | Keep `matches` |
| `test_given_up_reading_stops_at_its_next_file` | `read_folder()` with an `is_given_up` that says yes after two files | Two files | Never ask it |
| `test_error_in_the_middle_keeps_what_was_found` | `scan_directory` raises after two files | `Error scanning: …`, count 0, and the two files count, as today | Drop them |
| `test_counts_go_with_their_folder` | Folder A scanned, then `set_directory(B)` | `total_files` and `total_size` are 0 until B has been read | Leave them |
| `test_scan_without_a_folder_changes_nothing` | `scan()` after `clear()` | `(0, "No directory set")`, no file | Read the last folder |
| `test_look_during_a_rescan_finds_the_files[preview, test matching, emails of the Send tab]` | A Rescan held after three files; a look at Harsha (208) there; release | The file is found during the Rescan and after it (replaces the four checks of G14 for a look) | Empty the list at the start |
| `test_file_added_before_a_rescan_counts_after_it` | A new file for 201; Rescan held, released | Not there during the reading, there afterwards, in Preview and on the Send tab | Do not take over |
| `test_profile_after_an_earlier_folder_gives_everybody_their_files[before the first file, after three files]` | The flow list and folder read; then `other_profile`, its folder held, its list arriving first | After the reading `5/5 identifiers matched` and every email with its own file | Leave `total_files` |
| `test_folder_chosen_during_a_reading_is_read[another folder, the same folder, by a profile, twice another one]` | A reading held after three files; then the choice; release | Exactly the files of the folder that is shown, all of them; the line `Found N files` of that folder | Return while a reading goes |
| `test_new_session_during_a_reading_leaves_no_file` | A reading held; New Session; release; then another list with the same codes | `No folder selected`, no bar, *Rescan* grey, no file in any email | Take the reading over |
| `test_switched_off_client_files_need_no_waiting` | Client files switched off, a Rescan held; Start | The run goes, with the file for everyone alone | Ask only `is_reading_folder()` |
| `test_numbers_follow_the_reading[send tab, preview tab]` | The tab is opened while the folder is held before its first file; release | The status line says `The client folder is still being read.`, later `Ready: 8 emails to send`, `With attachments: 8`; Preview names the client's file | Do not join `reading_ended` |
| `test_scan_error_ends_the_waiting` | `read_folder` raises; then Start | Box `Scan Error`; afterwards Start asks its question | Leave the flag set |

### 10.4 `tests/test_safe_buttons.py`

**Questions**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_question_before_resume_and_retry[resume, retry; send, display]` | Waiting, or failed; the click, Yes, to the end | The box with its title and its whole text (the start taken from the record); then exactly these clients are handed, or only displayed | Do not ask; separately, give the number of all emails |
| `test_no_changes_nothing[resume, retry; send, display]` and `[start; display]` | The same with No | Record, buttons, lines, status line, session file byte for byte, Outlook's items and the newest worker as before | Open the record before the question; separately, save the session before it |
| `test_question_comes_every_time` | Resume cancelled after its first email, and Resume again | Two questions, 6 and 5 emails | Ask once |
| `test_question_says_who_is_not_ticked[resume, retry]` | Waiting with two of six unticked; failed with one of two unticked | The "Attention" with these numbers; after a Yes only the ticked ones are handed | Count the ticked ones twice |
| `test_retry_with_nobody_ticked_keeps_its_button` | Failed; only rows 0 and 2 ticked; Retry; then rows 1 and 4 ticked, Retry, Yes | The new text; the button stays; then both get their email | Hide the button |
| `test_start_asks_as_before` | Start, real run | `Are you sure you want to send 8 emails?` | Another word |

**What is sent**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_buttons_send_what_is_on_the_screen[start, resume, retry, test email; list, letter, file for everyone, ticks]` | The Send tab is in front with its emails; then one of the four is changed without leaving the tab behind (the list by a Refresh that ends while the tab is in front; the others by the other tabs' own functions, without opening the Send tab again); the click | The emails carry the change, and the summary shows it; for "ticks" only those ticked now (Start, test email: the first one ticked now) | Use the emails of the last opening |
| `test_universal_bcc_as_it_stands_at_the_click[typed last, emptied, replaced; start, resume, retry]` | The letter first, then the BCC box alone; the click | Every email carries the box as it stands, or none | Read the box only when the letter changes |
| `test_golden_emails_through_resume_and_retry` | The golden campaign `or`; Bharat refused; cancelled after 3; Resume; accept everything; Retry (point 160) | The nine emails that went are those of the golden file, each once | Build Resume's emails without CC and BCC |
| `test_golden_emails_in_preview_mode` | The golden campaign `or` with Preview mode ticked (point 161) | Each is displayed once, as the golden file has it; none is sent | Display without the files |
| `test_delay_holds_for_resume_and_retry` | The delay box at 5; waiting, Resume; failed, Retry (point 199) | Five pauses of 5, then one | Launch Retry with 0 |
| `test_mailbox_stays_through_a_run[corrected letter, coming back to the tab]` | Two mailboxes, the second chosen; the thing named happens during the run (point 200) | All eight go from the second one | Select the first one in `set_emails()` |

**The saved session**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_session_is_saved_first_and_last[start, resume, retry, preview]` | The session file deleted; the click; the first email held; released; the file deleted in a pause; to the end | The file is there, with the ticks on the screen, before the first email goes; and again when the run has ended, before its box is closed | Save after the launch; separately, not at the end |
| `test_run_does_not_start_when_the_session_cannot_be_saved[start, resume, retry, preview]` | Another program holds the file open, so that Windows refuses the exchange; the click, Yes | Box 8; no worker, nothing handed or displayed, record as before; after the file is free the same click works | Go on |
| `test_crash_brings_back_what_was_being_sent` | An older session saved; another subject and everybody ticked; Start; killed after 2; Restore = Yes; Resume | Rows 2 to 7 get the newer subject (replaces G70's second check) | Do not save at the start |
| `test_automatic_save_goes_on_after_a_run` | The automatic save fired during a run and after it, each with other ticks (point 189) | Nothing is written during the run; the later ticks afterwards | Leave it paused |

**Preview mode**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_preview_run_leaves_every_record_alone[no run before, waiting, failed; to the end, cancelled, stopped]` | One of the three; then a run in Preview mode by Start | The record byte for byte as before (or none); Resume and Retry are offered as before; afterwards the real Resume or Retry reaches exactly its clients, each once | Record it; separately, do not bring the buttons back |
| `test_preview_run_by_resume_or_retry_changes_nothing[resume, retry]` | Waiting or failed; Preview mode; the click; then the real one | Displayed, then handed: the same clients | Close the record |
| `test_preview_run_never_says_sent[all opened, two refused, cancelled, stopped]` | The run | Lines, summary, status line, box and the app's log as Section 7 has them; the word "sent" stands only in "not sent", "none sent" and "Nothing was sent" | One of today's words |
| `test_preview_then_a_real_run` | A Preview run, the tick away, Start | Each client displayed once and handed once; the words of a real run | Take the run for a Preview one still |
| `test_log_line_of_a_preview_batch`, `test_progress_list_at_the_end_of_a_preview_run` | `send_emails_batch(display_only=True)` with the pretend Outlook, to the end and stopped; `end_preview()` alone, with and without failures | 7.2 | Today's words |

**One thing at a time**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_only_cancel_can_be_used_during_a_run[start, resume, retry, preview]` | Parked at pause 1; look; leave the tab, untick two clients, change the subject, come back; look again; release | Only Cancel can be clicked, both times, Refresh beside "Send from" included; the status line, the numbers, the lines and the emails of the run have not changed; no second run; the end as without the visit (replaces G43, G78, G40) | Rebuild the tab during a run; separately, switch each button alone |
| `test_nothing_starts_until_a_cancelled_run_has_ended` | The third email held; Cancel; come back to the tab | No button can be clicked; after the release Resume can | Free the buttons at the click on Cancel |
| `test_nothing_else_starts_during_a_test_email` | The test email held; come back to the tab | Start, Resume, Retry, the test and Refresh are grey, and the status line says `Sending test email...`; afterwards all can be used (replaces G206) | Leave one out |
| `test_resume_and_retry_wait_for_outlook[connecting, refused, refused then connected]` | Waiting; restart with the connection held or refused | Resume is shown and grey; after the connection it can be clicked and reaches rows 2 to 7; nobody is marked as failed (replaces G46) | Enable Resume by the record alone |
| `test_connection_that_comes_during_a_run_frees_nothing` | A connected window; during a run the answer of a connection is handled once more | Start stays grey | Enable Start in that handler |
| `test_refresh_while_connecting_starts_no_second_attempt` | Point 209, as it stands there | | The two lines |
| `test_buttons_after_every_end[complete, with errors, cancelled, stopped, worker error, preview]` | Each end | Start, the test and Refresh can be used; the boxes for delay and Preview mode too; Cancel cannot | Leave the lock after a worker error |

**During a run**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_list_is_held_back_during_a_run[new session, load profile, dropped file]` | Parked; the step | Message 11, before any question or file window; the set-up and the run unchanged; after the run the same step works (replaces G160's first half) | Do not ask whether a run goes |
| `test_list_buttons_are_grey_during_a_run` | Parked; then released | Browse, Worksheet, Refresh, Apply grey, Validate Emails usable; afterwards all usable | Leave one out |
| `test_line_above_the_tabs[real, preview; complete, cancelled, stopped, worker error]` | During the run each tab once; then the end, with a tab other than the Send tab in front | 10, four times 9, nothing on tab 6; nothing after the end, before the box is closed | Show it always; separately, leave it after an error |
| `test_correction_during_a_run_reaches_the_next_click` | During a run another letter and other ticks; Cancel; Resume | The run goes on with its own letter; Resume sends the corrected one, to the waiting clients ticked now, and its question names those left out | Rebuild the emails of the run |

**Closing**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_closing_finishes_the_email_in_hand[an email in hand, in a pause; real, preview]` | `window.close()`, Yes; release | `close()` says no, the tabs and menus are grey, the line at the bottom says why, a second `close()` asks nothing; after the release the window closes by itself; the record has every email that went; after a restart Resume sends exactly the rest (replaces G10) | Accept the close at once; separately, do not wait for the thread |
| `test_closing_with_no_goes_on` | No | The run goes to its end, nothing is grey, no session is written by the question | Cancel before the answer |
| `test_closing_with_the_last_email_in_hand` | The eighth held; Yes; release | Box `Complete`, then the window closes; the record is closed | Close before the box |
| `test_run_that_ends_while_the_closing_question_stands_open` | The run ends inside the answer to 12 | The window closes at once | Wait for a run that has ended |
| `test_outlook_does_not_finish_the_last_email[closes anyway, stays, finished meanwhile]` | The third held; Yes; the 30 seconds are over (the timer is fired) | 13 with that address. Yes: session and window place are saved, the line in the log, `_end_program()` once. No: everything can be used; after the release the run is cancelled, and Resume offers the rest. Finished while 13 stands open, then Yes: closes as usual | Ask without an address; separately, end at once in the third case |
| `test_open_box_at_the_end_of_a_run_brings_no_question` | The last email in hand, Yes, release; the box `Complete` stands open while the 30 seconds end | 13 does not come | Leave the clock running |

**Another list, and what is left of the last run**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_leftovers_go_with_their_list[another file, the same file chosen again, another sheet, another start, profile, new session]` | Failed clients left, then the step with Yes; the Send tab | No Retry, none of the old lines, the numbers of the new list; Start reaches the new list (replaces G47 and the first check of G48) | Clear nothing; separately, clear only for another file |
| `test_refresh_keeps_everything` | Failed; Refresh; Retry | The button, and both clients get their email | Count every reading as another list |
| `test_refresh_that_reads_another_place_is_another_list[another sheet, a number typed and not applied]` | The workbook's active sheet is the second one, Browse, a run with failures, Refresh; or a number typed, Refresh | 14 comes, and after a Yes the leftovers are gone | Compare the file alone |
| `test_asks_before_failed_clients_are_left[another file, dropped file, another sheet, another start, profile, new session; yes, no]` | Failed clients left, and the step | 14, or the longer question; after No everything stands as before, the Worksheet box included | Ask nothing; separately, leave the box on the new sheet |
| `test_nobody_is_asked_without_failed_clients[no run, a complete run, waiting only, failed and then sent]` | The step "another file" | No question | Ask always |
| `test_list_that_cannot_be_opened_leaves_everything` | Failed; Browse to a damaged file, Yes; box `Error Loading File` | The list, the ticks and Retry as before | Clear at the request |
| `test_unfinished_run_survives_another_list` | Waiting; the other list; back to the first one | Resume is offered when the tab is opened, and its question names the first list's clients again | Clear the record |
| `test_load_profile_ends_on_tab_1[from the send tab, from tab 3]` | Load Profile, Yes | Tab 1 is in front; tab 6 then holds the new campaign | Stay |

**Reading**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_send_buttons_wait[start, resume, retry, test email; list, client folder]` | The reading is held; the Send tab; the click | Box 6 or 7; nothing handed, no record, no session written; the status line says the first sentence; after the reading the same click works with everybody's files (replaces G65 and G48's loading checks) | Ask only for one of the two; separately, leave one button out |

---

## 11. Checks of 0.1 that change

The test writer takes the marker away, writes the new rule in the place of the fault, and gives the check a name without `today`; or drops it where a check of Section 10 says the same and more, and
writes that into the evidence file. **Nothing else of the 865 may turn red.**

| Checks | New rule |
|---|---|
| All 53 lines under "1.1" in `Phase 0.1 marked checks.md` | Section 8; the check of Section 10 that replaces each is named there |
| G14 (5 lines), G50 (2), G63 (3), G64 (1) | 8.3 and 8.4 |
| G4 and G61: `test_universal_bcc_after_the_letter` (3 variants); `test_golden_emails[and]` | The box as it stands. In the golden file each of the nine handed emails of `and` gets `records@example.com`, by the rule that stands for `or` today (R6: not a second time where the client's own BCC has it, capitals counting); the file is now called `emails.json`. `test_preview_shows_neither_cc_nor_bcc` stays as it is (Change 3) |
| G181: `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` (Codex's) | After Load Profile tab 1 is in front; opened again, Preview shows the new clients. A Refresh or a folder reading that ends while Preview is in front brings it up to date (P58) |
| `test_failed_clients_can_be_retried_after_a_look_at_another_list` | It is asked, and after a Yes they are gone (Q34) |
| Clicks that end in `Resume Failed` or `Nothing to Retry` say `answer=None`: in the checks of G71 (first save fails, two variants; end of the run), of G74 (nobody waiting ticked) and of G76 (three variants) | Unchanged otherwise: these faults are 1.2's and 1.3's |
| `test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[emails refused]` | The same fault; a Resume that cannot be clicked any more is not clicked |
| `test_email_in_hand_when_the_app_dies_goes_out_twice` | The same fault; the address also stands in the question |
| `test_c4_start_asks_and_no_changes_nothing[display]`, `test_preview_mode_only_displays`, `test_buttons_in_every_state[after preview mode, running, cancelling]`, `test_practice_switches_do_what_they_say[client fails]` | The words and the box of a Preview run; the test button during a run |
| `test_closing_during_a_run[no, yes]` | The text of 12; Yes as in Section 10, *Closing* |
| `test_letter_changed_after_start[during the run]` (point 154), `test_restart_and_kill_differ[restart parked]` (point 159) | The line above the tabs; the marker goes |
| `tests/test_send_ux.py::test_finish_with_failures_offers_retry_of_only_failed_rows`, `tests/test_tab_send_resume.py::test_resume_continues_checkpoint_and_sends_only_remaining` | The question is answered with Yes |
| The three proofs of the helpers of 10.1 | As said there |

Of the points left open in 0.1 that name 1.1, these are taken in above: 154, 159, 160, 161, 178 (in `test_no_changes_nothing` and `test_nothing_else_starts_during_a_test_email`), 189, 199, 200, 209, 238. The
others (181, 183, 208, 210, 211, 220) are small; the test writer takes them along where the same check is being changed anyway, and leaves the rest.

---

## 12. Test data, and no real-data gate

Everything comes from the made-up office of 0.1. New: a damaged workbook (bytes that are no workbook), a workbook whose active sheet is its second one, and a second sheet with other clients. Nobody needs real client files:
1.1 changes when an email is put together and when it may go, not what stands in it, and the golden emails watch the latter.

---

## 13. How the nine steps run, and the exit gate

| Step | In 1.1 | Done when |
|---|---|---|
| .1 | This plan; Codex checks it read-only | Every point is fixed or answered (Section 15); commit |
| .2 | The helpers (10.1), then the files of Section 6 in their order, then the changed checks of Section 11; a coverage pass | The new checks are red because the code is missing; every other check is green; commit |
| .3 | The code, in the locked order | The whole suite is green but for logged disputes; commit |
| .4 | Only if there is a dispute | Ruled; commit |
| .5 | Codex's break-it tests, new files only (`tests/test_breakit_1_1_*.py`) | Every failure is sorted; commit |
| .6 | The defects are repaired; Codex reviews all code of 1.1. **Stop:** does the author want the second review? | Review saved word for word; commit |
| .7, .8 | Answers, with one independent checker; the test writer settles | Suite green; commit |
| .9 | **Stop:** the author's sitting. Then the gate below, the records, version 1.9.0 | Closed |

**1.1 is closed when all of these hold:**

1. The whole suite is green three times in a row in a clean copy, by the documented command, and the count is recorded.
2. No check is marked for 1.1 any more (`-m "pins_today(closes_in='1.1')"` finds none), and every check of Section 10 is there by its name.
3. `Phase 1.1 shown able to fail.md` has a line for every new or changed check, with its break.
4. The golden emails agree; only the BCC of the campaign `and` differs from 0.1's.
5. C4 (extended), C16, C18, C30 and C31 (first halves) and C33 have their checks; C1 to C14 still hold.
6. Only the files named in Section 8 differ from version 1.8.0, beside `CHANGELOG.md` and the version.
7. The window with the line above the tabs fits a screen of 1280 × 720 px less the taskbar as well as it does today without it (a picture at the close).
8. The sitting: the author goes through the stories of the Build Plan, Section 5, row 1.1, in the practice window.
9. `CHANGELOG.md` has its entry; the staff note says what has changed; the version is 1.9.0. Nothing is released.

---

## 14. What stays unsafe after 1.1, and what is carried forward

- As the Build Plan says under 1.1: G1, G5, G44, G45, G74, G75, G76 and G145 (but for its Preview-mode case) wait for 1.2, G71 for 1.3, two PCs for Change 9.
- A run left unfinished by version 1.8.0 in Preview mode still has its opened emails noted as sent, and Resume would really send the rest (G3, G146). The staff note says: do not continue such a run.
- The saved session is one for all PCs (until Change 9): another PC's automatic save can replace it, so C33 holds for one PC.
- Closing the app with failed clients left is not asked about: they are forgotten, as today (G75, 1.2).
- A workbook asked for while another one is being read is passed over, as today (G66). A folder that breaks off half-way still looks complete (G69).
- An error line of Outlook still says "then use Resume to continue", also during a run in Preview mode.

---

## 15. Codex's check of this plan

*(to come)*

## 16. Choices made while coding

*(to come, word for word, at step .3)*
