# Phase 1.1 Plan — Safe buttons: one run at a time, asked first, sent from what is on screen

> **What this file is.** The plan of sub-phase 1.1 of the Build Plan (`BUILD_PLAN.md`, Section 3), the first one that changes the
> app: what is built, in which order, with which words, and how we know it is right. The test writer writes the checks from this
> file and from the Brief, before any code, so it is long and exact on purpose (Build Loop rule 4).
>
> **Status: BUILT, and the gate is met (02-01-2027, Section 17); it waits for the author's yes to close.** Approved for tests on 02-01-2027. Codex has checked it; each of its 19 points is settled or answered (Section 15). The checks are
> written (02-01-2027); where their writers found this plan unclear or wrong, it has been corrected (Section 15.1).
>
> **For the author, in six lines.** Resume Previous and Retry Failed ask before they send. Every button sends what is on the screen
> at the click, and waits until the list and the client folder have been read. Only one thing goes out at a time. Preview mode
> never counts as sent, and never says so. Closing the app during a run finishes the email in hand first. Before another
> list, a profile or a new session the app says whose email failed, and asks (closing the app or a new *Start Sending* still forgets them: 1.2). Sections 1 to 4, 7 and 13 are written for you; the others are the working detail.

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
  Start Sending after a stop still emails the first clients again (G5, G145); and after a stop that left both groups Retry Failed still
  loses the clients not yet tried (G45). (Resume Previous keeps the failed ones behind Retry Failed while the app is open, but still says `Successfully sent` and closes the run: the rest of G44.) The questions are the chance to notice it: they name the first addresses.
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
| **C33** | Built: the session is saved when a run starts and when it ends; without the first save the run does not start; in between nothing else is saved over it |
| **C7** | Repaired: its known gap after a Rescan (G14) and its relatives (G50, G63, G64) |
| C1 to C3, C5, C6, C8 to C14 | Must hold as they do today. C3's known gap (G43) closes here. Their checks from 0.1 stay green, changed only where Section 11 says so |

---

## 5. Technical choices (P-flags) and assumptions

| No. | Choice | Why |
|---|---|---|
| **P49** | On tab 1 *Browse…*, *Worksheet*, *Refresh* and *Apply* are greyed out during a run, and the line above the tabs says why. New Session, Load Profile, Save Session and a file dropped onto the tab bring message 11 | A greyed-out button prevents a click that leads nowhere; a menu and a dropped file cannot be greyed out next to a reason |
| **P50** | **What counts as another list:** a file chosen with *Browse…* or dropped, always; a list read from another sheet, another heading row or another first column than the one on the screen, by whatever way. *Refresh* and *Apply* that read the same place again are the same list | The row numbers belong to that place. *Refresh* after G42 or with a number typed but not applied reads another place, and is caught by the same rule |
| **P51** | **Closing during a run** does not block the window: the app refuses the close, cancels the run, greys itself out, and closes by itself when the run has ended. After `config.CLOSE_WAIT_SECONDS` (30) it asks (message 13), but only while Outlook really has an email in hand: as long as the app is only noting an answer down, it goes on waiting. If the person then closes anyway and Outlook still has not answered, the program ends at once | Waiting inside the close would freeze the window. The usual way out destroys the waiting thread, and Qt then ends the program with an error report. Ended while an answer is being noted down, the app would send that email a second time (Codex, point 2) |
| **P52** | **One reading of a client folder counts as a whole.** `read_folder()` collects the files in the worker thread and changes nothing; `take_over()` exchanges them in the window's thread. A reading nobody wants any more stops at its next file, and its end begins the one that is wanted | It cures G14, G50, G63, G64 and G65 at their one root, and leaves no moment in which two threads use the same list |
| **P53** | The emails are still put together when the Send tab is opened (for its numbers), and once more at each click of the four send buttons. Meanwhile the pointer is that of a busy program, over the whole app; when the question comes it is the usual one again | The Build Plan asks how that wait is shown (G95). Building them only once would bring back G47 and G48 |
| **P54** | *Withdrawn (Codex, point 9).* The client folder is waited for whether its files are switched on or not | C31 says so, and one rule is simpler than two |
| **P55** | The save of the session at the end of a run only writes into the app's log when it fails | Nothing hangs on it any more, and the automatic save tries again within three minutes. 1.3 is about saves that matter |
| **P56** | *Retry Failed* clicked while none of these clients is ticked says so and keeps its button. Today it says "No failed recipients found." and disappears | The button is the only note of these clients until 1.2 |
| **P57** | The Send tab is given three functions by the main window (`connect_to_window`); it does not know the other tabs | The layout of the app stays as it is: the main window joins the tabs |
| **P58** | When a reading ends while tab 5 or tab 6 is in front, that tab is made anew; tab 6 never while a run goes | Otherwise it goes on showing what was there during the reading (G65, G181) |
| **P60** | *File › Save Session* waits during a run too, with message 11 | It would put corrected texts and other ticks in the place of the campaign that is being sent; after a crash Resume would go on with those (C33; Codex, point 1) |
| **P61** | A thread that has told its result is waited for, without a limit, before another one takes its place or the window goes; and a request that comes in that moment is not passed over | It ends within a moment, and Qt ends the program when a running thread loses its object (Codex, point 7) |
| **P59** | Numbers that several files need stand in `config.py`, where this app keeps them; the words stand in `ui/send_texts.py` (Build Plan, Section 4) | Standard 6, in the place this app has |

**Assumptions** (they stand unless the author objects):

- **AM.** G63 and G64 (another folder chosen, or New Session, while a folder is still being read) are closed too, although question Q30
  named only the Rescan and the profile: it is the same gap in the same lines, and with the old files going out it is the worse half of it.
- **AN.** The words of Section 7.2 follow from the approved ones (one email instead of several, a run in Preview mode, the end of a
  cancelled one) and are not asked about one by one. (It was meant that the author sees them in the practice window. Claude did the sitting, Decided 71: so the author is pointed to Section 7.2 at the close,
  and may change any of them.)

---

## 6. The locked order

Each file's checks are green before the next one begins. "driver" means the changed helpers of Section 10.1.

| No. | File | ← Checks |
|---|---|---|
| 1 | `config.py` (two numbers) and `ui/send_texts.py` (new) | `tests/test_send_texts.py` |
| 2 | `core/attachment_matcher.py` | `tests/test_client_folder_reading.py`, its checks without a window; `tests/test_attachment_matcher.py` |
| 3 | `ui/tab_attachments.py` | `tests/test_client_folder_reading.py`, its checks with a window that look at tab 3 alone |
| 4 | `core/outlook_sender.py`, `ui/components/progress_log.py` | `tests/test_safe_buttons.py`: `test_log_line_of_a_preview_batch`, `test_progress_list_at_the_end_of_a_preview_run` |
| 5 | `ui/tab_send.py`, `ui/tab_excel.py`, `ui/main_window.py`, in this order | `tests/test_safe_buttons.py`, `tests/test_one_thing_at_a_time.py`, `tests/test_another_list.py`, the rest of `tests/test_client_folder_reading.py`, and every check of Section 11 |
| 6 | `CHANGELOG.md`, `config.APP_VERSION` = `"1.9.0"` | at the close (.9) |

The three files of No. 5 are green together: each of them needs the other two. Whatever looks at tab 5 or 6, or clicks a send button, belongs to No. 5.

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
| `Nothing to Retry` (title as today) | `None of the clients whose email failed is ticked in the list on the screen.\n\nIf they are still in the list, tick them on the Recipients tab and click Retry again.` |
| 9 to 11 during a run in Preview mode | `Emails are being opened in Outlook.` in the place of `Emails are going out.`; 9 then ends after `do not change this run.`, because such a run leaves nothing to resume |
| 12 during a run in Preview mode | `Emails are still being opened in Outlook. Are you sure you want to exit?` |
| 13 during a run in Preview mode | `Outlook has not opened the last email yet (to chandra@example.com). Close the app anyway?` |
| The line at the bottom while the app waits to close | `Finishing the email being sent, then the app closes…`; in Preview mode `Finishing the email being opened, then the app closes…` |
| The progress line after Cancel in Preview mode | `Cancelling — finishing the email that is being opened…` (for a real run as today) |
| 14, added to the questions `New Session?` and `Load Profile?` | After their own text and a blank line: `2 clients of the last run have no email yet, because it failed:\nbharat@example.com, eshan@example.com\n\nIf you go on, the app can no longer offer them for Retry.` |
| The status line while the list or the folder is being read and the Send tab is open | The first sentence of 6 or 7: `The Excel file is still being read.` / `The client folder is still being read.` |
| The status line during a run in Preview mode | `Opening the email to asha@example.com (1/8)…` and `Opening: 3/8 — about 5s left` (the time as today; without it `Opening: 3/8`) |
| 16 with failures, title `Preview Finished with Errors` | `6 emails were opened in Outlook, 2 could not be opened. Nothing was sent.` |
| 16 after a cancelled run, no box | `3 emails were opened in Outlook, then the run was cancelled. Nothing was sent.`; with failures `2 emails were opened in Outlook, 1 could not be opened, then the run was cancelled. Nothing was sent.` (The email in hand still opens after the click, and closing the app cancels too: so nothing is said about the moment or the click) |
| 17, in the progress list | `Three emails in a row could not be opened, so the app stopped.` |
| *Resume Failed*, when the progress file cannot be read at the click (another program holds it) | `The saved progress of this run could not be read just now. Please try again in a moment.` (The other two reasons as today.) The same words come when the run has gone on elsewhere while its question stood open (P68): not quite exact there, but they lead to the right click |
| A run in Preview mode that breaks off with an error | The line and the status line as 16 (without `then the run was cancelled`), and the same sentence below the error, after a blank line, in the box `Send Error` |
| The status line after 17 | As 16 with failures: `2 emails were opened in Outlook, 3 could not be opened. Nothing was sent.` |
| 17, when the run was begun with another button than *Start Sending* | `… Please check Outlook, then click Resume Previous again.` · `… then click Retry again.` |
| The signs in front of the lines of a run in Preview mode | 15 `ℹ` · the line after Cancel `⚠` (as today) · the last line `ℹ`, with failures `⚠` · 17 `✗` |
| Above the progress list after a run in Preview mode | `Opened: 8/8` (opened / opened and failed) |
| The app's log | `Batch complete: 8 displayed, none sent, 0 failed, cancelled=False`; the stop: `Stopped after 3 consecutive failures — Outlook may be unavailable. Nothing was sent.`; closed while Outlook was busy: `Closed while Outlook was still opening the email to …; nothing was sent`. In either mode, when Outlook answers at the very last moment: `Not closed yet: Outlook has answered after all, and that is noted down first` (in Preview mode without `, and that is noted down first`) |

Every other word of the app stays as it is, among them `Are you sure you want to send 8 emails?`, `Starting: Displaying emails`, every
word of a real run and its end, and `Found incomplete session: 2/8 sent` (1.2).

---

## 8. The files: what each one offers, and its rules

New functions are described in full, as in Standard 4. In the old files only what a change touches gets that form.

### 8.1 `config.py`

| Name | Value | Meaning |
|---|---|---|
| `CLOSE_WAIT_SECONDS` | `30` | So long closing waits for the email in hand before it asks (message 13) |
| `ADDRESSES_NAMED` | `3` | So many addresses a question names before "and N more" |

### 8.2 `ui/send_texts.py` (new)

Titles: `TITLE_CONFIRM_RESUME`, `TITLE_CONFIRM_RETRY`, `TITLE_PLEASE_WAIT`, `TITLE_NOT_STARTED`, `TITLE_NOTHING_TO_RETRY`,
`TITLE_SENDING_IN_PROGRESS`, `TITLE_FAILED_EMAILS_LEFT`, `TITLE_PREVIEW_FINISHED`, `TITLE_PREVIEW_FINISHED_WITH_ERRORS`,
`TITLE_PREVIEW_STOPPED`, each with the words of Section 7. Messages without a number: `EXCEL_IS_BEING_READ` (first sentence of 6),
`EXCEL_IS_BEING_READ_MESSAGE` (6), `FOLDER_IS_BEING_READ`, `FOLDER_IS_BEING_READ_MESSAGE` (7), `SESSION_NOT_SAVED` (8),
`NOBODY_TICKED_TO_RETRY`, `PREVIEW_STOPPED_LINE`, `NO_ADDRESS`, `RUN_CANNOT_BE_READ`. The names of the buttons: `BUTTON_START`, `BUTTON_RESUME`, `BUTTON_RETRY`. Whose emails:
`STILL_WAITING`, `EMAIL_FAILED`.

**`addresses` is always one entry for each client (row), in the order of the list:** the To line of that client's email, several addresses joined by `"; "`; `""` for a client without one. Two
clients with the same address are two entries. Clients are counted by these entries, never by their addresses.

| Function | Gives |
|---|---|
| `name_addresses(addresses: list[str]) -> str` | The first three, and `and N more`; an empty address is `(no address)`; `""` for an empty list |
| `format_start(started_at: str \| None) -> str` | `28-12-2026 at 22:08` from the saved moment; `""` when it is missing or cannot be read |
| `ask_to_resume(addresses, waiting_count: int, sent_count: int, planned_count: int, started_at: str \| None) -> str` | 1, with 2 when `waiting_count` is more than the number of addresses |
| `ask_to_retry(addresses, failed_count: int) -> str` | 3, with its "Attention" when `failed_count` is more than the number of addresses |
| `ask_to_open(count: int, whose: str = "") -> str` | 4; 5 with `STILL_WAITING` or `EMAIL_FAILED` |
| `wait_for_the_run(is_preview: bool) -> str` | 11 |
| `describe_running_run(is_excel_tab: bool, is_preview: bool) -> str` | 10 or 9 |
| `ask_to_close(is_preview: bool) -> str` · `ask_to_close_anyway(address: str, is_preview: bool) -> str` | 12 · 13 |
| `describe_closing(is_preview: bool) -> str` · `describe_cancelling(is_preview: bool) -> str` | The line at the bottom · the progress line after Cancel |
| `ask_before_another_list(addresses) -> str` · `note_failed_clients(addresses) -> str` | 14 · its form for the other two questions |
| `describe_opened_email(address) -> str` · `describe_email_being_opened(address, current, total) -> str` · `describe_opening(current, total, time_left: str) -> str` | 15 · the two status lines |
| `describe_preview_end(opened_count: int, fail_count: int, is_cancelled: bool) -> str` | 16 in its four forms |
| `describe_preview_stop(button: str) -> str` | 17, naming the button the run was begun with: `BUTTON_START`, `BUTTON_RESUME` or `BUTTON_RETRY` |

### 8.3 `core/attachment_matcher.py`

| Offers | Rule |
|---|---|
| `FolderReading` (a dataclass): `files: list[tuple[str, str, int]]`, `total_size: int`, `error: str` | What one reading has found |
| `read_folder(directory: str, recursive: bool, extensions: list[str] \| None = None, is_given_up: Callable[[], bool] \| None = None) -> FolderReading` | Reads the folder through `scan_directory()` and **changes nothing in the matcher**. Asks `is_given_up()` before each file and stops when it says yes. After an error in the middle: what was found until then, and `Error scanning: …` in `error`. Writes `Scanning directory: …` into the log |
| `take_over(reading: FolderReading) -> tuple[int, str]` | From now on these files count, as a whole; every remembered answer is forgotten; the count, the size and the time are those of this reading. Gives the number and `Found 5 files (315 B)`, which also goes into the log; after an error it gives `0` and the error, while `total_files` and `total_size` hold what was found until then, because these files count |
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
- **A folder that cannot be opened** is as today (G97): the Folder field shows its name, and the folder before stays in use. *Browse…* says so in a message box (`Error`), a profile or a restore says nothing. A reading of the
  folder before that is still going goes on to its end and counts. A reading that breaks off is as today (G69).

### 8.5 `core/outlook_sender.py` and `ui/components/progress_log.py`

- `send_emails_batch(…, display_only=True)`: the two log lines of 7.2, and `aborted_reason` with `Nothing was sent.` in the place of `Fix the problem,
  then use Resume to continue.` A real batch is unchanged to the letter.
- `ProgressLog.end_preview(message: str, opened_count: int, fail_count: int) -> None`: one line (`ℹ`, with failures `⚠`), the summary `Opened: …`, and the bar goes.

### 8.6 `ui/tab_send.py`

| Offers | Rule |
|---|---|
| `connect_to_window(put_emails_together, get_reason_to_wait, take_session) -> None` | The three functions of P57. `take_session()` takes the session as it stands and gives back the function that saves exactly that (P66). Never called (the tab alone): the emails of `set_emails()` are used, nothing waits, and there is no session to save |
| `run_ended` (signal) | No email goes out any more, however the run ended; the box about it has not come yet |
| `run_told` (signal) | That box, if there was one, has been closed. `send_completed(dict)` stays as it is |
| `is_preview_run() -> bool` | Whether the newest run only opens its emails |
| `get_address_in_hand() -> str \| None` | Whose email Outlook has in hand at this moment; None between two emails, and from the moment Outlook has answered, also while the app is still noting that down. Asked of the worker itself (`SendWorker.address_in_hand`, set in its thread), because a signal comes later |
| `cancel_run() -> None` | As the Cancel button |
| `wait_for_ended_threads() -> None` | P61: waits for the threads of a run, a test email or an attempt to connect that have told their result; never for one that is still at work (tabs 1 and 3 have `wait_for_ended_thread()`) |
| `get_failed_clients() -> list[str]` | The addresses behind *Retry Failed*, in the order of the list |
| `clear_leftovers() -> None` | The emails, both buttons, the progress list and the numbers of the campaign before go, and the clients behind *Retry Failed* are forgotten: no later run brings them back, and nobody is asked about them a second time. The status line says `Ready`. The record of an unfinished run on the disk stays |

**Which button can be clicked** is decided in one place, `_update_buttons()`:

| Button | Can be clicked when |
|---|---|
| Start Sending, Resume Previous, Retry Failed | Outlook is connected, no attempt to connect is going, no run and no test email is going |
| Send Test Email First, Refresh beside "Send from" | no run and no test email is going |
| Cancel | a run is going and has not been cancelled |

"A run is going" lasts until its end has been handled, also after Cancel while an email is still in hand. **Which buttons are shown** stays as today: Resume when the
tab is opened, or made anew after a reading (P58), while the record is unfinished, and after a run that was cancelled or stopped; Retry after a real run in which an email failed, until the next real run or `clear_leftovers()`; new is that it also stays after a Resume in which nobody fails, if an email of that run had failed before (D1). Both are
hidden while a run goes. After a worker error neither comes back by itself; when the tab is opened again Resume does, and Retry too if an email had failed before the error (P63). After a run in Preview mode, also one that broke off, both stand as before it.

**Every click on one of the four send buttons**, in this order; whatever stops it changes nothing that came before:

1. Something goes already → nothing happens.
2. The list, or else the client folder (P54), is still being read → box 6 or 7.
3. The emails are put together from what is on the screen, and the Pre-Send Summary follows. The status line stays. The click works with these emails to its end, whatever
   happens while its question stands open.
4. Nobody to send to → today's boxes (`No emails to send.`, `No emails to test.`, `Resume Failed` with its two texts), or `Nothing to Retry` with its new text (P56).
5. The question: Start as today, in Preview mode 4; Resume 1 (with 2) or 5; Retry 3 or 5; the test email as today. **No:** the record, the buttons, the
   lines and the status line are as before, and the click has saved nothing. (The automatic save goes on as always; it may fall into the time a question stands open.)
6. (Not for the test email.) The session is saved **as it was at the click**, like the emails (P66). It fails → box 8, and nothing else happens. Something else has begun to go out meanwhile → nothing happens (the second lock; nobody can bring that about by hand).
7. The mailbox chosen in "Send from" is taken. (For the test email this comes before step 5, as today: its question names the address it goes to.) A real run opens its record (Start, Retry) or goes on with
   the one there is (Resume). **A run in Preview mode opens, changes and closes no record**, and its worker notes nothing down, whatever the app still holds of a run before.
8. The run begins. Whether it is one in Preview mode was settled at the click, with the question; the tick is not read again.

- **Resume** reads the record only, until the Yes, also when it looks up why there is nothing to resume. **Retry** sends to the clients of the last real run whose email failed and who are ticked now. That run is
  the run together with the Resumes that went on with it: a client whose email failed before a Resume stays behind Retry, also when nobody fails in that Resume, and also when this client was not ticked at it (the question then says so).
  After the app has been closed, the first Resume brings back those who are ticked then; the others stay forgotten (P62; G75, 1.2).
- **The end of any run:** the buttons can be used again, the session is saved as it stands then, with whatever was corrected during the run (P55), `run_ended`; then lines and box; then `run_told`. After a worker error the record stays unfinished, and from then on nothing more is noted into it.
- **What the run was started with stays with it:** its emails, and the clients whose email fails, whatever is ticked, read or opened meanwhile.
- **The end of a run in Preview mode:** the line, the status line and the box say how many emails were opened and that nothing was sent. What stood there
  before comes back: Resume when the record is unfinished, Retry when clients are left. Cancelled → no box, like a real one. Three failures in a row → 17. An error of the worker → the same numbers in the line, the status line and the box.
- **`set_emails()`** (the tab is opened, or a reading has ended): while something is being read the status line says that; while a test email is going out
  it stays as it is.

### 8.7 `ui/tab_excel.py`

| Offers | Rule |
|---|---|
| `is_reading_list() -> bool` | From the request until the rows, columns and ticks stand in the window, also in the moment in which the thread has ended and its result has not been taken in yet |
| `reading_ended` (signal) | After that moment; also when the file could not be read, after its box |
| `another_list_opened` (signal) | A list has been read that is another one (P50); told before its rows come into the window. Not for the first list of a window or after New Session |
| `may_leave_list` (a function, set by the main window) | Asked before another list is opened (P50): after the file was chosen or dropped, at a change of the Worksheet box, at *Apply* and *Refresh* when they would read another place. Not asked while a workbook is being read (that request is passed over, as today: G66). A request that comes when the rows stand in the window is never passed over (P61) |
| `hold_back(reason: str) -> None` | P49. `""` lets everything go again. *Validate Emails*, the column boxes and *Export Blank Template* stay usable |

- A **No** leaves everything: the list, the ticks, and after a change of the Worksheet box that box names the sheet on the screen again. A number typed under *Data starts at* stays in its box, and nothing is read.
- A file that **cannot be opened** leaves the list and the leftovers of the Send tab, as `another_list_opened` is not told.

### 8.8 `ui/main_window.py`

- `run_line`: a label above the tabs, shown during a run on tabs 1 to 5 (10 on tab 1, 9 on the others), hidden on tab 6 and as soon as the run has ended.
- **Putting the emails together** (`_put_emails_together() -> list[Email]`): what waits in the letter box is taken over, as today; the pictures, as today; **the Universal
  BCC box as it stands** (also when it is empty); one email for each ticked client, in the order of the list.
- **During a run nothing in the Send tab is made anew**, whether the tab is opened or a reading ends.
- **The reason to wait** (`_get_reason_to_wait() -> str`): 6 before 7.
- **New Session, Load Profile and Save Session** during a run: 11, before any question or file window. Otherwise the question of the first two, with the clients who have no email yet below it.
  After the Yes the leftovers of the Send tab go; after Load Profile tab 1 is in front.
- **Another list:** `may_leave_list` asks 14 when `get_failed_clients()` names somebody; `another_list_opened` clears the leftovers.
- **Closing** (`closeEvent`): no run → as today. A run: 12. No → everything goes on. Yes → the run is cancelled, the tabs and the menus are greyed out, the line
  at the bottom says what it waits for, and when `run_told` comes the window closes by itself. A second click on the X does nothing, also while the box at the end of the run or one of the two questions stands open. If the run has ended
  while the question stood open, the window closes at once. The thread of the run is waited for before the window goes.
- **30 seconds after the Yes**, and every 30 seconds after that:
  - Outlook has no email in hand, because the app is still noting its answer down → it goes on waiting, without a question.
  - Otherwise everything can be used again, and 13 is asked. **No** → the app stays open, also when the run has ended meanwhile; the run ends as cancelled, and Resume offers the others. The clock stops: 13 comes again only after another click on the X and another Yes. **Yes** → looked at once more: the
    run has ended → the window closes as usual; the place of the window is saved and the last line of the log is written (either may take a moment, in which Outlook may answer); then Outlook is looked at last: it has answered and the app is noting that down → the log says so too, and it waits again as after the first Yes; it still has the email → the log says `Closed while Outlook was still busy with the
    email to …: nobody knows whether it went`, **the session stays as it was saved when the run started**, and the program ends at once (`_end_program()`).
- The clock of these 30 seconds stops when the run ends, so a box about the run that nobody has closed yet does not bring 13.

### 8.9 Names the checks hold on to

The driver and some checks find their way by these names. Changing one is a dispute for the test writer, not a choice of the coder:

- one `QTimer` of `config.CLOSE_WAIT_SECONDS`, held by the main window as its child; `_end_program()` as a method of the main window, called last; `window.run_line`;
- the five worker classes and where they are kept (`_send_worker`, `_test_worker`, `_init_worker`, `_load_worker`, `_scan_worker`); each tells its result last in `run()`; the signal `done` of `_init_worker`;
- `EmailBuilder.build_email()`; on the main window `_load_profile()` and `_apply_profile()` (the practice button);
- for the two oldest files of checks, on the Send tab: `_retry_failed()`, `_resume_sending()`, `_launch_send(emails)` with one argument, `_emails`, and an `_on_finished(results)` that also works when no run was launched.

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
| Save Session during a run | Message 11; the saved session stays the one being sent | `test_saved_session_is_not_touched_during_a_run` |
| A reading ends during a run while the Send tab is in front | Nothing in the tab changes, and Retry names the run's own failed client | `test_only_cancel_can_be_used_during_a_run` |
| The clients behind Retry were left with a Yes, and the next run is one in Preview mode | Retry does not come back, and nobody is asked about them again | `test_left_clients_never_come_back` |
| A worker error, then a run in Preview mode, then Resume | The opened emails are noted nowhere; Resume reaches everybody who is waiting | `test_preview_run_leaves_every_record_alone` |
| A click or a request after a thread has ended, before its result has been taken in; or while it is only ending | The click waits; the request is carried out | `test_moment_between_a_thread_and_its_result` |
| Another folder that cannot be opened while one is being read | The reading goes on and counts | `test_folder_chosen_during_a_reading_is_read` |
| Another folder, the same folder, a profile's folder or New Session while a folder is being read | The folder that is shown is read to its end; no old file counts | `test_folder_chosen_during_a_reading_is_read`, `test_new_session_during_a_reading_leaves_no_file` |
| The session cannot be saved at the start | Nothing was sent, no record was opened | `test_run_does_not_start_when_the_session_cannot_be_saved` |
| The app dies during a run | The restored session is the one being sent | `test_crash_brings_back_what_was_being_sent` |
| The last email of the run is in hand when the app is closed | Its box comes, then the app closes | `test_closing_with_the_last_email_in_hand` |
| Outlook hangs while the app is being closed | After 30 seconds a question; both answers work | `test_outlook_does_not_finish_the_last_email` |
| Outlook has answered, and the save of the progress is slow | No question; the app waits until it is noted | `test_slow_save_is_never_cut_off` |
| Another list cannot be opened | Nothing is lost | `test_list_that_cannot_be_opened_leaves_everything` |
| No to message 14 at the Worksheet box | The box names the old sheet again | `test_asks_before_failed_clients_are_left` |
| *Refresh* reads another sheet than the one on the screen (G42), or with a number typed but not applied | It counts as another list | `test_refresh_that_reads_another_place_is_another_list` |

---

## 10. The checks

They use the driver, the made-up office and the pretend Outlook of 0.1 (plan of 0.1, Sections 8 and 9), and follow its rules (its 10.1): a check names its rule or gap,
looks at the whole end state and waits by the driver's own names. It is red before the code exists, because what the plan asks for is missing. (Of the 273 variants in the five new files at step .2 18 are green from the start, and have to be: they hold what 1.1 must not lose. The evidence file names each with its reason, in its Section 5.) After step .3 the break named here is planted in a throwaway copy of the finished code, and the check must turn red once more (`Phase 1.1 shown able to fail.md`).
S-CANCEL2, S-STOP3 and S-ERRORS2 are the standard starts of 0.1. "Waiting" is a run cancelled after 2; "failed" a run in which rows 1 and 4 failed.

### 10.1 What changes in the helpers (first of all)

- `click_resume(answer)` announces `Confirm Resume`, `click_retry(answer)` `Confirm Retry`. `answer=None`: no question comes, because the click ends in another box.
- New titles in `constants.py`, each with the words of Section 7; `TITLE_COMPLETE_IN_PREVIEW_MODE` becomes `Preview Finished`.
- `close_normally()` and `restart()`: after a Yes during a run the window has not closed yet when `close()` comes back. The driver then lets go whoever of this window stands at a hold,
  as an Outlook that answers would, and waits until the window has closed.
- The steps that open another list, a profile or a new session can answer message 14, or the longer question.
- `dialogs.answer()` can be given something to do before the answer is handed over, for what happens while a box stands open.
- `buttons()` also names the Refresh beside "Send from" (so the table `READY` in `test_safety_net_send_flow.py` has one line more).
- A worker can be held after it has told its result, and the driver can wait for what the window does by itself (closing included) **before** it lets its own threads go: otherwise the clean-up of the driver hides a wait the app has forgotten. A window counts as closed when its close was accepted, never because it is hidden: before a restart it is hidden all the time.
- Four proofs of the helpers look at the emails, or at the matcher's own list, while a folder is half read (`test_readings_wait_at_their_hold` in two variants, `test_held_folder_hands_out_its_files_by_name`, `test_reading_of_a_small_folder_waits_at_its_end`). From now on nothing counts before the reading has
  ended: they look at where the reading stands, not at the emails. A fifth one (`test_close_knows_by_itself_whether_a_run_goes`, its first variant) closes a window that has lost sight of a run which stands at a hold: the app now waits
  for that run's thread before it closes (P61), so the proof lets the hold go meanwhile.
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
| `test_reading_changes_nothing_until_it_is_taken_over` | The matcher alone: folder A scanned; `read_folder()` of a fuller folder; then a code asked that nobody has asked before; `take_over()`; asked again | The answer of folder A until the takeover, then that of the new one; count and size of the new reading | Fill `file_index` while reading |
| `test_take_over_forgets_every_answer` | Answers for codes with and without a file, one code and two with AND; then a reading with other files | Every answer is that of the new files | Keep `matches` |
| `test_given_up_reading_stops_at_its_next_file` | `read_folder()` with an `is_given_up` that says yes after two files | Two files | Never ask it |
| `test_error_in_the_middle_keeps_what_was_found` | `scan_directory` raises after two files | `Error scanning: …`, count 0, and the two files count, as today | Drop them |
| `test_counts_go_with_their_folder` | Folder A scanned, then `set_directory(B)` | `total_files` and `total_size` are 0 until B has been read | Leave them |
| `test_scan_without_a_folder_changes_nothing` | `scan()` after `clear()` | `(0, "No directory set")`, no file | Read the last folder |
| `test_look_during_a_rescan_finds_the_files[preview, test matching]` | A Rescan held after three files; a look at Harsha (208) there; release | The file is found during the Rescan and after it (replaces the checks of G14 for a look) | Empty the list at the start |
| `test_file_added_before_a_rescan_counts_after_it` | A new file for 201; Rescan held, released | Not there during the reading, there afterwards, in Preview and on the Send tab | Do not take over |
| `test_profile_after_an_earlier_folder_gives_everybody_their_files[before the first file, after three files]` | The flow list and folder read; then `other_profile`, its folder held, its list arriving first | After the reading `5/5 identifiers matched` and every email with its own file | Leave `total_files` |
| `test_folder_chosen_during_a_reading_is_read[another folder, the same folder, by a profile, twice another one, one that cannot be opened]` | A reading held after three files; for "the same folder" a file is added and one taken away meanwhile; then the choice; release | Exactly the files that lie now in the folder that is shown, by their names; the line `Found N files` of that folder. For the last one the files of the first folder, all of them, and the box `Error` | Return while a reading goes |
| `test_new_session_during_a_reading_leaves_no_file` | A reading held; New Session; release; then another list with the same codes | `No folder selected`, no bar, *Rescan* grey, no file in any email | Take the reading over |
| `test_numbers_follow_the_reading[send tab, preview tab; folder, list]` | No file for everyone. A new folder (or list) whose reading is held before its first file; the tab is opened; release | The status line says the first sentence of 7 (or 6), later `Ready: 8 emails to send` and `With attachments: 8`, and each email has its client's own file by its name; Preview shows the client and the file of the new reading | Do not join `reading_ended` |
| `test_moment_between_a_thread_and_its_result[folder, list; click on Start, another request]` | (1) The thread has ended, and its result still waits in the queue of the window: Start is clicked. (2) The result has been taken in, and the thread goes on for a moment: another folder, or another list, is asked for | (1) Box 7 or 6. (2) The folder or list that was asked for is read; nobody's request is passed over; no thread is left without its object | Ask whether the thread runs, in the place of the app's own note; separately, do not wait for it |
| `test_scan_error_ends_the_waiting` | `read_folder` raises; then Start | Box `Scan Error`; afterwards Start asks its question | Leave the flag set |

### 10.4 `tests/test_safe_buttons.py`: questions, what is sent, the saved session, Preview mode

**Questions**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_question_before_resume_and_retry[resume, retry; send, display]` | Waiting, or failed; the click, Yes, to the end | The box with its title and its whole text (the start taken from the record); then exactly these clients are handed, or only displayed | Do not ask; separately, give the number of all emails |
| `test_no_changes_nothing[start, resume, retry; send, display]` | After a stop by three failures (S-STOP3), so that Resume and Retry both stand there; the click with No | Record, both buttons, lines, status line, the session file byte for byte (the automatic save does not fire in this check), Outlook's items and the newest worker as before (point 178) | Open the record before the question (with Resume this cannot be seen: opening writes nothing); separately, save the session before it |
| `test_question_comes_every_time` | Resume cancelled after its first email, and Resume again | Two questions, 6 and 5 emails | Ask once |
| `test_question_says_who_is_not_ticked[resume, retry; also two clients with one address, and one client with two addresses]` | Waiting with two of six unticked; failed with one of two unticked; the same on a list in which two of these clients share an address, and one where the ticked client has two | The "Attention" with the number of clients, never of addresses; after a Yes only the ticked ones are handed | Count different addresses; separately, count every address |
| `test_retry_with_nobody_ticked_keeps_its_button` | Failed; only rows 0 and 2 ticked; Retry; then rows 1 and 4 ticked, Retry, Yes | The new text; the button stays; then both get their email | Hide the button |
| `test_start_asks_as_before` | Start, real run | `Are you sure you want to send 8 emails?` | Another word |

**What is sent**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_buttons_send_what_is_on_the_screen[start, resume, retry, test email; letter, file for everyone, ticks, list]` | The Send tab is in front with its emails; then one of the four changes, and the tab is not opened again before the click: the letter is typed into its box and its timer (300 ms) is still running; the file and the ticks through their own tabs' parts; the list is read anew with `reading_ended` cut off from the tab; the click | The emails that are handed over carry the change, and the summary shows it (not for the letter: the summary holds only numbers); for "ticks" only those ticked now (Start, test email: the first one ticked now) | Use the emails of the last opening |
| `test_universal_bcc_as_it_stands_at_the_click[typed last, emptied, replaced; start, resume, retry]` | The letter first, then the BCC box alone; the click | Every email carries the box as it stands, or none | Read the box only when the letter changes |
| `test_golden_emails_through_resume_and_retry` | The golden campaign `or`; Bharat refused; cancelled after 3; Resume, in which Eshan fails (no address); accept everything; Retry (point 160) | After the cancel `Retry 1 Failed`, after Resume `Retry 2 Failed`, after Retry `Retry 1 Failed` (Eshan: an address nobody can send to). The nine emails that went are those of the golden file, by row and content, each sent once | Build Resume's emails without CC and BCC |
| `test_golden_emails_in_preview_mode` | The golden campaign `or` with Preview mode ticked (point 161) | The nine handed entries are displayed once each, as the golden file has them, and none is sent; Eshan fails before Outlook is asked; box `Preview Finished with Errors`: `9 emails were opened in Outlook, 1 could not be opened. Nothing was sent.` | Display without the files |
| `test_delay_holds_for_resume_and_retry` | The delay box at 5; waiting, Resume; failed, Retry (point 199) | Five pauses of 5, then one | Launch Retry with 0 |
| `test_mailbox_stays_through_a_run[corrected letter, coming back to the tab]` | Two mailboxes, the second chosen; the thing named happens during the run (point 200) | All eight go from the second one | Select the first one in `set_emails()` |

**The saved session**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_session_is_saved_first_and_last[start, resume, retry, preview, cancelled, stopped, worker error]` | The order is written down in which the session is saved, the record is opened and the worker starts; in a pause the letter, the files for everyone and the ticks are corrected; then the run ends as the variant says | Session, record, worker, in this order (Preview: no record); until the end the file holds what stood there at the click; afterwards, before the box is closed, it holds the corrections | Save between the record and the worker; separately, after the worker; separately, not at the end; separately, the session of the click once more at the end |
| `test_session_that_cannot_be_saved_at_the_end_harms_nothing` | The file is held open by another program when the run ends (P55) | The end of the run is as always; the app's log has the error | Show a box, or keep the buttons grey |
| `test_saved_session_is_not_touched_during_a_run[save session, closed anyway]` | During a run another letter and other ticks; then File › Save Session, or the app is closed while Outlook hangs (13, Yes); killed; Restore = Yes; Resume | Message 11 for the first; the restored session is the one the run was started with, and the rest gets its letter | Save there |
| `test_run_does_not_start_when_the_session_cannot_be_saved[start, resume, retry, preview]` | Another program holds the file open, so that Windows refuses the exchange; the click, Yes | Box 8; no worker, nothing handed or displayed, record as before; after the file is free the same click works (the file is held open inside the check, as `test_save_that_fails_is_told` does it) | Go on |
| `test_crash_brings_back_what_was_being_sent` | An older session saved; another subject and everybody ticked; Start; killed after 2; Restore = Yes; Resume | Rows 2 to 7 get the newer subject (replaces G70's second check) | Do not save at the start |
| `test_automatic_save_goes_on_after_a_run` | The automatic save fired during a run and after it, each with other ticks (point 189) | Nothing is written during the run; the later ticks afterwards | Leave it paused |

**Preview mode**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_preview_run_leaves_every_record_alone[no run before, waiting, failed, worker error before; to the end, cancelled, stopped, broken off]` | One of the three; then a run in Preview mode by Start | The record byte for byte as before (or none); Resume and Retry are offered as before; afterwards the real Resume or Retry reaches exactly its clients, each once | Record it; separately, do not bring the buttons back |
| `test_preview_run_by_resume_or_retry_changes_nothing[resume, retry]` | Waiting or failed; Preview mode; the click; then the real one | Displayed, then handed: the same clients | Close the record |
| `test_preview_run_never_says_sent[all opened, two refused, cancelled, stopped, broken off]` | The run | Lines with their signs, summary, status line, box and the app's log as Section 7 has them; the word "sent" stands only in "not sent", "none sent" and "Nothing was sent" | One of today's words |
| `test_preview_then_a_real_run` | A Preview run, the tick away, Start | Each client displayed once and handed once; the words of a real run | Take the run for a Preview one still |
| `test_log_line_of_a_preview_batch`, `test_progress_list_at_the_end_of_a_preview_run` | `send_emails_batch(display_only=True)` with the pretend Outlook, to the end and stopped; `end_preview()` alone, with and without failures | 7.2 | Today's words |

### 10.5 `tests/test_one_thing_at_a_time.py`: one thing at a time, during a run, closing

**One thing at a time**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_only_cancel_can_be_used_during_a_run[start, resume, retry, preview]` | The first email refused; parked at pause 1; look; leave the tab, untick that client, change the subject, start a Rescan that is held, come back; let the Rescan end while the tab is in front; look again; release | Only Cancel can be clicked, both times, Refresh beside "Send from" included; the status line, the numbers, the lines and the emails of the run have not changed; no second run; the end as without the visit, `Retry 1 Failed` included (replaces G43, G78, G40) | Rebuild the tab during a run; separately, switch each button alone |
| `test_nothing_starts_until_a_cancelled_run_has_ended` | The third email held; Cancel; come back to the tab | No button can be clicked; after the release Resume can | Free the buttons at the click on Cancel |
| `test_nothing_else_starts_during_a_test_email` | After a stop by three failures, so that Resume and Retry stand there; the test email held; come back to the tab | Start, Resume, Retry, the test and Refresh are grey, and the status line says `Sending test email...`; afterwards all can be used, and both buttons still stand there with their numbers (replaces G206; point 178) | Leave one out |
| `test_resume_and_retry_wait_for_outlook[connecting, refused, refused then connected]` | Waiting; restart with the connection held or refused | Resume is shown and grey; after the connection (not in `refused`) it can be clicked and reaches rows 2 to 7; nobody is marked as failed (replaces G46). Retry cannot be seen in this state by a person, because it is gone after a restart; so for it the answer of a refused connection is handled once more in a window that has it, and all three are grey | Enable Resume by the record alone |
| `test_connection_that_comes_during_a_run_frees_nothing` | A connected window; during a run the answer of a connection is handled once more | Start stays grey | Enable Start in that handler |
| `test_refresh_while_connecting_starts_no_second_attempt` | Point 209, as it stands there | | The two lines |
| `test_buttons_after_every_end[complete, with errors, cancelled, stopped, worker error, preview]` | Each end | Start, the test and Refresh can be used; the boxes for delay and Preview mode too; Cancel cannot | Leave the lock after a worker error |

**During a run**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_list_is_held_back_during_a_run[new session, load profile, dropped file]` | Parked; the step | Message 11, before any question or file window; the set-up and the run unchanged; after the run the same step works (replaces G160's first half) | Do not ask whether a run goes |
| `test_list_buttons_are_grey_during_a_run` | Parked; then released | Browse, Worksheet, Refresh, Apply grey, Validate Emails usable; afterwards all usable | Leave one out |
| `test_line_above_the_tabs[real, preview; complete, cancelled, stopped, worker error]` | During the run each tab once; then the end, with a tab other than the Send tab in front | 10, four times 9, nothing on tab 6; nothing after the end, before the box is closed | Show it always; separately, leave it after an error |
| `test_cancelling_a_preview_run_says_what_it_does` | The third held in Preview mode; Cancel; release | The line of 7.2; `3 emails were opened in Outlook, then the run was cancelled. Nothing was sent.` | Count what was open at the click |
| `test_correction_during_a_run_reaches_the_next_click` | During a run another letter and other ticks; Cancel; Resume | The run goes on with its own letter; Resume sends the corrected one, to the waiting clients ticked now, and its question names those left out | Rebuild the emails of the run |

**Closing**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_closing_finishes_the_email_in_hand[an email in hand, in a pause; start, resume, preview without a run before, preview by resume]` | `window.close()`, Yes; release | `close()` says no, the tabs and menus are grey, the line at the bottom says why, a second `close()` asks nothing; after the release the window closes by itself, and no thread of the run is left at that moment; the record has every email that went; after a restart Resume sends exactly the rest (replaces G10). Preview without a run before: no record, and a later Start reaches everybody; by Resume: the record as it was, and a later Resume reaches the same clients | Accept the close at once; separately, do not wait for the thread |
| `test_closing_with_no_goes_on` | No | The run goes to its end, nothing is grey, no session is written by the question | Cancel before the answer |
| `test_closing_with_the_last_email_in_hand` | The eighth held; Yes; release | Box `Complete`, then the window closes; the record is closed | Close before the box |
| `test_run_that_ends_while_the_closing_question_stands_open` | The run ends inside the answer to 12 | The window closes at once | Wait for a run that has ended |
| `test_outlook_does_not_finish_the_last_email[closes anyway, stays, finished meanwhile and Yes, finished meanwhile and No; real, preview]` | The third held; Yes; the 30 seconds are over (the timer is fired) | 13 with that address. Yes: the window's place is saved, the session is not, the line in the log, `_end_program()` is called. No: everything can be used; after the release the run is cancelled, and Resume offers the rest (a run in Preview mode leaves no record, so there a real Start reaches everybody). Finished while 13 stands open: after a Yes it closes as usual, after a No it stays open and can be used | Ask without an address; separately, end at once in the third case |
| `test_slow_save_is_never_cut_off[when the time is over, when 13 is answered]` | The third email has gone, and the save of its success is held; Yes to 12; the 30 seconds are over. Second variant: Outlook has the email when 13 comes, answers while it stands open, and the save is held; Yes | No question, or after the Yes no end: the app waits until the third is noted, then it closes; the log takes back that nobody knows about this email; a restart and Resume reach rows 3 to 7 alone | Ask only whether the run goes |
| `test_open_box_at_the_end_of_a_run_brings_no_question` | The last email in hand, Yes, release; the box `Complete` stands open while the 30 seconds end | 13 does not come | Leave the clock running |

### 10.6 `tests/test_another_list.py`: another list, and waiting for a reading

**Another list, and what is left of the last run**

| Check | What is done | What must be seen | The break |
|---|---|---|---|
| `test_leftovers_go_with_their_list[another file, the same file chosen again, another sheet, another start, profile, new session]` | Failed clients left, then the step with Yes; the Send tab | No Retry, none of the old lines, the numbers of the new list; Start reaches the new list (replaces G47 and the first check of G48) | Clear nothing; separately, clear only for another file |
| `test_left_clients_never_come_back` | Failed; the other list, Yes; there a run in Preview mode; then the first list again | No Retry after the Preview run, and no second question about them | Take the Retry button from what the record manager still holds |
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
| `test_send_buttons_wait[start, resume, retry, test email; list, client folder, client folder whose files are switched off after the Rescan has begun]` | The reading is held; the Send tab; the click | Box 6 or 7; nothing handed, the record as before, no session written; the status line says the first sentence; after the reading the same click works: with everybody's own file, or with the file for everyone alone in the last variant (replaces G65 and G48's loading checks) | Ask only for one of the two; separately, leave one button out |

### 10.7 What the test writers added

Rules that no row above named, each seen missing when a small fault was planted (the evidence file, Section 6): in `test_send_texts.py` `test_addresses_are_named_client_by_client`, `test_closing_waits_thirty_seconds`; in
`test_safe_buttons.py` `test_click_keeps_its_emails_while_its_question_stands_open`, `test_retry_counts_those_who_failed_before_a_resume`, `test_retry_stays_when_nobody_fails_in_the_resume` (D1), `test_pointer_is_busy_while_the_emails_are_put_together`, `test_two_locks_keep_a_preview_run_out_of_the_record`; in
`test_one_thing_at_a_time.py` `test_closing_when_the_worker_breaks_off`, `test_thread_that_is_only_ending_is_waited_for`; in `test_another_list.py` `test_nobody_is_asked_while_a_list_is_being_read`,
`test_profile_is_waited_for_until_both_are_read`, `test_first_list_of_a_window_takes_nothing_away`; in `test_safety_net_record_of_a_run.py` `test_second_stop_leaves_both_groups_on_offer`; 18 proofs of the helpers; and some variants more.
At step .8: `test_stopped_preview_run_names_its_button` in `test_send_texts.py` and `test_run_that_has_gone_on_elsewhere_is_not_continued` (P68) in `test_safe_buttons.py`.

---

## 11. Checks of 0.1 that change

The test writer takes the marker away, writes the new rule in the place of the fault, and gives the check a name without `today`; or drops it where a check of Section 10 says the same and more, and
writes that into the evidence file. **Nothing else of the 865 may turn red.**

| Checks | New rule |
|---|---|
| All 53 lines under "1.1" in `Phase 0.1 marked checks.md` | Section 8; the check of Section 10 that replaces each is named there, but for two: the corrected letter of a profile (G48) is held by `test_load_profile_ends_on_tab_1`, `test_buttons_send_what_is_on_the_screen` and `test_unfinished_run_survives_another_list`; the first half of G103 by `test_only_cancel_can_be_used_during_a_run` and `test_mailbox_stays_through_a_run` |
| G14 (5 lines), G50 (2), G63 (3), G64 (1) | 8.3 and 8.4 |
| G4 and G61: `test_universal_bcc_after_the_letter` (3 variants); `test_golden_emails[and]` | The box as it stands. In the golden file each of the nine handed emails of `and` gets `records@example.com`, by the rule that stands for `or` today (R6: not a second time where the client's own BCC has it, capitals counting); the file is now called `emails.json`. `test_preview_shows_neither_cc_nor_bcc` stays as it is (Change 3) |
| G181: `test_refresh_preview_keeps_the_old_clients_after_a_profile_load` (Codex's) | After Load Profile tab 1 is in front; opened again, Preview shows the new clients. A Refresh or a folder reading that ends while Preview is in front brings it up to date (P58) |
| `test_failed_clients_can_be_retried_after_a_look_at_another_list` | It is asked, and after a Yes they are gone (Q34) |
| Clicks that end in `Resume Failed` or `Nothing to Retry` say `answer=None`: in the checks of G71 (first save fails, two variants; end of the run), of G74 (nobody waiting ticked), of G76 (three variants) and of G45 (`test_today_g45_retry_that_fails_again_leaves_nobody_to_resume[emails refused]`) | Unchanged otherwise: these faults are 1.2's and 1.3's |
| `test_email_in_hand_when_the_app_dies_goes_out_twice` | The same fault; the address also stands in the question |
| `test_c4_start_asks_and_no_changes_nothing[display]`, `test_preview_mode_only_displays`, `test_buttons_in_every_state[after preview mode, running, cancelling]`, `test_practice_switches_do_what_they_say[client fails]` | The words and the box of a Preview run; the test button during a run |
| `test_closing_during_a_run[no, yes]` | The text of 12; Yes as in Section 10, *Closing* |
| `test_letter_changed_after_start[during the run]` (point 154), `test_restart_and_kill_differ[restart parked]` (point 159) | The line above the tabs; the marker goes |
| `tests/test_send_ux.py::test_finish_with_failures_offers_retry_of_only_failed_rows`, `tests/test_tab_send_resume.py::test_resume_continues_checkpoint_and_sends_only_remaining` | The question is answered with Yes |
| The five proofs of the helpers of 10.1 | As said there |
| `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent` (3 variants) | 8.6 and dispute D1: Retry stays after the Resume, and only once the app has been closed is nobody on offer. Otherwise unchanged: what is left of G44 is 1.2's |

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
| .3 | The code, in the locked order; then every break of Section 10 is planted, one at a time, in throwaway copies. A break that no check notices goes to the test writer | The whole suite is green but for logged disputes; every break is noticed; commit |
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
6. Of the app itself (`core`, `data`, `ui`, `utils`, `resources`, `config.py`, `main.py`, `requirements.txt`) only the files named in Section 8 differ from version 1.8.0, beside `CHANGELOG.md`.
7. The window with the line above the tabs fits a screen of 1280 × 720 px less the taskbar as well as it does today without it (a picture at the close).
8. The sitting: the author goes through the stories of the Build Plan, Section 5, row 1.1, in the practice window.
9. `CHANGELOG.md` has its entry; the staff note says what has changed; the version is 1.9.0. Nothing is released.

---

## 14. What stays unsafe after 1.1, and what is carried forward

- As the Build Plan says under 1.1: G1, G5, G44 (but for the Retry button while the app is open), G45, G74, G75, G76 and G145 (but for its Preview-mode case) wait for 1.2, G71 for 1.3, two PCs for Change 9.
- A run left unfinished by version 1.8.0 in Preview mode still has its opened emails noted as sent, and Resume would really send the rest (G3, G146). The staff note for 1.9.0 says: *Resume Previous* is on tab 6 before you have sent anything (an older sending, a colleague's, only a Preview)? Click neither it nor Start Sending: ask.
- The saved session is one for all PCs (until Change 9): another PC's automatic save can replace it, so C33 holds for one PC.
- Closing the app with failed clients left is not asked about: they are forgotten, as today (G75, 1.2). If their run is still unfinished, its next Resume brings back those who are ticked then; the others stay forgotten.
- Message 14 says that the app can no longer offer these clients for Retry. Once 1.2 remembers them that is not true any more: its plan must name this question, its words in the other two questions, and their checks.
- **The HTML view of the letter (G62)** is the one place where C31 does not hold yet: what somebody types there counts only after *Hide HTML*, as today. It is a fault of the letter box, which 1.1 does not touch, and is nobody's
  decision yet; its repair (one thing out of two) belongs to the letter.
- Closing the app while it is connecting, reading a file or sending a test email is as today.
- **G210** (new, older than 1.1; found by the independent checker of step .7): another program holds the progress file at the very moment the Send tab is opened → neither *Resume Previous* nor a word about the unfinished run appears, and whoever clicks
  *Start Sending* then emails those who have theirs already once more. Opened once more, the tab offers it. For 1.2, with its question 11: a file that is held for a moment is not a damaged one.
- **G98 has a second face:** *New Session* during a *Refresh*, before the workbook is opened → the old rows come back with everybody ticked while the tab says `No file selected`. Not decided yet; best taken together with G66.
- Of **G103** the half between two runs stays: *Refresh* beside "Send from" goes back to the first mailbox without a word (Change 8).
- A workbook asked for while another one is being read is passed over, as today (G66). A folder that breaks off half-way still looks complete (G69).
- An error line of Outlook still says "then use Resume to continue", also during a run in Preview mode.

---

## 15. Codex's check of this plan (02-01-2027)

Codex read the plan, the code and the helpers in a clean copy, read-only, on GPT-6.3-Astra at Ultra (Decided 69; seen in its session log). Its report, word for word: `Phase 1.1 Codex plan check.md`. 19 points, 8 of them
blocking. The coder made each of them happen, or looked it up in the code, before answering.

| No. | Weight | The point, in short | Right? | What was done |
|---|---|---|---|---|
| 1 | blocking | Save Session during a run puts another campaign in the place of the one being sent | yes | P60, C33, 8.8; the session is not saved at a forced end either |
| 2 | blocking | The end after 30 seconds can cut off the noting down of an email that went | yes | P51, 8.6 (`address_in_hand`), 8.8; `test_slow_save_is_never_cut_off` |
| 3 | blocking | A reading that ends during a run could rebuild the Send tab | in part | The trial already let the run go first; the plan did not say so. P58, 8.6, 8.8; the check now holds a Rescan |
| 4 | blocking | Retry could come back for a list that was left | in part | As before: right in the trial, missing in the plan. 8.6; `test_left_clients_never_come_back` |
| 5 | blocking | After a worker error a Preview run could be noted as sent | in part | The worker notes nothing in Preview mode (now said); after a worker error the noting down ends as well. 8.6 |
| 6 | blocking | What stands in the open HTML view is not what is sent | yes, left | It is G62, a known fault of the letter box that nobody has decided yet, and older than this plan. Named in Section 14 as the one exception of C31 |
| 7 | blocking | A result is no proof that the thread has ended | yes | P61, 8.6, 8.7; `test_moment_between_a_thread_and_its_result`. Two of the three places were safe in the trial; a list asked for in that moment was passed over |
| 8 | blocking | The locked order asks for green checks too early; gate 6 forbids the tests | yes | Sections 6 and 13 |
| 9 | should fix | The exception for switched-off client files contradicts C31 | yes | P54 withdrawn |
| 10 | should fix | Words of a cancelled or closed Preview run are not true | yes | 7.2, 8.2; the checks of Section 10.5 |
| 11 | should fix | Addresses are no count of clients | yes | 8.2 says what an entry is; the text for `Nothing to Retry` covers clients who are gone from the list |
| 12 | should fix | The automatic save may fall into an open question | in part | The rule now says that the click itself saves nothing. The automatic save is not stopped for a question: what it saves is what stands on the screen, as always. The dialog helper gets its action before the answer (10.1) |
| 13 | should fix | When Resume is shown; the connected case of G45 | yes | 8.6 says it exactly, the worker error included; Section 11 corrected |
| 14 | should fix | The test email needs its mailbox before its question | yes | 8.6, step 7 |
| 15 | should fix | A profile's folder that cannot be opened says nothing | yes | 8.4; a variant of `test_folder_chosen_during_a_reading_is_read` |
| 16 | should fix | Some timing checks could not fail | yes | 10.1 and the rows named there; P55 has its check |
| 17 | should fix | Some breaks would not be seen | yes | The rows of 10.3 and 10.4 |
| 18 | should fix | One golden client has no address | yes | Both golden rows of 10.4 |
| 19 | should fix | Retry while connecting, and point 178, had no real check | yes | 10.4, 10.5; a person cannot bring Retry into that state, so the handler is called |

Codex's last sentence: the tests may be written once the blocking points are settled, "provided the conflicting expected results and helper instructions above are settled in the same revision". They are.

### 15.1 What the test writers found in this plan (02-01-2027)

Six test writers (Opus 5.6, each with a clean slate; five wrote, the last one joined and looked for gaps) named 13 places that were wrong, unclear or silent. All were right; each is corrected where it stands: 5 (P53), 6, 7.2, 8.3, 8.6
(whom Retry reaches), 8.7, 8.8, 10, 10.1, 10.4, 10.5, 11, 14. New: 8.9 (the names the checks hold on to) and 10.7 (what they added). None is a question for the author.

## 16. Choices made while coding

Made at step .3 (02-01-2027). None changes what the author has decided.

- **P62. Who is behind *Retry Failed*** is kept in the Send tab as row and address, from the run's own emails, not from what is ticked or read meanwhile. At the first Resume after the app was closed
  only the record knows who had failed: those who are ticked then are taken from it. Clients who were left with a Yes for another list do not come back, also not when the same run is
  resumed later in the same sitting.
- **P63. After an error of the worker** the clients whose email had failed before it are not lost: *Retry Failed* comes back with *Resume Previous* when the tab is opened again. (Version 1.8.0 forgot them.)
- **P64. The record of a real run is closed first,** before the session is saved and before anything is shown: whatever goes wrong afterwards, the run on the disk is right. One function opens a record (`_open_record()`), one
  closes it (`_close_record()`).
- **P65. Cancel, too, is switched by `_update_buttons()`.** Closing the app after a click on Cancel does not cancel a second time, so the progress list has that line once.
- A run in Preview mode remembers at its start which of the two buttons are shown, and puts them back at its end.
- When a test email has gone out while something is still being read, the status line says that, not `Ready`.
- `keep_first_sentence()` in `ui/send_texts.py` is the one function beyond Section 8.2: it makes the status line out of message 6 or 7.
- A file chosen with *Browse…* or dropped carries a mark through its reading (`is_chosen_anew`), so that the same file chosen again counts as another list, and a *Refresh* does not (P50).
- The line above the tabs is kept slim (22 px): on a screen of 1280 × 720 px tab 1 is squeezed already without it.

**Found while the faults were planted (.3b), and repaired, each with its check in `tests/test_regressions_1_1.py`:** the keys Ctrl+1 to Ctrl+6, Ctrl+Tab and Ctrl+Shift+Tab still changed the tab while the window waited to close,
and put another line in the place of the one at the bottom (8.8); a folder chosen right after *New Session*, while the one before was still coming to its end, left `No folder selected` and no bar on tab 3 (8.4);
and a *Refresh* after only the capitals of the sheet's name had changed in Excel counted as another list, so that *Retry Failed* went without a question (P50, Q34).

**Made at step .6, after Codex's break-it checks** (`Phase 1.1 Codex break-it checks.md`: 14 checks, 10 of them red, all ten repaired):

- **P66. The session is taken at the click** and saved after the Yes. Until then it was read from the screen after the Yes; nobody can change the screen while the question blocks the window, but the rule is now true by itself.
- **P67. The forced end looks at Outlook last.** What may be slow (the place of the window) comes before it, so an answer that arrives meanwhile is noted, and that client is not sent to again.
- The reason of `Resume Failed` is only looked up (`_say_why_nothing_can_be_resumed()`). Version 1.8.0 and the first version of 1.1 asked `resume_session()` for it, which took the run up without a Yes when the file could be read again by then.
- A list counts as being read until its rows, columns and ticks stand in the window, and the mark goes also when something breaks on the way.
- *Rescan* and *Generate Report* stay grey when the client files were switched off during a reading (older than 1.1; its place was rewritten here).
- The status line keeps `Sending test email...` when another list is opened meanwhile.

**Made at step .7, after Codex's review** (`Phase 1.1 Codex code review.md`: nine findings, two of them blocking; seven repaired in the code, one handed to the test writer, one left with its reason):

- **P68. The run a Resume goes on with must be the one of its question.** After the Yes the record is read once more; if it is another run by now, or if other clients are waiting in it than at the click, nothing is sent, and the next click asks anew.
- **P69. A workbook that *New Session* has closed is not taken in.** Its result has no sheet any more. (G98 is another thing and stays as it is.)
- Every question about closing is asked in one place (`_ask_about_closing()`); while it stands open, nothing else closes the window.
- Two lines that did nothing are gone (the coder's own sweep: small changes in every line of 1.1, each in a throwaway copy). It also showed that no check noticed when the Worksheet box stayed deaf after a No, or when closing did not wait for
  a reading that is only ending, when a run in Preview mode named the button or went on with the numbers of the run before, and when a second Resume after a restart looked into the record once more; all have their check now.
- **P70. The time left counts the pauses still to come.** With a pause of 10 seconds the line said `about 0s left` during the whole first pause. Older than 1.1; seen by the coder on a walk through the steps of the sitting.

---

## 17. The gate at the close (02-01-2027)

The nine points of Section 13, looked at on commit dcb4e36 by a program that only reads, and by three whole runs.

| Point | Seen |
|---|---|
| 1. The suite, three times in a clean copy | 1188 passed, 1 skipped (T7) of 1189, three times, each as one program by the documented command; side by side in three clean copies, which asks more of them than one after the other (about nine minutes) |
| 2. Nobody marked for 1.1, every check by its name | `-m "pins_today(closes_in='1.1')"` finds none of 1189 (1.2: 54; 1.3: 12); the 95 names of Sections 9 and 10 are all there |
| 3. A line with its break for each check | 145 new, 29 changed and 39 dropped checks, Codex's 14 among the new ones: each has its line, or its number in `Phase 1.1 Codex break-it checks.md` |
| 4. The golden emails | Only the BCC of the campaign `and` differs from 0.1's |
| 5. The contracts | C4 (extended), C16, C18, C30, C31 and C33 have their checks; those of C1 to C14 are green |
| 6. The app's files | Only those of Section 8 and `CHANGELOG.md` differ from version 1.8.0 |
| 7. A small screen | The line above the tabs is 22 px tall. On 1280 × 720 px less the taskbar tab 1 has 512 px in the place of 540; it needs 703 and was squeezed before, too. The line is there only during a run. Measured; the two pictures were looked at and are not kept |
| 8. The sitting | Done by Claude on the author's computer, at the author's word (Decided 71): every step as planned |
| 9. Version, change log, staff note | 1.9.0; `CHANGELOG.md` has its entry; the staff note for 1.9.0 is one page and was tried on the app. Nothing is released |
