# Phase 0.1 facts — The 19 defects today

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was re-checked against the code, line by line, by a second reader: the re-check is at the end of this file under "Re-check by a second reader", and where the two differ the re-check is right.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# The 19 defects of the first repair: today's behaviour in v1.8.0, as the code stands

**How this was gathered.** Read-only, from `C:\Apps-dev\advanced_email_tool` (branch `record-of-a-run`). Nothing was run: every "then" below is traced by reading the code, not observed. Where the bug hunt's checkers did run it, I say whether their result agrees. `git diff --stat f5b9511 HEAD -- "*.py"` is empty, so every line number is for the v1.8.0 code. "Row N" means `Email.row_index`: the 0-based position in the loaded data (`ui/main_window.py:482-485`), not the Excel row number.

---

## 1. Shared facts used by every check

### 1.1 Send-tab controls (`ui/tab_send.py`)

| Attribute | Text / start state | Lines |
|---|---|---|
| `start_btn` | `▶ Start Sending`; disabled at construction | 340, 187 |
| `cancel_btn` | `⬛ Cancel`; disabled | 345-347 |
| `retry_btn` | created with no text, hidden; later `↻ Retry {n} Failed` | 352-356, 772 |
| `resume_btn` | `Resume Previous`; hidden; never disabled anywhere | 358-361 |
| `test_btn` | `📧 Send Test Email First` | 303 |
| `preview_check` | `Preview mode (display in Outlook, don't send)` | 237 |
| `interval_spin` | range 1 to 30, value `int(config.SEND_INTERVAL)` = 1, suffix ` seconds` | 224-227; `config.py:44` |
| `online_label` | `Not connected` → `⏳ Connecting to Outlook…` → `✓ Online` or `⚠ Outlook not available — click Refresh to retry` | 188, 377, 440, 396 |
| `status_label` | `Ready` | 317 |

Status-line texts:
- `Ready: {n} emails to send` (458, 573)
- `Sending to {recipient} ({current}/{total})…` (701)
- `Sending: {current}/{total}` plus optional ` — about {N}s left` or ` — about {N} min left` (716, 23-31)
- `Cancelled: {sent} sent, {failed} failed` (746)
- `Stopped: {sent} sent, {failed} failed` (750)
- `Complete: {sent} sent, {failed} failed` (755)
- `Error occurred` (814)

Button states set by the code:
- `_launch_send` (621-629): Start disabled, Cancel enabled, account, delay and Preview boxes disabled, Retry hidden, Resume hidden.
- `_on_finished` (736-741): Start **enabled** (no Outlook check), Cancel disabled, the three boxes enabled, Resume hidden; then Resume shown if cancelled (748) or stopped (752); Retry shown if `failed > 0` and a failed row is in `self._emails` (768-773).

### 1.2 Message boxes

`ui/components/dialogs.py:17-75`: `show_info` → `QMessageBox.information`, `show_warning` → `.warning`, `show_error` → `.critical`, `show_question` → `.question(parent, title, message, Yes|No)` returning `result == QMessageBox.Yes`.

| Kind | Title | Text | Lines |
|---|---|---|---|
| question (direct `QMessageBox.question`) | `Confirm Send` or `Confirm Display` | `Are you sure you want to send {n} emails?` or `Are you sure you want to display {n} emails?` | tab_send 589-597 |
| information | `Complete` | `Successfully sent {sent} emails!` | 757 |
| warning | `Complete with Errors` | `Sent: {sent}\nFailed: {failed}\n\nUse 'Retry {failed} Failed' to send again to just those recipients.` | 759-765 |
| warning | `Sending Stopped` | the stop text below | 753 |
| critical | `Resume Failed` | `No checkpoint found`, or `No incomplete session to resume`, or `The remaining recipients are not in the current email list.\n\nReload the same Excel file and select the same recipients, then try Resume again.` | 672, 682-688; checkpoint 303, 306 |
| critical | `Nothing to Retry` | `No failed recipients found.` | 783 |
| critical | `Error` | `No emails to send.` | 585 |
| critical | `Send Error` | the error text | 816 |
| question (`show_question`) | `New Session?` | `This will clear all current data. Continue?` | main_window 619-623 |
| question | `Load Profile?` | `Load profile from:\n{basename}\n\nThis will replace your current settings.\nContinue?` | 801-807 |
| information | `Profile Loaded` | `Profile loaded successfully!` | 814 |
| question | `Restore Previous Session?` | `Found a saved session:\n\n📁 File: {basename}\n📝 Template: {template_name}\n👥 Recipients: {n} selected\n🕐 Last saved: {time_ago}\n\nDo you want to restore this session?` | 599-608 |
| question (direct) | `Sending in Progress` | `Emails are still being sent. Are you sure you want to exit?\n\nProgress will be saved and can be resumed.` | 665-671 |

Stop text (`core/outlook_sender.py:512-516`): `Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue.`

### 1.3 Progress list (`ui/components/progress_log.py`)

Every line is `[HH:MM:SS] ` + symbol + space + message (109-111, 139-180). Symbols: `✓` success, `⚠` warning, `✗` error, `ℹ` info. `get_log_text()` returns the plain text (220-227); the `log_added` signal carries each line as it is written (31, 130).

| Message after the symbol | Written by |
|---|---|
| `Starting: Sending emails` or `Starting: Displaying emails` (info) | tab_send 632-635; progress_log 246 |
| `Sent to: {to}` (success) | tab_send 709 |
| `Failed: {to} - {message}` (error) | 711 |
| `Cancelling — finishing the email currently being sent…` (warning) | 663-665 |
| `Completed: Email sending ({sent} successful)` (success, when failed is 0) | 743; progress_log 268-271 |
| `Completed: Email sending ({sent} successful, {failed} failed)` (warning) | 743; progress_log 272-276 |
| `Operation cancelled by user` (warning) | 747 |
| the stop text (error) | 751 |
| `Found incomplete session: {completed_count}/{total_recipients} sent` (warning) | 468-470 |
| `Resuming with {n} remaining` (info) | 695; checkpoint 325 |
| `Retrying {n} failed recipient(s)…` (info) | 797-799 |
| `Outlook connected` (success); `Outlook not available: {error}` (error) | 392, 394 |
| `Error: {error}` (error) | 813 |

- `{to}` is `"; ".join(email.to)`, or `Unknown` when the row has no address (tab_send 66, 76).
- `summary_label`: `Ready` (48, 217); `Progress: {current}/{total} ({percent:.0f}%)` (207); `Done: {sent}/{sent+failed}` (278).
- `clear()` empties the list, sets `Ready` and hides the bar (213-218).

### 1.4 The progress file

- Path: `config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE` = `.app_data\checkpoints\send_checkpoint.json` (`config.py:24, 31, 139`; `data/checkpoint.py:36-37`). Written by `write_json_atomic(..., indent=2)` through `send_checkpoint.json.tmp` and `os.replace` (`utils/file_utils.py:16-29`).
- Keys written at `start_session` (checkpoint 88-99): `session_id` (`%Y%m%d_%H%M%S`, line 55), `started_at`, `total_recipients`, `planned_indices`, `excel_file` (always `""`; see G1), `sending_account`, `completed_indices` `[]`, `failed_indices` `[]`, `last_updated`, `status` `in_progress`.
- After every email (139-155): `completed_indices`, `failed_indices`, `last_updated`, `progress_percent` (float, `(done+failed)/total*100`).
- `complete_session` (195-201): `status` `completed`, `completed_at`, `final_completed`, `final_failed`.
- `suspend_session` (219-230) writes nothing.
- The file is written **on the worker thread**: the record call sits inside the worker's callback (tab_send 65-73). The `progress` signal is emitted before the record call (67, then 70-73).
- Session file: `.app_data\sessions\current_session.json` (`config.py:28, 59`; `data/session_manager.py:36`).

### 1.5 What Outlook is handed (`core/outlook_sender.py:280-368`)

- `mail.To = "; ".join(email.to)` (321); `mail.CC`, `mail.BCC` (323-327); `mail.Subject` (330); `mail.HTMLBody` (338); `mail.Attachments.Add(path)` per file (344-346); then `mail.Display()` (360) or `mail.Send()` (363).
- Return values: `(True, "Email sent successfully")`, `(True, "Email displayed in Outlook")`, `(False, "Outlook not initialized")` (295-296), `(False, "No recipients specified")` (298-299), `(False, "Not sent - could not attach: {names} (file may be open, moved, or renamed)")` (351-356), or `(False, friendly_send_error(e))`, which is `Error: {raw}` for an unknown error (20-38, 366-368).
- Real Outlook is reached at only two places: `initialize()` (107-123) and `_get_fresh_outlook()` (149-157), which `_load_accounts` (166), `is_online` (270) and `send_email` (303) all use.
- `detect_new_outlook()` (41-70) runs `tasklist` and reads the registry. It is called whenever the connection fails (tab_send 122-126); if it returns True, a `New Outlook Detected` warning box opens (tab_send 399-410).

### 1.6 Ways to drive the hard parts without changing app code

1. **Park the worker at a known point.**
   - In the pause: replace `OutlookSender._interruptible_sleep` (staticmethod, outlook_sender 533-542; called at 522-523 after every email except the last) with a stand-in that returns at once, except that call number K waits on a `threading.Event`. Parked after email K, nothing is in hand and email K is already recorded.
   - In the send: the pretend Outlook waits on an Event inside its K-th send. That email still goes out after release.
   - Without parking, the delay cannot go below 1 second through the screen (range 1 to 30), so 8 emails take at least 7 seconds.
2. **A second click during a run:** park the worker, do the clicks on the main thread, release.
3. **"The app died" (no `closeEvent`):** never call `window.close()`. Park, or cancel (`suspend_session` writes nothing, so the files equal what a kill leaves), stop the first window's auto-save timer, then build a second `MainWindow` on the same data folder. A new `CheckpointManager()` starts with empty memory (`failed == []`, cache `None`; checkpoint 41-47).
4. **A save that must fail:** `_save_checkpoint` imports `write_json_atomic` at each call (checkpoint 163), so replacing the attribute `utils.file_utils.write_json_atomic` with a wrapper takes effect. The wrapper raises `PermissionError` only for a path ending `send_checkpoint.json` while a switch is on, and calls the original otherwise. The app's own `except` at 166-167 then runs.
5. **Boxes:** record and answer `QMessageBox.question/information/warning/critical` on the class. This catches the direct calls (tab_send 513, 540, 592; main_window 665) and every `show_*` helper.
6. **End of a run:** `finished` arrives as a queued signal, so spin the event loop until `not tab.is_sending()` and the status line has its end text; then `worker.wait()`.

### 1.7 Three standard starting scenarios

Eight made-up clients, rows 0 to 7, all ticked; pretend Outlook connected with one account; boxes answered Yes.

**S-CANCEL2** (Start, Yes, park at pause 2, click Cancel, release)
- Outlook handed: rows 0 and 1, one Send each.
- Progress list: `ℹ Starting: Sending emails` · `✓ Sent to: {row 0}` · `✓ Sent to: {row 1}` · `⚠ Cancelling — finishing the email currently being sent…` · `✓ Completed: Email sending (2 successful)` · `⚠ Operation cancelled by user`.
- `summary_label` `Done: 2/2`; status `Cancelled: 2 sent, 0 failed`.
- Buttons: Start enabled, Cancel disabled, Retry hidden, Resume shown.
- Boxes: only the `Confirm Send` question.
- File: `total_recipients` 8, `planned_indices` [0..7], `excel_file` `""`, `completed_indices` [0, 1], `failed_indices` [], `status` `in_progress`, `progress_percent` 25.0.

**S-STOP3** (pretend Outlook refuses rows 2, 3, 4; Start, Yes)
- Outlook: rows 0 and 1 sent; rows 2, 3, 4 attempted and refused; rows 5 to 7 not tried.
- Progress list: `ℹ Starting: Sending emails` · 2 × `✓ Sent to:` · 3 × `✗ Failed: {to} - {message}` · `⚠ Completed: Email sending (2 successful, 3 failed)` · `✗ ` + the stop text.
- `summary_label` `Done: 2/5`; status `Stopped: 2 sent, 3 failed`.
- Box: warning `Sending Stopped` with the stop text.
- Buttons: Start enabled, Retry `↻ Retry 3 Failed`, Resume shown.
- File: `completed_indices` [0, 1], `failed_indices` [2, 3, 4], `status` `in_progress`, `progress_percent` 62.5.

**S-ERRORS2** (pretend Outlook refuses rows 1 and 4; Start, Yes; the run reaches its end)
- Progress list ends `⚠ Completed: Email sending (6 successful, 2 failed)`; `summary_label` `Done: 6/8`; status `Complete: 6 sent, 2 failed`.
- Box: warning `Complete with Errors`, text `Sent: 6\nFailed: 2\n\nUse 'Retry 2 Failed' to send again to just those recipients.`
- Buttons: Retry `↻ Retry 2 Failed`, Resume hidden.
- File: `completed_indices` [0, 2, 3, 5, 6, 7], `failed_indices` [1, 4], `status` `completed`, `final_completed` 6, `final_failed` 2, `progress_percent` 100.0.

`{message}` for a refused email is whatever the pretend Outlook produces: `Error: {raw}` if it raises inside `Send()`, or the returned text if `send_email` itself is replaced.

---

## 2. The 19 defects

### G1 — Resume sends to whatever rows sit at the old row numbers (HIGH; closed in 1.2)

- **Cause.**
  - `ui/tab_send.py:609-612`: `self.checkpoint_manager.start_session(` / `[e.row_index for e in self._emails],` / `sending_account=account_email or ""` / `)`. No file name is passed, so `data/checkpoint.py:60` `excel_file: str = "",` and line 93 `'excel_file': excel_file,` store `""`.
  - `ui/tab_send.py:677-678`: `remaining_set = set(remaining)` / `resume_emails = [e for e in self._emails if e.row_index in remaining_set]`. Row number is the only test; nothing compares the file, the addresses or `sending_account`.
- **Check.**
  - Given S-CANCEL2 on list A (file key `excel_file` equals `""`).
  - When list B (another workbook, 8 other clients, all ticked) is loaded, the Send tab is opened (Resume shown, line `⚠ Found incomplete session: 2/8 sent`) and Resume Previous is clicked.
  - Then no box is shown before sending. Outlook is handed B's rows 2 to 7, once each, with B's addresses. A's rows 2 to 7 get nothing. Box `Complete` / `Successfully sent 6 emails!`. File: `status` `completed`, `completed_indices` [0..7], `final_completed` 8.
- **Hard to drive.** Loading B runs in a worker thread (`ui/tab_excel.py:389-411`): wait for it; a second load while one is running is silently dropped (398-399). Opening the Send tab only rebuilds the list on a tab change (main_window 443-445), so leave and re-enter. Lower level: `tab.set_emails(emails_B)` then `resume_btn.click()`.
- **Not borne out.** Nothing; the audit's wording matches.

### G2 — Resume Previous and Retry Failed send at once, without a question (HIGH; 1.1)

- **Cause.** The only confirmation is in `_start_sending` (tab_send 592-597). `_resume_sending` (667-696) and `_retry_failed` (777-800) contain no `QMessageBox` or `show_question` call; they end with `self._launch_send(resume_emails)` (696) and `self._launch_send(retry_emails)` (800). `set_emails` shows Resume whenever the file says `in_progress`, with no age test (464-470).
- **Check, route 1 (Resume).** Given S-CANCEL2. When Resume Previous is clicked. Then zero boxes between the click and the first email; Outlook handed rows 2 to 7 once each; box `Successfully sent 6 emails!`.
- **Check, route 2 (Retry).** Given S-ERRORS2, pretend Outlook now accepting. When `↻ Retry 2 Failed` is clicked. Then zero boxes before sending; Outlook handed rows 1 and 4 once each; `Successfully sent 2 emails!`. File is a new record: `planned_indices` [1, 4], `total_recipients` 2, `completed_indices` [1, 4], `failed_indices` [], `status` `completed`, `final_completed` 2, `final_failed` 0.
- **Optional route 3 ("days later").** A file whose `started_at` is days old with `status` `in_progress`: each visit to the Send tab shows Resume and adds one more `Found incomplete session` line.
- **Hard to drive.** Nothing special; count the boxes recorded after the click.
- **Not borne out.** Nothing.

### G3 — A Preview-mode run counts as sent; a later Resume never sends those emails (HIGH; 1.1)

- **Cause.** `ui/tab_send.py:70-73`: `if success:` / `self.checkpoint.record_success(email.row_index, to_str)`, with no look at `display_only`. `core/outlook_sender.py:359-361`: `if display_only:` / `mail.Display()` / `return True, "Email displayed in Outlook"`.
- **Check.**
  - Given Preview mode ticked.
  - When Start (question `Confirm Display` / `Are you sure you want to display 8 emails?`, Yes), park at pause 2, Cancel, release.
  - Then Outlook displayed rows 0 and 1 and sent none; list shows `ℹ Starting: Displaying emails`, 2 × `✓ Sent to:`, `✓ Completed: Email sending (2 successful)`, `⚠ Operation cancelled by user`; file `completed_indices` [0, 1], `in_progress`.
  - When Preview mode is unticked (it is enabled again at line 740) and Resume Previous is clicked.
  - Then rows 2 to 7 are really sent, once each; rows 0 and 1 are never sent; `Successfully sent 6 emails!`; file `completed`, `completed_indices` [0..7], `final_completed` 8.
- **Hard to drive.** The pretend Outlook must record Display and Send separately.
- **Not borne out.** Nothing.

### G5 — Start Sending after a stop emails the first clients again (MEDIUM; 1.2)

- **Cause.** `_start_sending` (582-614) never looks for an unfinished run. Line 595 counts `len(self._emails)`; 609-612 start a new record over the old file (checkpoint 81-86, 101); 614 sends the whole list.
- **Check.** Given S-CANCEL2. When Start Sending is clicked (enabled by line 736). Then the question is `Confirm Send` / `Are you sure you want to send 8 emails?` with no mention of the unfinished run. After Yes, Outlook is handed all 8 rows, so rows 0 and 1 have now been handed twice. `Successfully sent 8 emails!`. File: a new record, `completed_indices` [0..7], `status` `completed`.
- **Hard to drive.** Nothing special.
- **Not borne out.** Nothing.

### G43 — Resume Previous clicked during a run sends the waiting emails twice (HIGH; 1.1)

- **Cause.**
  - `ui/main_window.py:444-445`: `elif index == 5:  # Send tab` / `self._update_send_tab()`, with no check for a running batch.
  - `ui/tab_send.py:464-467` shows Resume whenever the file says `in_progress`, which is true during a run.
  - `_resume_sending` and `_launch_send` never test `self._is_sending`.
  - Line 640, `self._send_worker = SendWorker(`, replaces the first worker's reference; both workers share one `checkpoint_manager`.
- **Check (order fixed so it is deterministic).**
  - Given Start, Yes, park the first worker at pause 2.
  - When any other tab is opened and the Send tab re-opened (status `Ready: 8 emails to send`, Resume shown, line `⚠ Found incomplete session: 2/8 sent`), then Resume Previous is clicked; wait until the second worker has finished; release the first.
  - Then no box before sending. Outlook: rows 0 and 1 once, rows 2 to 7 twice each (14 in all). Two boxes: `Successfully sent 6 emails!` (second worker), then `Successfully sent 8 emails!` (first). File: `completed`, `completed_indices` [0..7], `final_completed` 8. The first worker's later sends are not recorded, because `record_success` returns when `is_active` is False (checkpoint 114-115).
- **Hard to drive.** Two worker threads. If both run at once they write the same `.tmp` file from two threads, and the file content and box order become a matter of timing; hold the first until the second ends. Keep your own reference to the first worker before the click and `wait()` on both.
- **Not borne out.** Nothing. Two further facts from the code:
  - Which clients get two emails depends on when the click lands.
  - While two runs overlap, Cancel reaches only the newer one (`_cancel_sending` uses `self._send_worker`, 660-661).

### G44 — Resume skips the clients whose emails failed, then says "Successfully sent" (HIGH; 1.2)

- **Cause.**
  - `data/checkpoint.py:288-292`: `completed = set(...)` / `failed = set(...)` / `processed = completed | failed` / `return [i for i in planned if i not in processed]`.
  - tab_send 628 `self.retry_btn.setVisible(False)` and 631 `self.progress_log.clear()`.
  - 732-733 close the run when the resumed part reaches its end; 756-757 look only at this part's `failed`.
- **Check.**
  - Given S-STOP3.
  - When pretend Outlook now accepts everyone and Resume Previous is clicked.
  - Then Outlook is handed rows 5, 6, 7 only; rows 2, 3, 4 are not attempted again. List is only `ℹ Starting: Sending emails`, 3 × `✓ Sent to:`, `✓ Completed: Email sending (3 successful)` (the `Failed` lines are gone). Status `Complete: 3 sent, 0 failed`; box `Successfully sent 3 emails!`; Retry hidden, Resume hidden. File: `status` `completed`, `completed_indices` [0, 1, 5, 6, 7], `failed_indices` [2, 3, 4], `final_completed` 5, `final_failed` 3, `progress_percent` 100.0.
- **Variants the entry names.** With a restart between stop and Resume (second window), and after Cancel following a failure. Same outcome by the code.
- **Hard to drive.** The pretend Outlook must refuse chosen addresses and be switchable between runs.
- **Not borne out.** Loose wording only: after a restart Resume is not "the only button offered"; Start Sending is enabled too once Outlook connects (391).

### G45 — Retry Failed drops the clients not yet tried (HIGH; 1.2)

- **Cause.** `ui/tab_send.py:791-795`: `# Fresh checkpoint session covering just the failed rows` / `self.checkpoint_manager.start_session(` / `[e.row_index for e in retry_emails],` … A new record replaces the run's record (checkpoint 81-101).
- **Check, route 1.** Given S-STOP3, pretend Outlook now accepting. When `↻ Retry 3 Failed` is clicked. Then no box before sending; Outlook handed rows 2, 3, 4 once each; rows 5 to 7 never; `Successfully sent 3 emails!`; Retry hidden and Resume hidden. File: `planned_indices` [2, 3, 4], `total_recipients` 3, `completed_indices` [2, 3, 4], `failed_indices` [], `status` `completed`, `final_completed` 3, `final_failed` 0. A second window on the same folder shows neither button.
- **Check, route 2 (the retried emails fail again).** Given S-STOP3, pretend Outlook still refusing rows 2 to 4. When Retry is clicked. Then three failures in a row stop it: `Stopped: 0 sent, 3 failed`; file `planned_indices` [2, 3, 4], `failed_indices` [2, 3, 4], `in_progress`; both buttons shown. Resume Previous then gives critical `Resume Failed` with the "not in the current email list" text. Rows 5 to 7 are lost either way.
- **Hard to drive.** Nothing beyond the switchable pretend Outlook.
- **Not borne out.** Route 2 as written holds only when the retried batch is stopped by three failures in a row. With one or two retried clients failing again, the retry run reaches its end (outlook_sender 511 needs three), the run is closed (732-733), Resume is hidden (741), and the box is `Complete with Errors`. There is then no Resume to click.

### G46 — Resume Previous works before Outlook is connected (HIGH; 1.1)

- **Cause.**
  - `set_emails` shows Resume with no Outlook test (464-467); `_resume_sending` never calls `is_initialized()`.
  - `core/outlook_sender.py:295-296`: `if not self._initialized:` / `return False, "Outlook not initialized"`.
  - The worker records that as a failure (tab_send 72-73); three in a row stop the batch (outlook_sender 511-518).
  - `self.start_btn.setEnabled(True)` at 736 (end of any run) and at 391 (connection done), neither checking the other condition.
- **Check, route 1 (early clicks).**
  - Given the files of S-CANCEL2, a new window whose Outlook is not connected (`Not connected`, `⏳ Connecting to Outlook…`, or `⚠ Outlook not available — click Refresh to retry`), the same list, Send tab opened. Start is disabled; Resume is shown and enabled.
  - When Resume Previous is clicked.
  - Then Outlook is handed nothing. List: `ℹ Starting: Sending emails`, 3 × `✗ Failed: {to} - Outlook not initialized` (rows 2, 3, 4), `⚠ Completed: Email sending (0 successful, 3 failed)`, the stop text. `Done: 0/3`; `Stopped: 0 sent, 3 failed`; box `Sending Stopped`; Retry `↻ Retry 3 Failed`; Resume shown; **Start now enabled** although Outlook is not connected. File: `completed_indices` [0, 1], `failed_indices` [2, 3, 4], `in_progress`.
  - A second click marks rows 5, 6, 7 failed the same way (`↻ Retry 6 Failed`). A third gives `Resume Failed` with the "not in the current email list" text.
- **Check, route 2 (after connecting).** After one early click, connect the pretend Outlook and click Resume. Then rows 5, 6, 7 are sent, `Successfully sent 3 emails!`, the run is closed, and rows 2, 3, 4 were never handed to Outlook.
- **Check, route 3 (Start becomes clickable mid-run).** Hold the pretend connection attempt; click Resume; park the send worker at pause 1; let the connection finish. Then `start_btn.isEnabled()` is True while `is_sending()` is True (line 391).
- **Hard to drive.**
  - A failed pretend connection calls the real `detect_new_outlook()` unless `ui.tab_send.detect_new_outlook` is replaced (imported by name, line 20).
  - Simplest "not connected" state: build the window and never call `start_background_init()`.
  - A retry asked a moment after a failed attempt is dropped while the old init thread is still running (374-375; weak-test note T3).
- **Not borne out.** "In about two seconds" holds only at the default delay of 1 second: it is two pauses of the chosen delay.

### G47 — An old "Retry N Failed" button sends to a new list (HIGH; 1.1)

- **Cause.**
  - `ui/tab_send.py:779-780`: `failed_rows = set(self.checkpoint_manager.failed)` / `retry_emails = [e for e in self._emails if e.row_index in failed_rows]`: row numbers held in memory, matched against whatever list is on screen now.
  - `set_emails` (450-470) never hides `retry_btn` and never clears the Progress list.
  - `_new_session` (main_window 625-639) resets tabs 1 to 4 and never touches `tab_send`.
- **Check, route 1 (New Session, then another list).** Given S-ERRORS2 on list A, Retry not clicked. When File > New Session (Yes), list B is loaded, a subject and body are typed, and the Send tab is opened. Then Retry is still shown as `↻ Retry 2 Failed` and A's lines are still in the Progress list. When it is clicked: no box before sending; Outlook is handed B's rows 1 and 4 with the subject and body now on screen; `Successfully sent 2 emails!`; A's rows 1 and 4 get nothing. File: new record, `planned_indices` [1, 4], `completed`.
- **Route 2 (New Session, the same list, a draft letter).** Rows 1 and 4 of list A are handed the draft.
- **Route 3 (Browse to another list, no New Session).** B's rows 1 and 4 are handed A's subject and body.
- **Route 4 (Load Profile).** Same mechanism; the entry says it was read from the code only.
- **Branch.** If no ticked row has an old failed row number: critical `Nothing to Retry` / `No failed recipients found.`, and the button is hidden (782-785).
- **Hard to drive.** Browse opens a file dialog: replace `ui.tab_excel.show_file_dialog` (imported by name, `ui/tab_excel.py:20`), or call `tab_excel.load_file_path(path)`. Set the column choices explicitly rather than trusting auto-detect (`ui/tab_excel.py:520-546`).
- **Not borne out.** For route 2 the entry says "the clients that had really failed got nothing". By the code the same row numbers are picked, so with the same list in the same order those same clients are handed the draft. Unsure how the checker's run was laid out.

### G48 — After Load Profile with the Send tab open, Start Sending sends the previous campaign (HIGH; 1.1)

- **Cause.**
  - The batch is built only on a tab change to Send (main_window 443-445, 473-488) and kept (`ui/tab_send.py:457` `self._emails = emails`).
  - `_load_profile` and `_apply_profile` (772-896) neither change tab nor rebuild; line 814 always says `Profile loaded successfully!`.
  - Start sends the kept batch (614).
- **Check, route 1.**
  - Given campaign A (8 clients) built, Send tab in front.
  - When Profile > Load Profile… picks a profile for campaign B (a list with a different count, say 5), Yes, OK; wait for B's workbook to finish loading.
  - Then the tab is still Send; `summary_recipients` reads `Recipients: 8` while the Recipients tab holds B's 5.
  - When Start Sending is clicked: question `Are you sure you want to send 8 emails?`. After Yes, Outlook is handed A's 8 clients with A's subject, body and attachments; B's clients get nothing; `Successfully sent 8 emails!`. If A had just been sent, each A client has now been handed twice.
- **Route 2 (still loading; rarer).** Open the Send tab while a workbook load is held back: the batch is built from the list on screen before, and is not rebuilt when the load ends.
- **Hard to drive.**
  - Must be the real main window.
  - Replace `ui.main_window.show_file_dialog` to return the profile path.
  - The profile needs `_profile_metadata` or `excel` (792).
  - Route 2 needs the load held, for example a wrapper around `tab_excel.excel_handler.load_file` that waits on an Event.
- **Not borne out.** Nothing material. Besides the question and `Recipients: N`, the status line and `With attachments: N` also still show the old batch.

### G70 — The session is not saved when a run starts (HIGH; 1.1)

- **Cause.**
  - `ui/tab_send.py:637` `self.send_started.emit()` and 775 `self.send_completed.emit(results)` have no listener anywhere (the only other mentions are the definitions at 165-166).
  - `ui/main_window.py:326-329` sets `set_pause_check(self.tab_send.is_sending)`; `data/session_manager.py:335-337`: `if self._pause_check and self._pause_check():` / `return`.
  - The only saves are the 180-second timer, File > Save Session (641-647) and `closeEvent` (677-679).
- **Check, route 1 (no save at the start or the end).** Given the real window, list loaded, no `current_session.json` on disk. When Start, Yes, and the run reaches its end. Then the session file still does not exist: not after the click, not while parked mid-run, not after `Successfully sent 8 emails!`. A direct `auto_save_manager._do_save()` while parked writes nothing. Control: `_save_session()` outside a run does write it.
- **Check, route 2 (the crash story).**
  - Given a session saved with subject OLD and rows 0 to 5 ticked; then the subject is changed to NEW and all 8 are ticked.
  - When Start, Yes, park at pause 2, and the app "dies" (way 3 in 1.6). Files left: session OLD with 6 ticks; progress file `in_progress`, `planned_indices` [0..7], `completed_indices` [0, 1].
  - In a second window: `Restore Previous Session?` Yes; wait for the workbook; open Send; click Resume Previous.
  - Then no question; Outlook is handed rows 2, 3, 4, 5 with subject OLD; rows 6 and 7 get nothing; `Successfully sent 4 emails!`; file `completed`.
- **Hard to drive.** Needs the main window and a second window on one folder. Stop the first window's auto-save timer. The restore runs through a load worker thread.
- **Not borne out.** Nothing; a normal close during a run does save, because `save_now()` has no pause test (345-356).

### G71 — A progress save that fails is hidden (HIGH; 1.3)

- **Cause.** `data/checkpoint.py:160-167`: the `try` around `write_json_atomic(self.checkpoint_file, data, indent=2)` ends in `except Exception as e:` / `self.logger.error(f"Error saving checkpoint: {e}")`. Nothing reaches the window. Also:
  - line 144 `checkpoint_data = self._checkpoint_cache or self._load_checkpoint()` and 145-146 `if not checkpoint_data:` / `return`;
  - `complete_session` re-reads the file (195);
  - `suspend_session` writes nothing (219-230);
  - `resume_session` reads the file and overwrites what the app knew (301-316).
- **Route A (a later save fails, then Cancel and Resume).** Start, Yes; park at pause 2; switch the failure on; release; park at pause 4; Cancel; release. Then Outlook handed rows 0 to 3; status `Cancelled: 4 sent, 0 failed`; no box and no line about the save; two ERROR records `Error saving checkpoint: …` on logger `AdvancedEmailTool`; memory `completed == [0, 1, 2, 3]`; file `completed_indices` [0, 1], `in_progress`. Click Resume: rows 2 to 7 are handed, so rows 2 and 3 a second time; `Successfully sent 6 emails!`.
- **Route B (saves fail to the end).** Failure on from pause 2 to the end. Then `Successfully sent 8 emails!` and `Complete: 8 sent, 0 failed`, but the file still says `in_progress` with `completed_indices` [0, 1] (7 failed writes). On the next visit to the Send tab: Resume shown, `⚠ Found incomplete session: 2/8 sent`. Click (failure off): rows 2 to 7 are handed a second time.
- **Route C1 (first save fails, no earlier record).** Failure armed for the first write only; Start, Yes; park at pause 2; Cancel. Then rows 0 and 1 handed; the progress file does not exist at all; Resume shown (line 748); click gives critical `Resume Failed` / `No checkpoint found`.
- **Route C2 (first save fails, an earlier finished run in the same sitting).** The new run's progress is written into the earlier record: `status` still `completed`, the earlier `completed_at` and `final_completed` still present, `completed_indices` [0, 1]. Resume gives `Resume Failed` / `No incomplete session to resume`.
- **Route C3 (first save fails, an earlier unfinished run with a different list).** Earlier record `planned_indices` [0, 1, 2, 3], `completed_indices` [0], `in_progress`. Start with all 8 (first write fails), Cancel after 2. File: `planned_indices` [0, 1, 2, 3], `completed_indices` [0, 1]. Resume sends rows 2 and 3 only, `Successfully sent 2 emails!`, run closed; rows 4 to 7 never handed.
- **Hard to drive.** The save must fail on the worker thread at a chosen moment: the wrapper in 1.6 with a thread-safe switch or a "fail the next N" counter. A real lock (holding the file open) also works, as the checker did, but leaves `send_checkpoint.json.tmp` behind and depends on timing.
- **Not borne out.** Nothing; "one failed save followed by a good one repairs itself" is right (the next good write carries the full lists).

### G73 — A Preview-mode run says "Sent to" and "Successfully sent" (MEDIUM; 1.1)

- **Cause.** tab_send 708-709 `if success:` / `self.progress_log.log_success(f"Sent to: {email}")`; 743 `self.progress_log.end_operation("Email sending", sent, failed)`; 755-757. None looks at Preview mode. Only 590-595 and 633 do.
- **Check.** Given Preview mode ticked. When Start (question `Confirm Display` / `Are you sure you want to display 8 emails?`), Yes, to the end. Then Outlook displayed 8 and sent 0. List: `ℹ Starting: Displaying emails`, 8 × `✓ Sent to: {to}`, `✓ Completed: Email sending (8 successful)`. `Done: 8/8`; status `Complete: 8 sent, 0 failed`; box `Complete` / `Successfully sent 8 emails!`; Preview mode still ticked. File: `completed`, `completed_indices` [0..7], `final_completed` 8. App log: `Batch complete: 8 sent, 0 failed, cancelled=False` (outlook_sender 525-529).
- **Hard to drive.** Nothing special.
- **Not borne out.** The entry quotes the log line as 'Batch complete: 3 sent, 0 failed'; the real line continues `, cancelled=False`.

### G74 — Resume sends only the waiting clients ticked now, then closes the run (MEDIUM; 1.2)

- **Cause.** tab_send 677-680: the list is filtered by what is on the Send tab now, and Resume refuses only `if not resume_emails:`. 732-733 then call `complete_session(success=True)`, which marks the whole record `completed` (checkpoint 195-201).
- **Check.** Given S-CANCEL2. When rows 6 and 7 are unticked on the Recipients tab, the Send tab is re-opened (`Ready: 6 emails to send`, Resume shown) and Resume Previous is clicked. Then Outlook is handed rows 2, 3, 4, 5; `Successfully sent 4 emails!`; `Complete: 4 sent, 0 failed`. File: `status` `completed`, `planned_indices` [0..7], `completed_indices` [0..5], `final_completed` 6, `progress_percent` 75.0. Ticking rows 6 and 7 again and re-opening Send shows no Resume and adds no `Found incomplete session` line.
- **Control.** With none of the waiting rows ticked: `Resume Failed` and the run stays `in_progress`.
- **Hard to drive.** Untick through the table's check items so the app's own handler runs (`ui/components/recipient_list.py:91, 220-235`).
- **Not borne out.** Nothing.

### G75 — Failed clients can be retried only until the app is closed or another run starts (MEDIUM; 1.2)

- **Cause.** The Retry offer is built from memory only (tab_send 768-773). `start_session` empties it (`data/checkpoint.py:84-85`: `self.completed = []` / `self.failed = []`). Every launch hides the button (628). At start-up only an `in_progress` file is looked at (464; checkpoint 243).
- **Check, route 1 (restart).** Given S-ERRORS2, Retry not clicked. When the window is closed and a second window built on the same folder, same list, Send tab opened. Then Retry is hidden (text `""`), Resume hidden, status `Ready: 8 emails to send`, `checkpoint_manager.failed == []`. The file still holds `failed_indices` [1, 4] and `status` `completed`, which nothing reads.
- **Check, route 2 (another run in the same sitting).** Given S-ERRORS2. When Start Sending, Yes. Then at launch Retry is hidden and `failed == []`; the old failed rows are gone from memory and the file is a new record.
- **Hard to drive.** The second window. A normal `close()` here is faithful, and it writes the session and preferences into the data folder.
- **Not borne out.** "An empty Progress list" after reopening is true only before the connection result arrives. After it, the list holds `✓ Outlook connected` (392) or `✗ Outlook not available: {error}` (394).

### G76 — With only failed emails left, Resume gives an untrue reason and never goes away (MEDIUM; 1.2)

- **Cause.**
  - The three-failure stop has no exemption for the last email (`core/outlook_sender.py:511-518` comes before the "except for last one" test at 522).
  - A stopped run is suspended, not closed (tab_send 730-731).
  - With nobody waiting, `resume_emails` is empty and 680-688 show the fixed "not in the current email list" text.
- **Check (Outlook refuses the last three).** Given pretend Outlook refusing rows 5, 6, 7. When Start, Yes. Then rows 0 to 4 sent; `⚠ Completed: Email sending (5 successful, 3 failed)`; `Done: 5/8`; `Stopped: 5 sent, 3 failed`; box `Sending Stopped`; Resume shown; `↻ Retry 3 Failed`. File: `completed_indices` [0..4], `failed_indices` [5, 6, 7], `in_progress`, `progress_percent` 100.0. When Resume Previous is clicked: critical `Resume Failed` with the "not in the current email list" text; nothing handed to Outlook; file unchanged; both buttons still shown. Each later visit to the Send tab, and a second window, shows Resume and adds `⚠ Found incomplete session: 5/8 sent`.
- **The entry's other ways in.**
  - Three blank addresses at the end: needs no simulated failure; lines read `✗ Failed: Unknown - No recipients specified`.
  - A run of exactly three, all failing.
  - S-style run with three separate failures, then Retry of three that fail again (same end state as G45 route 2).
- **Hard to drive.** For the blank-address route the rows need a blank email cell but something in another cell: a wholly blank row is dropped on load (`core/excel_handler.py:170`), and a blank cell becomes `""` (177).
- **Not borne out.** Nothing.

### G78 — Opening the Send tab again during a run replaces its list (MEDIUM; 1.1)

- **Cause.** main_window 443-445 rebuilds on every entry. `ui/tab_send.py:457-458`: `self._emails = emails` / `self.status_label.setText(f"Ready: {len(emails)} emails to send")`. The Retry offer is then built from the replaced list (769-770).
- **Check, route 1 (the failed client unticked).** Given pretend Outlook refusing row 0; Start, Yes; park at pause 1. When row 0 is unticked on the Recipients tab and the Send tab re-opened. Then status `Ready: 7 emails to send`, `Recipients: 7`, Resume shown, line `⚠ Found incomplete session: 0/8 sent`. Release: rows 1 to 7 go out from the worker's own list of 8. End: `Complete: 7 sent, 1 failed`; box `Complete with Errors` / `Sent: 7\nFailed: 1\n\nUse 'Retry 1 Failed' to send again to just those recipients.`; Retry **hidden**; Resume hidden. File: `completed`, `failed_indices` [0], `final_failed` 1.
- **Route 2 (control: ticks unchanged).** Same wrong status line and Resume during the run, but `↻ Retry 1 Failed` does appear at the end.
- **Route 3.** `Clear Selection` (`ui/tab_recipients.py:99`) or File > New Session during the run: the Send tab then holds 0 emails (`Ready: 0 emails to send`) and no Retry appears.
- **Hard to drive.** Must be the real main window, with a tab round trip while the worker is parked. Wait until the status line has taken the `Sending to …` text for the email before the park, or a late queued signal overwrites the `Ready:` text.
- **Not borne out.** Nothing; precisely, the `Ready:` line lasts until the next `sending` signal (698-701).

### G116 — A cancelled or stopped run is logged as "Completed"; the Resume and Retry lines vanish (LOW; 1.2)

- **Cause.** tab_send 743 calls `end_operation("Email sending", sent, failed)` for every outcome, before the outcome is looked at (745-753). `progress_log.py:266-279` computes `total = success_count + fail_count` and writes `Done: {success_count}/{total}`. The Resume line (695) and the Retry line (797-799) are written just before `_launch_send`, whose line 631 clears the list.
- **Check 1 (cancel).** S-CANCEL2: `✓ Completed: Email sending (2 successful)` comes before `⚠ Operation cancelled by user`; `Done: 2/2`.
- **Check 2 (stop).** S-STOP3: `⚠ Completed: Email sending (2 successful, 3 failed)` comes before the stop text; `Done: 2/5`.
- **Check 3 (Resume line).** After S-CANCEL2, click Resume: `log_added` carries `ℹ Resuming with 6 remaining`, but when the click returns `get_log_text()` starts with `ℹ Starting: Sending emails`, and the earlier lines are gone.
- **Check 4 (Retry line).** After S-ERRORS2, click Retry: `ℹ Retrying 2 failed recipient(s)…` is written and wiped the same way.
- **Hard to drive.** The wiped line exists only inside one call; catch it with the `log_added` signal.
- **Not borne out.** Nothing; the entry's "Done: 3/3" and "Done: 2/5" follow from the code.

### G129 — The end message and the Retry button name different numbers (LOW; 1.2)

- **Cause.** The box uses this part's count (tab_send 724 `failed = results.get('failed', 0)`, used at 759-765). The button counts every failed row of the record that is in the list (769-772). Resume brings the earlier failures back (`data/checkpoint.py:313-314`) and new ones are added (134).
- **Check.** Given S-STOP3. When pretend Outlook is set to refuse only row 6 and Resume Previous is clicked. Then rows 5 and 7 sent, row 6 refused. `⚠ Completed: Email sending (2 successful, 1 failed)`; `Done: 2/3`; `Complete: 2 sent, 1 failed`; box `Complete with Errors` / `Sent: 2\nFailed: 1\n\nUse 'Retry 1 Failed' to send again to just those recipients.`; button `↻ Retry 4 Failed`. File: `completed`, `completed_indices` [0, 1, 5, 7], `failed_indices` [2, 3, 4, 6], `final_completed` 4, `final_failed` 4.
- **Hard to drive.** Nothing beyond the switchable pretend Outlook.
- **Not borne out.** Nothing; the entry's pop-up words are a paraphrase of the newline-separated text.

---

## 3. Table of the 19

All 19 can be driven through the real main window with the pretend Outlook; the last column says what else is needed.

| Defect | Suggested check name | Routes | Real main window? |
|---|---|---|---|
| G1 | `test_today_g1_resume_sends_to_same_row_numbers_of_another_list` | 1 | Yes (second workbook) |
| G2 | `test_today_g2_resume_and_retry_send_without_asking` | 2 (+1 optional) | Yes; Send tab alone also works |
| G3 | `test_today_g3_preview_run_counts_as_sent_and_resume_skips_them` | 1 | Yes; park the worker |
| G5 | `test_today_g5_start_after_cancel_sends_everyone_again` | 1 | Yes |
| G43 | `test_today_g43_resume_during_a_run_sends_waiting_clients_twice` | 1 | Yes, needs it (tab round trip); two workers, fixed order |
| G44 | `test_today_g44_resume_skips_failed_clients_and_says_successfully_sent` | 1 (+2 variants) | Yes |
| G45 | `test_today_g45_retry_drops_clients_not_yet_tried` | 2 | Yes |
| G46 | `test_today_g46_resume_before_outlook_connects_marks_clients_failed` | 3 | Yes; second window or a seeded file |
| G47 | `test_today_g47_leftover_retry_button_sends_new_lists_rows` | 4 (+ branch) | Yes, needs it |
| G48 | `test_today_g48_start_after_load_profile_sends_previous_campaign` | 2 | Yes, needs it; route 2 needs the load held |
| G70 | `test_today_g70_session_not_saved_when_run_starts` | 2 | Yes, needs it; route 2 needs a second window |
| G71 | `test_today_g71_failed_progress_save_is_hidden` | 3 (C in three forms) | Yes, plus the failing-save wrapper |
| G73 | `test_today_g73_preview_run_is_reported_as_sent` | 1 | Yes |
| G74 | `test_today_g74_resume_sends_only_ticked_waiting_clients_then_closes_run` | 1 (+ control) | Yes |
| G75 | `test_today_g75_failed_clients_forgotten_after_restart_or_next_run` | 2 | Yes; route 1 needs a second window |
| G76 | `test_today_g76_resume_with_only_failed_left_gives_untrue_reason` | 4 ways in | Yes |
| G78 | `test_today_g78_reopening_send_tab_during_run_replaces_its_list` | 3 | Yes, needs it; park the worker |
| G116 | `test_today_g116_stopped_run_logged_as_completed_and_resume_line_wiped` | 4 | Yes; Send tab alone also works |
| G129 | `test_today_g129_end_message_and_retry_button_disagree` | 1 | Yes |

---

## Traps for the test writer

**Touching real data or the real Outlook**
- Building any part of the app creates and uses `.app_data` next to the code unless `config`'s paths are redirected first: `CheckpointManager()` (checkpoint 36-38, 51), `SessionManager()`, `TabCompose()`, `TabRecipients()`, and the first `get_logger()` call (`utils/logger.py:39, 59`). The logger is a module-level singleton, so a late redirect does not move the log.
- Replacing `OutlookSender.initialize` alone is not enough: after a pretend "connected", `_update_online_status()` calls `is_online()`, which goes to `_get_fresh_outlook()` (real COM).
- A pretend connection that fails calls the real `detect_new_outlook()` unless `ui.tab_send.detect_new_outlook` is replaced; on a PC running New Outlook that opens a warning box.

**Hanging**
- Any unanswered `QMessageBox` blocks forever. `Sending Stopped`, `Complete` and `Complete with Errors` open inside `_on_finished`, before the Retry button is set (753 to 765, then 768-773).
- Not verified here, from general PyQt5 behaviour: an exception raised inside a Qt slot can abort the whole process. A "nobody answered" guard should record and fail afterwards rather than raise inside the slot.
- `window.close()` during a run asks `Sending in Progress`.
- `start_background_init()` can ask `Restore Previous Session?`.

**Passing for the wrong reason**
- `click()` on a disabled button does nothing, and Start is disabled until the connection path has run. Assert `isEnabled()` first.
- `click()` on a hidden button still fires (my reading of Qt, not run). Assert `not btn.isHidden()` before clicking Resume or Retry.
- `isVisible()` is False for every child of a window that was never shown; use `isHidden()`, as the existing tests do.
- `setCurrentIndex(5)` when the tab is already 5 does nothing, so no rebuild happens.
- A wholly blank Excel row is dropped, shifting every row number after it.
- Auto-detected column choices depend on heading words (`id` matches inside other words); set the mapping explicitly.

**Flaking**
- Reading the progress file while the worker is running can itself make a save fail silently. This rests on the bug hunt's real-lock test, not run here: on Windows `os.replace` fails while another handle holds the file. Read it only while the worker is parked or finished. The app's own `set_emails` reads it on the main thread too.
- The log line for an email can appear before its record is written (signal first, then the write). Wait on the park, not on the line.
- In G43, never let both workers run at once.
- `session_id` has one-second resolution; two runs in the same second share an id.
- Every log line has a clock prefix, and the status line can carry a time-left suffix; compare after stripping, or with `startswith`.
- A second load while one is running, and a reconnect while the old attempt is ending, are silently ignored (`ui/tab_excel.py:398-399`; tab_send 374-375).
- Stop each window's auto-save timer and `wait()` on every worker (send, init, load) before teardown.

**Speed**
- The delay box cannot go below 1 second; use the pause stand-in from 1.6, not real waiting.

---

# Re-check by a second reader

# Re-check of the fact sheet "defects-19" against the v1.8.0 code

Read-only, from `C:\Apps-dev\advanced_email_tool` (branch `record-of-a-run`; `git diff --stat f5b9511 HEAD -- "*.py"` is empty, confirmed). Nothing was run: every "then" below is traced by reading the code.

**Overall verdict.** The sheet is accurate in almost every detail. I checked every quoted text, every file:line reference and every route against the code. I found one materially wrong expectation (W1), two ordering/wording errors that would make a test wrong or flaky (W2, W3), and four imprecise statements (W4 to W7). Everything not listed under "Wrong" matched the code: all 19 defects, their severities and "closed in" sub-phases (against `BUILD_PLAN.md:50-70`), all texts in sections 1.1 to 1.3 character for character, and all end states and numbers in S-CANCEL2, S-STOP3, S-ERRORS2 and the 19 checks.

---

## Wrong

**W1. `Restore Previous Session?` — the `{n} selected` and `{template_name}` placeholders are not live values (sheet 1.2; used by G70 route 2).**
- `data/session_manager.py:149-150` reads the wrong key: `selected_indices = state.get('selected_indices', [])` / `selected_count = len(selected_indices) if selected_indices else 0`.
- The session is saved under `'selected_recipients'` (`ui/main_window.py:505`), so the count is always 0.
- `data/session_manager.py:157` is `'template_name': state.get('template_name', 'Custom'),` and no `template_name` key is ever saved (`ui/main_window.py:494-507`).
- So on v1.8.0 the box always contains `📝 Template: Custom` and `👥 Recipients: 0 selected`, whatever was ticked. In G70 route 2 it says `0 selected`, not 6.
- `{basename}` is `os.path.basename(...)` of the saved `excel_file_path` (`ui/main_window.py:575-578`). If the saved path is `''`, the line is `📁 File: ` with nothing after it.
- `{time_ago}` (`ui/main_window.py:590-597`) is `{d} day(s) ago`, or `{h} hour(s) ago` when `diff.seconds > 3600`, else `{m} minute(s) ago`. A fresh save gives `0 minute(s) ago`.

**W2. G3's Progress list leaves out the Cancel line.**
- The G3 sequence (park at pause 2, Cancel, release) is the same clicks as S-CANCEL2.
- `_cancel_sending` always writes `⚠ Cancelling — finishing the email currently being sent…` (`ui/tab_send.py:663-665`).
- The real list is: `ℹ Starting: Displaying emails` · 2 × `✓ Sent to:` · `⚠ Cancelling — finishing the email currently being sent…` · `✓ Completed: Email sending (2 successful)` · `⚠ Operation cancelled by user`.

**W3. G78 "Hard to drive" names the wrong status text to wait for.**
- The sheet says to wait until the status line has taken the `Sending to …` text for the email before the park.
- Per email the worker's order is:
  1. `sending` signal (`ui/tab_send.py:75-77`, fired from `core/outlook_sender.py:485-486`);
  2. the send;
  3. `progress` signal (`ui/tab_send.py:67`, from `core/outlook_sender.py:508-509`);
  4. the record (`ui/tab_send.py:70-73`);
  5. the pause (`core/outlook_sender.py:522-523`).
- So the last queued signal before a park at pause K is `progress` for email K. Its slot overwrites `Sending to …` with `Sending: {K}/{total}` plus a suffix (`ui/tab_send.py:713-716`).
- The text to wait for is one starting `Sending: 1/8` (G78) or `Sending: 2/8` (G43, S-CANCEL2).
- The suffix is not really optional: `format_eta` returns `""` only when `done <= 0 or done >= total or elapsed_seconds <= 0` (`ui/tab_send.py:25-26`). Every email but the last carries ` — about {N}s left`, and with instant pauses that can read `about 0s left`.

**W4. Sheet 1.4: "The file is written on the worker thread" is true only for the per-email writes.**
- The first write of a run is `start_session` → `_save_checkpoint` (`data/checkpoint.py:101`), called from `_start_sending` or `_retry_failed` (`ui/tab_send.py:609-612`, `792-795`) on the main thread.
- The closing write is `complete_session` (`data/checkpoint.py:195-201`), called from `_on_finished` (`ui/tab_send.py:733`), also on the main thread.
- This matters for the failing-save wrapper. In G71 routes C1 to C3 the failing write is on the main thread, inside the Start click. In route B the 7th failed write is the main-thread one.

**W5. G70 cause: line reference off by one.** The two quoted lines are `data/session_manager.py:336-337`; line 335 is `try:`.

**W6. G73 cause: "Only 590-595 and 633 do" look at Preview mode — not literally.**
- The tick box is also read at `ui/tab_send.py:589` and `618`, and handed to the worker at `645` (`preview_mode` → `display_only`).
- It is true for the words on screen: only the question (590-595) and the `Starting:` line (633) change.

**W7. G78 route 3: New Session alone does not empty the Send tab.**
- `_new_session` jumps to tab 1 (`ui/main_window.py:637`) and never touches `tab_send`.
- The Send tab holds 0 emails only once it is re-opened during the run (`ui/main_window.py:443-445` → `set_emails([])` → `Ready: 0 emails to send`, `Recipients: 0`). Until then `self._emails` is still the old list and Retry would still appear.
- The route also raises the `New Session?` question (`ui/main_window.py:619-623`) and deletes the session file (`626`).

---

## Missing

### M1. Event order: a parked worker does not mean its lines have been delivered
- The `progress` signal for email K is queued to the main thread. The worker then goes on to record and park without waiting for it.
- If the test clicks Cancel or changes tab as soon as it sees the park, `✓ Sent to: {row K-1}` can land after `⚠ Cancelling — …`. A late `progress` slot can also overwrite `Ready: N emails to send`.
- The S-CANCEL2 list order and the `Ready: 8 emails to send` text in G43 hold only if the test first spins the event loop until the Progress list holds K `Sent to`/`Failed` lines (or the status starts `Sending: K/`).
- The sheet's trap "Wait on the park, not on the line" is right for the file. For screen order the test must wait on both.

### M2. The pause stand-in: how it must be installed
- `_interruptible_sleep` is a `@staticmethod` (`core/outlook_sender.py:533-534`) called as `self._interruptible_sleep(interval, cancel_check)` (`523`).
- A plain function set on the class would receive `self` as an extra first argument and raise `TypeError` after email 1.
- That exception leaves `send_emails_batch`, is caught at `ui/tab_send.py:93-94` and surfaces as status `Error occurred` plus a critical `Send Error` box (`802-816`). It would look like an app fault.
- Install it as `staticmethod(fn)` on the class, or as an instance attribute, with signature `(seconds, cancel_check=None)`.
- It receives `self.interval_spin.value()` (an int, `ui/tab_send.py:644`).
- The class is shared by every window and worker. The "call number K" counter is therefore global across two workers (G43) and two windows (G70, G46). A stand-in that parks every call while a flag is set would also park the second worker and deadlock.

### M3. `_on_error` path (`ui/tab_send.py:802-816`), absent from the sheet
- It sets `_is_sending = False` and enables Start (`807`). This is a third `setEnabled(True)` besides 391 and 736 (sheet G46 names two).
- It does not call `suspend_session` or `complete_session`, so `is_active` stays True.
- It does not change the visibility of Resume or Retry.
- It writes `✗ Error: {error}`.

### M4. G43: end state and waiting
- When the second worker finishes, `_on_finished` sets `_is_sending = False` (`ui/tab_send.py:721`) while the first worker is still parked. `tab.is_sending()` cannot be used to wait for the first worker.
- Use the kept reference: `worker.wait()`, then spin the event loop once more. The first worker's `finished` is queued, and its slot is what opens the second box.
- After release the first worker's `sending`/`progress` signals are still connected (`647-650`). The Progress list (cleared at the Resume click, `631`) ends as:
  - `ℹ Starting: Sending emails`
  - 6 × `✓ Sent to:` (rows 2 to 7, second worker)
  - `✓ Completed: Email sending (6 successful)`
  - 6 × `✓ Sent to:` (rows 2 to 7 again, first worker)
  - `✓ Completed: Email sending (8 successful)`
- `summary_label` ends `Done: 8/8`; status ends `Complete: 8 sent, 0 failed`.
- The first worker's `complete_session` is a no-op (`data/checkpoint.py:191-192`).

### M5. G71 details
- **C1.** The failed save in `start_session` is the only write attempted in that run:
  - the cache is `None` and no file exists, so `_update_checkpoint` returns at `data/checkpoint.py:145-146` for every email;
  - `complete_session` skips its write at `196` (`if checkpoint_data:`).
  - "Fail the first write" and "fail every write" give the same result: exactly one ERROR record, and no file even after a run that reaches its end.
  - `start_session` still returns normally and logs `Send session started: {id}` (`102`).
- **C1's "no earlier record"** must mean no progress file on disk and no cache. Line 144 is `checkpoint_data = self._checkpoint_cache or self._load_checkpoint()`. An older file on disk from a previous sitting turns C1 into C2 (old status `completed`) or C3 (old status `in_progress`).
- **C2** therefore does not need "the same sitting".
- **C3.** After the Cancel the file's `progress_percent` is 25.0 (2 of `self.total` = 8, set at line 82) while `total_recipients` stays 4. After the Resume it is 100.0 and `final_completed` is 4.
- **Route A** does not say whether the failure switch is off at the Resume click:
  - Off: the file ends `completed`, `completed_indices` [0..7], `final_completed` 8.
  - Still on: the box is still `Successfully sent 6 emails!`, but the file stays `in_progress` with [0, 1].
- **ERROR records.** A refusal raised inside the pretend `Send()` also logs ERROR `Error sending email: {e}` with a traceback (`core/outlook_sender.py:367`). The stop text is logged at ERROR too (`517`). Count save failures by the prefix `Error saving checkpoint: ` (`data/checkpoint.py:167`), not by level.

### M6. `{message}` and what the pretend Outlook must look like
- `friendly_send_error` (`core/outlook_sender.py:25-38`) replaces the raw text when its lower-cased form contains any of:
  - `-2147467260`, `operation aborted`
  - `rpc server`, `server unavailable`, `-2147023174`
  - `not registered`, `invalid class string`
  - `unknown recipient`, `address is not valid`
- Choose refusal texts without these, or expect the friendly sentences. Two of them are `Outlook stopped responding — restart Outlook, then use Resume to continue` and `The recipient's email address was rejected by Outlook`.
- Calls `send_email` makes before the fields the sheet lists:
  - `outlook.GetNamespace("MAPI")` (`304`) and `outlook.CreateItem(0)` (`307`);
  - when an account is selected, `namespace.Accounts`, `accounts.Item(self.selected_account.index)` and `mail._oleobj_.Invoke(*(64209, 0, 8, 0, …))` (`310-316`).
- A failure in that last step is only a WARNING, `Could not set sender account: {e}` (`317-318`), and the email still goes. A fake without `Accounts` or `_oleobj_` therefore "works" but cannot show which mailbox was used.
- `is_online` reads `namespace.Offline` (`272`). A truthy value gives label `⚠ Outlook is in offline mode`; an exception gives `⚠ Error checking status: {e}` (`278`; `ui/tab_send.py:443`). This third `online_label` outcome, `⚠ {status}`, is not in sheet 1.1. A MagicMock-style fake has a truthy `Offline`.
- `_load_accounts` needs an int `Accounts.Count`, and `Item(i)` with `DisplayName`, `SmtpAddress`, `AccountType` (`167-175`). Any error there is swallowed (`181-182`) and the drop-down shows `No accounts found` (`ui/tab_send.py:433`).
- A replaced `initialize` must itself set `self._initialized = True`, as `tests/test_tab_send_startup.py:24-28` does. Otherwise the screen says connected and every send returns `Outlook not initialized`.
- Account drop-down item: text `{email} ({name})`, data `email` (`ui/tab_send.py:427-430`).
- `sending_account` in the progress file is `account_combo.currentData()` or `""` (`603`, `611`). With one pretend account it is that address. In a window that never connected it is `""`. The sheet's file listings omit this key.

### M7. Session file and profile file shapes (needed for G70 and G48)
- **Session keys** (`ui/main_window.py:494-507`): `excel_file_path`, `column_mapping`, `subject_template`, `body_template`, `universal_bcc`, `static_attachments`, `attachment_folder`, `attachment_recursive`, `enable_static_attachments`, `enable_dynamic_attachments`, `selected_recipients`, `selected_account`.
- Plus `_metadata` with `saved_at` and `version` (`data/session_manager.py:55-58`).
- **Restore:**
  - The restore question appears only if `has_meaningful_content` holds (`data/session_manager.py:100-123`).
  - Ticks are applied only `if selected:` (`ui/main_window.py:557-559`). A saved empty selection leaves everyone ticked.
  - `selected_account` is never read back.
  - A missing workbook gives warning `Excel File Not Found` with text `The Excel file from your last session was not found:\n{excel_path}\n\nClick Browse on the Excel tab to reselect it.` (`520-526`).
- **Profile keys read by `_apply_profile`** (`ui/main_window.py:834-896`):
  - `excel.file_path`, `excel.column_mapping`;
  - `compose.subject_template`, `compose.body_template`, `compose.universal_bcc`;
  - `attachments.static_attachments`, `attachments.attachment_folder`, `attachments.attachment_recursive`, `attachments.enable_static`, `attachments.enable_dynamic`.
- **Extra boxes a profile can raise** (each must be answered):
  - warning `Excel File Not Found` (`849-855`);
  - warning `Some Attachments Missing` (`872-877`);
  - warning `Attachment Folder Not Found` (`886-890`);
  - critical `Invalid Profile` (`793-797`);
  - critical `Load Error` (`819`, `821`).
- The `Profile Loaded` box opens before the workbook has finished loading (the load is asynchronous, `841-847`).
- Subject and body changes are debounced by 300 ms (`ui/tab_compose.py:52-55`, `310-317`). They reach the builder when the Send tab is entered (`ui/main_window.py:447-452`, `475`).

### M8. More worker threads than "send, init, load"
- `ScanWorker` (`ui/tab_attachments.py:24-40`, started at `297-300`) runs whenever a folder is set: on session restore, on Load Profile (`set_folder`, `531-553`) and on Scan.
- Emails built before it finishes carry no matched files. A second scan request is dropped while one runs (`284-285`).
- `TestSendWorker` exists too (`ui/tab_send.py:131-148`, `565-567`).
- Wait on these before building the batch and before teardown.

### M9. App-log records in this area (logger `AdvancedEmailTool`, `utils/logger.py:19`; the sheet quotes only one)

| Level | Text | Where |
|---|---|---|
| INFO | `Send session started: {id}` | `data/checkpoint.py:102` |
| DEBUG | `Checkpoint: sent #{index + 1} to {email}` | `120` |
| WARNING | `Checkpoint: failed #{index + 1} ({email}): {reason}` | `137` |
| ERROR | `Error saving checkpoint: {e}` | `167` |
| INFO | `Session complete: {c}/{total} sent, {f} failed` | `212-215` |
| INFO | `Session suspended (resumable): {id}` | `230` |
| INFO | `Resuming session {id}: {n} emails remaining` | `320-323` |
| INFO | `Batch send cancelled by user` | `core/outlook_sender.py:482` |
| ERROR | the stop text | `517` |
| INFO | `Batch complete: {s} sent, {f} failed, cancelled={bool}` | `525-529` |

The checkpoint records at 120 and 137 are written only while `is_active` is True.

### M10. Smaller facts
- `start_operation` with a total above 0 sets `summary_label` to `Progress: 0/{total} (0%)` at once (`ui/components/progress_log.py:247-248`). During a run the label is never `Ready`.
- `Found incomplete session: {completed_count}/{total_recipients} sent` counts completed rows only (`data/checkpoint.py:267`). After the first early click in G46 it still reads `2/8 sent`.
- Keys of `get_incomplete_session_info` (`260-271`): `session_id`, `started_at`, `last_updated`, `excel_file`, `sending_account`, `total_recipients`, `completed_count`, `failed_count`, `remaining_count`, `progress_percent`.
- The question stand-in is called positionally as `(parent, title, text, QMessageBox.Yes | QMessageBox.No)` and must return `QMessageBox.Yes` (`ui/tab_send.py:599`; `ui/components/dialogs.py:74-75`).
- No code builds a `QMessageBox(...)` object (grep over all `*.py`), so patching the four static methods catches every message box except `QMessageBox.about` (`ui/main_window.py:651`).
- Other blocking calls not caught: `InputDialog.exec_` (`ui/components/dialogs.py:315`), the `QFileDialog` statics (`148`, `176`, `202`, `237`), `QMenu.exec_` (`ui/components/recipient_list.py:333`).
- G74 alternative to ticking items: `tab_recipients.set_selected_indices([...])` (`ui/tab_recipients.py:318-320`) goes through `_selection_updated` and emits `selection_changed`.
- A mapping change keeps the ticks only when the row count is unchanged (`ui/tab_recipients.py:292-296`). A new load always ends with everyone ticked, because `data_loaded` arrives after `mapping_changed` (`ui/tab_excel.py:483`, `489`; `ui/main_window.py:340-344`).
- `to_combo` has no `-- None --` entry. With no heading matching `email`, `e-mail`, `mail`, `to` or `recipient`, the To column silently stays the first column (`ui/tab_excel.py:499-503`, `525-534`). `to` and `pan` match inside other words, such as "Total" and "Company".
- Redirecting `config.USER_DATA_DIR` alone moves nothing. `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR` and `PREFERENCES_FILE` were computed once at import (`config.py:27-31`, `109`). All seven names need redirecting, before any object is built.
- `setup_logger` returns early when the named logger already has handlers, without setting `_logger` (`utils/logger.py:46-47`). Resetting `utils.logger._logger = None` does not move `app.log`.
- No module calls `get_logger()` or `ensure_directories()` at import time (grep); imports alone create nothing.
- Today's own tests build `TabSend()` before repointing the progress file (`tests/test_send_ux.py:27-29`, `tests/test_tab_send_resume.py:28-30`). The constructor has by then already created the data folders and opened the log.

---

## Confirmed as especially important

1. **Every user-visible text in sheet 1.1 to 1.3** matches the code character for character, including `…`, `—`, `↻`, `⬛`, `▶`, the two-line `Complete with Errors` text (`ui/tab_send.py:762-764`), the three `Resume Failed` texts and the stop text (`core/outlook_sender.py:512-516`).
2. **The three-failure stop comes before the pause** (`core/outlook_sender.py:511-518`, then `522-523`), and cancel is tested only at the top of the loop (`480`). "Park at pause K, Cancel, release" therefore gives exactly K emails, and a stop never pauses first.
3. **Progress-file facts** (`data/checkpoint.py`):
   - keys at `88-99`;
   - `excel_file` is always `""` (neither caller passes it);
   - `suspend_session` writes nothing (`219-230`);
   - `complete_session` re-reads the file, not the cache (`195`);
   - `record_*` do nothing when `is_active` is False (`114-115`, `131-132`);
   - `resume_session` overwrites memory from the file (`309-316`).
4. **Order inside `_on_finished`** (`ui/tab_send.py:721-775`): `_is_sending = False` → suspend or complete → buttons → `Completed:` line and `Done:` → status, log and box → Retry button. The box opens while Retry is still hidden.
5. **No listener for `send_started` or `send_completed`** anywhere (grep: only `ui/tab_send.py:165-166`, `637`, `775`). `save_session` has exactly three live callers: the timer (`data/session_manager.py:341`, paused by `336-337`), File > Save Session (`ui/main_window.py:644`) and `closeEvent` (`678`, no pause test).
6. **Resume and Retry ask nothing and match by row number only** (`ui/tab_send.py:667-696`, `777-800`). `set_emails` shows Resume for any `in_progress` file and never hides Retry or clears the list (`450-470`). `resume_btn` is never disabled anywhere.
7. **The three standard scenarios**: every list, label, button state and file value, including `progress_percent` 25.0, 62.5 and 100.0, follows from the code.
8. **The failing-save lever**: `write_json_atomic` is imported inside `_save_checkpoint` at each call (`data/checkpoint.py:163`), so replacing `utils.file_utils.write_json_atomic` takes effect. Routes A, B, C1, C2 and C3 trace as written (with the additions in M5).
9. **G43 trace**: 14 hand-offs (rows 0 and 1 once, rows 2 to 7 twice); boxes `Successfully sent 6 emails!` then `Successfully sent 8 emails!`; file `completed`, [0..7], `final_completed` 8; Cancel reaches only the newer worker (`ui/tab_send.py:660-661`).
10. **G129, G44, G74, G76 numbers**: `↻ Retry 4 Failed` against `Sent: 2\nFailed: 1…`; `final_completed` 5 with `final_failed` 3; `completed_indices` [0..5] with 75.0; `Done: 5/8` with 100.0 and the stuck Resume.

---

## Traps for the test writer (new ones only; the sheet's own traps all checked out)

- **Touching the wrong data:** in "the app died" flows that park the first window's worker, releasing the park later lets that worker send rows 2 to 7 and write the same progress file. Its manager is still active. Call `worker.cancel()` before releasing, and do it only after the second window's assertions.
- **Hanging:** release every park in a fixture finalizer, also when the test fails, and give the park a timeout. A QThread destroyed while blocked can hang or abort the run.
- **Hanging:** a pause stand-in installed without `staticmethod` does not hang. It shows up as a `Send Error` box after email 1 (M2).
- **Passing for the wrong reason:** asserting `6 selected` in the Restore question (it is always `0 selected`, W1), or counting ERROR log records without filtering by prefix (M5).
- **Passing for the wrong reason:** a refusal text containing a `friendly_send_error` keyword changes `{message}` (M6).
- **Passing for the wrong reason:** a loose fake gives `⚠ Outlook is in offline mode` or `No accounts found` and `sending_account` `""` without any failure (M6).
- **Flaking:** clicking Cancel, or leaving the Send tab, before the queued `progress` signal of the last email has been delivered (M1, W3).
- **Flaking:** in G43, waiting on `is_sending()` for the first worker, or asserting straight after `worker.wait()` without spinning the event loop (M4).
- **Flaking:** building the batch while a folder scan is still running (M8).
