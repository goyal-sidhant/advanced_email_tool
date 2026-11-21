# Phase 0.1 facts — Send tab

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was re-checked against the code, line by line, by a second reader: the re-check is at the end of this file under "Re-check by a second reader", and where the two differ the re-check is right.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# Send tab as it works today (v1.8.0) — facts for the Phase 0.1 plan

Read in full: `ui/tab_send.py` (824 lines), `ui/components/progress_log.py`, `ui/components/dialogs.py`, `ui/components/tab_navigation.py`, `ui/main_window.py`, `core/outlook_sender.py`, `data/checkpoint.py`, `data/session_manager.py`, `core/email_builder.py`, `utils/file_utils.py`, `utils/logger.py`, `config.py`, `main.py`, `tests/conftest.py`, and the five existing Send-tab test files. Parts of `ui/tab_excel.py`, `ui/tab_compose.py`, `ui/tab_attachments.py`, `ui/tab_recipients.py`, `ui/components/recipient_list.py` were read only where they feed the Send tab.

Nothing was run, edited or created. Working copy: `C:\Apps-dev\advanced_email_tool`, branch `record-of-a-run`, HEAD `104d267`; `git status` shows two uncommitted doc edits (`.build-docs/BUILD_PLAN.md`, `.build-docs/DECISIONS_LOG.md`). No `.app_data` and no `pytest.ini` at the top level.

Every special character below was checked by code point; none carries a variation selector: `⚠` U+26A0, `✓` U+2713, `✗` U+2717, `ℹ` U+2139, `▶` U+25B6, `⬛` U+2B1B, `📧` U+1F4E7, `⏳` U+23F3, `↻` U+21BB, `…` U+2026 (one character), `—` U+2014. Where three dots appear as `...` they are three ASCII full stops. `\n` inside a quoted text means a line break.

---

## 1. Widgets of the Send tab

No widget in `ui/tab_send.py`, `ui/components/progress_log.py` or `ui/components/tab_navigation.py` has an object name (`setObjectName` appears nowhere in the project). A test reaches them by attribute name only.

### On `TabSend` (`ui/tab_send.py`)

| Attribute | Qt class | Text at creation | Created | Wired to |
|---|---|---|---|---|
| `account_combo` | `QComboBox` | empty, minimum width 300 | 205-207 | no signal connected |
| `refresh_accounts_btn` | `QPushButton` | `Refresh` | 209-211 | `clicked` → `_refresh_accounts` |
| `interval_spin` | `QSpinBox` | range 1 to 30, value `int(config.SEND_INTERVAL)` = `1`, suffix ` seconds` | 224-233 | no signal connected |
| `preview_check` | `QCheckBox` | `Preview mode (display in Outlook, don't send)`, unticked | 237-243 | no signal connected |
| `summary_recipients` | `QLabel` | `Recipients: 0` (style `font-weight: bold;`) | 258-260 | — |
| `summary_attachments` | `QLabel` | `With attachments: 0` | 264-265 | — |
| `summary_no_attachments` | `QLabel` | empty (style `color: #856404;`) | 269-271 | — |
| `warning_frame` | `QWidget` | container, hidden | 278-298 | — |
| `warning_icon` | `QLabel` | `⚠` (style `color: #dc3545; font-size: 16px;`) | 282-284 | — |
| `warning_label` | `QLabel` | empty (style `color: #dc3545;`) | 286-288 | — |
| `view_warnings_btn` | `QPushButton` | `View List`, fixed width 80 | 290-293 | `clicked` → `_show_warning_details` |
| `test_btn` | `QPushButton` | `📧 Send Test Email First` | 303-306 | `clicked` → `_send_test_email` |
| `status_label` | `QLabel` | `Ready` (style `font-weight: bold; font-size: 12px;`) | 317-319 | — |
| `online_label` | `QLabel` | empty at 323, then `Not connected` (style `color: gray;`) at 188-189 | 323-324 | — |
| `progress_log` | `ProgressLog` | see below | 332-333 | — |
| `start_btn` | `QPushButton` | `▶ Start Sending` (style `font-weight: bold; padding: 10px 20px;`) | 340-343 | `clicked` → `_start_sending` |
| `cancel_btn` | `QPushButton` | `⬛ Cancel`, disabled | 345-348 | `clicked` → `_cancel_sending` |
| `retry_btn` | `QPushButton` | **no text** (`QPushButton()`), hidden | 352-356 | `clicked` → `_retry_failed` |
| `resume_btn` | `QPushButton` | `Resume Previous`, hidden | 358-361 | `clicked` → `_resume_sending` |
| `nav_bar` | `TabNavigationBar(show_previous=True, show_next=False)` | — | 366-368 | `previous_clicked` → `navigate_previous.emit` |

Local variables only, not attributes: labels `Send from:` (202) and `Delay between emails:` (220); group boxes `Send Configuration` (196), `Pre-Send Summary` (252), `Progress` (329).

### Inside `nav_bar` (`ui/components/tab_navigation.py`)

| Attribute | Class | Text | Line |
|---|---|---|---|
| `nav_bar.prev_btn` | `QPushButton` | `< Previous` | 36-40 |
| `nav_bar.next_btn` | `QPushButton` | `Next >`, hidden on the Send tab | 44-48 |

### Inside `progress_log` (`ui/components/progress_log.py`)

| Attribute | Class | Text | Line |
|---|---|---|---|
| `progress_log.summary_label` | `QLabel` | `Ready` | 48-49 |
| `progress_log.progress_bar` | `QProgressBar` | fixed width 200, hidden | 53-56 |
| `progress_log.log_text` | `QTextEdit` | read-only, no line wrap, font `Consolas` 9 or else `Courier New` 9 | 61-65, 88-94 |
| `progress_log.auto_scroll_btn` | `QPushButton` | `Auto-scroll: ON`, checkable, checked | 70-74 |
| `progress_log.copy_btn` | `QPushButton` | `Copy Log` | 78-80 |
| `progress_log.clear_btn` | `QPushButton` | `Clear` | 82-84 |

Helpers a test can read: `progress_log.get_log_text()` (220-227), `get_entry_count()` (229-236), signal `log_added(str)` (31, emitted at 130).

### Non-widget state on `TabSend` (170-181)

`outlook_sender` (`OutlookSender()`, 175), `checkpoint_manager` (`CheckpointManager()`, 176), `_email_builder` (177), `_emails` (178), `_send_worker` (179), `_init_worker` (180), `_is_sending` (181). Created later, not in `__init__`: `_no_attachment_emails` (489), `_test_worker` (565), `_send_started_at` (622).

---

## 2. Every user-visible text

### 2.1 `status_label`

| Text | Condition | Line |
|---|---|---|
| `Ready` | at build | 317 |
| `Ready: {N} emails to send` | every `set_emails()` call; N = length of the list (also `Ready: 0 emails to send`, `Ready: 1 emails to send`) | 458 |
| `Sending test email...` | after Yes on the test question | 563 |
| `Ready: {N} emails to send` | when the test send ends, success or failure; N = length of stored `_emails` | 573 |
| `Sending to {recipient} ({current}/{total})…` | worker's `sending` signal, just before each email; recipient = all To addresses joined with `; `, or `Unknown` | 701 |
| `Sending: {current}/{total}{suffix}` | worker's `progress` signal, after each email; suffix is empty or ` — {eta}` | 713-716 |
| `Cancelled: {sent} sent, {failed} failed` | run ended with `cancelled` true | 746 |
| `Stopped: {sent} sent, {failed} failed` | run ended with `aborted_reason` set | 750 |
| `Complete: {sent} sent, {failed} failed` | run reached the end | 755 |
| `Error occurred` | worker's `error` signal | 814 |

`format_eta(elapsed_seconds, done, total)` (23-31) returns an empty string when `done <= 0` or `done >= total` or `elapsed_seconds <= 0`; otherwise `about {n}s left` when the remainder is under 90 seconds, else `about {n} min left`.

### 2.2 `online_label`

| Text | Style | Condition | Line |
|---|---|---|---|
| `Not connected` | `color: gray;` | end of `__init__` | 188-189 |
| `⏳ Connecting to Outlook…` | `color: gray;` | `start_outlook_init()` | 377-378 |
| `✓ Online` | `color: #28a745;` | connection succeeded and `is_online()` true | 440-441 |
| `⚠ {status}` | `color: #fd7e14;` | connection succeeded and `is_online()` false | 443-444 |
| `⚠ Outlook not available — click Refresh to retry` | `color: #dc3545;` | connection failed | 396-397 |

`{status}` comes from `core/outlook_sender.py`: `Outlook not initialized` (263), `Outlook is in offline mode` (273), `Error checking status: {e}` (278).

### 2.3 Pre-Send Summary (`_update_summary`, 472-498)

| Widget | Text | Condition | Line |
|---|---|---|---|
| `summary_recipients` | `Recipients: 0` | stored list empty | 475 |
| | `Recipients: {total}` | otherwise | 485 |
| `summary_attachments` | `With attachments: 0` / `With attachments: {n}` | n = emails whose `attachments` list is non-empty | 476, 486 |
| `summary_no_attachments` | empty | stored list empty | 477 |
| | `⚠ {n} without attachments` | n > 0 | 492 |
| | `✓ All have attachments` and style set to `color: #28a745;` | n == 0 | 496-497 |
| `warning_label` | `{n} recipient(s) have no attachments` | n > 0 | 493 |
| `warning_frame` | shown when n > 0, hidden otherwise | | 478, 494, 498 |

The style of `summary_no_attachments` is set to green at 497 and never set back to `#856404`: once any list had all attachments, a later `⚠ {n} without attachments` keeps the green colour.

### 2.4 Lines written to the progress log

Each line is `[HH:MM:SS] ` + mark + message, with the time from `datetime.now().strftime("[%H:%M:%S]")` (`progress_log.py:109-111`).

| Method | Mark | Colour | Line |
|---|---|---|---|
| `log_success` | `✓ ` | `#28a745` | 142-150 |
| `log_warning` | `⚠ ` | `#fd7e14` | 152-160 |
| `log_error` | `✗ ` | `#dc3545` | 162-170 |
| `log_info` | `ℹ ` | `#007bff` | 172-180 |
| `log` (plain) | none | `#333333` | 132-140 — never called by the Send tab |

| Message | Level | Condition | `tab_send.py` line |
|---|---|---|---|
| `Outlook connected` | success | connection succeeded | 392 |
| `Outlook not available: {error}` | error | connection failed | 394 |
| `Found incomplete session: {completed_count}/{total_recipients} sent` | warning | every `set_emails()` call while the checkpoint file's status is `in_progress`; added again on every entry; counts completed rows only | 468-470 |
| `Test email sent to {recipient}` | success | test send succeeded; written after the box closes | 577 |
| `Test email failed: {message}` | error | test send failed; written before the box opens | 579 |
| `Starting: Sending emails` or `Starting: Displaying emails` | info | every `_launch_send`, right after the log is cleared | 632-635, `progress_log.py:246` |
| `Cancelling — finishing the email currently being sent…` | warning | Cancel clicked | 663-665 |
| `Resuming with {n} remaining` | info | Resume — **wiped at once**, see below | 695, text from `checkpoint.py:325` |
| `Retrying {n} failed recipient(s)…` | info | Retry — **wiped at once**, see below | 797-799 |
| `Sent to: {recipients}` | success | each email reported as success (also in Preview mode) | 709 |
| `Failed: {recipients} - {message}` | error | each email reported as failure | 711 |
| `Completed: Email sending ({sent} successful)` | success | run ended with `failed == 0`, including cancelled runs | 743, `progress_log.py:268-271` |
| `Completed: Email sending ({sent} successful, {failed} failed)` | warning | run ended with `failed > 0` | 743, `progress_log.py:272-276` |
| `Operation cancelled by user` | warning | run ended cancelled | 747 |
| `{aborted_reason}` | error | three-failure stop | 751 |
| `Error: {error}` | error | worker's `error` signal | 813 |

- **Wiped lines.** `_launch_send` calls `progress_log.clear()` at 631, straight after the Resume line (695) and the Retry line (797-799) are written. Those two lines, and everything written earlier, are gone from `log_text` when the click returns. `log_added` is still emitted for them.
- **`{aborted_reason}`** is always `Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue.` (`outlook_sender.py:511-516`; `MAX_CONSECUTIVE_FAILURES = 3` at 438).
- **`{message}` in a `Failed:` line**, all from `core/outlook_sender.py`:
  - `Outlook not initialized` (296)
  - `No recipients specified` (299)
  - `Not sent - could not attach: {file names joined with ", "} (file may be open, moved, or renamed)` (352-356)
  - `Outlook blocked the send — check for a security prompt in the Outlook window, then retry` (28-29)
  - `Outlook stopped responding — restart Outlook, then use Resume to continue` (31-32)
  - `Microsoft Outlook is not installed or not accessible` (34)
  - `The recipient's email address was rejected by Outlook` (36)
  - `Error: {raw_error}` (38)
- **`{error}` in `Outlook not available:`**: `Microsoft Outlook is not installed` (136), `Cannot start Outlook. Please ensure Outlook is properly configured.` (138), `Failed to connect to Outlook: {e}` (141), or the text of an exception caught at `tab_send.py:118-119`.
- **Success messages never shown on screen:** `Email sent successfully` (364), `Email displayed in Outlook` (361).

`progress_log.summary_label` texts: `Ready` (48, and after `clear()` at 217), `Progress: {current}/{total} ({percent:.0f}%)` (207), `Done: {sent}/{sent+failed}` (278). `Running: {operation_name}` (250) is not reachable from the Send tab, because all three launch paths refuse an empty list.

### 2.5 Message boxes

`tab_send.py` opens boxes two ways. Helpers imported by name at line 16 (`show_error`, `show_info`, `show_warning`, `show_question`; the last is imported but never used here) call `QMessageBox.critical / information / warning` with parent, title and text only (`dialogs.py:26, 38, 50`), so one OK button. Three calls use `QMessageBox` directly.

| # | Call | Title | Text | Buttons | Condition | Line |
|---|---|---|---|---|---|---|
| 1 | `show_warning` | `New Outlook Detected` | `This app requires Outlook Classic — New Outlook cannot be automated.\n\nTo switch back:\n1. Open Outlook\n2. Go to Settings (gear icon)\n3. Toggle OFF 'New Outlook'\n\nThen click Refresh on the Send tab to reconnect.` | OK | connection failed and `detect_new_outlook()` returned true | 399-410 |
| 2 | `QMessageBox.information` (direct) | `Recipients Without Attachments` | `Recipients without attachments:\n\n`, then one line `{i}. {first To address or Unknown}\n` for each of the first 50, then `\n... and {n-50} more` if over 50 | OK | View List clicked and `_no_attachment_emails` non-empty; otherwise nothing happens (502-503) | 505-517 |
| 3 | `show_error` | `Error` | `No emails to test.` | OK | test button, stored list empty | 522 |
| 4 | `show_error` | `Error` | `No Outlook account selected.` | OK | test button, `outlook_sender.get_selected_account()` is `None` | 534 |
| 5 | `QMessageBox.question` (direct) | `Send Test Email` | `This will send the FIRST email to yourself:\n\nTo: {my_email}\nSubject: [TEST] {first 50 characters of the first email's subject}...\n\nContinue?` | `Yes \| No` | test button, after 3 and 4 pass; the `...` is always added | 540-548 |
| 6 | `show_info` | `Test Sent` | `Test email sent to {recipient}\n\nCheck your inbox!` | OK | test send succeeded | 576 |
| 7 | `show_error` | `Test Failed` | `Could not send test email:\n{message}` | OK | test send failed | 580 |
| 8 | `show_error` | `Error` | `No emails to send.` | OK | Start, stored list empty | 585 |
| 9 | `QMessageBox.question` (direct) | `Confirm Send` or `Confirm Display` | `Are you sure you want to send {N} emails?` or `Are you sure you want to display {N} emails?` | `Yes \| No` | Start, list non-empty; wording follows the Preview tick box | 589-597 |
| 10 | `show_error` | `Resume Failed` | `No checkpoint found` or `No incomplete session to resume` (`checkpoint.py:303, 306`) | OK | Resume, checkpoint missing or not `in_progress` | 672 |
| 11 | `show_error` | `Resume Failed` | `The remaining recipients are not in the current email list.\n\nReload the same Excel file and select the same recipients, then try Resume again.` | OK | Resume, none of the remaining rows are in the stored list | 682-688 |
| 12 | `show_warning` | `Sending Stopped` | `{aborted_reason}` | OK | three-failure stop | 753 |
| 13 | `show_info` | `Complete` | `Successfully sent {sent} emails!` | OK | run reached the end with `failed == 0` — also after a Preview-mode run | 757 |
| 14 | `show_warning` | `Complete with Errors` | `Sent: {sent}\nFailed: {failed}\n\nUse 'Retry {failed} Failed' to send again to just those recipients.` | OK | run reached the end with `failed > 0` | 759-765 |
| 15 | `show_error` | `Nothing to Retry` | `No failed recipients found.` | OK | Retry, no stored email has a row in `checkpoint_manager.failed`; the button is then hidden (784) | 783 |
| 16 | `show_error` | `Send Error` | `{error}` | OK | worker's `error` signal | 816 |

- **Default button:** no call passes one. For the two-button questions (5, 9) I did not run the app, so which button Enter triggers is **unsure**. From my knowledge of Qt 5 only: no explicit default is set for Yes/No, the first button (Yes) takes focus, and Escape or the window's X gives No.
- **No box at all** for Cancel, Resume (when it proceeds), Retry (when it proceeds), or a cancelled run ending.

Main-window boxes that touch the Send tab (`ui/main_window.py`):

| Call | Title | Text | Buttons | Condition | Line |
|---|---|---|---|---|---|
| `QMessageBox.question` (direct) | `Sending in Progress` | `Emails are still being sent. Are you sure you want to exit?\n\nProgress will be saved and can be resumed.` | `Yes \| No` | window closed while `tab_send.is_sending()` is true | 664-675 |
| `show_question` | `New Session?` | `This will clear all current data. Continue?` | `Yes \| No` | File › New Session (Ctrl+N) | 619-623 |
| `show_question` | `Restore Previous Session?` | `Found a saved session:\n\n📁 File: {excel_file}\n📝 Template: {template_name}\n👥 Recipients: {recipients} selected\n🕐 Last saved: {time_ago}\n\nDo you want to restore this session?` | `Yes \| No` | `_check_restore_session`, saved session exists and has content | 599-608 |

In the restore box, `{template_name}` is always `Custom` and `{recipients}` is always `0`: `get_session_info` reads keys `template_name` and `selected_indices` (`session_manager.py:149, 157`), which `_get_session_state` never writes (it writes `selected_recipients`, `main_window.py:505`).

### 2.6 Tooltips

| Widget | Tooltip | Line |
|---|---|---|
| `Delay between emails:` label | `Wait time between sending each email` | 221 |
| `interval_spin` | `Delay between sending emails.\nHelps avoid triggering spam filters.\nRecommended: 2-5 seconds.` | 228-232 |
| `preview_check` | `Opens each email in Outlook for review.\nYou can then send manually or close.\nUseful for testing before bulk send.` | 238-242 |
| `test_btn` | `Send first email to yourself for verification` | 304 |
| `retry_btn` | `Send again only to the recipients that failed` | 353 |
| `nav_bar.prev_btn` | `Go to previous tab (Ctrl+Shift+Tab)` | `tab_navigation.py:37` |
| `nav_bar.next_btn` | `Go to next tab (Ctrl+Tab)` | `tab_navigation.py:45` |

No tooltip on `start_btn`, `cancel_btn`, `resume_btn`, `refresh_accounts_btn`, `account_combo`, `view_warnings_btn`.

### 2.7 Captions that change

- `retry_btn`: empty until `_on_finished` sets `↻ Retry {n} Failed` (772). `n` is the number of stored emails whose row is in `checkpoint_manager.failed`, which can differ from the `{failed}` in box 14 (that one is this run's count).
- `progress_log.auto_scroll_btn`: `Auto-scroll: ON` / `Auto-scroll: OFF` (99-101).
- `account_combo` items: `{account.email} ({account.name})` with the email as item data (427-430), or the single item `No accounts found` with no data (433).
- Main-window status bar on entering the tab: `Send emails via Outlook` (`main_window.py:435`).

---

## 3. State table

E = enabled, D = disabled, V = shown, H = hidden. `start_btn`, `cancel_btn`, `test_btn` are never hidden; `resume_btn` and `retry_btn` are never disabled. `refresh_accounts_btn`, `view_warnings_btn`, `nav_bar.prev_btn` and the three progress-log buttons are enabled at every moment; no code disables them.

| Moment | `start_btn` | `cancel_btn` | `resume_btn` | `retry_btn` | `test_btn` | `account_combo` | `interval_spin` | `preview_check` | Evidence |
|---|---|---|---|---|---|---|---|---|---|
| 1. Built, Outlook not yet connected | D | D | H | H, no caption | E | E, empty | E, `1` | E, unticked | 187, 347, 355, 360 |
| 1a. Connecting | D | D | H | H | E | E, empty | E | E | 377-379 |
| 1b. Connection failed | D | D | H | H | E | E, empty | E | E | 394-397 |
| 2. Connected, idle, emails ready | E | D | H; V if checkpoint file says `in_progress` | H | E | E, filled | E | E | 389-392, 464-467 |
| 3. During a run | D | E | H | H | **E** | D | D | D | 621-629 |
| 3a. Cancel clicked, worker finishing | D | D | H | H | E | D | D | D | 660-665 |
| 4. Run ended cancelled | E | D | V | V with caption if this run's `failed > 0` and a stored email matches; else H | E | E | E | E | 730-748, 768-773 |
| 5. Three-failure stop | E | D | V | V `↻ Retry {n} Failed` (same condition) | E | E | E | E | 749-753, 768-773 |
| 6. Completed, no failures | E | D | H | H | E | E | E | E | 733-741, 754-757 |
| 7. Completed with failures | E | D | H | V `↻ Retry {n} Failed` (same condition) | E | E | E | E | 758-773 |
| 8. After a Preview-mode run | as 6 or 7; tick box stays ticked | | | | | | | | no preview branch in `_on_finished` (718-775) |
| 8a. Worker raised (`_on_error`) | E | D | unchanged (H) | unchanged (H) | E | E | E | E | 802-816 |
| 9. After New Session | unchanged | unchanged | unchanged | unchanged | unchanged | unchanged | unchanged | unchanged | `main_window.py:617-639` never touches `tab_send` |
| 10. After re-entering the Send tab | unchanged | unchanged | V if checkpoint `in_progress`; otherwise unchanged (never hidden here) | unchanged | unchanged | unchanged | unchanged | unchanged | `tab_send.py:450-470` |

Other parts at the same moments:

| Moment | `status_label` | `progress_log` |
|---|---|---|
| 1 | `Ready` | summary `Ready`, bar hidden, log empty |
| 2 | `Ready: {N} emails to send` | log has `✓ Outlook connected`, plus the `Found incomplete session` line if any |
| 3 | unchanged at launch, then `Sending to …` / `Sending: i/N…` | cleared, then `ℹ Starting: …`; summary `Progress: 0/{N} (0%)`; bar shown |
| 4 | `Cancelled: {sent} sent, {failed} failed` | `Completed: …` line, then `⚠ Operation cancelled by user`; summary `Done: {sent}/{sent+failed}`; bar hidden |
| 5 | `Stopped: {sent} sent, {failed} failed` | `⚠ Completed: … failed)`, then `✗ {aborted_reason}`; bar hidden |
| 6 | `Complete: {sent} sent, 0 failed` | `✓ Completed: Email sending ({sent} successful)`; bar hidden |
| 7 | `Complete: {sent} sent, {failed} failed` | `⚠ Completed: Email sending ({sent} successful, {failed} failed)`; bar hidden |
| 8a | `Error occurred` | `✗ Error: {error}`; **bar stays shown**, summary stays `Progress: …` |
| 9 | unchanged | unchanged |
| 10 | overwritten with `Ready: {N} emails to send`, even mid-run | not cleared; `Found incomplete session` line appended if it applies |

Facts behind the table:

- `test_btn` is disabled only between Yes on the test question (562) and `_on_test_send_done` (572). It is enabled during a batch run.
- `_on_finished` (736) and `_on_error` (807) enable `start_btn` whether or not Outlook is connected. `_on_outlook_init_done(True, …)` (391) enables it whether or not a run is going.
- Resume, Retry and Test are not tied to `start_btn` or to the Outlook connection. With Outlook not connected and an `in_progress` checkpoint, Resume Previous is shown and clickable; every email then fails with `Outlook not initialized` and the run stops after three.
- **Moment 3 plus 10:** during a run the checkpoint status is `in_progress`, so leaving and re-entering the Send tab shows `resume_btn` mid-run (464-467), replaces `_emails`, and overwrites the status label. Neither `_resume_sending`, `_retry_failed` nor `_start_sending` checks `_is_sending`.
- **Moment 9:** the Send tab has no reset. `_emails`, `_no_attachment_emails`, labels, log, button states and `checkpoint_manager` (memory and file) all stay. `tab_send._email_builder` still points at the old builder, because the main window replaces its own at 630. `clear_checkpoint()` is never called anywhere in the app. New Session does not check `is_sending()`.
- **Moment 1 inside a `MainWindow`:** `set_emails` has not run. `_setup_tabs()` (52) runs before `_connect_signals()` (55), so the first tab's `currentChanged` is not seen.

---

## 4. Flows, step by step

### 4.1 Entering the Send tab

1. `tab_widget.currentChanged` → `_on_tab_changed(index)` (`main_window.py:305, 426-445`). It fires only when the index changes. Status bar shows `Send emails via Outlook`.
2. For index 5 → `_update_send_tab()` (473-488).
3. `_sync_compose_state()` (447-452): `tab_compose.flush_pending_changes()` (`tab_compose.py:319-328`; if the 300 ms typing timer is running, it is stopped and `template_changed` is emitted now, so `_on_template_changed` at `main_window.py:391-404` updates the builder), then `email_builder.set_embedded_images(tab_compose.get_embedded_images())`.
4. `data = tab_excel.get_data()` (a copy of the list, `tab_excel.py:834-841`); `selected_indices = tab_recipients.get_selected_indices()` (sorted ascending, `recipient_list.py:388-395`).
5. For each index below `len(data)`: `email_builder.build_email(data[idx], idx)` (482-485). Larger indices are skipped silently. `row_index` is the 0-based position in the data list (`email_builder.py:218`).
6. `tab_send.set_email_builder(self.email_builder)` (stored at `tab_send.py:448`, never used again), then `tab_send.set_emails(emails)`.
7. `set_emails` (450-470): store the list; status label; `_update_summary()`; then `has_incomplete_session()` and `get_incomplete_session_info()` (two reads of the checkpoint file). If `in_progress`: show `resume_btn` and write the warning line.

Nothing is validated here. An email with no To address is built and counted, and later fails as `Failed: Unknown - No recipients specified`.

### 4.2 Start Sending (`_start_sending`, 582-614)

1. Stored list empty → box 8, stop.
2. Read `preview_check.isChecked()` (589); word is `display` or `send`.
3. Box 9. Any answer but Yes → return, nothing changed.
4. `account_email = account_combo.currentData()`; if truthy, `outlook_sender.select_account(account_email)` (603-605; result ignored).
5. `checkpoint_manager.start_session([e.row_index for e in self._emails], sending_account=account_email or "")` (609-612). This replaces any earlier checkpoint with no question.
6. `_launch_send(self._emails)` (614) — the same list object, not a copy.

No check that Outlook is connected, that a run is already going, or that Outlook is online.

### 4.3 `_launch_send(emails)` (616-651), shared by Start, Resume and Retry

1. Read `preview_check.isChecked()` again (618).
2. `_is_sending = True`; `_send_started_at = time.monotonic()` (621-622).
3. Widget states (623-629).
4. `progress_log.clear()` (631); `start_operation(…, len(emails))` (632-635).
5. `send_started.emit()` (637). Nothing in the app is connected to it.
6. `self._send_worker = SendWorker(outlook_sender, emails, checkpoint_manager, interval_spin.value(), preview_mode)` (640-646). The old reference is overwritten.
7. Connect `progress`, `sending`, `finished`, `error` (647-650); `start()` (651).

### 4.4 Inside the worker (`SendWorker.run`, 63-94; `send_emails_batch`, `outlook_sender.py:440-531`)

For each email, in order:

1. `cancel_check()`; if true → `results['cancelled'] = True`, stop the loop (480-483).
2. `before_send_callback` → `sending.emit(idx+1, total, to_str)` (485-486; `tab_send.py:75-77`).
3. `send_email(email, display_only)` (489).
4. Update `results`: keys `total`, `sent`, `failed`, `cancelled`, `details` (468-474, 491-505). Each detail has `index`, `to`, `subject`, `success`, `message`.
5. `progress_callback` (508-509; `tab_send.py:65-73`): **first** `progress.emit(...)`, **then** `checkpoint.record_success(email.row_index, to_str)` or `record_failure(email.row_index, to_str, message)`.
6. Three failures in a row → set `aborted_reason`, stop the loop (511-518). This check also runs after the last email.
7. If not the last email → `_interruptible_sleep(interval, cancel_check)` (522-523).

Then `finished.emit(results)` (`tab_send.py:91`). Any exception inside `run` → `error.emit(str(e))` (93-94).

### 4.5 When the run ends (`_on_finished`, 718-775)

1. `_is_sending = False`.
2. Read `sent`, `failed`, `cancelled`, `aborted_reason` from the results.
3. Cancelled or aborted → `checkpoint_manager.suspend_session()`; otherwise `complete_session(success=True)`.
4. Widget states (736-741).
5. `progress_log.end_operation("Email sending", sent, failed)`.
6. The branch: status label, log line, `resume_btn`, box 12, 13 or 14.
7. If `failed > 0`: collect stored emails whose row is in `checkpoint_manager.failed`; if any, set the caption and show `retry_btn`.
8. `send_completed.emit(results)`. Nothing in the app is connected to it.

The box in step 6 opens before steps 7 and 8.

`_on_error` (802-816) sets `_is_sending = False`, re-enables the controls, writes the log line, sets the status label and opens box 16. It makes **no** checkpoint call, leaves `resume_btn` and `retry_btn` as they were, and does not emit `send_completed`. The checkpoint stays active in memory and `in_progress` on disk.

### 4.6 Cancel (`_cancel_sending`, 653-665)

1. If `self._send_worker` is set (it stays set after a run, never reset to `None`): `cancel()` sets `_cancelled = True` (96-97); `cancel_btn` disabled; warning line. No box, no checkpoint call.
2. The worker sees the flag at the top of the loop or within one sleep slice of at most 0.1 s (`outlook_sender.py:533-542`). An email already being sent is finished first.
3. `finished` → `_on_finished` with `cancelled` true (moment 4).

If Cancel is clicked while the **last** email is going out, no check follows it (522): `cancelled` stays false and the run counts as complete (`Complete: …`, box 13 or 14, checkpoint `completed`).

### 4.7 Resume Previous (`_resume_sending`, 667-696)

1. `checkpoint_manager.resume_session()` (reads the file).
2. Not successful → box 10, stop.
3. `resume_emails` = stored `_emails` whose `row_index` is in the remaining rows, in the stored list's order (677-678).
4. None → `suspend_session()`, box 11, stop.
5. Account from the box → `select_account`.
6. `progress_log.log_info(msg)` (wiped in the next step).
7. `_launch_send(resume_emails)`.

No question is asked. Matching is by row number only. The checkpoint's `excel_file` is always `""` (never passed) and its `sending_account` is neither compared nor updated. Rows already recorded as failed are not in "remaining", so they are not sent again. The Preview tick box is read at launch. `{n}` in the message counts the checkpoint's remaining rows, not the emails actually launched.

### 4.8 Retry Failed (`_retry_failed`, 777-800)

1. `failed_rows = set(checkpoint_manager.failed)` — the list in memory, not the file.
2. `retry_emails` = stored `_emails` whose row is in it.
3. None → box 15, hide `retry_btn`, stop.
4. Account from the box → `select_account`.
5. `checkpoint_manager.start_session([rows of retry_emails], sending_account=account_email or "")` — a new session that replaces the file, so rows not yet tried in the earlier run are no longer on record.
6. `log_info` (wiped in the next step).
7. `_launch_send(retry_emails)`.

No question is asked. The Preview tick box is read at launch.

### 4.9 Send Test Email First (`_send_test_email`, 519-567; `_on_test_send_done`, 569-580)

1. Stored list empty → box 3.
2. Account from the box → `select_account` (527-529).
3. `outlook_sender.get_selected_account()`; `None` → box 4.
4. Box 5. Not Yes → return.
5. `deepcopy(self._emails[0])` (the lowest selected row); `to = [my_email]`, `cc = []`, `bcc = []`, `subject = "[TEST] " + subject`. Body, attachments and embedded images are kept.
6. `test_btn` disabled; status label `Sending test email...`.
7. `self._test_worker = TestSendWorker(outlook_sender, test_email)`; connect `finished_with_result`; `start()`.
8. Worker (141-148): `sender.send_email(self.email)` with one argument, so `display_only` is false. **The Preview tick box is ignored: the test email is always really sent.** An exception becomes `(False, str(e))`.
9. `_on_test_send_done`: `test_btn` enabled; status label back to `Ready: {N} emails to send` (also mid-run or after a finished run); then box 6 and the success line, or the error line and box 7.

No checkpoint call anywhere in this flow.

### 4.10 Preview-mode tick box

Read at 589 (wording of box 9) and at 618 (passed to the worker as `display_only`). In `send_email`, true means `mail.Display()` instead of `mail.Send()` (`outlook_sender.py:359-364`). Everything after that is identical to a real send: `Sent to:` lines, checkpoint rows recorded as successes, `complete_session`, `Successfully sent {n} emails!`. Not saved in the session or profile; not reset by New Session.

### 4.11 Delay box

Created with `int(config.SEND_INTERVAL)`; `SEND_INTERVAL = 1.5` (`config.py:44`), so it starts at `1` and shows `1 seconds`. Range 1 to 30. Read once per launch at 644. The 1.5 is used only if `send_emails_batch` is called with no interval (`outlook_sender.py:465-466`), which the app never does. Not saved anywhere.

### 4.12 "Send from" box and Refresh

- Filled by `_populate_accounts` (421-433), called after a successful connection (389) and by Refresh when connected (419).
- The choice reaches the sender only at a click of Start, Resume, Retry or Test (`select_account`). Changing the box does nothing by itself.
- `select_account` matches the address ignoring case (`outlook_sender.py:211-228`); if not found, the earlier selection stays.
- If the box has no data (`No accounts found`, or empty), no account is selected and the checkpoint's `sending_account` is `""`.
- `_refresh_accounts` (412-419): not connected → `start_outlook_init()` and return. Connected → `outlook_sender.refresh_accounts()` **on the window's own thread** (`outlook_sender.py:197-209` → `_load_accounts` → `_get_fresh_outlook`), then refill. Refilling puts the box back to its first item, and `_load_accounts` sets `selected_account` to the first account (178-179). The online label is not refreshed.
- Refresh stays enabled during a run.
- `selected_account` is written into the session (`main_window.py:506`) and the profile (728) but is never read back by `_restore_session_state`, `_restore_data_dependent_state` or `_apply_profile`.

### 4.13 Outlook connection

- `MainWindow.start_background_init()` (`main_window.py:58-64`) is called only by `main.py:66`, not by `MainWindow.__init__`.
- `start_outlook_init()` (`tab_send.py:370-383`) returns at once if already connected or if an init worker is running; otherwise sets the label, disables `start_btn`, starts `OutlookInitWorker`.
- `_on_outlook_init_done` (385-410), on success: fill accounts → `_update_online_status()` (calls `is_online()` on the window's thread) → enable `start_btn` → success line. On failure: error line, `start_btn` disabled, red label, and box 1 if New Outlook was detected.

### 4.14 Main window: New Session, Load Profile, auto-save, restore, close

- **New Session** (617-639): after Yes → `session_manager.clear_session()`; new `EmailBuilder()`; `tab_excel.reset()`, `tab_compose.reset()`, `tab_attachments.reset()`, `tab_recipients.clear()`; `setCurrentIndex(0)`; status bar `New session started`. The Send tab and the checkpoint are not touched.
- **Load Profile** (772-896): never calls anything on `tab_send` and does not change tab. If the Send tab is open at the time, its stored list is not rebuilt.
- **Auto-save** (324-329): saves `_get_session_state()` every 180 s; skipped while `tab_send.is_sending()` is true (`session_manager.py:333-343`). State keys: `excel_file_path`, `column_mapping`, `subject_template`, `body_template`, `universal_bcc`, `static_attachments`, `attachment_folder`, `attachment_recursive`, `enable_static_attachments`, `enable_dynamic_attachments`, `selected_recipients`, `selected_account` (492-507), plus `_metadata` with `saved_at` and `version` (`session_manager.py:55-58`).
- **Session restore** (509-561, 563-615): does nothing to the Send tab. The checkpoint is not looked at on start-up; `resume_btn` can appear only when the Send tab is entered. The Excel file loads in a worker; mapping and ticks are applied when it finishes.
- **`closeEvent`** (661-689): if sending, ask; No → `event.ignore()`. Otherwise `auto_save_manager.save_now()` (not subject to the pause check), `stop()`, save `window_geometry`, accept. It does not cancel or wait for the worker and makes no checkpoint call.

---

## 5. Threads, signals, slots, timers

### 5.1 Worker classes (all `QThread`, `ui/tab_send.py`)

| Class | Signals | Started at | Kept in |
|---|---|---|---|
| `SendWorker` (39-97) | `progress(int, int, str, bool, str)`, `sending(int, int, str)`, `finished(dict)`, `error(str)` | 651 | `tab._send_worker` |
| `OutlookInitWorker` (100-128) | `done(bool, str, bool)` — success, error, new-Outlook flag | 383 | `tab._init_worker` |
| `TestSendWorker` (131-148) | `finished_with_result(bool, str, str)` — success, message, recipient | 567 | `tab._test_worker` |

`SendWorker.finished` is declared with the same name as `QThread`'s own no-argument `finished`, so `worker.finished` in Python is the `dict` signal. From reading only; not run.

`TabSend` signals (165-168): `send_started()`, `send_completed(dict)`, `navigate_previous()`, `navigate_next()` (never emitted). `ProgressLog`: `log_added(str)`.

### 5.2 Which thread runs what

| Code | Thread |
|---|---|
| `SendWorker.run`, its three inner functions, `send_emails_batch`, `send_email`, `_interruptible_sleep`, `record_success` / `record_failure` and their file writes | send worker |
| `SendWorker.cancel()` (sets a plain attribute) | window thread |
| `_on_sending`, `_on_progress`, `_on_finished`, `_on_error` (all `@pyqtSlot`, 698-816) | window thread, delivered through the event queue |
| `OutlookInitWorker.run`: `pythoncom.CoInitialize()`, `sender.initialize()`, `detect_new_outlook()` | init worker |
| `_on_outlook_init_done`, `_populate_accounts`, `_update_online_status` → `is_online()` | window thread |
| `_refresh_accounts` → `refresh_accounts()` → `_load_accounts()` | window thread |
| `TestSendWorker.run` → `send_email` | test worker |
| `_on_test_send_done` | window thread |
| `start_session`, `resume_session`, `suspend_session`, `complete_session`, `has_incomplete_session`, `get_incomplete_session_info`, `select_account` | window thread |
| Auto-save `_do_save`, `closeEvent` | window thread |

### 5.3 Waiting without sleeping

- `QThread.wait(ms)` on `tab._send_worker`, `tab._init_worker` or `tab._test_worker` blocks until `run()` has returned. By then every signal has been emitted, but the slots run only when the window thread next processes events.
- "Run fully over" markers on the window thread: `tab.send_completed` (last line of `_on_finished`, 775) and `tab.is_sending()` turning false. The error path emits no `TabSend` signal; only `worker.error` and `is_sending()` show it.
- Connection: `tab._init_worker.done`, or `start_btn` becoming enabled, or the red label.
- Test send: `tab._test_worker.finished_with_result`, or `test_btn` enabled again.
- `tests/conftest.py:26-40` has a `wait_until` helper; it polls with `time.sleep(0.01)`. `pytest-qt` is not in `requirements.txt`, and `pytest` is not either.

### 5.4 Every timer, sleep and delay

| What | Value | Where from | Line |
|---|---|---|---|
| Pause between emails | `interval_spin.value()` seconds (1 to 30, default 1), slept in slices of at most 0.1 s; none after the last email | spin box at launch | `outlook_sender.py:522-523, 533-542`; `tab_send.py:644` |
| Fallback interval | 1.5 s | `config.SEND_INTERVAL`, only if no interval is passed | `config.py:44`; `outlook_sender.py:465-466` |
| Three-failure limit | 3 | `OutlookSender.MAX_CONSECUTIVE_FAILURES` | `outlook_sender.py:438` |
| Deferred start-up | two `QTimer.singleShot(0, …)` | `start_background_init()` only | `main_window.py:63-64` |
| Auto-save | repeating `QTimer`, 180 000 ms, no parent | `config.AUTO_SAVE_INTERVAL = 180`; started in `MainWindow.__init__` | `config.py:56`; `main_window.py:329`; `session_manager.py:318-324` |
| Compose typing delay | single-shot 300 ms; flushed on entering Send | hard-coded | `tab_compose.py:52-55, 319-328` |
| Recipient search delay | single-shot 250 ms; not flushed; affects the filter view only, not the ticks | hard-coded | `recipient_list.py:67-70` |
| New Outlook check | `tasklist` with `timeout=5` | hard-coded | `outlook_sender.py:51-54` |
| Elapsed time for the ETA | `time.monotonic()` | — | `tab_send.py:622, 713` |
| Status-bar messages | 4000 ms | hard-coded | `main_window.py:561, 645` |

No `QTimer` and no `time.sleep` in `ui/tab_send.py` or `ui/components/progress_log.py`.

---

## 6. What is written to the checkpoint

**File:** `config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE` = `<app folder>/.app_data/checkpoints/send_checkpoint.json` (`config.py:24, 31, 139`). The path is fixed when `CheckpointManager()` is built (`checkpoint.py:36-37`), which is inside `TabSend.__init__` (176); the constructor also calls `config.ensure_directories()` (38, 49-51).

**How:** every write is a full rewrite through `write_json_atomic(file, data, indent=2)`: write `send_checkpoint.json.tmp`, then `os.replace` (`file_utils.py:16-29`). A failed write is caught and only logged (`checkpoint.py:160-167`).

| Moment | Call, in order | Arguments | Effect on the file |
|---|---|---|---|
| Start (609-612) | `start_session(planned, sending_account=…)` | `planned` = row numbers of the stored list in its order; `sending_account` = box data or `""`; `excel_file` not passed | New file, keys in this order: `session_id` (`%Y%m%d_%H%M%S`), `started_at`, `total_recipients`, `planned_indices`, `excel_file` (`""`), `sending_account`, `completed_indices` (`[]`), `failed_indices` (`[]`), `last_updated`, `status` (`in_progress`) (`checkpoint.py:76-101`) |
| Each sent email (worker, 70-71) | `record_success(email.row_index, to_str)` | row number; To addresses joined with `; ` or `Unknown` | Row appended to memory, then rewrite with `completed_indices`, `failed_indices`, `last_updated`, and `progress_percent` (float) (106-120, 139-158). Skipped entirely if the session is not active |
| Each failed email (worker, 72-73) | `record_failure(email.row_index, to_str, message)` | as above plus the reason | Same rewrite with the row in `failed_indices`. The reason is not stored (122-137) |
| Cancel click | none | — | none |
| Run ended cancelled (731) | `suspend_session()` | — | **No write.** Memory flag off; file stays `in_progress` (219-230) |
| Three-failure stop (731) | `suspend_session()` | — | No write; the three failed rows are already there |
| Run reached the end (733) | `complete_session(success=True)` | always `True`, also with failures | Re-reads the file, adds `status` = `completed`, `completed_at`, `final_completed`, `final_failed`, rewrites (181-217). `interrupted` is never written by the app |
| Worker raised (`_on_error`) | none | — | none; session stays active in memory, `in_progress` on disk |
| Entering the tab (464-465) | `has_incomplete_session()`, `get_incomplete_session_info()` | — | two reads, no write |
| Resume (669) | `resume_session()` | — | Read only. Loads `session_id`, `total`, `planned`, `completed`, `failed`; sets active; returns `(True, "Resuming with {n} remaining", remaining)` where remaining = planned rows not in completed or failed (294-325, 273-292). Same session continues; later records extend the old lists; percent is against the original total |
| Resume, nothing matches (681) | `suspend_session()` | — | no write |
| Retry (792-795) | `start_session(rows of the retry emails, sending_account=…)` | — | New file as for Start, with only the failed rows planned; the earlier session's record is gone |

Order within one email: the `progress` signal is emitted first, the checkpoint is written second (`tab_send.py:67-73`). By the time `_on_finished` runs, all of that run's records are written.

`checkpoint_manager.failed` in memory survives the end of a run (it feeds Retry at 769 and 779) and is emptied only by the next `start_session`, or replaced by `resume_session`.

`clear_checkpoint()` and `get_progress()` exist (327-380) but nothing in the app calls them.

---

## 7. State read from earlier, not at the click

| State | Built when | Used later by |
|---|---|---|
| `tab_send._emails` (whole emails: To, CC, BCC, subject, body, attachment paths, embedded images) | on entering the Send tab (`main_window.py:473-488`) | Start (584, 595, 610, 614); Test (521, 545, 555, 573); Resume (678); Retry (780); retry count (770); summary (474-498) |
| `Email.row_index` | at build, the position in the Excel data list at that time (`email_builder.py:218`) | checkpoint `planned_indices` (610, 793); `record_success` / `record_failure`; matching in Resume and Retry |
| `Email.attachments` (file paths) | matched at build (`email_builder.py:257-289`) | attached at send time (`outlook_sender.py:343-356`) |
| `tab_send._no_attachment_emails` | inside `_update_summary`, only when the list is non-empty (489); not cleared when the list becomes empty | View List (502-511) |
| `tab_send._email_builder` | on entering the tab (448) | nothing |
| `checkpoint_manager.failed` (memory) | during the last run or resume | retry count (769), Retry (779) |
| `checkpoint_manager.checkpoint_file` | when the tab is built | every checkpoint read and write |
| `outlook_sender.accounts`, `selected_account` and its `index` | at connection or Refresh (`outlook_sender.py:159-182`) | every send (310-318); Test (532) |
| `account_combo` items | at connection or Refresh | Start, Resume, Retry, Test, session and profile saves |
| The worker's `emails`, `interval`, `display_only` | at launch (640-646) | the whole run. Start hands over the same list object as `_emails`; `set_emails` replaces the attribute, so a running worker keeps the old list |
| `_send_started_at` | at launch (622) | ETA (713) |
| `summary_no_attachments` colour | first time all emails had attachments (497) | every later summary |
| `retry_btn` caption | the last `_on_finished` (772) | stays until the next one |
| Main window's `email_builder` settings (column mapping, templates, universal BCC, static files, matcher, toggles) | pushed by the other tabs' signals (`main_window.py:350-419`), not read when the Send tab is entered; only embedded images and a pending compose edit are brought up to date at entry (447-452) | `build_email` on entering Send or Preview |
| `tab_recipients` ticks (row positions) | by the user, by `select_all` on a data load, or by session restore (`tab_recipients.py:262-298`) | `_update_send_tab` (478) |

The list is rebuilt only when the tab index **changes** to 5. Anything changed while the Send tab stays open (Load Profile, a workbook still loading from a session restore, Refresh) does not rebuild it.

---

## Traps for the test writer

**Hangs**

1. Every box in 2.5 blocks for ever if nobody answers. Two different names need a stand-in: the helpers bound in the tab's own module (`ui.tab_send.show_info`, `show_warning`, `show_error`; replacing them in `ui.components.dialogs` has no effect on the tab), and `QMessageBox` used directly at `tab_send.py:513, 540, 592` and `main_window.py:665`. `ui.main_window` binds its own `show_question`, `show_info`, `show_warning`, `show_error` (line 21).
2. `_on_finished` opens a box in three of its four branches, and `_on_error` always does. Processing events after a run reaches it.
3. A `QThread` still running when its object is dropped or the test ends can abort the process. `_launch_send` overwrites `_send_worker` without waiting, and `closeEvent` does not stop it.
4. Closing a `MainWindow` while `is_sending()` is true opens the `Sending in Progress` question.

**Touching the real folder or the real Outlook**

5. Building a `TabSend` (or anything that calls `get_logger()`) calls `config.ensure_directories()`, which creates `.app_data` and its six folders beside the code, and opens `.app_data/logs/app.log`. The existing tests re-point `checkpoint_manager.checkpoint_file` only **after** construction (`tests/test_tab_send_resume.py:28-30`), so this has already happened.
6. The logger is one per process (`utils/logger.py:16, 33-36`): once made, it keeps writing to the first log file whatever is changed afterwards. Each object also keeps its own `self.logger`.
7. Paths are fixed at three different times: at import of `config` (`USER_DATA_DIR` and the five sub-folders, `PREFERENCES_FILE`; `config.py:21-31, 109`); at object construction (`CheckpointManager.checkpoint_file`, `SessionManager.session_file` at `session_manager.py:36`); and at each call (`config.PREFERENCES_FILE` in `file_utils.py:36, 47, 54`; the folder list in `ensure_directories`).
8. Building a `MainWindow` also reads `preferences.json` (`main_window.py:73-74`) and starts the 180 s auto-save; closing it writes the session file and `preferences.json` (678-686). `TabCompose` and `TabRecipients` build their own storage objects in their constructors (`tab_compose.py:46`, `tab_recipients.py:42`), which I did not trace.
9. Ways into the real Outlook: `OutlookSender.initialize()` (`outlook_sender.py:106-123`) and `_get_fresh_outlook()` (143-157), which is used by `_load_accounts` (166), `is_online` (270) and `send_email` (303). A stand-in `initialize` that sets `_initialized = True` but leaves `is_online` real reaches Outlook **on the window thread** straight after connecting (`tab_send.py:390`). Refresh does the same through `refresh_accounts`.
10. `OutlookInitWorker.run` imports `pythoncom` and calls `CoInitialize()` itself (111-112), whatever `initialize` is replaced with.
11. When connecting fails, the real `detect_new_outlook()` runs `tasklist` and reads the registry key `Software\Microsoft\Office\16.0\Outlook\Preferences` → `UseNewOutlook` (`outlook_sender.py:41-70`). The result depends on the PC and can open box 1. The tab uses its own bound name, `ui.tab_send.detect_new_outlook` (line 20).
12. `set_emails` reads the checkpoint file from disk. A leftover `in_progress` file changes `resume_btn` and the log.
13. The Test flow always calls `send_email` with sending on, whatever the Preview tick box says.

**Flaky results**

14. Through the buttons the shortest pause is 1 s per gap (spin box minimum 1). `time` in `core/outlook_sender.py` is the shared module, so replacing `time.sleep` there replaces it everywhere, including the `wait_until` helper.
15. Log lines start with the clock time; `session_id` has one-second resolution (two sessions in the same second share an id); `started_at`, `last_updated`, `completed_at` are clock times; `progress_percent` is a float such as 33.33333333333333.
16. `Sending: i/N` may or may not carry ` — about 0s left`, depending on the clock.
17. Slots run only when events are processed. Right after `worker.wait()` the labels, buttons and `_is_sending` still show the running state.
18. The `progress` signal is emitted before that email's checkpoint write.
19. The worker thread rewrites the checkpoint while the window thread may read it (tab entry, or a test). `_save_checkpoint` swallows any error, so a collision would lose a record without a sign. Whether Windows raises one here is **unsure**; not run.
20. `_checkpoint_cache` is the same dictionary object each time; `resume_session` makes `self.completed` and `self.failed` the very lists inside it until the next record replaces them with copies (`checkpoint.py:313-316, 148-149`).

**Passing for the wrong reason**

21. With no window shown, `isVisible()` is false for every widget. Use `isHidden()`, as the existing tests do. `ProgressLog.set_progress` itself tests `isVisible()` (199).
22. `Resuming with {n} remaining` and `Retrying {n} failed recipient(s)…` are never in `log_text` after the click; only `log_added` carries them. `Outlook connected` and `Found incomplete session` are wiped by the next launch as well.
23. `Successfully sent {n} emails!`, `Sent to:` and checkpoint status `completed` are identical for a Preview-mode run. Only the `display_only` value handed to the sender tells them apart.
24. `Complete with Errors` quotes this run's `failed`; the button counts stored emails whose rows are in `checkpoint_manager.failed`. After a resumed run the two differ, and a resumed run with no new failures shows no Retry button even if earlier failures are on record.
25. After a three-failure stop **both** `resume_btn` and `retry_btn` are shown. The same holds after a cancelled run that had failures.
26. Cancel during the last email ends as a completed run, not a cancelled one.
27. `tab._test_worker` does not exist before the first test send; `tab._no_attachment_emails` does not exist before the first non-empty `set_emails`.
28. `setCurrentIndex(5)` when the Send tab is already current does not rebuild the list. Building a `MainWindow` never calls `set_emails`, and `start_background_init()` is not called by the constructor.
29. `_cancel_sending()` after a finished run still "works": the old worker object is still there, so it disables `cancel_btn` and writes the warning line.
30. Calling `_on_finished` directly, as four existing tests do, skips the worker, the signals and the per-email checkpoint calls. Those tests re-create the checkpoint state by hand.
31. `tab.send_started` and `tab.send_completed` have no listeners in the app; removing them would break no app behaviour.
32. `retry_btn` has no caption until a run with failures ends.
33. `tests/conftest.py:12` sets `QT_QPA_PLATFORM=offscreen` with `setdefault`; a value already in the environment wins.

---

# Re-check by a second reader

# Re-check of the Send-tab fact sheet against the code (v1.8.0)

Checked in `C:\Apps-dev\advanced_email_tool` (branch `record-of-a-run`, HEAD `104d267`, two uncommitted doc edits, as the sheet says). Nothing was run, edited or created.

**Overall:** the sheet is accurate. Every quoted text in sections 2.1 to 2.7, every row of the state table and the checkpoint table matches the code. I found one factual slip, two imprecise sentences that would mislead a test, and three small reference slips. The larger part of this report is facts the sheet lacks.

Not verified, because I may not run anything:
- which button Enter triggers in the Yes/No boxes (the sheet marks this unsure);
- that `SendWorker.finished` hides `QThread`'s own `finished` (the sheet marks this "from reading only");
- whether Windows raises on a checkpoint read/write collision (the sheet marks this unsure);
- whether `.app_data` exists (not looked at, by rule).

---

## Wrong

1. **Trap 5: "creates `.app_data` and its six folders".**
   It is `.app_data` plus **five** sub-folders, six directories in all. `config.py:36-37`: `for directory in [USER_DATA_DIR, TEMPLATES_DIR, SESSIONS_DIR,` / `LOGS_DIR, RECIPIENT_LISTS_DIR, CHECKPOINTS_DIR]:`. The sub-folders are `templates`, `sessions`, `logs`, `recipient_lists`, `checkpoints` (`config.py:27-31`). Trap 7 of the same sheet says "five sub-folders", which is right.

2. **Section 3, "Resume, Retry and Test are not tied to `start_btn` or to the Outlook connection" — misleading for Test.**
   The button is enabled, but with Outlook never connected the flow cannot get past box 4. `core/outlook_sender.py:96` sets `self.selected_account: Optional[OutlookAccount] = None`, the box has no item data, so `ui/tab_send.py:532-535` shows `No Outlook account selected.` and returns. The question (box 5) and the send are never reached. The same happens when connected with zero accounts.

3. **Section 3, "every email then fails with `Outlook not initialized` and the run stops after three" — true only when at least 3 emails are launched.**
   With 1 or 2 resumed emails the failure streak never reaches 3 (`core/outlook_sender.py:511` `if consecutive_failures >= self.MAX_CONSECUTIVE_FAILURES:`). The run then ends as a completed run: `Complete: 0 sent, {n} failed`, box 14, and `complete_session(success=True)` writes status `completed` (`ui/tab_send.py:733, 755-765`).

4. **Section 2.5 intro: "`QMessageBox.critical / information / warning` … (`dialogs.py:26, 38, 50`)" — names and lines are paired in the wrong order.**
   - `ui/components/dialogs.py:26` `QMessageBox.information(parent, title, message)` (`show_info`)
   - `:38` `QMessageBox.warning(parent, title, message)` (`show_warning`)
   - `:50` `QMessageBox.critical(parent, title, message)` (`show_error`)

5. **Section 2.5: "reads keys `template_name` and `selected_indices` (`session_manager.py:149, 157`)" — lines swapped.**
   `data/session_manager.py:149` is `selected_indices = state.get('selected_indices', [])`; `:157` is `'template_name': state.get('template_name', 'Custom'),`. The conclusion (always `Custom`, always `0`) is right.

6. **Header: "Every special character below was checked by code point" — the list omits four characters the sheet quotes in the restore box.**
   `ui/main_window.py:603-606`: `📁` U+1F4C1, `📝` U+1F4DD, `👥` U+1F465, `🕐` U+1F550. I checked them: none carries a variation selector. The only variation selectors in the project's `.py` files are at `ui/main_window.py:127` and `:142` and `ui/components/rich_text_editor.py:220`, none in a text the sheet quotes.

Nothing else in the sheet is wrong.

---

## Missing

### A. Threads and signals

1. **A worker's signal does not mean its thread has ended.** Each worker emits its last signal from inside `run()`:
   - `ui/tab_send.py:91` `self.finished.emit(results)`
   - `:128` `self.done.emit(ok, error, new_outlook)`
   - `:148` `self.finished_with_result.emit(success, message, recipient)`

   When `_on_finished` has run, `send_completed` has fired and `is_sending()` is false, `tab._send_worker.isRunning()` can still be true for a moment. Section 5.3 calls these "run fully over" markers; they are over for the window, not for the thread. `is_sending()` turns false at the first line of `_on_finished` (`:721`).

2. **Reconnect guard depends on that same moment.** `ui/tab_send.py:374-375`: `if self._init_worker and self._init_worker.isRunning():` / `return`. A Refresh clicked straight after the failure label appears can return silently. `tests/test_tab_send_startup.py:84-92` waits only for `"Refresh" in tab.online_label.text()` and then calls `tab._refresh_accounts()`, so it has this latent race.

3. **`send_started` is emitted before the new worker exists.** `ui/tab_send.py:637` `self.send_started.emit()` comes before `:640` `self._send_worker = SendWorker(`. A listener on `send_started` sees the previous worker or `None`.

4. **Worker attributes a test can read** (`ui/tab_send.py:56-61`): `sender`, `emails`, `checkpoint`, `interval`, `display_only`, `_cancelled`. `tab._send_worker.display_only` is the only place that tells a Preview run from a real one. `TestSendWorker` has `sender`, `email` (`:138-139`); `OutlookInitWorker` has `sender` (`:107`).

### B. Call shapes a stand-in must accept

5. **Batch call** (`ui/tab_send.py:82-89`), keywords exactly: `self.sender.send_emails_batch(self.emails, display_only=self.display_only, interval=self.interval, progress_callback=progress_callback, cancel_check=cancel_check, before_send_callback=before_send)`.

6. **`send_email` is called two ways.** One positional argument from the test worker (`ui/tab_send.py:143` `self.sender.send_email(self.email)`); two positional from the batch (`core/outlook_sender.py:489` `self.send_email(email, display_only)`).

7. **Checkpoint calls from the worker:** `record_success(email.row_index, to_str)` and `record_failure(email.row_index, to_str, message)` (`ui/tab_send.py:71, 73`).

8. **Account shape.** `core/outlook_sender.py:73-79`: dataclass `OutlookAccount` with `name: str`, `email: str`, `account_type: str`, `index: int  # 1-based index for COM`. Used: `.email` and `.name` (`ui/tab_send.py:428-429`), `.email` (`:537`), `.email.lower()` (`outlook_sender.py:222`), `.index` (`:315`).

9. **`Email` defaults.** `core/email_builder.py:42` `row_index: int = -1`. An `Email` built by hand without `row_index` gets -1, so Resume and Retry matching collapses onto one row number.

10. **Replacing the boxes.**
    - `tests/test_send_ux.py:69` does `monkeypatch.setattr(tab_send_module.QMessageBox, "question", no_dialogs)`. That patches the shared PyQt class, so it also changes `ui/main_window.py:665` and `show_question` (`dialogs.py:74`).
    - `tests/test_tab_send_test_email.py:48-66` replaces the name `ui.tab_send.QMessageBox` with a fake class. The fake must have `Yes`, `No`, `question` and `information`, because the code evaluates `QMessageBox.Yes | QMessageBox.No` and `reply != QMessageBox.Yes` through that name (`ui/tab_send.py:547, 550, 596, 599`).
    - Patching `information`, `warning`, `critical`, `question` on the real `QMessageBox` class catches every box in 2.5, helpers included, because the helpers look the method up at call time.

### C. Behaviour the plan will want written down

11. **How the `_on_error` path is reached.** Not by a failed send. `send_email` catches everything and returns `(False, friendly_send_error(e))` (`core/outlook_sender.py:366-368`), and `record_success` / `record_failure` swallow write errors (`data/checkpoint.py:157-158, 166-167`). `SendWorker.run` reaches `self.error.emit(str(e))` (`ui/tab_send.py:93-94`) only if something outside those raises, in practice a stand-in.

12. **Three failures at the very end of a batch.** The streak check (`core/outlook_sender.py:511`) comes before the last-email test (`:522` `if idx < len(emails) - 1:`). A batch whose last three emails fail, including a batch of exactly 3 that all fail, ends as "Stopped":
    - `suspend_session()`, file stays `in_progress`, nothing remaining;
    - box 12; `resume_btn` and `retry_btn` both shown.
    - Resume then gets `(True, "Resuming with 0 remaining", [])` (`data/checkpoint.py:325`), finds no emails, and shows box 11 (`The remaining recipients are not in the current email list.…`).
    - Every later entry to the tab logs `Found incomplete session: 0/{total} sent` and shows Resume again.

13. **Shape of the results** (`core/outlook_sender.py:468-474, 491-497, 512`):
    - `aborted_reason` is present only after a three-failure stop.
    - `details[i]['index']` is the position in the batch list (`idx`), not `row_index`.
    - `details[i]['to']` is the list `email.to`, not the joined string.
    - `details[i]['message']` holds `Email sent successfully` / `Email displayed in Outlook` on success. These go out in `send_completed` but never reach the screen.

14. **Triggers of `friendly_send_error`** (`core/outlook_sender.py:25-38`). Matching is on `str(raw_error).lower()`, checked in this order:
    - `'-2147467260' in text or 'operation aborted' in text`
    - `'rpc server' in text or 'server unavailable' in text or '-2147023174' in text`
    - `'not registered' in text or 'invalid class string' in text`
    - `'unknown recipient' in text or 'address is not valid' in text`
    - else `f"Error: {raw_error}"`

15. **Refresh during a run changes the sender.** `_load_accounts` does `self.accounts = []` (`core/outlook_sender.py:161`) and then `if self.accounts:` / `self.selected_account = self.accounts[0]` (`:178-179`). `send_email` reads `self.selected_account` at each email (`:310`). Clicking Refresh mid-run therefore moves the remaining emails to the first account.
    If the reload fails, `accounts` stays empty, the box shows `No accounts found`, `selected_account` keeps its old value, and only `Error loading accounts: {e}` is logged (`:181-182`). `initialize()` can also return `(True, "")` with zero accounts for the same reason.

16. **`_on_progress` called directly on a fresh tab gives no time suffix, every time.** `ui/tab_send.py:713`: `elapsed = time.monotonic() - getattr(self, '_send_started_at', time.monotonic())`. The default is evaluated after the left side, so `elapsed <= 0` and the label is exactly `Sending: {current}/{total}`. This holds only before the first `_launch_send` on that object.

17. **Rounding.**
    - `format_eta` (`ui/tab_send.py:28-31`) tests the unrounded remainder against 90, then uses `int(round(...))`, which rounds halves to even. Examples: `format_eta(100, 10, 50)` → `about 7 min left`; `format_eta(10, 5, 6)` → `about 2s left`; `format_eta(90, 1, 2)` → `about 2 min left`; `format_eta(150, 1, 2)` → `about 2 min left`; `format_eta(89.6, 1, 2)` → `about 90s left`.
    - `ui/components/progress_log.py:206-207` `({percent:.0f}%)` also rounds halves to even: 1 of 8 → `Progress: 1/8 (12%)`, 3 of 8 → `(38%)`, 5 of 8 → `(62%)`.

18. **Progress log details** (`ui/components/progress_log.py:122, 129-130, 213-218`):
    - the text sent with `log_added` has no line break at the end;
    - `get_log_text()` has `\n` after every entry, so it ends with one;
    - `clear()` sets the entry count to 0, the summary to `Ready`, and hides the bar. After any launch the count restarts at 1 (the `Starting:` line).

19. **`complete_session` does nothing when no session is active.** `data/checkpoint.py:191-192`: `if not self.is_active:` / `return {}`. Calling `_on_finished` directly on a tab with no session, or twice in a row, leaves the checkpoint file untouched the second time.

20. **Resume side effects before the list check.** `resume_session()` sets `is_active = True` and replaces `completed` and `failed` from the file (`data/checkpoint.py:313-316`) before the tab looks for matching emails. `resume_session` reads the file twice (`:301` and `:318` → `:280`). Box 10 does not hide `resume_btn` (`ui/tab_send.py:671-673`).

### D. What a run leaves in the log file (the only record besides the checkpoint)

21. Exact lines; the file handler is at DEBUG level (`utils/logger.py:66`), the console at INFO (`:71`):
    - `Send session started: {session_id}` — info, `data/checkpoint.py:102`
    - `Checkpoint: sent #{index + 1} to {email}` — **debug**, `:120`. This is the only per-email line for a success, and it is written only while the session is active.
    - `Checkpoint: failed #{index + 1} ({email}): {reason}` — warning, `:137`. The reason is in the log, not in the checkpoint.
    - `Error sending email: {e}` with traceback — error, `core/outlook_sender.py:367`
    - `Could not attach file: {attachment_path} - {e}` — warning, `:348`
    - `Batch send cancelled by user` — info, `:482`
    - the `aborted_reason` text — error, `:517`
    - `Batch complete: {sent} sent, {failed} failed, cancelled={True|False}` — info, `:525-529`
    - `Session complete: {completed}/{total} sent, {failed} failed` — info, `data/checkpoint.py:212-215`
    - `Session suspended (resumable): {session_id}` — info, `:230`
    - `Resuming session {session_id}: {n} emails remaining` — info, `:320-323`
    - `Selected account: {email}` — info, `core/outlook_sender.py:224`; `Account not found: {email}` — warning, `:227`

    The subject is never logged. A Preview-mode run writes the same lines. `log_send_event` (`utils/logger.py:114-133`) exists but nothing calls it.

### E. Fence facts

22. **`tests/test_tab_send_startup.py:53-55` (`return TabSend()`) never re-points the checkpoint at all.** The other four Send-tab fixtures re-point after construction. `tests/test_send_batch.py:22`, `tests/test_outlook_thread_safety.py:52` and `tests/test_outlook_sender_attachments.py:54` build `OutlookSender()`, which calls `get_logger()` (`core/outlook_sender.py:92`) and so creates the real folders and log file.

23. **Pre-attaching a handler does not stop folder creation.** `utils/logger.py:39` `config.ensure_directories()` runs before `:46-47` `if logger.handlers:` / `return logger`. That early return also leaves `_logger` unset, so every later `get_logger()` calls `ensure_directories()` again.

24. **`CheckpointManager()` calls `ensure_directories()` on every construction** (`data/checkpoint.py:38, 51`). So do `TemplateStorage()` (`data/template_storage.py:32-37`, path fixed at `config.TEMPLATES_DIR`) and `RecipientListStorage()` (`data/recipient_lists.py:32-37`, path fixed at `config.RECIPIENT_LISTS_DIR`). These are the two constructors the sheet says it did not trace.

25. **No pytest configuration file exists** (no `pytest.ini`, `pyproject.toml`, `setup.cfg`, `tox.ini`). The project root reaches `sys.path` only through `tests/conftest.py:9`.

---

## Confirmed as especially important

1. **The wiped lines.** `progress_log.clear()` at `ui/tab_send.py:631` removes `Resuming with {n} remaining` (`:695`) and `Retrying {n} failed recipient(s)…` (`:797-799`) before the click returns; `log_added` still carries them.
2. **Order within one email.** `self.progress.emit(...)` at `ui/tab_send.py:67`, then `record_success` / `record_failure` at `:70-73`.
3. **End of a run.** `suspend_session()` for cancelled or stopped, `complete_session(success=True)` otherwise (`:730-733`); the box opens before the Retry button is set and before `send_completed` (`:745-775`); `suspend_session` writes nothing (`data/checkpoint.py:219-230`).
4. **`_on_error`** (`ui/tab_send.py:802-816`): no checkpoint call, no `end_operation` (bar stays shown), `resume_btn` and `retry_btn` untouched, no `send_completed`.
5. **The test email ignores Preview mode.** `ui/tab_send.py:143` calls `send_email(self.email)`, so `display_only` is false.
6. **Dots and dashes, checked by code point.** ASCII `...` in `Sending test email...` (`:563`), box 5 (`:545`) and `\n... and {n} more` (`:511`). U+2026 in `⏳ Connecting to Outlook…` (`:377`), `Sending to {recipient} ({current}/{total})…` (`:701`), the Cancel line (`:664`) and the Retry line (`:798`). U+2014 at `:396`, `:403`, `:664`, `:715` and in `core/outlook_sender.py:28, 31, 513`. `data/checkpoint.py` is pure ASCII.
7. **The stop text and its limit.** `Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue.` (`core/outlook_sender.py:512-516`), `MAX_CONSECUTIVE_FAILURES = 3` (`:438`), and the check runs after the last email too.
8. **All 16 boxes of section 2.5**: titles, texts, line numbers and which call opens each. Helpers are bound by name in `ui/tab_send.py:16`; direct `QMessageBox` calls are at `:513, :540, :592` and `ui/main_window.py:665`.
9. **The checkpoint table (section 6).** Key order at `data/checkpoint.py:88-99`; `excel_file` always `""`; `progress_percent` added on the first record; `complete_session` adds `completed_at`, `final_completed`, `final_failed`; Retry's `start_session` replaces the file.
10. **The "not there" claims.** `setObjectName` appears nowhere; nothing is connected to `send_started` or `send_completed`; `navigate_next` is never emitted by the Send tab; `clear_checkpoint()` and `get_progress()` are never called; `_new_session` (`ui/main_window.py:617-639`) never touches `tab_send`; `selected_account` is saved (`:506, :728`) but never read back; `pytest` and `pytest-qt` are not in `requirements.txt`.

The state table (section 3) was also checked row by row and is right.

---

## Traps for the test writer (new ones only; the sheet's 33 stand, with Trap 5 corrected to five sub-folders)

1. After `send_completed`, `done` or `finished_with_result`, still call `wait()` on the worker before dropping the tab; the signal comes from inside `run()`.
2. Do not click Refresh straight after a failed connection without first waiting for `tab._init_worker` to stop; `start_outlook_init` returns silently while `isRunning()` is true.
3. A batch of exactly 3 failing emails ends as "Stopped", not "Complete with Errors"; a batch of 1 or 2 failing emails ends as "Complete with Errors" with the checkpoint `completed`.
4. `Email(...)` without `row_index` has -1.
5. `monkeypatch.setattr(ui.tab_send.QMessageBox, "question", …)` changes the question box for the whole process, the main window included.
6. Clicking `progress_log.copy_btn` writes to the clipboard (`ui/components/progress_log.py:103-107`). `tests/conftest.py:12` uses `setdefault`, so if the environment already names another Qt platform, that is the user's real clipboard.
7. Running the real `send_email` with a fake Outlook and an email that has embedded images writes a temp file in the system temp folder (`core/outlook_sender.py:407`, `delete=False`). If the fake `Attachments.Add` raises, the file is not removed (`:431-432`).
8. Percent and ETA texts round halves to even: `Progress: 1/8 (12%)`, not 13%.
9. Clicking Refresh during a run with a stand-in sender calls `refresh_accounts()` on the window thread and resets `selected_account` to the first account.
10. Calling `_on_finished` on a tab with no active session changes the widgets but not the checkpoint.
