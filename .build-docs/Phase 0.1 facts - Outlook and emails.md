# Phase 0.1 facts — Outlook and emails

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was not re-checked by a second reader.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# Fact report: how an email is put together and handed to Outlook (v1.8.0)

## 0. What was read, and the state of the copy

- Read to the last line, in `C:\Apps-dev\advanced_email_tool`: all of `core/` (`__init__.py`, `outlook_sender.py`, `email_builder.py`, `template_engine.py`, `attachment_matcher.py`, `excel_handler.py`, `validators.py`), `config.py`, `main.py`, `utils/` (`__init__.py`, `logger.py`, `file_utils.py`, `html_converter.py`), `data/checkpoint.py`, `ui/main_window.py`, `ui/tab_send.py`, `ui/tab_preview.py`, `ui/tab_excel.py`, `ui/tab_attachments.py`, `ui/tab_compose.py`, `ui/tab_recipients.py`, `ui/components/` (`rich_text_editor.py`, `file_list.py`, `recipient_list.py`, `progress_log.py`, `dialogs.py`), and the tests named in section 3.
- Branch `record-of-a-run`, HEAD `104d267`. App code is identical to v1.8.0: `git diff --stat f5b9511 HEAD -- core ui utils data config.py main.py tests requirements.txt` is empty.
- The working copy is not clean: `git status` shows ` M .build-docs/BUILD_PLAN.md` and ` M .build-docs/DECISIONS_LOG.md` (uncommitted; not made by me).
- No `pytest.ini`, no `requirements-dev.txt` are tracked. `.build-docs/context/` holds only `.gitkeep`.
- Nothing was run. Every statement about what openpyxl, Qt, Windows or NTFS does at run time is marked "(not run)". Everything else is read from the code.
- Long dashes (`—`) and ellipses (`…`) in quoted texts are single characters in the source. Copy them from the source file, do not retype them.

---

## 1. `core/outlook_sender.py`

### 1.1 Imports of win32com, pythoncom and other outside reaches

Module level (lines 8-17): `os`, `sys`, `time`, `typing`, `dataclass`, `from utils import get_logger`, `from core.email_builder import Email`, `import config`. **No win32com or pythoncom at module level**, so importing the module does not touch COM.

| Line | Statement | Where | Notes |
|---|---|---|---|
| core/outlook_sender.py:107 | `import pythoncom` | inside `OutlookSender.initialize()`, inside its `try` | ImportError becomes `Failed to connect to Outlook: …` |
| :108 | `import win32com.client` | same | |
| :111 | `pythoncom.CoInitialize()` | same | |
| :118 | `win32com.client.gencache.EnsureDispatch("Outlook.Application")` | same, inner `try` | |
| :121 | `win32com.client.Dispatch("Outlook.Application")` | fallback in `except Exception` | |
| :149 | `import pythoncom` | inside `_get_fresh_outlook()`, not in a `try` | |
| :150 | `import win32com.client` | same | |
| :151 | `pythoncom.CoInitialize()` | same, not in a `try` | |
| :154 / :157 | `EnsureDispatch(...)` / fallback `Dispatch(...)` | same | |
| :50 | `import subprocess` | inside `detect_new_outlook()` | runs `tasklist` |
| :61 | `import winreg` | inside `detect_new_outlook()` | reads the registry |
| :387-389 | `import tempfile`, `import base64`, `import os` | inside `_process_embedded_images()` | writes into the system temp folder |
| ui/tab_send.py:111-112 | `import pythoncom` / `pythoncom.CoInitialize()` | inside `OutlookInitWorker.run()`, in `try/except Exception: pass` | |
| main.py:105, 109 | `('pywin32', 'win32com.client')` then `__import__(module)` | inside `_check_dependencies()` | import only |

- `pythoncom.CoUninitialize()` is not found anywhere in the project.
- `_get_fresh_outlook()` is called by `_load_accounts()` (:166), `is_online()` (:270) and `send_email()` (:303).
- `initialize()` does not use `_get_fresh_outlook()` for its own connection (:118/:121), but it calls `_load_accounts()` (:126), which does.

### 1.2 Public names, signatures and return shapes

| Name | Lines | Signature | Returns |
|---|---|---|---|
| `friendly_send_error` | 20-38 | `(raw_error: str) -> str` | one of 5 texts (1.6) |
| `detect_new_outlook` | 41-70 | `() -> bool` | 1.7 |
| `OutlookAccount` (dataclass) | 73-79 | fields `name: str`, `email: str`, `account_type: str`, `index: int` (`# 1-based index for COM`) | |
| `OutlookSender.__init__` | 90-97 | `(self)` | sets `logger`, `outlook=None`, `namespace=None`, `accounts=[]`, `selected_account=None`, `_initialized=False` |
| `initialize` | 99-141 | `(self) -> Tuple[bool, str]` | `(True, "")` or `(False, text)` |
| `get_accounts` | 184-191 | `(self) -> List[OutlookAccount]` | `self.accounts.copy()` |
| `is_initialized` | 193-195 | `(self) -> bool` | `self._initialized` |
| `refresh_accounts` | 197-209 | `(self) -> List[OutlookAccount]` | reloads only if `_initialized`; returns `get_accounts()` |
| `select_account` | 211-228 | `(self, email: str) -> bool` | first account with `account.email.lower() == email.lower()` |
| `select_account_by_index` | 230-244 | `(self, index: int) -> bool` | 0-based list index; no caller found |
| `get_selected_account` | 246-253 | `(self) -> Optional[OutlookAccount]` | |
| `is_online` | 255-278 | `(self) -> Tuple[bool, str]` | 1.6 |
| `send_email` | 280-368 | `(self, email: Email, display_only: bool = False) -> Tuple[bool, str]` | 1.3 |
| `MAX_CONSECUTIVE_FAILURES` | 438 | class attribute `= 3` | |
| `send_emails_batch` | 440-531 | `(self, emails: List[Email], display_only: bool = False, interval: float = None, progress_callback=None, cancel_check=None, before_send_callback=None) -> Dict[str, Any]` | section 2 |
| `create_preview_html` | 544-639 | `(self, email: Email) -> str` | full HTML page; **no caller found** |
| `close` | 641-648 | `(self) -> None` | clears `outlook`, `namespace`, `accounts`, `selected_account`, `_initialized`; logs `Outlook connection closed` |
| private | | `_get_fresh_outlook(self)` 143-157; `_load_accounts(self) -> None` 159-182; `_process_embedded_images(self, mail, images: List[Dict[str, Any]], body_html: str) -> str` 370-434; `@staticmethod _interruptible_sleep(seconds: float, cancel_check=None) -> None` 533-542 | |

### 1.3 The exact sequence for one email (`send_email`, lines 280-368)

| # | Line | What happens |
|---|---|---|
| 1 | 295-296 | `if not self._initialized: return False, "Outlook not initialized"` (no COM call) |
| 2 | 298-299 | `if not email.to: return False, "No recipients specified"` (no COM call, no item created) |
| 3 | 303 | `outlook = self._get_fresh_outlook()` |
| 4 | 304 | `namespace = outlook.GetNamespace("MAPI")` |
| 5 | 307 | `mail = outlook.CreateItem(0)  # 0 = olMailItem` |
| 6 | 310-318 | only `if self.selected_account:` → `accounts = namespace.Accounts` (312), then `mail._oleobj_.Invoke(*(64209, 0, 8, 0, accounts.Item(self.selected_account.index)))` (313-316). On any exception: `self.logger.warning(f"Could not set sender account: {e}")` (318) and the send continues |
| 7 | 321 | `mail.To = "; ".join(email.to)` |
| 8 | 323-324 | `if email.cc: mail.CC = "; ".join(email.cc)` (never assigned when empty) |
| 9 | 326-327 | `if email.bcc: mail.BCC = "; ".join(email.bcc)` (never assigned when empty) |
| 10 | 330 | `mail.Subject = email.subject` |
| 11 | 333-335 | `body_html = email.body_html`; if `email.embedded_images`: `_process_embedded_images(mail, email.embedded_images, body_html)`. Per picture: `mail.Attachments.Add(temp_path)` (413), then `attachment.PropertyAccessor.SetProperty(PR_ATTACH_CONTENT_ID, cid)` (417) |
| 12 | 338 | `mail.HTMLBody = body_html` |
| 13 | 343-349 | for each `attachment_path in email.attachments`: `mail.Attachments.Add(attachment_path)`. On exception: `self.logger.warning(f"Could not attach file: {attachment_path} - {e}")` and `failed_attachments.append(os.path.basename(str(attachment_path)))`. **Every attachment is tried**; there is no early stop |
| 14 | 351-356 | if any failed: `return False, "Not sent - could not attach: " + ", ".join(failed_attachments) + " (file may be open, moved, or renamed)"`. Neither `Send` nor `Display` is called. No `Close`, `Delete` or `Save` is called on the item |
| 15 | 359-364 | `if display_only: mail.Display(); return True, "Email displayed in Outlook"`, else `mail.Send(); return True, "Email sent successfully"` |
| 16 | 366-368 | any other exception: `self.logger.error(f"Error sending email: {e}", exc_info=True)`; `return False, friendly_send_error(e)` |

- `mail.Body` is never set. `Email.body_text` is built (core/email_builder.py:254-255) but nothing reads it.
- Not found anywhere: `Recipients`, `ResolveAll`, `Save`, `SentOnBehalfOfName`, `SendUsingAccount` by name, `DeleteAfterSubmit`, read receipts.
- A successful send writes **no log line** in this file.
- The numbers in step 6 have no comment in the source. My reading: 64209 is hex FAD1, the dispatch id usually used for a mail item's `SendUsingAccount`, and flag 8 means "set property by reference".

### 1.4 Inline pictures (`_process_embedded_images`, lines 370-434)

For each dict in `email.embedded_images`, inside one `try` per picture:

1. `mime_type = img.get('mime_type', 'image/png')` (397).
2. Extension from `{'image/png': '.png', 'image/jpeg': '.jpg', 'image/gif': '.gif', 'image/bmp': '.bmp'}`, default `'.png'` (398-404).
3. `tempfile.NamedTemporaryFile(suffix=ext, delete=False)`; writes `base64.b64decode(img['data'])` (407-410). This is a real file with a random name in the system temp folder.
4. `attachment = mail.Attachments.Add(temp_path)` (413).
5. `cid = img['cid']`; `attachment.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", cid)` (392, 416-417).
6. `original_tag = img.get('original_tag', '')`; if not empty: `body_html = body_html.replace(original_tag, f'<img src="cid:{cid}" />')` (420-423). All other attributes of the tag are dropped.
7. `os.unlink(temp_path)` inside a bare `try/except: pass` (426-429).

- Any exception for a picture: `self.logger.warning(f"Could not embed image: {e}")` (431-432) and the loop continues. **The email is still sent.** If the failure came before step 6 the `data:` tag stays in the body; if it came after step 3 the temp file is left behind.
- Inline pictures are added **before** `HTMLBody` is set and **before** the ordinary attachments, so they come first in the Attachments collection.
- Where the dicts come from: `RichTextEditor.get_embedded_images()` (ui/components/rich_text_editor.py:741-769). Pattern `r'<img[^>]+src="data:([^;]+);base64,([^"]+)"[^>]*>'` (755) over `editor.toHtml()`. Keys: `'mime_type'`, `'data'`, `'cid'`, `'original_tag'`. `cid = f"image_{uuid.uuid4().hex[:8]}"` (760), so it is **random on every extraction**.
- Extraction happens in `MainWindow._sync_compose_state()` (ui/main_window.py:447-452), called on entering the Preview tab and the Send tab. All emails built in one visit share the same cids.
- Only double-quoted `src="data:…"` tags match (audit G34).

### 1.5 The sending account

- Accounts are loaded in `_load_accounts()` (159-182): `outlook.GetNamespace("MAPI").Accounts`, then `for i in range(1, accounts.Count + 1): account = accounts.Item(i)` giving `OutlookAccount(name=account.DisplayName, email=account.SmtpAddress, account_type=account.AccountType, index=i)`. Then `if self.accounts: self.selected_account = self.accounts[0]` (178-179), so **every load or refresh resets the selection to the first account**.
- An exception in the loop is logged as `Error loading accounts: {e}` (182) and swallowed. `initialize()` still returns `(True, "")`, possibly with no accounts and `selected_account` unchanged.
- The window chooses with `account_email = self.account_combo.currentData()`; `if account_email: self.outlook_sender.select_account(account_email)` in `_start_sending` (ui/tab_send.py:603-605), `_resume_sending` (691-693), `_retry_failed` (787-789) and `_send_test_email` (527-529).
- Combo items are `f"{account.email} ({account.name})"` with data `account.email` (427-430). With no accounts the single item is `No accounts found` with no data (432-433), so nothing is selected.
- `select_account` not finding the address logs `Account not found: {email}` (227), returns `False`, keeps the old selection. The window ignores the return value.
- At send time the account is fetched **by position** (`accounts.Item(self.selected_account.index)`, :315), not by address.
- **When setting fails** (step 6): only the log warning `Could not set sender account: {e}`. The email is still sent and reported as `Email sent successfully`. Nothing reaches the window (audit G7).
- With `selected_account is None`, step 6 is skipped entirely.

### 1.6 Every text the file produces

Return texts:

| Where | Lines | Exact text | When |
|---|---|---|---|
| `friendly_send_error` | 27-29 | `Outlook blocked the send — check for a security prompt in the Outlook window, then retry` | `'-2147467260' in text or 'operation aborted' in text` |
| | 30-32 | `Outlook stopped responding — restart Outlook, then use Resume to continue` | `'rpc server' in text or 'server unavailable' in text or '-2147023174' in text` |
| | 33-34 | `Microsoft Outlook is not installed or not accessible` | `'not registered' in text or 'invalid class string' in text` |
| | 35-36 | `The recipient's email address was rejected by Outlook` | `'unknown recipient' in text or 'address is not valid' in text` |
| | 38 | `Error: {raw_error}` | anything else |
| `initialize` | 136 | `Microsoft Outlook is not installed` | `"not registered"` in the lower-cased error (nothing logged) |
| | 138 | `Cannot start Outlook. Please ensure Outlook is properly configured.` | `"cannot start"` in it (nothing logged) |
| | 141 | `Failed to connect to Outlook: {e}` | otherwise |
| `is_online` | 263 | `Outlook not initialized` | |
| | 273 | `Outlook is in offline mode` | `namespace.Offline` true |
| | 274 | `Outlook is online` | |
| | 278 | `Error checking status: {e}` | |
| `send_email` | 296 | `Outlook not initialized` | |
| | 299 | `No recipients specified` | |
| | 352-356 | `Not sent - could not attach: ` + names joined by `, ` + ` (file may be open, moved, or renamed)` | |
| | 361 | `Email displayed in Outlook` | |
| | 364 | `Email sent successfully` | |
| `send_emails_batch` | 512-516 | `Stopped after {consecutive_failures} consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue.` | |

- In `friendly_send_error`, `text = str(raw_error).lower()` (25) and the checks run in the order shown; the first match wins.

Log texts (logger `AdvancedEmailTool`):

| Line | Level | Text |
|---|---|---|
| 113 | info | `Initializing Outlook connection...` |
| 129 | info | `Outlook initialized with {len(self.accounts)} account(s)` |
| 140 | error + traceback | `Outlook initialization failed: {e}` |
| 182 | error | `Error loading accounts: {e}` |
| 208 | error | `Error refreshing accounts: {e}` |
| 224 | info | `Selected account: {email}` |
| 227 | warning | `Account not found: {email}` |
| 242 | info | `Selected account: {self.selected_account.email}` |
| 277 | error | `Error checking online status: {e}` |
| 318 | warning | `Could not set sender account: {e}` |
| 348 | warning | `Could not attach file: {attachment_path} - {e}` |
| 367 | error + traceback | `Error sending email: {e}` |
| 432 | warning | `Could not embed image: {e}` |
| 482 | info | `Batch send cancelled by user` |
| 517 | error | the stop text above |
| 525-529 | info | `Batch complete: {sent} sent, {failed} failed, cancelled={cancelled}` |
| 648 | info | `Outlook connection closed` |

### 1.7 New Outlook detection (`detect_new_outlook`, lines 41-70)

1. `if sys.platform != 'win32': return False`.
2. `subprocess.run(['tasklist', '/FI', 'IMAGENAME eq olk.exe'], capture_output=True, text=True, timeout=5)`; `if 'olk.exe' in result.stdout: return True`. The check is a case-sensitive "contains" on the whole output. Any exception is swallowed.
3. `winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Outlook\Preferences")`, `winreg.QueryValueEx(key, "UseNewOutlook")`, `winreg.CloseKey(key)`, `return value == 1`. Any exception returns `False`.

- Only caller: `OutlookInitWorker.run()` (ui/tab_send.py:121-126), and **only when `initialize()` failed**.
- `ui/tab_send.py` imports the name directly (line 20), so it lives in two namespaces: `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook`.
- When true, the window shows `show_warning(self, "New Outlook Detected", …)` (ui/tab_send.py:399-410).

---

## 2. `send_emails_batch`, line by line (core/outlook_sender.py:440-531)

- **Delay default (465-466):** `if interval is None: interval = config.SEND_INTERVAL`, and `SEND_INTERVAL = 1.5` (config.py:44). `interval=0` is kept as 0.
- **From the window** the delay is always a whole number: `interval_spin.setRange(1, 30)`, `setValue(int(config.SEND_INTERVAL))` which is 1, suffix ` seconds` (ui/tab_send.py:224-227). It is passed as `self.interval_spin.value()` (644). So the window's default is 1 second and its minimum is 1.
- **Results at the start (468-474):** `{'total': len(emails), 'sent': 0, 'failed': 0, 'cancelled': False, 'details': []}`. The key `'aborted_reason'` exists **only** after an abort.
- `consecutive_failures = 0` (476).

Each pass of `for idx, email in enumerate(emails)` (478):

1. **Cancel (480-483):** `if cancel_check and cancel_check():` → `results['cancelled'] = True`, log `Batch send cancelled by user`, `break`. This is the only place `cancelled` is set.
2. **Before-send callback (485-486):** `before_send_callback(idx + 1, len(emails), email)`.
3. **Send (489):** `success, message = self.send_email(email, display_only)`.
4. **Detail (491-498):** `{'index': idx, 'to': email.to, 'subject': email.subject, 'success': success, 'message': message}`. `'index'` is the position in this batch, **not** `email.row_index`. `'to'` is the same list object as `email.to`.
5. **Counts (500-505):** success → `sent += 1`, `consecutive_failures = 0`; else `failed += 1`, `consecutive_failures += 1`.
6. **Progress callback (508-509):** `progress_callback(idx + 1, len(emails), email, success, message)`. `email` is the `Email` object and `success` a bool.
7. **Stop rule (511-518):** `if consecutive_failures >= self.MAX_CONSECUTIVE_FAILURES:` sets `results['aborted_reason']` to the stop text, logs it at error level, `break`. With the constant 3 the text is exactly `Stopped after 3 consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue.`
8. **Delay (522-523):** `if idx < len(emails) - 1: self._interruptible_sleep(interval, cancel_check)`. It runs after a failed email as well as after a sent one, and not after the last email.

After the loop (525-531): the `Batch complete: …` info line, then `return results`.

What counts as a failure for the stop rule: any `success == False`, including `No recipients specified`, `Not sent - could not attach: …` and `Outlook not initialized`. Three such clients in a row stop the run with the "Outlook may be unavailable" text. The rule also fires when the third failure in a row is the last email of the list.

`results['total']` stays `len(emails)` after a cancel or stop, so `sent + failed` can be smaller.

**`_interruptible_sleep(seconds, cancel_check=None)` (533-542):** `remaining = float(seconds)`; `while remaining > 0:` → `if cancel_check and cancel_check(): return` → `slice_len = min(0.1, remaining)` → `time.sleep(slice_len)` → `remaining -= slice_len`.

- A cancel during the pause ends the pause early and is recorded at the top of the next pass.
- A cancel during the last email is never recorded (no next pass), so `cancelled` stays `False`.
- With `seconds == 0` the loop body never runs, so `cancel_check` is not called there.
- The number of slices is not exact (floating-point subtraction).

Exceptions raised by a callback are not caught here.

**What the window passes (`SendWorker.run`, ui/tab_send.py:63-94):**

- `progress_callback`: `to_str = "; ".join(email.to) if email.to else "Unknown"`; `self.progress.emit(current, total, to_str, success, message)`; then `self.checkpoint.record_success(email.row_index, to_str)` or `self.checkpoint.record_failure(email.row_index, to_str, message)`. The signal is emitted first.
- `before_send`: `self.sending.emit(current, total, to_str)`.
- `cancel_check`: `return self._cancelled`.
- The whole call is in `try/except Exception as e: self.error.emit(str(e))`; then `finished` is not emitted.
- Signals: `progress = pyqtSignal(int, int, str, bool, str)`, `sending = pyqtSignal(int, int, str)`, `finished = pyqtSignal(dict)`, `error = pyqtSignal(str)` (42-45).

Log lines the checkpoint adds during a batch (data/checkpoint.py): debug `Checkpoint: sent #{index + 1} to {email}` (120), warning `Checkpoint: failed #{index + 1} ({email}): {reason}` (137), info `Send session started: {session_id}` (102), `Session complete: {c}/{t} sent, {f} failed` (212-215), `Session suspended (resumable): {session_id}` (230).

Display mode: the window's log still says `Sent to: {email}` (ui/tab_send.py:709) and the checkpoint records a success (audit G3).

---

## 3. The seam for a recording pretend Outlook

### 3.1 Two seams that let the real send code run

**Seam A, narrowest: replace `OutlookSender._get_fresh_outlook`.**

- On the class: `lambda self: fake_app`. On one instance: `lambda: fake_app`.
- Everything in `send_email`, `_process_embedded_images`, `send_emails_batch`, `_load_accounts`, `refresh_accounts` and `is_online` then runs unchanged.
- It does **not** cover `initialize()`: lines 107-123 import the real modules and call the real `EnsureDispatch("Outlook.Application")`. With seam A alone, `initialize()` must never run for real. Set `_initialized = True`, or replace `initialize` as well.
- `TabSend.__init__` builds its own `OutlookSender()` (ui/tab_send.py:175) and `MainWindow` builds `TabSend()` with no arguments (ui/main_window.py:204). There is no way to pass a sender in, so for window-level tests the replacement goes on the class, or on `tab.outlook_sender` after construction.

**Seam B, deepest: put pretend `pythoncom`, `win32com` and `win32com.client` modules in `sys.modules`.**

- All the imports are inside functions, so `initialize()`, `_get_fresh_outlook()` and `OutlookInitWorker.run()` pick up the pretend modules and run unchanged.
- Needed: `pythoncom.CoInitialize()`; `win32com.client.gencache.EnsureDispatch(progid)` and `win32com.client.Dispatch(progid)` returning the pretend application.
- The pretend `win32com` object must itself have an attribute `client` pointing at the pretend client module. The code writes `win32com.client.gencache…`, and Python sets that attribute only when it really loads a submodule (not run).
- `EnsureDispatch` is called once in `initialize()` and again on every `_get_fresh_outlook()`, so every pretend application must write into one shared recorder.

### 3.2 What the pretend objects need so today's code runs unchanged

| Object | Needed | Used at |
|---|---|---|
| Application | `GetNamespace(name)` (called with `"MAPI"`); `CreateItem(kind)` (called with `0`), returning a **new** item on each call | :123, :167, :271, :304, :307 |
| Namespace | `Accounts`; `Offline` | :167, :272, :312 |
| Accounts | `Count`; `Item(i)` with i starting at 1 | :168-169, :315 |
| Account | `DisplayName`, `SmtpAddress`, `AccountType` | :171-173 |
| Mail item | `_oleobj_` with `Invoke(a, b, c, d, account)` taking 5 positional arguments; assignable `To`, `CC`, `BCC`, `Subject`, `HTMLBody`; `Attachments`; `Send()`; `Display()` | :313-364 |
| Attachments | `Add(path)` returning an object | :346, :413 |
| Attachment (inline only) | `PropertyAccessor.SetProperty(tag, value)` | :417 |

- For the account step to run, `sender.selected_account` must be set. It is `None` after a bare `OutlookSender()`.
- It becomes set by `_load_accounts()` (first account), by `select_account(email)`, or by hand with `OutlookAccount(name=…, email=…, account_type=…, index=1)`.

### 3.3 What the pretend Outlook must record to prove "handed over exactly once with these fields"

Per `CreateItem` call (one record per item, in creation order):

1. The argument (`0`).
2. An ordered list of every event on the item, so the order in 1.3 can be checked.
3. The account step: whether `Invoke` was called, its five arguments (`64209, 0, 8, 0`, and which account by `SmtpAddress` or position).
4. `To`, the exact string.
5. `CC` and `BCC`: the exact string, or "never assigned". Today's code never assigns an empty one.
6. `Subject` and `HTMLBody`, the exact strings.
7. Every `Attachments.Add(path)` in order, with the path exactly as passed and whether it raised.
8. For inline pictures: the file's bytes and extension read **at the moment of `Add`** (the file is deleted straight after), and the `SetProperty` tag and value.
9. The number of `Send()` calls and of `Display()` calls.

Across a run:

- The number of `CreateItem` calls equals the number of emails that reached step 5.
- Each client's `To` appears on exactly one item with `Send() == 1` (or `Display() == 1` in display mode).
- A client with a blank address creates **no** item.
- A client whose attachment failed has an item with `Send() == 0` and `Display() == 0`.
- Also useful: the arguments of `GetNamespace`, and the thread the call came from.

### 3.4 What the existing tests replace instead

| Test file | What it replaces | Does the real `send_email` run? |
|---|---|---|
| tests/test_send_batch.py | `sender.send_email` with lambdas (lines 28, 50, 65, 77-81); sets `s._initialized = True` (23); one test replaces `sender._get_fresh_outlook` with a function that raises (105-108) | Only in that last test, up to the exception |
| tests/test_outlook_sender_attachments.py | instance `sender._get_fresh_outlook` → `FakeOutlook(mail)` (56-58). `GetNamespace` returns `object()`; `CreateItem` returns the same single `FakeMail` each time; `FakeMail` has `Attachments.Add` (returns `None`, can raise `OSError`), `Send`, `Display` | Yes, but `selected_account` is `None` so the account step is skipped; there is no `_oleobj_`; no order is recorded; To, Subject and HTMLBody are never checked |
| tests/test_outlook_thread_safety.py | instance `_get_fresh_outlook` → a pretend with `Offline = False` and one account (57); `s.outlook` and `s.namespace` set to objects that raise | Only `is_online` and `refresh_accounts` |
| tests/test_tab_send_resume.py, test_send_ux.py, test_tab_send_test_email.py, test_polish.py (`window`), test_compose_debounce.py (`window`) | class-level `OutlookSender.initialize` → `lambda self: (False, "disabled in tests")`; `show_info`, `show_warning`, `show_error` in `ui.tab_send`; `tab._launch_send`; in the test-email file also `QMessageBox` in `ui.tab_send`, `tab.outlook_sender.select_account`, `get_selected_account`, `send_email` | No |
| tests/test_tab_send_startup.py | class-level `initialize` (recording), `get_accounts`, `is_online`; `detect_new_outlook` in **both** `core.outlook_sender` and `ui.tab_send` (40-41) | No |

- No existing test builds an email with `EmailBuilder` and passes it through the real `send_email`.
- No existing test redirects `config.USER_DATA_DIR`, `config.LOGS_DIR` or the logger. Checkpoint paths are redirected only **after** construction (for example tests/test_tab_send_resume.py:29-30). `tests/conftest.py` has no fence: only `sys.path`, `QT_QPA_PLATFORM=offscreen`, `qapp` and `wait_until`.

---

## 4. How one client's email is produced (`core/email_builder.py`, `core/template_engine.py`, `core/attachment_matcher.py`)

### 4.1 The inputs and how the window feeds them

- `Email` fields (core/email_builder.py:33-42): `to`, `cc`, `bcc` (lists of str), `subject`, `body_html`, `body_text`, `attachments` (list of paths), `embedded_images` (list of dicts), `row_data` (the **same dict object** as the row, :217), `row_index` (default `-1`).
- `EmailBuilder` defaults (77-102): templates `""`; `email_column = ""`; `cc_column`, `bcc_column`, `identifier_column`, `identifier_column2`, `universal_bcc` all `None`; `identifier_logic = "OR"`; `static_attachments = []`; `attachment_matcher = None`; both switches `True`; `embedded_images = []`.
- Column mapping from the window (ui/tab_excel.py:759-779): keys `'to'`, `'cc'`, `'bcc'`, `'identifier'`, `'identifier2'` (a column name, or `None` when the box shows `-- None --` or is empty) and `'identifier_logic'` (`'OR'` or `'AND'`). Passed on in `MainWindow._on_mapping_changed` (ui/main_window.py:353-360) with `email_column=mapping.get('to', '')`.
- Auto-detected mapping (ui/tab_excel.py:520-546):
  - To = the first column whose lower-cased name contains, in this order of preference, `email`, `e-mail`, `mail`, `to`, `recipient`. If none matches, To stays on the **first column**.
  - Identifier 1 likewise, with `identifier`, `id`, `code`, `pan`, `gstin`, `client`.
  - CC, BCC and Identifier 2 are never auto-detected (audit G28).
- Templates: `set_templates(get_subject_template(), get_body_template())` in `_on_template_changed` (ui/main_window.py:391-399). The body is `QTextEdit.toHtml()` (ui/components/rich_text_editor.py:441-448), a whole HTML page written by Qt.
- Attachment settings: `_on_attachments_changed` (ui/main_window.py:406-419) passes the static list, the matcher and the two switches.
- When emails are built: once, on entering the Send tab (`_update_send_tab`, ui/main_window.py:473-488): `for idx in selected_indices: if idx < len(data): email = self.email_builder.build_email(data[idx], idx)`.
  - `selected_indices` is sorted ascending (ui/components/recipient_list.py:395).
  - `row_index` is the 0-based position in the loaded rows, with blank sheet rows already skipped.

### 4.2 To, CC, BCC (`build_email`, lines 220-243)

- Column lookup uses `_find_key` (104-112), which **ignores capital letters**: the first key in the row whose `.lower()` equals the mapped name's `.lower()`. An empty or `None` mapping finds nothing.
- To: `email_value = str(row_data.get(email_key, "")) if email_key else ""`; `email.to = self._parse_email_list(email_value)` (221-223).
- CC: only if the CC column is found (226-229). BCC: likewise (232-236).
- `_parse_email_list` (315-332): empty string gives `[]`; otherwise `[e.strip() for e in email_string.split(';') if e.strip()]`.
  - Only `;` separates. A comma or a line break does not.
  - No validity check, no removal of repeats, no change of capital letters.
  - A numeric cell becomes its `str()`.
- Outlook gets `"; ".join(...)` (core/outlook_sender.py:321-327).

### 4.3 Universal BCC

- In the builder (239-243): `if self.universal_bcc: if self.universal_bcc not in bcc_list: bcc_list.append(self.universal_bcc)`.
  - Added as **one entry, not split on `;`**.
  - Skipped only when an identical string (capital letters included) is already in the row's BCC list.
  - Added even when it equals a To or CC address. Not validated (bug hunt G89).
- The window reads it with `get_universal_bcc()` (ui/tab_compose.py:404-407): stripped text, or `None` when empty.
- **Applied or ignored:** the builder is told only inside `_on_template_changed` (ui/main_window.py:397-399).
  - That runs on the Compose tab's `template_changed` signal, which is fired (after a 300 ms pause) only by a change to the **subject or body** (ui/tab_compose.py:120, 146, 310-317).
  - The BCC box has no change connection (ui/tab_compose.py:157-159).
  - `_sync_compose_state()` (ui/main_window.py:447-452) flushes a pending subject or body change and sets the inline pictures; it does not read the BCC box.
  - So a Universal BCC typed, changed or cleared after the last subject or body edit is not used (audit G4, bug hunt G61).
- The Preview tab never shows BCC. The test email clears `cc` and `bcc` (ui/tab_send.py:557-558).

### 4.4 Subject and body: variables in curly brackets (`TemplateEngine.substitute`, core/template_engine.py:51-90)

- Pattern (28): `re.compile(r'\{([^{}:;]+)\}')`. One or more characters between braces, none of them `{`, `}`, `:` or `;`.
- An empty template returns `""` (68-69).
- For each match:
  1. `_is_valid_variable` (30-45) is false when the name is empty or only spaces, or has a space at the start or end. Then the text is **left exactly as typed**, with no warning. Example: `{ Name }` stays `{ Name }`.
  2. Otherwise, `if clean_name in data` (80): an exact match on the heading, **capital letters matter**. The value is `""` when `None`, else `str(value)` (81-85).
  3. Otherwise: logs the warning `Variable '{clean_name}' not found in data` (87) and inserts the literal `{MISSING}` (default at :55). The email is still built and sent (audit G31).
- Anything containing `:` or `;` between braces never matches and stays as typed. That covers the CSS Qt writes into the body, and a variable whose heading contains `:` or `;`.
- `{}` never matches. In `{{Name}}` the inner `{Name}` is replaced and the outer braces stay.
- Values are inserted raw: no HTML escaping in the body (audit G33); inserted values are not scanned again.
- A heading with a space at its end can never be filled: `{Name }` is left as typed, `{Name}` gives `{MISSING}`.
- The same `substitute` call is used for subject (246-248) and body (249-251).
- (not run) In the window, a heading containing `&`, `<` or `>` is written into the body HTML as an entity containing `;`, so it would not be filled in the body while it is in the subject.

### 4.5 Capital letters, in one table

| Thing | Capital letters matter? | Where |
|---|---|---|
| To, CC, BCC column lookup when sending | No | core/email_builder.py:104-112, 221-233 |
| To column lookup in Preview | **Yes** | :397 |
| Identifier 1 and 2 column lookup (sending and Preview) | **Yes**: `row_data.get(self.identifier_column, "")` | :270, :275, :426, :431 (audit G13) |
| Variable names in subject and body | **Yes** | core/template_engine.py:80 |
| Identifier against file name | No, both lower-cased | core/attachment_matcher.py:130-133, 221-225 |
| Universal BCC against the row's BCC | **Yes** | core/email_builder.py:240 |
| Sheet name | No | core/excel_handler.py:61-69 |
| Account address in `select_account` | No | core/outlook_sender.py:222 |
| Addresses themselves | passed on as typed | |

### 4.6 Numbers and dates from Excel

- The reader keeps the cell's Python value and turns only `None` into `""` (core/excel_handler.py:177).
- Every use applies `str(value)`: template (core/template_engine.py:85), addresses (core/email_builder.py:222, 228, 235), identifiers (270, 275).
- No formatting code exists anywhere: no thousands separators, no date format, no rounding.
- (not run, by openpyxl's behaviour; matches audit G32) whole number 150000 → `150000`; 1234.5 → `1234.5`; a date cell → `2026-04-30 00:00:00`; 18 % → `0.18`; true/false → `True`/`False`.
- A code typed as a number loses its leading zeros in Excel before the app sees it (audit G30).
- A formula gives its last saved value, or blank if Excel never calculated it (5.5).

### 4.7 The attachment list (lines 257-289)

Order of work: `attachments = []`, then:

1. **Files for everyone:** `if self.enable_static_attachments: attachments.extend(self.static_attachments)` (261-262).
   - Paths exactly as given, in list order. In the window that is the order they were added (ui/components/file_list.py:257-278, 328-335).
   - No check that they exist.
2. **Client-folder files:** only `if self.enable_dynamic_attachments and self.attachment_matcher and (self.identifier_column or self.identifier_column2)` (265).
   - `id1 = str(row_data.get(self.identifier_column, "")).strip()`, used if not empty; the same for `id2` (269-277).
   - If any identifier: `if self.identifier_logic == "AND" and len(identifiers) > 1:` → `match_identifiers_and(identifiers)`, else `match_multiple_identifiers(identifiers)` (281-284).
   - Each match's `full_path` is appended (286-287).

**The two switches:** `set_attachment_toggles(static, dynamic)` (190-199), fed from the tick boxes `Enable Static Attachments` and `Enable Dynamic Attachments` (ui/tab_attachments.py:77-89, 446-452). Off means that half is skipped completely.

**The match rule** (`core/attachment_matcher.py`):

- `match_identifier` (107-141): `identifier = str(identifier).strip()`; a file matches when `identifier_lower in filename.lower()`.
  - `filename` is the bare file name **including its extension**. The folder path is never looked at.
  - So `101` matches `1010_x.pdf`, `C101.pdf` and `Challan_20261015.pdf` (audit G11).
  - Results are remembered per identifier in `self.matches` (125-126, 137), cleared by `set_directory`, `scan` and `clear`.
- OR, `match_multiple_identifiers` (162-193): all matches of identifier 1 in index order, then matches of identifier 2 not already taken. Repeats are removed by `full_path`.
- AND, `match_identifiers_and` (195-229): a file matches when **every** identifier (lower-cased) is contained in its lower-cased name. Index order. Not remembered.
- AND chosen but one of the two cells blank for a row: `len(identifiers) > 1` is false, so the OR path runs with the single identifier (audit G12).

**Which files are in the index** (`scan`, 66-105, using `scan_directory`, utils/file_utils.py:266-322):

- Without subfolders: `os.scandir`, files only, giving `(entry.path, entry.name, size)`.
- With subfolders: `os.walk`, files of every level, matched by file name only.
- The folder path is first made absolute by `ensure_extended_path` (utils/file_utils.py:59-90), which adds a `\\?\` prefix when longer than 240 characters.
- The window scans with no extension filter (`ScanWorker(self.attachment_matcher)`, ui/tab_attachments.py:297). `config.ATTACHMENT_FILE_EXTENSIONS` (config.py:118) is used nowhere. Every file counts, including hidden files and Office lock files.
- The index is built at scan time. A file added later is not seen. A file deleted later is still listed and fails at `Attachments.Add`.
- A folder that cannot be read gives an empty index with no error (utils/file_utils.py:317-322; audit G16).

**Order of attachments in the email:** files for everyone first (list order), then client files in index order.

- The code sorts nothing; the index order is whatever the operating system returns.
- Python documents `os.scandir` order as arbitrary. (not run) On an NTFS disk it is normally by name, so `1010_GSTR3B.pdf` comes **before** `101_GSTR3B.pdf` (`0` sorts before `_`).

**Repeats:** nothing removes repeats between the two halves. A file that is both in the everyone-list and matched in the client folder is attached twice.

### 4.8 Inline pictures at build time

`email.embedded_images = self.embedded_images.copy() if self.embedded_images else []` (292). The same list of dicts goes to every client (a shallow copy). The body still holds the original `data:` tags; they are swapped for `cid:` only in the sender (1.4).

### 4.9 When a file cannot be attached

- Building checks nothing.
- In the sender (1.3, steps 13-14): every file is tried, the email is **not** sent, and the result is `(False, "Not sent - could not attach: A.pdf, B.pdf (file may be open, moved, or renamed)")`.
- It counts as a failure in the batch, and towards the three-in-a-row stop.
- An inline picture that fails does not stop the email (1.4).

### 4.10 The second copy of the rules (Preview) and where it differs

`get_preview_data(row_data) -> Dict[str, Any]` (383-458) returns `{'to': [...], 'subject': str, 'body_html': str, 'attachments': [dict, ...], 'attachment_count': int}`. Each attachment dict has `'type'` (`'static'` or `'variable'`), `'path'`, `'filename'`, `'size'` (text), `'size_bytes'`. It is called for the shown client in `TabPreview._show_preview` (ui/tab_preview.py:364-365) and in `validate_all` (501), which has no caller.

| Aspect | Sending (`build_email`) | Preview (`get_preview_data`) |
|---|---|---|
| To column lookup | ignores capital letters (221-223) | exact heading only (397) |
| CC | built (226-229) | not produced; the `cc_display` label is never filled (ui/tab_preview.py:149-151) |
| BCC and Universal BCC | built (232-243) | not produced |
| Subject and body | `substitute` (246-251) | same call (401-402) |
| Files for everyone | paths (261-262) | one dict per path; size read from disk, a missing file shows `0 B` (408-418) |
| Client files | 265-287 | the same logic, written out a second time (421-450) |
| Inline pictures | copied (292) | none |
| When worked out | once, on entering the Send tab; kept in `TabSend._emails` | each time a client is shown |

- No difference in the matching logic itself was found between the two copies.
- A third look-alike, `OutlookSender.create_preview_html` (core/outlook_sender.py:544-639), has no caller.
- A fourth, small one: the Preview tab's `Custom...` display format replaces `{Column}` by plain text replacement with stripped values (ui/tab_preview.py:327-337).

### 4.11 Look-alike code with no caller in `core/`, `ui/`, `data/`, `utils/`

`EmailBuilder.build_emails`, `EmailBuilder.validate_build_config`, `TemplateEngine.substitute_safe`, `preview_substitution`, `create_sample_data`, `substitute_template`, `AttachmentMatcher.match_all_identifiers`, `get_unmatched_files`, `get_total_attachment_size`, `core.validators.validate_template_variables` and `extract_template_variables` (these two use a different pattern, `\{([^}]+)\}`), `check_attachment_size`, `validate_identifier`, `check_duplicate_identifiers`, `utils.file_utils.list_files_with_identifier` (capital letters matter there), `TabCompose.is_valid`, `TabPreview.validate_all`.

---

## 5. `core/excel_handler.py`

### 5.1 Opening

- `_open_workbook` (45-59): the whole file is read into memory (`io.BytesIO(f.read())`), then `openpyxl.load_workbook(buffer, read_only=True, data_only=True)`. The file on disk is not kept open.
- The app never saves the workbook.

### 5.2 `load_file(file_path: str, sheet_name: str = None) -> Tuple[bool, str]` (79-130)

1. `self.close()` first. **There are two `close` methods** (35-43 and 443-454); the second one wins. It also clears `file_path`, `columns`, `data`, `filtered_data` and `row_count`. So a failed load leaves the handler empty (audit G29).
2. Log `Loading Excel file: {file_path}`.
3. Missing file → `(False, f"File not found: {file_path}")`.
4. Extension not `.xlsx` or `.xlsm` (lower-cased) → `(False, "File must be .xlsx or .xlsm format")`.
5. Open; then the sheet: a given name is matched ignoring capital letters, not found → `(False, f"Sheet '{sheet_name}' not found")`. With no name: `self.workbook.active` (the sheet in view when last saved; the docstring says "first sheet").
6. `_read_data()`, `self.file_path = file_path`, log `Loaded {row_count} rows with {n} columns`, `return True, ""`.
7. Errors: `Invalid Excel file format`; `Permission denied - file may be open in another program`; `Error loading file: {e}` (124-130). Unsure whether the first can still be reached now that the file is opened from memory (not run).

`load_file_with_offset(file_path, sheet_name=None, start_row=1, start_col=1)` (184-239) is the same with `_read_data(start_row, start_col)` and the log line `Loading Excel file with offset: {file_path} (row={start_row}, col={start_col})`.

In the window, a newly chosen file is loaded with no sheet name, so the active sheet is read, while the Worksheet box is filled with all names and shows the first one (ui/tab_excel.py:379-387, 440-463; audit G42).

### 5.3 `_read_data(start_row=1, start_col=1)` (132-182)

- `rows = list(self.worksheet.iter_rows(values_only=True))`: the whole sheet.
- No rows, or the heading row beyond the last row: `row_count = 0`, return.
- **Heading row** = `rows[start_row - 1]`. For each cell from `start_col` on: `col_name = str(cell) if cell else f"Column_{i - col_offset + 1}"` (162).
  - A blank heading (or `0`, or `False`) becomes `Column_N`, counted from the start column.
  - Headings are not trimmed. Number or date headings become their `str()`.
- **Repeated headings:** both stay in `self.columns`, but each row is a dict, so the **later column overwrites the earlier** (173-177; audit G26).
- **Data rows:** everything after the heading row.
  - `row_values = row[col_offset:] if col_offset < len(row) else []`.
  - **Blank rows:** skipped when every value `is None` (170-171). A cell holding an empty text or a space is not `None`, so that row is kept.
  - Skipped rows take no place, so a client's position is not its Excel row number.
- Per value: `row_dict[col_name] = value if value is not None else ""`, only for `i < len(self.columns)` (174-177). Values beyond the headings are dropped.
- A row shorter than the headings simply **lacks those keys**, which then gives `{MISSING}`. The bug hunt records this for workbooks without the "used range" note (G68) and rows silently missing when that note is wrong (audit G25).
- End: `self.row_count = len(self.data)`; `self.filtered_data = self.data.copy()`.

### 5.4 Shapes returned

| Method | Lines | Returns |
|---|---|---|
| `get_columns()` | 241-248 | `List[str]`, a copy, repeats included |
| `get_data(filtered: bool = True)` | 250-262 | `List[Dict[str, Any]]`, a new list of the **same dict objects** |
| `get_row(index, filtered=True)` | 264-278 | a copy of one dict, or `None` |
| `get_sheet_names()` | 393-402 | `self.workbook.sheetnames`, or `[]` |
| `validate_email_column(column_name)` | 404-441 | `(row_indices_with_issues, messages)`; texts `Row {idx + 2}: Empty email`, `Row {idx + 2}: {errors joined by '; '}`, `Row {idx + 2}: Did you mean {suggestion}? (currently: {email})` |
| `filter_data`, `clear_filter`, `sort_data`, `get_row_count`, `get_column_values`, `get_unique_values` | 280-391 | no caller in `ui/` |

- Values in a row dict (not run, by openpyxl's behaviour): `str`, `int`, `float`, `bool`, `datetime.datetime`, `datetime.time`; blank cells are `""`.
- The window keeps its own copies: `self._columns = get_columns()`, `self._data = get_data(filtered=False)` (ui/tab_excel.py:475-476).

### 5.5 Formulas, dates, hidden rows

- `data_only=True`: a formula gives the value Excel last saved. A workbook written by a program and never opened in Excel has none, so it reads as blank (audit G27).
- No code looks at hidden rows, hidden columns or Excel filters. Every row is read.

### 5.6 The limit of rows shown

- The reader has no limit.
- The Excel tab's table shows the first 100 rows: `_populate_preview_table(self, max_rows: int = 100)` (ui/tab_excel.py:548), with `f"Showing first {max_rows} of {len(self._data)} rows"` (624-626), else `""`.
- The count label is `f"{count} row{'s' if count != 1 else ''}"` (480).
- The validity count covers all rows (611-620): `✓ All {total} emails valid` or `⚠ {invalid} invalid email(s)` (650-653).
- Start row box 1 to 1000, start column box 1 to 100 (180, 189).

---

## 6. Tricky cases the expected ("golden") emails should include

The "today" column is from reading the code, not from a run.

| # | Case in the made-up office | Rule it pins | Today |
|---|---|---|---|
| 1 | A plain client (code `205`, one address, own file `205_GSTR3B.pdf`) | base rule | To one address; file for everyone first, then own file; `Send` once |
| 2 | Code `101` with files `101_GSTR3B.pdf` and `1010_GSTR3B.pdf` in the folder | "name contains" (G11) | 101 gets **both**; on NTFS the 1010 file is likely listed first (not run) |
| 3 | Code `1010` | the reverse | only `1010_GSTR3B.pdf` |
| 4 | A file with a date that contains a code, such as `Challan_20261015.pdf` | match anywhere in the name | attached to 101 as well |
| 5 | Code in small letters in the sheet (`abcde1234f`), file `ABCDE1234F_Form16.PDF` | file match ignores capital letters | matched |
| 6 | A client with no file in the folder | no match | only the file for everyone; with that switch off, no attachments |
| 7 | To cell `a@example.com ; b@example.com;` | split on `;`, trim, drop empties | `a@example.com; b@example.com` |
| 8 | To cell `c@example.com, d@example.com` | comma is not a separator | one entry, passed as typed |
| 9 | Blank To cell | no recipients | no item created; `(False, "No recipients specified")`; counted as failed |
| 10 | CC cell filled for one client, blank for another | CC only when not empty | `CC` assigned for the first, never assigned for the second |
| 11 | Row BCC exactly equal to the Universal BCC | repeat check | appears once |
| 12 | Row BCC equal except for capital letters | the check is exact | appears twice |
| 13 | Universal BCC with two addresses separated by `;` | kept as one entry | BCC string ends with the text as typed |
| 14 | Universal BCC typed after the last subject or body edit (window level) | G4 / G61 | not applied |
| 15 | Template with `{Client Name}`, `{client name}`, `{ Client Name }`, `{NoSuchColumn}` | variable rules (G31) | filled; `{MISSING}`; left as typed; `{MISSING}` |
| 16 | A name such as `A & B <Pvt> Ltd` | no escaping (G33) | raw in subject and body |
| 17 | Amount `150000`, `1234.5`, a date cell, `0.18`, a blank cell | `str()` only (G32) | `150000`, `1234.5`, `2026-04-30 00:00:00`, `0.18`, empty |
| 18 | Two identifiers, OR: second column holds another text found in other file names | OR order and no repeats | identifier 1 matches first, then new identifier 2 matches |
| 19 | Two identifiers, AND: both present | AND | only files containing both |
| 20 | AND with the second cell blank for one client | G12 | behaves as identifier 1 only |
| 21 | A file in a subfolder (`2025-26\101_old.pdf`) | subfolder switch | ignored when off; matched when on |
| 22 | A folder named `101` holding `return.pdf` | folder names never count | never matched |
| 23 | The file for everyone also sits in the client folder with a code in its name | no repeat check between halves | attached twice for that client |
| 24 | Both switches off; one off at a time | the two switches | none; only the other half |
| 25 | A client file deleted after the scan, or a file for everyone that does not exist | cannot attach | all files tried; `Not sent - could not attach: … (file may be open, moved, or renamed)`; `Send` never called |
| 26 | Three failing clients in a row, placed at the **end** of a separate list | stop rule | stop text; with them in the middle, later clients are never attempted |
| 27 | The same address on two rows | no repeat check (G9) | two emails |
| 28 | A blank row in the middle of the sheet | skipped rows shift positions | later clients' `row_index` is one lower than Excel row minus 2 |
| 29 | A second small workbook: repeated heading, blank heading, heading with a space at its end | reader rules (G26) | last column wins; `Column_N`; that variable can never be filled |
| 30 | One inline picture in the body | 1.4 | temp file attached first, content id set, tag replaced by `<img src="cid:image_xxxxxxxx" />` |
| 31 | Display mode for the same list | `display_only` | `Display` once, `Send` never; text `Email displayed in Outlook` |
| 32 | Mapping names differing from headings only in capital letters (builder level) | 4.5 | To found when sending but not in Preview; identifier not found, so no client files (G13) |
| 33 | An account selected, and a second run with the account step made to fail | 1.5 | first: `Invoke` recorded; second: warning only, still sent |
| 34 | A code such as `7` (from `007` typed as a number) | short identifiers (G30) | matches every file name containing `7` |

---

## Traps for the test writer

1. **Constructing almost anything writes into the real data folder.** `OutlookSender()`, `EmailBuilder()`, `TemplateEngine()`, `AttachmentMatcher()`, `ExcelHandler()`, `CheckpointManager()` and every tab call `get_logger()`. Its first call runs `config.ensure_directories()` (utils/logger.py:39), which creates the whole `.app_data` tree beside the code, and opens `.app_data\logs\app.log` (59-67).
2. **The fence must be in place before the first `get_logger()` of the test process.** The logger is a process-wide singleton (`_logger`, utils/logger.py:16, 35-36); once created, its file handler keeps the first path.
3. **Redirect each folder constant, not just the parent.** `LOGS_DIR`, `CHECKPOINTS_DIR`, `SESSIONS_DIR`, `TEMPLATES_DIR`, `RECIPIENT_LISTS_DIR` and `PREFERENCES_FILE` are worked out once at import (config.py:24-31, 109). Changing `USER_DATA_DIR` alone moves nothing.
4. **Pre-attaching a handler is not enough.** If the `AdvancedEmailTool` logger already has a handler, `setup_logger` returns early (utils/logger.py:46-47) without setting `_logger`, so every later `get_logger()` runs `ensure_directories()` again.
5. Log records do travel up to the root logger (`propagate` is never switched off), so pytest's `caplog` can check lines such as `Could not set sender account`.
6. **Never let the real `initialize()` run with seam A only.** It calls the real `EnsureDispatch("Outlook.Application")` (core/outlook_sender.py:118), which starts Outlook.
7. **A pretend mail item without `_oleobj_`, or a namespace without `Accounts`, makes the account step fail silently** into the warning branch, and the test still passes. And with `selected_account` left at `None` the step is skipped. Golden tests must check that `Invoke` was recorded.
8. **`CreateItem` must return a new item each time.** The existing pretend returns one shared item, which cannot prove "exactly once".
9. **CC and BCC are never assigned when empty.** Record "never assigned" separately from "assigned empty".
10. **Inline pictures:** the cid is random per extraction and the temp file name is random, so compare by pattern. The temp file is deleted right after `Add`, so read it inside `Add`. It is written to the real system temp folder unless that is redirected.
11. **The body from the window is Qt's `toHtml()` page.** Its exact text depends on the Qt version and fonts (not run). Do not hand-write expected bodies for the window path; at builder level pass the body template straight to `set_templates`.
12. **Client-file order comes from the operating system, not the code.** Do not assume "own file first"; on NTFS `1010_…` likely sorts before `101_…`.
13. **Path spelling differs between the two halves.** Client files come as absolute paths joined to the scanned folder; files for everyone are passed exactly as given (Qt's file box returns forward slashes). Compare normalised paths or file names.
14. **The made-up workbook must be written the ordinary openpyxl way** (not write-only), or rows with blank last cells lose keys and give `{MISSING}` (G68, G25). Have the fixture check that every row dict has every heading.
15. **Formulas written by openpyxl read back as blank** (G27). Write values.
16. **Write client codes as whole numbers or text.** Unsure whether a decimal such as `101.0` reads back as `101` or `101.0` (not run); `str()` would then give `101.0`, matching no file.
17. **The stop rule can cut a golden run short.** Three failing clients in a row stop the batch, and later clients are never handed over. Keep such clients apart in the main list.
18. **Time.** From the window the delay is at least 1 second per gap (`setRange(1, 30)`), so eight clients take 7 seconds or more. At sender level pass `interval=0`. Do not replace `time.sleep` through `core.outlook_sender.time`: that is the shared `time` module, and it also changes the `wait_until` helper.
19. Do not check an exact number of `cancel_check` calls or pause slices. With `interval=0` it is not called during the pause at all.
20. **A cancel during the last email is not recorded** (`cancelled` stays `False`).
21. **`detail['index']` is the batch position, not the sheet row.** The checkpoint gets `email.row_index`.
22. **Worker threads.** `SendWorker.finished` (carrying a dict) and `ScanWorker.finished` hide QThread's own `finished`; they fire before the thread has ended. Call `wait()` on `tab._send_worker`, `tab._test_worker`, `tab._init_worker`, `tab_attachments._scan_worker` and `tab_excel._load_worker` before the test ends, and pump events to receive their signals.
23. **Message boxes freeze a run under the offscreen platform.**
    - `_start_sending` uses `QMessageBox.question` directly (ui/tab_send.py:592).
    - `_on_finished` calls `show_info` or `show_warning` (753-765).
    - `_on_error` calls `show_error` (816).
    - The names to replace live in `ui.tab_send`.
24. **`detect_new_outlook` runs the real `tasklist` and reads the real registry** whenever a replaced `initialize()` returns `False` and `start_outlook_init()` is called. Replace it in both `core.outlook_sender` and `ui.tab_send`.
25. **The matcher is filled by a background scan.** Building emails or previewing before the scan ends can store "no files" for an identifier (audit G14). The builder has no matcher at all until the Attachments tab has fired its change signal once.
26. **Emails are built on entering the Send tab, not on pressing Start.** Tests that set `tab._emails` by hand skip `build_email`.
27. **Preview and sending can disagree** (4.10). A test that reads only the Preview tab proves nothing about CC, BCC, Universal BCC or inline pictures.
28. **Other outside reaches:**
    - `MainWindow` starts an auto-save timer writing the session file (ui/main_window.py:324-329).
    - `closeEvent` writes preferences (682-686).
    - The file list's `Open File Location` runs `explorer` (ui/components/file_list.py:208).
    - File boxes save the last folder to preferences (ui/components/dialogs.py:117-125).
    - `ThemeManager` reads the registry (utils/theme_manager.py:85-92).
29. The existing fixtures redirect the checkpoint only after `TabSend()` exists. By then `CheckpointManager.__init__` has already run `config.ensure_directories()` on the real paths (data/checkpoint.py:36-38, 51).
