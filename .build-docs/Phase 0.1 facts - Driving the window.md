# Phase 0.1 facts — Driving the window

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was not re-checked by a second reader.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# Fact report — driving the REAL main window in a test, and a "practice window"

**Scope and method.** Read-only. Nothing was run (no app, no tests, no Python importing the project, no Outlook). I read to the last line: `main.py` (118 lines), `config.py` (157), every file under `ui/` (`main_window.py` 919, `tab_excel.py` 1004, `tab_compose.py` 567, `tab_attachments.py` 554, `tab_recipients.py` 325, `tab_preview.py` 519, `tab_send.py` 824, `components/dialogs.py` 479, `file_list.py` 431, `progress_log.py` 279, `recipient_list.py` 452, `rich_text_editor.py` 787, `tab_navigation.py` 72, `variable_completer.py` 402, both `__init__.py`), plus `core/outlook_sender.py`, `core/email_builder.py`, `core/excel_handler.py`, `core/attachment_matcher.py`, `core/template_engine.py`, `core/validators.py`, all of `data/`, `utils/logger.py`, `utils/theme_manager.py`, `utils/file_utils.py`, and every test file that builds a widget.

**State of the copy.** `C:\Apps-dev\advanced_email_tool`, branch `record-of-a-run`, HEAD `104d267`. `git diff --stat f5b9511 HEAD -- '*.py' resources requirements.txt` is empty: the code is exactly v1.8.0. The project root holds no `.app_data`, no `pytest.ini`, no `requirements-dev.txt`, no `tests/manual/`, no `tests/__init__.py`. There is no `ui/dialogs/` or theme folder: theme code is `utils/theme_manager.py` plus `resources/style.qss` (472 lines) and `resources/style_dark.qss` (529).

**Two kinds of statement below.**
- **[code]** = read at the file:line given.
- **[Qt rule, not run]** = follows from how Qt/PyQt5 work as I know them; not shown by this repository and not verified by running. Each one should be confirmed by a small spike before a test depends on it.

---

## 1. What happens when the main window is constructed and shown

### 1.1 `MainWindow.__init__` in order (`ui/main_window.py:41-56`) [code]

| # | Line | What is created / done | Disk, registry, threads |
|---|---|---|---|
| 1 | 45 | `self.logger = get_logger()` (`utils/logger.py:85-99`). First call in the process runs `setup_logger()` (19-82): `config.ensure_directories()`, `logging.getLogger("AdvancedEmailTool")` at DEBUG, a `RotatingFileHandler` on `config.LOGS_DIR / config.LOG_FILE_NAME` (`app.log`, 5 MB, 3 backups, utf-8, DEBUG) and a `StreamHandler` (stderr, INFO, format `%(levelname)s: %(message)s`); logs `Logger initialized - Log file: {log_file}` | Creates the six data folders; opens and writes the log file |
| 2 | 46 | `self.email_builder = EmailBuilder()` (`core/email_builder.py:77-102`) | none |
| 3 | 47 | `self.session_manager = SessionManager()` (`data/session_manager.py:33-37`): `self.session_file = config.SESSIONS_DIR / config.SESSION_FILE`, then `config.ensure_directories()` | mkdir only; the session file is not read here |
| 4 | 48 | `self.auto_save_manager = AutoSaveManager(self.session_manager)` (276-288): `_timer = None`, `_interval = config.AUTO_SAVE_INTERVAL` (`180`) | none |
| 5 | 50 | `_setup_window()` (66-82): title `f"{config.APP_NAME} v{config.APP_VERSION}"` = `Advanced Email Tool v1.8.0`; `setMinimumSize(900, 600)`; `resize(1100, 750)`; `load_preference('window_geometry')`; if truthy, `restoreGeometry(QByteArray.fromBase64(...))` inside `try/except Exception: pass` | Reads `config.PREFERENCES_FILE` |
| 6 | 51 | `_setup_menu()` (84-160). Menus `&File` (`&New Session` Ctrl+N, `&Save Session` Ctrl+S, `E&xit` Ctrl+Q), `&Profile` (`💾 &Save Profile...` Ctrl+Shift+S, `📂 &Load Profile...` Ctrl+Shift+O, `ℹ️ Profile &Info`), `&View` › `🎨 Theme` (`System (Auto)`, `☀️ Light`, `🌙 Dark`, all checkable), `&Help` (`&About`). Then `_update_theme_menu_state()` (177-186) | If a theme manager is registered (only `main.py` does that), reads `preferences.json` key `theme`. With none registered (every test today) nothing is read and no theme item is ticked |
| 7 | 52 | `_setup_tabs()` (188-218): central `QWidget`, `QVBoxLayout` (margins 5), `QTabWidget`, then `TabExcel()`, `TabCompose()`, `TabAttachments()`, `TabRecipients()`, `TabPreview()`, `TabSend()`. Tab titles `"1. Excel"`, `"2. Compose"`, `"3. Attachments"`, `"4. Recipients"`, `"5. Preview"`, `"6. Send"` | see 1.2 |
| 8 | 53 | `_setup_status_bar()` (239-243): `self.status_bar = QStatusBar()`, message `Ready` | none |
| 9 | 54 | `_setup_shortcuts()` (245-265): `QShortcut` Ctrl+1 … Ctrl+6, Ctrl+Tab, Ctrl+Shift+Tab, and **window-wide** `Qt.Key_Left` / `Qt.Key_Right` (act only when the Preview tab, index 4, is current) | none |
| 10 | 55 | `_connect_signals()` (289-322) | none |
| 11 | 56 | `_setup_auto_save()` (324-329): `set_state_getter(self._get_session_state)`, `set_pause_check(self.tab_send.is_sending)`, `auto_save_manager.start(config.AUTO_SAVE_INTERVAL)` | **Starts the one timer that runs from construction** (1.3); logs `Auto-save started (interval: 180s)` |

`tab_widget.currentChanged` is connected at line 305, after the tabs were added, so `_on_tab_changed` does not run at start-up: the status bar says `Ready`, not the tab-1 hint.

### 1.2 What each tab's constructor does [code]

- **`TabExcel.__init__`** (`ui/tab_excel.py:77-91`): `ExcelHandler()`, `_file_path = None`, `_columns = []`, `_data = []`, `_load_worker = None`, `_setup_ui()`, `setAcceptDrops(True)`. No disk, timer or thread.
- **`TabCompose.__init__`** (`ui/tab_compose.py:41-57`): `TemplateStorage()` (`data/template_storage.py:29-33`: `self.templates_dir = config.TEMPLATES_DIR`, mkdir), `TemplateEngine()`, `self._change_timer = QTimer(self)` (single-shot, 300 ms, → `_flush_content_change`; not started here). `_setup_ui()` calls `_refresh_template_list()` (73, 174-191) → `template_storage.list_templates()` **reads every `*.json` in the templates folder**. Creates `RichTextEditor()` and `LineEditCompleter(self.subject_input)`.
- **`RichTextEditor.__init__`** (`ui/components/rich_text_editor.py:42-50`): toolbar with `QFontComboBox` (`QFont("Segoe UI")`), size combo set to `"11"`, `QTextEdit` with `QFont("Segoe UI", 11)`, `TextEditCompleter(self.editor)`, hidden `QPlainTextEdit` source view with `QFont("Consolas", 10)`, insert-image `QPushButton` carrying a `QMenu` (`From File...`, `From Clipboard`). Signals are connected after the initial values are set, so nothing fires at construction.
- **Three parentless top-level popups.** Each completer builds `VariableCompleterPopup()` with no parent and flags `Qt.Tool | Qt.FramelessWindowHint | Qt.WindowStaysOnTopHint` (`ui/components/variable_completer.py:24, 150, 270`). They are `tab_compose._subject_completer.popup`, `tab_compose.body_editor._text_completer.popup`, `tab_preview._format_completer.popup`. Hidden until `{` is typed.
- **`TabAttachments.__init__`** (`ui/tab_attachments.py:59-68`): `AttachmentMatcher()`, `_identifiers = []`, `_scan_worker = None`. Both tick boxes are set before their signal is connected (78/80, 86/88). No disk, timer or thread.
- **`TabRecipients.__init__`** (`ui/tab_recipients.py:37-46`): `RecipientListStorage()` (`data/recipient_lists.py:29-33`: `self.lists_dir = config.RECIPIENT_LISTS_DIR`, mkdir). `_setup_ui()` calls `_refresh_lists()` (61, 111-128) → `list_storage.list_all()` **reads every `*.json` in the recipient-lists folder**. `RecipientListWidget()` creates `self._filter_timer = QTimer(self)` (single-shot, 250 ms, → `_apply_filter`; `recipient_list.py:67-73`; not started).
- **`TabPreview.__init__`** (`ui/tab_preview.py:40-55`): `TemplateEngine()`; `body_browser.setOpenExternalLinks(True)` (158); `LineEditCompleter(self.custom_format_input)` (112).
- **`TabSend.__init__`** (`ui/tab_send.py:170-189`): `OutlookSender()` (`core/outlook_sender.py:90-97`: **no COM at construction**; `outlook = None`, `_initialized = False`), `CheckpointManager()` (`data/checkpoint.py:33-47`: `checkpoints_dir = config.CHECKPOINTS_DIR`, `checkpoint_file = checkpoints_dir / config.CHECKPOINT_FILE`, mkdir; the file is not read), `_email_builder = None`, `_emails = []`, `_send_worker = None`, `_init_worker = None`, `_is_sending = False`. Then `start_btn.setEnabled(False)`, `online_label` text `Not connected`, style `color: gray;`. `interval_spin` has range 1–30 and value `int(config.SEND_INTERVAL)` = `int(1.5)` = **1**, suffix ` seconds` (224-227). `ProgressLog()` picks `QFont("Consolas", 9)` and falls back to `QFont("Courier New", 9)` when `exactMatch()` is false (`progress_log.py:88-94`). `_test_worker` is not created in `__init__`; it first exists at line 565.

**Summary of construction:** no thread started, no dialog, no registry read, no other program called, one repeating timer started. Disk: six folders made, log opened and written, `preferences.json` read, every template and saved-list JSON read.

### 1.3 Every QTimer and `QTimer.singleShot` [code]

| Timer | File:line | Delay | Slot | Starts when |
|---|---|---|---|---|
| `AutoSaveManager._timer` — `QTimer()` **with no parent**, repeating | `data/session_manager.py:318-324`; started from `main_window.py:329` | `int(180 * 1000)` = 180000 ms | `AutoSaveManager._do_save` (333-343): returns early if `tab_send.is_sending()`, else `session_manager.save_session(self._get_session_state())` | In `MainWindow.__init__`. Stopped only by `auto_save_manager.stop()` (closeEvent, line 679) |
| `QTimer.singleShot(0, self.tab_send.start_outlook_init)` | `main_window.py:63` | 0 | `TabSend.start_outlook_init` | Only when `start_background_init()` is called |
| `QTimer.singleShot(0, self._check_restore_session)` | `main_window.py:64` | 0 | `MainWindow._check_restore_session` | same |
| `TabCompose._change_timer` | `tab_compose.py:52-55`, started 312 | 300 ms single-shot | `_flush_content_change` (314-317): `_update_variable_info()`, `template_changed.emit()` | Every `subject_input.textChanged` and every body `content_changed` |
| `RecipientListWidget._filter_timer` | `recipient_list.py:67-73` | 250 ms single-shot | `_apply_filter` | `search_input.textChanged` |
| `QTimer.singleShot(100, self._check_hide_popup)` | `variable_completer.py:186` | 100 ms | hides the popup if the line edit lost focus | FocusOut of `subject_input` or of Preview's `custom_format_input` |
| `QTimer.singleShot(10, self._show_popup_after_brace)` | `variable_completer.py:310` | 10 ms | shows the variable popup | a `{` key press in the body editor |
| `QTimer.singleShot(100, self._check_hide_popup)` | `variable_completer.py:313` | 100 ms | hides the popup | FocusOut of the body editor |
| Qt's own status-bar timers, `showMessage(text, 4000)` | `main_window.py:561, 645`; `tab_excel.py:438`; `tab_compose.py:286`; `tab_recipients.py:186` | 4000 ms | clears the message | restore, save session, tab status messages |

### 1.4 Every worker thread [code]

All five are `QThread` subclasses created with **no Qt parent**, held only in a Python attribute. App code never calls `wait()`, `quit()` or `terminate()` on any of them (grep for `\.wait\(|\.terminate\(|\.quit\(` finds only `tests/test_tab_send_test_email.py:111`).

| Class | Defined | Started by | Held in | What `run()` does | Signal that reports the end |
|---|---|---|---|---|---|
| `OutlookInitWorker` | `tab_send.py:100-128` | `TabSend.start_outlook_init` (370-383), reached by the 0 ms single-shot and by the `Refresh` button when not connected (`_refresh_accounts`, 412-416). Guards: returns if `outlook_sender.is_initialized()` or a worker is running | `tab_send._init_worker` | `pythoncom.CoInitialize()` (errors swallowed); `sender.initialize()`; **if that failed**, `detect_new_outlook()` | `done(bool, str, bool)` → `_on_outlook_init_done` |
| `ExcelLoadWorker` | `tab_excel.py:29-57` | `TabExcel._start_load` (389-411). Guard at 398-399: **returns silently if a load is already running** | `tab_excel._load_worker` | `handler.load_file(...)` or `handler.load_file_with_offset(...)` | `finished_load(bool, str)` → a lambda → `_on_load_finished` (413-424) |
| `ScanWorker` | `tab_attachments.py:24-40` | `TabAttachments._scan_folder` (282-300). Guard: returns silently if running | `tab_attachments._scan_worker` | `matcher.scan(extensions)` | `finished(int, str)` → `_on_scan_finished`; `error(str)` → `_on_scan_error`. **`finished` here hides Qt's own `QThread.finished`** |
| `SendWorker` | `tab_send.py:39-97` | `TabSend._launch_send` (616-651), reached from `_start_sending`, `_resume_sending`, `_retry_failed`. **No guard against a second start** | `tab_send._send_worker` (overwritten on each start) | `sender.send_emails_batch(...)`. Its `progress_callback` runs **on the worker thread** and calls `checkpoint.record_success` / `record_failure` there (65-73), so the checkpoint file is written from the worker thread | `finished(dict)` → `_on_finished` (**also hides `QThread.finished`**); `error(str)` → `_on_error`; plus `progress(int, int, str, bool, str)` and `sending(int, int, str)` |
| `TestSendWorker` | `tab_send.py:131-148` | `TabSend._send_test_email` (565-567) | `tab_send._test_worker` | `sender.send_email(email)` | `finished_with_result(bool, str, str)` → `_on_test_send_done` |

Each end-signal is emitted from the worker thread and its slot runs on the GUI thread only when the event loop next processes events. `worker.wait()` alone therefore never updates the window.

### 1.5 `window.show()` and `start_background_init()` [code]

- `MainWindow` overrides only `closeEvent` (661). There is no `showEvent`, `resizeEvent` or `changeEvent` anywhere in `ui/`. `show()` runs no app code.
- **Nothing in the constructor starts Outlook or the restore question.** They start only through `start_background_init()` (58-64), which `main.py:66` calls after `show()`. No existing test calls it.

**Outlook start-up path.**
1. `start_outlook_init` (370-383) sets `online_label` to `⏳ Connecting to Outlook…` (style `color: gray;`), disables `start_btn`, starts `OutlookInitWorker`.
2. `OutlookSender.initialize()` (`core/outlook_sender.py:99-141`): `pythoncom.CoInitialize()`; **`win32com.client.gencache.EnsureDispatch("Outlook.Application")` directly at line 118** (fallback `win32com.client.Dispatch` at 121); `GetNamespace("MAPI")`; `_load_accounts()` (159-182, through `_get_fresh_outlook()`); `_initialized = True`; returns `(True, "")`. Failure returns `(False, "Microsoft Outlook is not installed")` when the error text contains `not registered`, `(False, "Cannot start Outlook. Please ensure Outlook is properly configured.")` when it contains `cannot start`, otherwise `(False, f"Failed to connect to Outlook: {e}")`. A missing `pythoncom` or `win32com` (ImportError) lands in that last branch.
3. Only on failure, `detect_new_outlook()` (41-70) runs **`subprocess.run(['tasklist', '/FI', 'IMAGENAME eq olk.exe'], capture_output=True, text=True, timeout=5)`** and reads registry value `UseNewOutlook` under `HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Outlook\Preferences`.
4. `_on_outlook_init_done` (385-410), on the GUI thread:
   - success: `_populate_accounts()` (items `f"{account.email} ({account.name})"` with data `account.email`; or one item `No accounts found` with no data); `_update_online_status()` → **`outlook_sender.is_online()`, which opens a COM connection on the GUI thread** (255-278) → `✓ Online` (`color: #28a745;`) or `⚠ {status}` (`color: #fd7e14;`); `start_btn.setEnabled(True)`; log line `✓ Outlook connected`.
   - failure: log line `✗ Outlook not available: {error}`; `online_label` = `⚠ Outlook not available — click Refresh to retry` (`color: #dc3545;`); if New Outlook was detected, the warning in 1.6 no. 3.

[Qt rule, not run] `EnsureDispatch("Outlook.Application")` starts `OUTLOOK.EXE` when it is not running, and pywin32's `gencache` writes generated files into its own cache folder outside the project.

### 1.6 Dialogs that can appear by themselves

"By themselves" means without a click in that moment: from the single-shots or from a worker's queued end-signal.

1. **Restore question** — `main_window.py:599-608`, in `_check_restore_session` (563-615).
   - **Condition:** `session_manager.has_saved_session()` (the file exists) **and** `SessionManager.has_meaningful_content(load_session())` (`session_manager.py:99-123`). That is true when any of `excel_file_path`, `subject_template`, `attachment_folder`, `universal_bcc` is non-blank, or `static_attachments` is non-empty, or `body_template` has visible text after removing tags and `&nbsp;`.
   - **Call:** `show_question(self, "Restore Previous Session?", ...)` → `QMessageBox.question(parent, title, message, QMessageBox.Yes | QMessageBox.No)` (`dialogs.py:71-75`). No default button is named.
   - **Text:** `f"Found a saved session:\n\n📁 File: {excel_file}\n📝 Template: {template_name}\n👥 Recipients: {recipients} selected\n🕐 Last saved: {time_ago}\n\nDo you want to restore this session?"`
   - `{excel_file}`: base name of the saved path. When the saved path is `''` (which `_get_session_state` writes when no file is loaded) the line reads `📁 File: ` with nothing after it.
   - `{template_name}`: always `Custom`. `get_session_info()` returns `state.get('template_name', 'Custom')` (`session_manager.py:157`) and nothing ever saves a `template_name` key.
   - `{recipients}`: **always `0`**. `get_session_info()` counts key `'selected_indices'` (149-150); the session is saved under `'selected_recipients'` (`main_window.py:505`).
   - `{time_ago}` (584-597): `f"{diff.days} day(s) ago"` if `diff.days > 0`; else `f"{diff.seconds // 3600} hour(s) ago"` if `diff.seconds > 3600`; else `f"{diff.seconds // 60} minute(s) ago"`. Bare `except:` falls back to the raw `saved_at` text. **It depends on the clock.**
   - **Yes:** the session is loaded again and `_restore_session_state(state)` runs (509-549); status bar `Session restored`. **No:** nothing; the file stays.
   - Unguarded: `info = self.session_manager.get_session_info()` may be `None` (it returns `None` on any exception, 161-162) and the next line calls `info.get(...)` (575).
2. **`Excel File Not Found`** — `main_window.py:520-526`, after Yes, when `tab_excel.load_file_path()` returns False. `show_warning(self, "Excel File Not Found", f"The Excel file from your last session was not found:\n{excel_path}\n\nClick Browse on the Excel tab to reselect it.")`.
3. **`New Outlook Detected`** — `tab_send.py:400-410`, when the connection failed and `detect_new_outlook()` returned True. `show_warning(self, "New Outlook Detected", "This app requires Outlook Classic — New Outlook cannot be automated.\n\nTo switch back:\n1. Open Outlook\n2. Go to Settings (gear icon)\n3. Toggle OFF 'New Outlook'\n\nThen click Refresh on the Send tab to reconnect.")`.
4. **`Error Loading File`** — `tab_excel.py:419`, when a restored (or any) Excel load fails: `show_error(self, "Error Loading File", error)`.
5. **`Scan Error`** — `tab_attachments.py:323`, only if `ScanWorker.run` raises. `AttachmentMatcher.scan` catches its own errors (`attachment_matcher.py:103-105`), so this is hard to reach.
6. **End of a send or test send** (queued from the worker): `Complete`, `Complete with Errors`, `Sending Stopped`, `Send Error`, `Test Sent`, `Test Failed` (texts in section 2).
7. **In `main.py`, before any window:** `Missing Dependencies` (51-56) and `Startup Error` (83-87).

A restore after Yes starts up to two workers at once: `ExcelLoadWorker` (through `load_file_path`) and `ScanWorker` (through `tab_attachments.set_folder`). `set_folder` returns False silently, with no dialog, when the folder is missing (`tab_attachments.py:542-544`). The mapping and the ticks are applied later by `_restore_data_dependent_state` (551-561) when the Excel load finishes. A saved **empty** tick list is not re-applied (`if selected:` at 558), so everyone stays ticked.

### 1.7 Registry, theme and other programs [code]

- Theme registry read: `utils/theme_manager.py:84-96`, `HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize`, value `AppsUseLightTheme` (1 = light). Reached only through a `ThemeManager`, which only `main.py:45-47` creates and registers. `MainWindow()` built in a test has none: `get_theme_manager()` returns `None`, no style sheet is applied, and `is_dark` is False in `tab_excel.py:578-583, 636-641`.
- Other programs at construction and show: none. After `start_background_init()`: Outlook through COM, and `tasklist` on failure.

---

## 2. Complete list of dialog call sites

**How I searched.** (a) Grep over every `*.py` in the project for `QMessageBox|QFileDialog|QInputDialog|QColorDialog|QFontDialog|QProgressDialog|QErrorMessage|QDialog\b|QPrintDialog|QWizard`. (b) Grep for `exec_\(|\.exec\(|\.popup\(|\.open\(\)|\.show\(\)`. (c) Grep for `show_info\(|show_warning\(|show_error\(|show_question\(|show_question_cancel\(|show_file_dialog\(|show_files_dialog\(|show_folder_dialog\(|show_save_dialog\(|InputDialog|ProgressDialog|\.get_text\(`. (d) Grep for `QMessageBox\(|QFileDialog\(|QColorDialog\(|QMenu\(|setMenu\(`. (e) Cross-checked by reading every `ui/` file to its last line.

**Totals:** 70 message boxes, 9 file dialogs, 2 input dialogs, 2 colour dialogs, 3 menus = **86 call sites**.

**Buttons and defaults for every message box.**
- `information`, `warning`, `critical`, `about`: called with `(parent, title, text)` only, so a single OK button.
- `question`: buttons are passed (`Yes | No`, or `Yes | No | Cancel` in one place); **no call passes a default button**.
- No `QMessageBox(...)` instance is ever built, and no dialog is opened with `.open()` or `.show()`.
- [Qt rule, not run] With no default named, Qt decides at show time which button Enter presses (expected Yes on Windows) and Esc or the X maps to No.

### 2.1 The Qt entry points actually used

A guard placed on these catches every call, whichever module made it.

| Qt entry point | Called at |
|---|---|
| `QMessageBox.information` | `dialogs.py:26` (inside `show_info`); `main_window.py:900`; `tab_send.py:513`; `rich_text_editor.py:526, 661, 668` |
| `QMessageBox.warning` | `dialogs.py:38` (`show_warning`); `tab_excel.py:682`; `tab_attachments.py:369`; `rich_text_editor.py:711` |
| `QMessageBox.critical` | `dialogs.py:50` (`show_error`); `main.py:51, 83` |
| `QMessageBox.question` | `dialogs.py:74` (`show_question`); `dialogs.py:94` (`show_question_cancel`, **no caller**); `main_window.py:665`; `tab_compose.py:238, 266, 478`; `tab_recipients.py:204, 240`; `tab_send.py:540, 592` |
| `QMessageBox.about` | `main_window.py:651` |
| `QFileDialog.getOpenFileName` | `dialogs.py:148` (`show_file_dialog`) |
| `QFileDialog.getOpenFileNames` | `dialogs.py:176` (`show_files_dialog`) |
| `QFileDialog.getExistingDirectory` | `dialogs.py:202` (`show_folder_dialog`) |
| `QFileDialog.getSaveFileName` | `dialogs.py:237` (`show_save_dialog`) |
| `QColorDialog.getColor` | `rich_text_editor.py:343, 351` |
| `QDialog.exec_` on a custom dialog | `dialogs.py:315` (`InputDialog.get_text`); `dialogs.py:478` (`MultiLineInputDialog.get_text`, **no caller**) |
| `QMenu.exec_` | `file_list.py:198`; `recipient_list.py:333` |
| A button with a menu (`setMenu`) | `rich_text_editor.py:227` (`🖼️ Image`) |

Not used anywhere: `QInputDialog` (imported only, `dialogs.py:10`), `QProgressDialog` (imported only, `tab_excel.py:13`), `QFontDialog`, `QErrorMessage`. `ProgressDialog` (`dialogs.py:319-411`, modal) is defined and exported but never constructed.

**How the wrapper names are bound** (this decides where a patch works):
- `ui/main_window.py:21`: `from ui.components.dialogs import show_question, show_info, show_warning, show_error, show_file_dialog, show_save_dialog`
- `ui/tab_send.py:16`: `show_error, show_info, show_warning, show_question`
- `ui/tab_excel.py:20`: `show_error, show_info, show_file_dialog, show_save_dialog`
- `ui/tab_compose.py:16`: `show_error, show_info, show_warning, InputDialog`
- `ui/tab_attachments.py:16`: `show_error, show_info, show_folder_dialog, show_save_dialog`
- `ui/tab_recipients.py:15`: `show_error, show_info, show_warning, InputDialog`
- Imported inside the function at call time: `tab_compose.py:448` (`show_file_dialog`), `file_list.py:128` (`show_files_dialog`), `rich_text_editor.py:639` (`show_file_dialog`).

Replacing `ui.components.dialogs.show_error` after import therefore does **not** change `ui.tab_send.show_error`. Today's tests patch each tab module's own name (`tests/test_tab_send_resume.py:22-24`). `tests/test_send_ux.py:69` already patches the Qt class itself: `monkeypatch.setattr(tab_send_module.QMessageBox, "question", no_dialogs)`. `InputDialog` is one class object everywhere, so patching `InputDialog.get_text` covers both callers (`tests/test_recipient_lists.py:99-103`).

After any successful pick through the four file-dialog wrappers that pass a `remember_key`, `_remember_dir` (`dialogs.py:117-125`) **writes `last_dir/<key>` into `preferences.json`**. Keys in use: `excel`, `compose_import`, `attachments_folder`, `match_report`, `attachment_files`, `compose_image`.

### 2.2 Every call site, by file

**`main.py`**
- 51-56 · `QMessageBox.critical(None, ...)` · title `Missing Dependencies` · text `"Required dependencies are not installed.\n\nPlease run: pip install -r requirements.txt"` · when `_check_dependencies()` is False.
- 83-87 · `QMessageBox.critical(None, ...)` · title `Startup Error` · text `f"The application failed to start.\n\n{error_msg}"` with `error_msg = f"Application failed to start: {e}"`.

**`ui/main_window.py`**
- 520-526 · `show_warning` · `Excel File Not Found` · see 1.6 no. 2.
- 599-608 · `show_question` (Yes, No) · `Restore Previous Session?` · see 1.6 no. 1.
- 619-623 · `show_question` (Yes, No) · `New Session?` · `"This will clear all current data. Continue?"` · File › New Session, Ctrl+N.
- 647 · `show_warning` · `Warning` · `"Could not save session."` · File › Save Session (Ctrl+S) when the save returns False.
- 651-659 · `QMessageBox.about` · title `f"About {config.APP_NAME}"` = `About Advanced Email Tool` · text `f"<h2>{config.APP_NAME}</h2><p>Version {config.APP_VERSION}</p><p>Bulk personalized email sending tool with attachment matching.</p><p>Created by {config.APP_AUTHOR}</p>"` · Help › About.
- 665-671 · `QMessageBox.question` (Yes, No) · `Sending in Progress` · `"Emails are still being sent. Are you sure you want to exit?\n\nProgress will be saved and can be resumed."` · `closeEvent` while `tab_send.is_sending()`.
- 738-743 · `show_save_dialog(self, "Save Profile", "JSON Files (*.json);;All Files (*.*)", default_name="email_profile.json")` · no `remember_key`.
- 758-764 · `show_info` · `Profile Saved` · `f"Profile saved to:\n{os.path.basename(save_path)}\n\nYou can share this file with others or use it to quickly restore your email settings."`
- 769 · `show_error` · `Save Error` · `f"Could not save profile:\n{e}"`
- 778-782 · `show_file_dialog(self, "Load Profile", "JSON Files (*.json);;All Files (*.*)")` · no `remember_key`.
- 793-797 · `show_error` · `Invalid Profile` · `"This file does not appear to be a valid email profile."`
- 801-807 · `show_question` (Yes, No) · `Load Profile?` · `f"Load profile from:\n{os.path.basename(load_path)}\n\nThis will replace your current settings.\nContinue?"`
- 814 · `show_info` · `Profile Loaded` · `"Profile loaded successfully!"`
- 819 · `show_error` · `Load Error` · `f"Invalid JSON file:\n{e}"`
- 821 · `show_error` · `Load Error` · `f"Could not load profile:\n{e}"`
- 849-855 · `show_warning` · `Excel File Not Found` · `f"The Excel file in the profile was not found:\n{excel_path}\n\nPlease load the Excel file manually."` (same title as line 520, different text).
- 872-877 · `show_warning` · `Some Attachments Missing` · `f"{len(static) - len(existing_static)} static attachment(s) were not found and will be skipped."`
- 886-890 · `show_warning` · `Attachment Folder Not Found` · `f"The attachment folder was not found:\n{folder}"`
- 900-919 · `QMessageBox.information` · `About Profiles` · text `"<h3>What is a Profile?</h3><p>A profile saves your email settings to a file that can be:</p><ul><li><b>Shared</b> - Send to colleagues to use the same settings</li><li><b>Reused</b> - Load for recurring email campaigns</li><li><b>Backed up</b> - Keep a copy of your configuration</li></ul><h4>What's saved in a profile:</h4><ul><li>Excel file path and column mappings</li><li>Email subject and body templates</li><li>Static and variable attachment settings</li><li>BCC settings</li></ul><p><i>Note: The actual Excel data and attachments are not stored in the profile - only the paths and settings.</i></p>"` · Profile › Profile Info.

**`ui/tab_excel.py`**
- 369-374 · `show_file_dialog(self, title="Select Excel File", filter=config.EXCEL_FILTER, remember_key="excel")` · filter `Excel Files (*.xlsx *.xlsm);;All Files (*.*)` · button `Browse...`.
- 419 · `show_error` · `Error Loading File` · the error text from `ExcelHandler` (`f"File not found: {file_path}"`, `"File must be .xlsx or .xlsm format"`, `f"Sheet '{sheet_name}' not found"`, `"Invalid Excel file format"`, `"Permission denied - file may be open in another program"`, `f"Error loading file: {e}"`) or `str(e)` from the worker.
- 665 · `show_error` · `Validation Error` · `"Please select an email column first."` · button `Validate Emails`.
- 671-675 · `show_info` · `Validation Complete` · `f"All {len(self._data)} email addresses are valid!"`
- 682-686 · `QMessageBox.warning` · `Email Validation Issues` · `f"Found {len(issues_msg)} issue(s):\n\n" + "\n".join(display_issues)` (first 20 lines, then `f"... and {len(issues_msg) - 20} more issues"`).
- 873 · `show_error` · `Error` · `"No file loaded."` · `_reload_with_offset`. The `Apply` button is disabled without a file, so this needs a direct call.
- 895-900 · `show_save_dialog(self, "Save Excel Template", "Excel Files (*.xlsx)", default_name="email_template.xlsx")` · button `Export Blank Template` · no `remember_key`.
- 973 · `show_info` · `Template Exported` · `f"Template saved to:\n{save_path}"`
- 977 · `show_error` · `Export Error` · `f"Could not export template: {e}"`

**`ui/tab_compose.py`**
- 207 · `show_error` · `Error` · `f"Could not load template '{name}'."` · button `Load`.
- 225 · `show_error` · `Error` · `msg` from `TemplateStorage.save_template` (`"Template name is required"`, `"Template must have subject or body"`, `f"Error saving template: {e}"`) · button `Save`.
- 229-234 · `InputDialog.get_text(self, "Save Template", "Enter template name:", "")` · custom `QDialog` with OK and Cancel · button `Save As...`, and `Save` when the combo shows `-- New Template --`.
- 238-243 · `QMessageBox.question` (Yes, No) · `Overwrite?` · `f"Template '{name}' already exists. Overwrite?"`
- 258 · `show_error` · `Error` · `msg` (save-as failed).
- 266-271 · `QMessageBox.question` (Yes, No) · `Delete Template?` · `f"Are you sure you want to delete '{name}'?"` · button `Delete`.
- 280 · `show_error` · `Error` · `msg` (`"Template not found"`, `f"Error deleting template: {e}"`).
- 450-455 · `show_file_dialog(self, title="Import File", filter="Supported Files (*.docx *.txt *.html *.htm);;Word Documents (*.docx);;Text Files (*.txt);;HTML Files (*.html *.htm);;All Files (*.*)", remember_key="compose_import")` · button `Import File...`.
- 473 · `show_warning` · `Unsupported` · `f"File type '{ext}' is not supported."`
- 478-485 · `QMessageBox.question` (**Yes, No, Cancel**) · `Import Content` · `"How would you like to import this content?\n\nYes = Replace current body\nNo = Append to current body"`
- 499 · `show_error` · `Import Error` · `f"Could not import file:\n{e}"`
- 517-522 · `show_warning` · `Limited Support` · `"python-docx not installed. Install it for better Word support:\npip install python-docx"`

**`ui/tab_attachments.py`**
- 261-263 · `show_folder_dialog(self, "Select Attachments Folder", remember_key="attachments_folder")` · button `Browse...`.
- 279 · `show_error` · `Error` · `f"Cannot access directory: {error}"` from `AttachmentMatcher.set_directory`.
- 323 · `show_error` · `Scan Error` · `error`.
- 359 · `show_info` · `All Matched` · `"All identifiers have matching files!"` (its `View List` button is hidden when nothing is unmatched; needs a direct call).
- 369-373 · `QMessageBox.warning` · `Unmatched Identifiers` · `"Identifiers with NO matching files:\n\n"` + `f"{i}. {identifier}\n"` for the first 100 + `f"\n... and {n} more"`.
- 395 · `show_error` · `Error` · `"No identifiers available. Load Excel data first."` · button `Generate Report`.
- 398-404 · `show_save_dialog(self, "Save Match Report", "Excel Files (*.xlsx)", default_name="match_report.xlsx", remember_key="match_report")`
- 412 · `show_info` · `Report Generated` · `f"Match report saved to:\n{save_path}"`
- 414-419 · `show_error` · `Report Not Saved` · `"Could not save the report.\n\nIf the file is open in Excel, close it and try again."`

**`ui/tab_recipients.py`**
- 161-166 · `show_warning` · `Partial Load` · `f"{len(missing)} saved recipient(s) are not in the current Excel data and were skipped:\n\n{shown}"` where `shown` is `"\n".join(f"• {email}" ...)` for the first 10, then `f"\n… and {len(missing) - 10} more"`.
- 171 · `show_error` · `Error` · `f"Could not load list '{name}'."`
- 192 · `show_error` · `Error` · `"No recipients selected to save."` · button `Save Selection...`.
- 195-200 · `InputDialog.get_text(self, "Save Recipient List", "Enter list name:", "")`
- 204-209 · `QMessageBox.question` (Yes, No) · `Overwrite?` · `f"List '{name}' already exists. Overwrite?"`
- 230 · `show_error` · `Error` · `msg` (`"List name is required"`, `"No recipients selected"`, `f"Error saving list: {e}"`).
- 240-245 · `QMessageBox.question` (Yes, No) · `Delete List?` · `f"Are you sure you want to delete '{name}'?"` · button `Delete`.
- 254 · `show_error` · `Error` · `msg` (`"List not found"`, `f"Error deleting list: {e}"`).

**`ui/tab_send.py`**
- 400-410 · `show_warning` · `New Outlook Detected` · see 1.6 no. 3.
- 513-517 · `QMessageBox.information` · `Recipients Without Attachments` · `"Recipients without attachments:\n\n"` + `f"{i}. {to_str}\n"` for the first 50 + `f"\n... and {n} more"` · button `View List`.
- 522 · `show_error` · `Error` · `"No emails to test."`
- 534 · `show_error` · `Error` · `"No Outlook account selected."`
- 540-548 · `QMessageBox.question` (Yes, No) · `Send Test Email` · `f"This will send the FIRST email to yourself:\n\nTo: {my_email}\nSubject: [TEST] {self._emails[0].subject[:50]}...\n\nContinue?"`
- 576 · `show_info` · `Test Sent` · `f"Test email sent to {recipient}\n\nCheck your inbox!"`
- 580 · `show_error` · `Test Failed` · `f"Could not send test email:\n{message}"`
- 585 · `show_error` · `Error` · `"No emails to send."`
- 592-597 · `QMessageBox.question` (Yes, No) · title `f"Confirm {action.title()}"` = `Confirm Send` or `Confirm Display` · `f"Are you sure you want to {action} {len(self._emails)} emails?"` with `action` = `send` or `display`.
- 672 · `show_error` · `Resume Failed` · `msg` = `No checkpoint found` or `No incomplete session to resume`.
- 682-688 · `show_error` · `Resume Failed` · `"The remaining recipients are not in the current email list.\n\nReload the same Excel file and select the same recipients, then try Resume again."`
- 753 · `show_warning` · `Sending Stopped` · `aborted_reason` = `f"Stopped after {consecutive_failures} consecutive failures — Outlook may be unavailable. Fix the problem, then use Resume to continue."` (`outlook_sender.py:512-516`).
- 757 · `show_info` · `Complete` · `f"Successfully sent {sent} emails!"` (also in display mode).
- 759-765 · `show_warning` · `Complete with Errors` · `f"Sent: {sent}\nFailed: {failed}\n\nUse 'Retry {failed} Failed' to send again to just those recipients."`
- 783 · `show_error` · `Nothing to Retry` · `"No failed recipients found."`
- 816 · `show_error` · `Send Error` · `error`.

**`ui/components/file_list.py`**
- 130-135 · `show_files_dialog(self, title="Select Files to Add", filter=self._file_filter, remember_key="attachment_files")` · button `Add Files...` · filter for the static list is `All Files (*.*)`.
- 198 · `menu.exec_(...)` · right-click menu with `Open File Location`, `Copy Path`, `Remove`.

**`ui/components/recipient_list.py`**
- 333 · `menu.exec_(...)` · right-click menu with `Select All Visible`, `Deselect All Visible`, `Copy Selected Emails`.

**`ui/components/rich_text_editor.py`**
- 343 · `QColorDialog.getColor(Qt.black, self, "Text Color")` · toolbar action `A`.
- 351 · `QColorDialog.getColor(Qt.yellow, self, "Highlight Color")` · toolbar action `H`.
- 526-532 · `QMessageBox.information` · `No Table Found` · `"No table data found in clipboard.\n\nCopy cells from Excel or Google Sheets first,\nthen click 'Paste Table'."` · action `📋 Table`, Ctrl+Shift+V.
- 641-646 · `show_file_dialog(self, title="Select Image", filter="Images (*.png *.jpg *.jpeg *.gif *.bmp);;All Files (*.*)", remember_key="compose_image")` · menu item `From File...`.
- 661-666 and 668-673 · `QMessageBox.information` · `No Image` · `"No image found in clipboard.\n\nCopy an image or take a screenshot first."` · menu item `From Clipboard`.
- 711-715 · `QMessageBox.warning` · `Image Error` · `f"Could not insert image:\n{str(e)}"`
- 220-228 · the `🖼️ Image` button has a menu; a click opens it.

---

## 3. Other calls that can block or escape a test [code unless marked]

| What | Where | Detail |
|---|---|---|
| `subprocess.run` | `core/outlook_sender.py:51-54` | `['tasklist', '/FI', 'IMAGENAME eq olk.exe']`, `capture_output=True, text=True, timeout=5`. Runs on the init worker thread, only when the Outlook connection failed |
| `subprocess.Popen` | `ui/components/file_list.py:208` | `f'explorer /select,"{path}"'` — opens a real Explorer window. Reached from the right-click item `Open File Location` when the file's folder exists |
| `os.startfile`, `webbrowser`, `QDesktopServices` | — | **Not found** in any file |
| Links in the preview | `ui/tab_preview.py:158` | `self.body_browser.setOpenExternalLinks(True)`. [Qt rule, not run] a click on a link in the previewed body makes Qt open it in the default browser or mail program |
| Clipboard, writing | `file_list.py:215-217` (`Copy Path`); `progress_log.py:105-107` (`Copy Log`); `recipient_list.py:357-359` (`Copy Selected Emails`) | `QApplication.clipboard().setText(...)` |
| Clipboard, reading | `rich_text_editor.py:503-504` (`📋 Table`); `653-657` (`From Clipboard`) | [Qt rule, not run] on the real Windows platform this is the PC's own clipboard |
| Drag and drop (receiving only) | `tab_excel.py:91-113`; `file_list.py:63, 140-155`; `rich_text_editor.py:71, 78, 235-274` | An `.xlsx`/`.xlsm` dropped on the Excel tab calls `_load_file`; files dropped on a `FileListWidget` call `add_files` (`MatchedFileListWidget` inherits this); images dropped on the editor are inserted. The app starts no drag. `tests/test_polish.py:55-62` shows how to build a drop event |
| `QApplication.processEvents` loops | — | **None in app code.** Only tests: `tests/conftest.py:34`, `test_compose_debounce.py:45`, `test_persistence.py:61`, `test_recipient_table.py:73` |
| `time.sleep` | `core/outlook_sender.py:533-542` | `_interruptible_sleep(seconds, cancel_check)`: 0.1 s slices on the send worker, between emails, never after the last. `interval` comes from `interval_spin.value()`: a whole number of seconds, **minimum 1** |
| COM | `outlook_sender.py:111, 118, 121` (`initialize`); `149-157` (`_get_fresh_outlook`, called from `_load_accounts` 166, `is_online` 270, `send_email` 303); `tab_send.py:111-112` | On the **GUI thread**: `is_online()` (from `_on_outlook_init_done`) and `refresh_accounts()` (the `Refresh` button, `tab_send.py:418`). On worker threads: `initialize`, `send_email` |
| Outlook windows | `outlook_sender.py:359-361` | `mail.Display()` when `Preview mode (display in Outlook, don't send)` is ticked |
| Registry | `theme_manager.py:85-93`; `outlook_sender.py:61-68` | see 1.7 and 1.5 |
| Temp files outside the data folder | `outlook_sender.py:407` | `tempfile.NamedTemporaryFile(suffix=ext, delete=False)` in the system temp folder for each embedded image, deleted after attaching |
| Files at a path the user picks | `main_window.py:755`; `tab_excel.py:970`; `attachment_matcher.py:462` | profile, blank template, match report |
| `print()` | `main.py:75, 111`; `theme_manager.py:75, 135, 137` | stdout |
| Event loop and exit | `main.py:70` `app.exec_()`; `main.py:118` `sys.exit(main())` | |
| Exception hooks | — | **None.** No `sys.excepthook`, `threading.excepthook` or `qInstallMessageHandler` anywhere |

---

## 4. `closeEvent` in full (`ui/main_window.py:661-689`) [code]

```python
if self.tab_send.is_sending():
    reply = QMessageBox.question(self, "Sending in Progress",
        "Emails are still being sent. Are you sure you want to exit?\n\n"
        "Progress will be saved and can be resumed.",
        QMessageBox.Yes | QMessageBox.No)
    if reply != QMessageBox.Yes:
        event.ignore(); return
self.auto_save_manager.save_now()
self.auto_save_manager.stop()
save_preference('window_geometry', bytes(self.saveGeometry().toBase64()).decode('ascii'))
self.logger.info("Application closing")
event.accept()
```

- **What it asks.** One question, and only when `tab_send._is_sending` is True (set at `tab_send.py:621`, cleared at 721 and 805). A running test email, Excel load, folder scan or Outlook connection does not trigger it.
- **What Yes does during a send.** Nothing to the send: no `_send_worker.cancel()`, no wait, no `checkpoint_manager.suspend_session()`. The worker goes on calling `send_email` and writing the checkpoint after the window has closed.
- **What it saves.**
  1. `save_now()` (`session_manager.py:345-356`) calls `_get_session_state()` and `save_session(state)`. It does **not** consult the pause check, so a snapshot is written even mid-send. Its result is ignored: a failed save shows nothing (`save_session` catches, logs `Error saving session: {e}`, returns False).
  2. Saved keys (`main_window.py:494-507`): `'excel_file_path'`, `'column_mapping'`, `'subject_template'`, `'body_template'`, `'universal_bcc'`, `'static_attachments'`, `'attachment_folder'`, `'attachment_recursive'`, `'enable_static_attachments'`, `'enable_dynamic_attachments'`, `'selected_recipients'`, `'selected_account'`, plus `'_metadata'` = `{'saved_at': <now, ISO>, 'version': config.APP_VERSION}`. Written atomically to `session_manager.session_file` with `indent=2, ensure_ascii=False, default=str`.
  3. `stop()` stops the timer and logs `Auto-save stopped`.
  4. `save_preference('window_geometry', ...)` merges one key into `preferences.json` (`file_utils.py:42-56`; errors swallowed).
- **Which threads it waits for.** None.
- **What it does not do.** No `outlook_sender.close()`, no `excel_handler.close()`, no checkpoint change, no stop of `_change_timer` or `_filter_timer`. `WA_DeleteOnClose` is not set anywhere, so `close()` only hides the window.
- `closeEvent` also runs on a window that was never shown: `tests/test_polish.py:259-264` calls `window.close()` on an unshown window and expects the geometry to be saved.

### 4.1 What a test must handle to end a window cleanly

**Things left alive by a window** [code]:
- `window.auto_save_manager._timer` (180 s, parentless).
- `window.tab_compose._change_timer` and `window.tab_recipients.recipient_list._filter_timer` (single-shot, possibly pending).
- Up to five threads: `window.tab_send._init_worker`, `window.tab_send._send_worker`, `getattr(window.tab_send, '_test_worker', None)`, `window.tab_excel._load_worker`, `window.tab_attachments._scan_worker`. Each is `None` or a `QThread`.
- The three parentless completer popups (1.2).
- Process-wide state that outlives every window: the logger (`utils.logger._logger` and the handlers on `logging.getLogger("AdvancedEmailTool")`, with `app.log` held open), `utils.theme_manager._theme_manager`, the `QApplication` and its style sheet.

**The only way to stop a send** is `SendWorker.cancel()` (`tab_send.py:96-97`). The flag is read before each email (`outlook_sender.py:480`) and every 0.1 s of the pause (538). A worker inside `send_email` cannot be interrupted. A cancelled run ends in `_on_finished` with `cancelled: True`, which shows **no dialog** (745-748).

**(a) "Close the app normally".**
1. Either let the send finish, or have the dialog guard answer `Sending in Progress`.
2. `window.close()`. It returns False if the answer was No.
3. `wait()` on each of the five thread attributes that is not `None`.
4. Process events so the queued end-signals are delivered. Those slots can open dialogs (`Complete` and the others), so the guard must still be active.
5. Only then let go of the window.

**(b) "Restart the app".** Do (a), then build a new `MainWindow()` in the same process with `config` still pointing at the same temporary folder, and repeat `main.py:64-66`: `MainWindow()`, `show()`, `start_background_init()`.
- Without `start_background_init()` the restore question never comes.
- A new window re-reads: `preferences.json` (`window_geometry`), the templates and saved lists (at construction), the session file (in `_check_restore_session`), the checkpoint file (only when the Send tab is entered, `tab_send.py:464`).
- A new `CheckpointManager` starts with `is_active = False`, `completed = []`, `failed = []`, `planned = []`, `session_id = None`. The file is all that survives.
- `retry_btn` is shown only inside `_on_finished` (768-773), so after a restart it stays hidden.
- Unlike a real restart, the logger, the theme manager, the `QApplication` and any patches carry over.

**(c) "Kill the app" (no `closeEvent`).** The app has no such path; the test has to drop the window without `close()`.
- A kill must not run `save_now()` or the geometry save, so the session and preferences on disk stay as they were.
- The auto-save timer can be stopped with `window.auto_save_manager._timer.stop()` (stops only; saves nothing).
- A running `SendWorker` cannot be killed. Its `progress_callback` writes the checkpoint on the worker thread, independently of signals, and returns early only when `checkpoint_manager.is_active` is False (`checkpoint.py:114-115, 131-132`). If its `finished` signal still reaches `_on_finished`, the non-cancelled branch **writes `status: 'completed'` into the checkpoint file** (`tab_send.py:733`; `checkpoint.py:195-201`).
- So "the disk as it was at the kill" has to be captured at that moment (the pretend Outlook can hold the worker at a chosen email), before the worker is cancelled and waited for.
- [Qt rule, not run] `deleteLater()` or `sip.delete()` destroys a widget without sending a close event.

**Thread lifetime warning for (a), (b) and (c).** [Qt rule, not run] A `QThread` object destroyed while its thread still runs makes Qt abort the whole process with `QThread: Destroyed while thread is still running`. The workers have no Qt parent and are held only by attributes on the tabs, so:
- every worker must be waited for before the window is released;
- anything that overwrites `tab_send._send_worker` while a send runs (a second `_launch_send`, the G43 situation) drops the last reference to a running thread. A test that records that behaviour should hold its own reference to the first worker.

---

## 5. From empty to "eight clients loaded, mapped, composed, folder scanned, all ticked, Send tab open with emails ready"

Widget attribute names are exact. No step below opens a dialog when driven through the window's own methods and when it succeeds; the click route opens the file dialogs noted.

| # | Step | Own method (no dialog) | Click route (dialog) | Wait for |
|---|---|---|---|---|
| 0 | Build | `window = MainWindow()`; optionally `window.show()` | — | nothing |
| 1 | Load the workbook | `window.tab_excel._load_file(path)` (what Browse does after the dialog, `tab_excel.py:379-387`), or `window.tab_excel.load_file_path(path, on_loaded=None)` (980-1004; returns False with no dialog if the file is missing) | `window.tab_excel.browse_btn` → `Select Excel File` dialog; a pick also writes `last_dir/excel` to preferences | **`ExcelLoadWorker`**: process events until `len(window.tab_excel.get_data()) == 8` and `window.tab_excel.browse_btn.isEnabled()` (idiom in `tests/test_tab_excel_async_load.py:46-49`), then `window.tab_excel._load_worker.wait()`. Failure shows `Error Loading File` |
| 2 | Map the columns | `window.tab_excel.set_column_mapping({'to': ..., 'cc': ..., 'bcc': ..., 'identifier': ..., 'identifier2': ..., 'identifier_logic': 'OR' or 'AND'})` (781-791 → `_restore_column_mapping` 717-757; one `mapping_changed`) | set `to_combo`, `cc_combo`, `bcc_combo`, `identifier_combo`, `identifier2_combo`, `logic_or_radio`, `logic_and_radio`; each change emits `mapping_changed` | nothing (synchronous) |
| 3 | Compose | `window.tab_compose.set_universal_bcc(text)` **first**, then `set_subject_template(text)` and `set_body_template(html)` (409-419) | type into `subject_input`, `body_editor.editor`, `universal_bcc_input` | **the 300 ms debounce**: process events until `window.email_builder.subject_template == text` (`tests/test_compose_debounce.py:88-93`), or call `window.tab_compose.flush_pending_changes()` (319-328). Entering Preview or Send also flushes |
| 4a | One file for everyone | `window.tab_attachments.set_static_attachments([path])` (498-500) | `window.tab_attachments.static_file_list.add_btn` → `Select Files to Add` dialog | nothing |
| 4b | Client folder | `window.tab_attachments.set_folder(folder, recursive=False)` (531-554; returns False with no dialog if missing or unreadable) | `window.tab_attachments.browse_btn` → `Select Attachments Folder` dialog (also writes a preference) | **`ScanWorker`**: process events until `window.tab_attachments.scan_status_label.text()` starts with `Found ` (full text `f"{message}. Use 'Rescan' to refresh."`, message `f"Found {n} files ({size})"`), then `_scan_worker.wait()` |
| 5 | All ticked | nothing needed: loading ticks everyone (`tab_recipients.set_data` → `select_all()`, 292-296). Explicit: `window.tab_recipients.recipient_list.select_all()` or `window.tab_recipients.set_selected_indices(list(range(8)))` | `window.tab_recipients.select_all_btn`; one row: `window.tab_recipients.recipient_list.table.item(row, 0).setCheckState(Qt.Checked)` | nothing. Result: `summary_label` = `8 of 8 recipients selected` |
| 6 | Open the Send tab | `window.tab_widget.setCurrentIndex(5)` → `_on_tab_changed(5)` → `_update_send_tab()` (473-488) | `Next >` on each tab (`nav_bar.next_btn`; on Preview `tab_nav_bar.next_btn`), or Ctrl+6 | nothing. Result: `window.tab_send._emails` holds 8 `Email` objects; `status_label` = `Ready: 8 emails to send`; `summary_recipients` = `Recipients: 8` |

### 5.1 What each step sets off [code]

**Step 1** (`tab_excel.py:413-489`). `_on_load_finished` → `_update_ui_after_load` → `_load_sheet_data`:
1. `_populate_column_combos()` auto-detects the columns and emits **`mapping_changed` first**. `MainWindow._on_mapping_changed` (350-389) then sets the builder's mapping, calls `tab_attachments.set_identifiers(...)` and `tab_recipients.set_data(..., preserve_selection=True)`.
2. `_populate_preview_table()`.
3. `data_loaded.emit(columns, data)` → `MainWindow._on_data_loaded` (331-348): `tab_compose.set_available_columns`, `tab_recipients.set_data` (ticks everyone), status bar `Loaded 8 rows from Excel`, tab titles gain ` ✓`.

- `row_count_label` shows `8 rows`; while loading it shows `f"Loading {basename}…"`.
- **Which sheet:** the workbook's **active** sheet (`excel_handler.py:114`). `sheet_combo` is filled with all sheet names and left on index 0. A workbook whose active sheet is not the first shows one name and loads the other.
- **Auto-detection** (520-546) matches by **substring** on lower-cased names, first pattern that hits any column wins.
  - To: `['email', 'e-mail', 'mail', 'to', 'recipient']`. With no hit, the first column stays selected (`to_combo` has no `-- None --`).
  - Identifier 1: `['identifier', 'id', 'code', 'pan', 'gstin', 'client']`. `id` also matches names such as `Paid` or `Valid`; `pan` matches `Company`.
  - CC, BCC and Identifier 2 are never auto-detected (they start at `-- None --`).

**Step 2.** `_on_mapping_changed` passes identifiers to the Attachments tab only when Identifier 1 or 2 is set (366-378). With both `None`, that tab keeps its old identifier list. A falsy `'to'` leaves the To combo unchanged (724-728).

**Step 3.**
- **`universal_bcc_input` has no change signal** (`tab_compose.py:157-159`). The builder's BCC is set only inside `_on_template_changed` (`main_window.py:397-399`), which runs only after a subject or body change. `_sync_compose_state` (447-452) does not set it. A BCC typed after the last subject or body edit never reaches the emails.
- The stored body is `QTextEdit.toHtml()` (`rich_text_editor.py:441-448`): Qt's full HTML document, not the string passed in.
- `get_embedded_images()` gives each image a new random `cid` (`f"image_{uuid.uuid4().hex[:8]}"`, 760) on every entry to Preview or Send.

**Step 4b.** `_on_scan_finished` (302-315) updates the match statistics and emits `attachments_changed` → `MainWindow._on_attachments_changed` (406-419). **That is the only place the builder receives the matcher** (`set_attachment_matcher`), the static list and the two tick boxes. The scan replaces `matcher.file_index` on the worker thread, so wait for it before the next step.

**Step 6.** `_update_send_tab`: `_sync_compose_state()`; `emails = [email_builder.build_email(data[idx], idx) for idx in selected if idx < len(data)]`; `tab_send.set_email_builder`; `tab_send.set_emails(emails)` (450-470), which then reads the checkpoint file. If its status is `in_progress`, `resume_btn` becomes visible and the log gets `⚠ Found incomplete session: {completed_count}/{total_recipients} sent`.
- **The emails are built only here.** `setCurrentIndex(5)` when the tab is already current emits nothing. Call `window._update_send_tab()` directly (as `tests/test_compose_debounce.py:98, 106` do) or leave the tab and come back.

### 5.2 To go on and send [code]

- **Outlook "connected".** `start_btn` is disabled at construction (187) and enabled only by a successful `_on_outlook_init_done` (391), or unconditionally after any run ends (736, 807). Use `window.start_background_init()` or `window.tab_send.start_outlook_init()` with a pretend Outlook (section 6), then wait for `window.tab_send.start_btn.isEnabled()` (`tests/test_tab_send_startup.py:70`) and `_init_worker.wait()`.
- `test_btn` and `resume_btn` are not tied to the connection.
- `_start_sending()` does not check the connection. Called directly without one, every email returns `(False, "Outlook not initialized")` and the run stops after three with `Sending Stopped`.
- **Start.** `window.tab_send.start_btn.click()` → **dialog** `Confirm Send` → `outlook_sender.select_account(account_combo.currentData())` if there is one → `checkpoint_manager.start_session([row numbers], sending_account=account_email or "")` → `_launch_send`. The log is cleared; `ℹ Starting: Sending emails`; summary `Progress: 0/8 (0%)`.
- **Wait for:** `not window.tab_send.is_sending()` and `window.tab_send._send_worker.wait()`.
- **The end dialog comes from inside `_on_finished`** (`Complete` / `Complete with Errors` / `Sending Stopped`, lines 753-765). It appears **after** `_is_sending` is already False (721) and **before** the retry button is updated (768-773) and before `send_completed` is emitted (775).
- `send_started` (emitted at 637) and `send_completed(dict)` (775) are connected to nothing in the app and are free for a test to listen to. `send_completed` is not emitted when the run ends through `_on_error`.
- **Time.** Eight emails take at least 7 seconds of real waiting (7 pauses of at least 1 s).
- **Other buttons:** `cancel_btn` (`⬛ Cancel`, no dialog), `resume_btn` (`Resume Previous`), `retry_btn` (`f"↻ Retry {n} Failed"`), `test_btn` (`📧 Send Test Email First`, dialog `Send Test Email`), `preview_check`, `interval_spin`, `account_combo`, `refresh_accounts_btn` (`Refresh`), `view_warnings_btn` (`View List`).

---

## 6. How `main.py` starts the app, and what a practice-window launcher must do

### 6.1 `main.py` step by step [code]

1. 15-17: its own folder is put first on `sys.path`.
2. 27-28: `QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)` and `QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)`, **before** the application object exists.
3. 31: `app = QApplication(sys.argv)`. Nothing else is set: no application name, style, font or icon.
4. 35-36: `import config`; `config.ensure_directories()`.
5. 39-41: `from utils import setup_logger`; `logger = setup_logger()`; logs `Starting Advanced Email Tool v1.8.0`.
6. 44-47: `ThemeManager(app)`; `set_theme_manager(theme_manager)`; `theme_manager.initialize()` (`theme_manager.py:139-148`). It reads `theme` from `preferences.json` (default `system`); for `system` it reads the registry; it applies `resources/style.qss` or `resources/style_dark.qss` with `app.setStyleSheet(...)`. The style-sheet paths come from the location of `utils/theme_manager.py` (line 34), not from `config`.
7. 50-57: `_check_dependencies()` (91-114) imports `PyQt5.QtWidgets`, `openpyxl` and, on Windows, **`win32com.client`**. On failure: prints `Missing dependency: {name}`, shows `Missing Dependencies`, returns 1.
8. 62-66: `from ui.main_window import MainWindow`; `window = MainWindow()`; `window.show()`; `window.start_background_init()`.
9. 68-70: logs `Application startup complete`; `return app.exec_()`.
10. 72-88: any exception → print, log at critical, `Startup Error` box, return 1.
11. No exception hook of any kind.

### 6.2 (a) Data folder pointed at a temporary folder before anything is imported

- `config.py` has **no environment variable and no argument** for the data folder. `USER_DATA_DIR = APP_DIR / ".app_data"` with `APP_DIR` taken from the location of `config.py` (21, 24).
- Importing `config` has no side effect: it only defines names and `ensure_directories()`.
- **Seam:** put the project root first on `sys.path`, `import config`, and rebind **all seven** module names before importing or building anything else:
  `config.USER_DATA_DIR`, `config.TEMPLATES_DIR`, `config.SESSIONS_DIR`, `config.LOGS_DIR`, `config.RECIPIENT_LISTS_DIR`, `config.CHECKPOINTS_DIR`, `config.PREFERENCES_FILE`.
  Each was computed once at import (24, 27-31, 109); changing `USER_DATA_DIR` alone moves nothing else.
- **Why this works:** every reader goes through `config.<NAME>` at call time. No module uses `from config import ...` (grep), and none reads these at import time.
- **It must happen before:**
  - the first `get_logger()` or `setup_logger()` — the log file path is fixed then, once per process (`logger.py:35-36, 59-65`);
  - each object that copies a path in its constructor: `SessionManager.session_file` (`session_manager.py:36`), `CheckpointManager.checkpoints_dir` and `.checkpoint_file` (`checkpoint.py:36-37`), `TemplateStorage.templates_dir` (`template_storage.py:32`), `RecipientListStorage.lists_dir` (`recipient_lists.py:32`).
- Read at each call, so they follow the rebinding at any time: `config.ensure_directories()` (34-38), `load_preference` / `save_preference` (`file_utils.py:36, 47, 54`), `ThemeManager.load_preference` / `save_preference` (`theme_manager.py:49-50, 66-72`).
- **Zero-patch alternative:** run from a temporary copy of the tracked files; `.app_data` is then created inside that copy.
- A launcher under `tests/manual/` has to add the project root to `sys.path` itself (`main.py` does it only for its own folder; `tests/conftest.py:9` does it for the tests).

### 6.3 (b) A pretend Outlook in place of the real one

The only places that reach Outlook [code]: `pythoncom.CoInitialize` (`outlook_sender.py:111, 151`; `tab_send.py:112`), `win32com.client.gencache.EnsureDispatch("Outlook.Application")` and `win32com.client.Dispatch(...)` (`outlook_sender.py:118, 121, 154, 157`). All three modules are imported inside functions, never at module import (107-108, 149-150; `tab_send.py:111`).

| Seam | What to patch | Effect |
|---|---|---|
| **1. Stand-in modules** | Before anything else, put pretend `pythoncom` (with `CoInitialize()`), `win32com` and `win32com.client` (with `gencache.EnsureDispatch(name)` and `Dispatch(name)` returning a pretend application) into `sys.modules` | Every path gets the pretend, including `main._check_dependencies` and `OutlookInitWorker.run`. All of `OutlookSender` (`initialize`, `_load_accounts`, `is_online`, `send_email`, `_process_embedded_images`, `send_emails_batch`) runs unchanged |
| **2. Two class patches** | `OutlookSender._get_fresh_outlook` (143-157) **and** `OutlookSender.initialize` (99-141) | Patching `_get_fresh_outlook` alone is **not enough**: `initialize` dispatches directly at line 118. The replacement `initialize` must set `_initialized = True`, fill `accounts` with `OutlookAccount(name, email, account_type, index)` and set `selected_account`. Existing idioms: `tests/test_tab_send_startup.py:24-38`, `tests/test_outlook_sender_attachments.py:56-58` |
| **3. Swap the object** | `window.tab_send.outlook_sender`, right after `MainWindow()` and before `start_background_init()` | Works because every use is `self.outlook_sender` at call time (`tab_send.py:372, 381, 414, 418, 425, 437, 529, 532, 565, 605, 641, 693, 789`). A subclass of `OutlookSender` overriding only `initialize` and `_get_fresh_outlook` keeps the real batch loop |

**What the pretend application must offer** (everything the code touches):
- `app.GetNamespace("MAPI")` → an object with `.Accounts` (`.Count`; `.Item(i)`, 1-based, giving `.DisplayName`, `.SmtpAddress`, `.AccountType`) and `.Offline` (bool).
- `app.CreateItem(0)` → a mail object with settable `.To`, `.CC`, `.BCC`, `.Subject`, `.HTMLBody`; `.Attachments.Add(path)` returning an object with `.PropertyAccessor.SetProperty(tag, value)`; `.Send()`; `.Display()`; and `._oleobj_.Invoke(64209, 0, 8, 0, account)` (the chosen sending account, 310-318). Without `_oleobj_` the code only logs `Could not set sender account: {e}`.

**`detect_new_outlook`** is bound in two places: `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook` (`tab_send.py:20`; the worker calls the second, line 124). Patch both (`tests/test_tab_send_startup.py:39-41`). It runs only when the connection fails.

**The existing "raise ImportError" stand-ins** (RESUME_CONTEXT lesson 14: `win32com/__init__.py` and `pythoncom.py` at the root, each raising ImportError) by reading give: `initialize()` → `(False, "Failed to connect to Outlook: {e}")`; `send_email` → `(False, f"Error: {e}")`; `is_online()` → `(False, f"Error checking status: {e}")`; `main._check_dependencies()` → False → `Missing Dependencies` box. Because the connection then always fails, **`tasklist` and the registry read do run** unless `detect_new_outlook` is patched.

### 6.4 (c) A title that says it is the practice window

- The title is set once, at `main_window.py:68`, and never again (grep `setWindowTitle`: only that line and three dialog classes).
- **Seam:** `window.setWindowTitle("...")` after `MainWindow()`.
- Rebinding `config.APP_NAME` before construction also changes the title, but it changes the About box (653-654) and the start-up log line (`main.py:41`) as well.
- `config.APP_VERSION` is written into session, profile and template files (`session_manager.py:57`; `main_window.py:706`; `template_storage.py:100`).

### 6.5 (d) The two switches

**One client's email fails.** The decision point per email is `OutlookSender.send_email` (280-368), called from `send_emails_batch` (489) and from `TestSendWorker.run` (`tab_send.py:143`).
- Pretend mail's `Send()` raises → the real `send_email` catches at 366-368, logs `Error sending email: {e}` with the traceback, returns `(False, friendly_send_error(e))`. That is `f"Error: {raw_error}"` unless the text matches one of the patterns at 27-36 (`-2147467260`, `operation aborted`, `rpc server`, `server unavailable`, `-2147023174`, `not registered`, `invalid class string`, `unknown recipient`, `address is not valid`).
- Pretend `Attachments.Add(path)` raises → `(False, "Not sent - could not attach: " + ", ".join(names) + " (file may be open, moved, or renamed)")`.
- Or wrap `OutlookSender.send_email` and return `(False, text)` for the chosen `email.to` or `email.row_index`.
- The pretend mail knows the client from `.To` (addresses joined with `"; "`).
- The switch is read on the send worker's thread.
- Three failures in a row stop the run: `OutlookSender.MAX_CONSECUTIVE_FAILURES = 3` (438).

**A save of progress fails.** The save is `CheckpointManager._save_checkpoint` (`checkpoint.py:160-167`): `write_json_atomic(self.checkpoint_file, data, indent=2)` inside `try/except Exception`, which only logs `Error saving checkpoint: {e}`.
- **Seam:** `utils.file_utils.write_json_atomic` (`file_utils.py:16-29`). Every caller looks the name up at call time (`checkpoint.py:163`, `session_manager.py:62`, `recipient_lists.py:108`, and `save_preference` at `file_utils.py:54`), so a wrapper on the module attribute takes effect. To hit only the progress file, the wrapper should raise only when its `path` equals `window.tab_send.checkpoint_manager.checkpoint_file`; otherwise session, saved-list and preference saves fail too.
- Replacing `checkpoint_manager._save_checkpoint` itself would skip today's catch-and-log code.
- **Who calls it:** `start_session` (101, GUI thread), `_update_checkpoint` (155, send worker thread, after every email), `complete_session` (201, GUI thread).
- **Today's effect, by reading:** the error is logged, `_checkpoint_cache` is not updated, the run continues, the window shows nothing.

**Where a launcher can put its switches without touching an app file:** `window.status_bar` (a `QStatusBar`, `main_window.py:241-243`), or a separate small window.

### 6.6 What the launcher has to repeat from `main.py`

The two high-DPI attributes before `QApplication`; `config.ensure_directories()`; `setup_logger()`; `ThemeManager(app)` + `set_theme_manager(...)` + `initialize()` (without it the window has no style sheet and looks different from the real app); `MainWindow()`; `show()`; `start_background_init()`; `app.exec_()`.

It cannot simply call `main.main()` with the ImportError stand-ins, because `_check_dependencies` would stop it. With stand-in modules that import cleanly (seam 1), `main.main()` passes that check.

In a practice window the file dialogs are real and write wherever the author points them; `Open File Location` opens a real Explorer window.

---

## 7. Building the window under the off-screen platform

- `tests/conftest.py:12` sets `os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")` before Qt is imported. It is `setdefault`: a value already in the environment wins.
- Two existing fixtures build the real `MainWindow()` this way, without `show()`: `tests/test_polish.py:229-244` and `tests/test_compose_debounce.py:63-77`. RESUME_CONTEXT.md:186-191 records that the 82 tests pass. That is the evidence that the window can be built off-screen; I did not run it.
- No code in the app asks about screens (`QScreen`, `availableGeometry`, `primaryScreen`, `desktop()`: not found). The window just calls `resize(1100, 750)` and `restoreGeometry(...)`.

**Things that differ off-screen:**

| Area | Fact | Kind |
|---|---|---|
| Fonts | `QFont("Consolas", 9).exactMatch()` picks Consolas or Courier New (`progress_log.py:91-93`). The editor asks for `Segoe UI` 11 (`rich_text_editor.py:69`); `QFontComboBox` lists whatever the platform offers (117-118) | [code] |
| Fonts | On Windows the off-screen platform does not see the installed Windows fonts, so `exactMatch()` is False, text sizes differ, and Qt may print `QFontDatabase: Cannot find font directory ...` | [Qt rule, not run] |
| Body HTML | `get_body_template()` is `toHtml()`, which writes the editor's font into the document. The real app applies a style sheet whose first rule is `QWidget { font-family: "Segoe UI", Arial, sans-serif; font-size: 10pt; color: #333333; }` (`resources/style.qss:7-11`; the same family and size in `style_dark.qss:8-9`). A window built in a test has no style sheet. The exact `body_html` can therefore differ between test and real app, and between platforms. Measure before freezing an expected body | [code] for the two inputs; [Qt rule, not run] for the effect |
| Theme | The registry read happens the same on any Qt platform, but only when a `ThemeManager` exists. In tests none exists: no style sheet, no theme item ticked, light colours in `tab_excel` | [code] |
| Visibility | On a window that was never shown, `isVisible()` is False for every child. Today's tests use `not widget.isHidden()` (`tests/test_send_ux.py:87`, `tests/test_tab_send_resume.py:49`). `retry_btn`, `resume_btn`, `warning_frame`, `unmatched_frame`, both progress bars and Preview's custom-format inputs are switched with `setVisible` | [code] |
| Modal dialogs and menus | Still block forever off-screen; nobody can answer them (comment at `tests/test_tab_send_resume.py:21`) | [code] comment; [Qt rule, not run] |
| Window geometry | `saveGeometry()` bytes differ per platform. Today's test checks only that the key `window_geometry` exists (`tests/test_polish.py:259-264`) | [Qt rule, not run] |
| Clipboard, focus, key shortcuts | Off-screen the clipboard is private to the process; focus changes and key shortcuts need a shown, active window | [Qt rule, not run] |
| High-DPI | The `qapp` fixture creates `QApplication([])` without the two attributes `main.py` sets (`tests/conftest.py:17-23`) | [code] |

The practice window and any picture of a screen for the author need the real Windows platform, with `QT_QPA_PLATFORM` not set to `offscreen`.

---

## How tests build windows today (summary) [code]

- `tests/conftest.py`: project root onto `sys.path` (9); off-screen by `setdefault` (12); `qapp`, session-wide, `QApplication.instance() or QApplication([])`, never quit (17-23); `wait_until(condition, timeout_ms=5000, message="condition")`, a loop of `qapp.processEvents()` and `time.sleep(0.01)` ending in `pytest.fail` (26-40).
- No `pytest.ini`, `pyproject.toml`, `setup.cfg` or `tox.ini` is tracked. `requirements.txt` lists only `PyQt5>=5.15.0`, `openpyxl>=3.1.0`, `pywin32>=306`, `python-docx>=1.1.0` (no pytest, no pytest-qt).
- Idioms in use:
  - patch `OutlookSender.initialize` on the class to `(False, "disabled in tests")`;
  - patch `show_info` / `show_warning` / `show_error` in the tab's own module;
  - replace a module's `QMessageBox` with a small fake class (`tests/test_tab_send_test_email.py:48-66`);
  - patch `InputDialog.get_text`;
  - re-point `checkpoint_manager.checkpoints_dir` / `.checkpoint_file`, `session_manager.session_file`, `list_storage.lists_dir`, `config.PREFERENCES_FILE` at `tmp_path`;
  - call private slots directly (`_on_finished`, `_resume_sending`, `_retry_failed`, `_send_test_email`, `_cancel_sending`, `_load_file`, `_update_send_tab`, `_on_data_loaded`);
  - `worker.wait(5000)`.
- No test today calls `start_background_init()`, `show()` or `_start_sending()`, or runs a real `SendWorker`.
- No fixture waits for threads or deletes the window; the two window fixtures only call `win.auto_save_manager.stop()`.
- **Today's leaks into the real data folder:**
  - `tests/test_polish.py:229-244` redirects the session file, the checkpoint and the preferences, but not the templates folder, the recipient-lists folder or the log.
  - `tests/test_compose_debounce.py:63-77` redirects only the checkpoint: its window reads the real `preferences.json` and holds the real session path.
  - Every `get_logger()` creates the six real folders and writes the real `app.log`.

---

## Traps for the test writer

1. **An unanswered dialog hangs the run, and many arrive later.** `_on_finished`, `_on_error`, `_on_test_send_done`, `_on_load_finished`, `_on_outlook_init_done` and `_on_scan_error` open their dialogs from a queued signal, during some later `processEvents()`. Easy ones to miss in a guard: `QMessageBox.about`, `QColorDialog.getColor`, `QDialog.exec_`, both `QMenu.exec_` calls, the `🖼️ Image` button's menu.
2. **A guard that raises inside the fake dialog may kill the run instead of failing the test.** [Qt rule, not run] PyQt5 (5.5 and later) aborts the process on an unhandled Python error inside a slot when no `sys.excepthook` is installed, and the app installs none. `tests/test_send_ux.py:66-69` and `tests/test_polish.py:192-196` use that raising pattern today. Safer: record the dialog, return an answer, fail the test afterwards. The same applies to any error in a slot, e.g. `_check_restore_session` when `get_session_info()` returns `None` (`main_window.py:572-575`).
3. **Patch where the name is used.** `from ui.components.dialogs import show_error` binds the name in each tab module; `detect_new_outlook` lives in both `core.outlook_sender` and `ui.tab_send`.
4. **Real Outlook is one missed patch away.** `initialize()` dispatches directly (line 118), so patching `_get_fresh_outlook` alone is not enough. `is_online()` and the `Refresh` button use COM on the GUI thread. [Qt rule, not run] `EnsureDispatch` starts Outlook if it is closed.
5. **A failed connection runs `tasklist` and reads the registry**, and shows `New Outlook Detected` if the PC has `olk.exe` running or `UseNewOutlook` = 1. The result then depends on the PC.
6. **The data folder is seven separate names**, copied into objects when they are built.
7. **The logger is one per process and keeps its first file.** A per-test temporary folder does not move the log; the open `app.log` handle can stop Windows deleting that folder. Setting `utils.logger._logger = None` without removing the handlers hits the early return at `logger.py:46-47`: `_logger` stays `None`, every later `get_logger()` re-runs `config.ensure_directories()`, and the old handlers keep the old file.
8. **Never let go of a window or overwrite a worker while a thread runs** (4.1, thread lifetime warning). A send-during-a-send test needs its own reference to the first worker.
9. **`SendWorker.finished` and `ScanWorker.finished` are the app's own signals**, emitted before the thread has ended; use `wait()` or `isFinished()`. A run that ends through `error` never emits `finished` or `send_completed`.
10. **`worker.wait()` does not update the window**; keep processing events.
11. **Sending is slow by design.** The pause is at least 1 s, so eight emails need 7 s or more. `core.outlook_sender.time` is the global `time` module: patching `time.sleep` through it also changes the `time.sleep(0.01)` in `wait_until`. The narrow seam is the static method `OutlookSender._interruptible_sleep` (533-542).
12. **Texts that depend on the clock.**
    - Progress-log lines start with `[HH:MM:SS]`.
    - `status_label` during a run is `f"Sending: {current}/{total}{suffix}"` with an ETA from `time.monotonic()` (`tab_send.py:713-716`; `format_eta` at 23-31).
    - The restore question's `{time_ago}`.
    - `_metadata.saved_at`.
    - The checkpoint `session_id` is `%Y%m%d_%H%M%S` (`checkpoint.py:55`): two runs started in the same second share an id.
13. **Timers.** Compose 300 ms, recipient search 250 ms, focus-out 100 ms, brace 10 ms. The 180 s auto-save is real: in a long run or a practice window it writes the session file (skipped while sending).
14. **Emails are built only on entering the Send tab.** `setCurrentIndex(5)` on the current tab does nothing.
15. **A Universal BCC typed last is not applied** (`tab_compose.py:157-159`; `main_window.py:397-399, 447-452`).
16. **The body is Qt's `toHtml()`**, dependent on font, style sheet and platform; embedded-image `cid` values are random each time.
17. **Column auto-detection is by substring** (`to`, `mail`, `id`, `pan`, `code`, `client`). CC and BCC are never auto-mapped. Name the made-up columns with this in mind, or set the mapping explicitly.
18. **The active sheet is loaded while the combo shows the first sheet.** Make the data sheet both first and active.
19. **A second Excel load while one runs is dropped silently**, yet `load_file_path` returns True and its `on_loaded` never runs (`tab_excel.py:398-399, 1003-1004`).
20. **Buttons share their text.** `Browse...` (Excel, Attachments), `Refresh` (Excel, Send), `Load` and `Delete` (Compose, Recipients), `Insert` (twice on Compose), `View List` (Attachments, Send), and two `Select All` on the Recipients tab (`tab_recipients.select_all_btn`, `tab_recipients.recipient_list.select_all_btn`). Find widgets by attribute name.
21. **Left and Right arrows are window-wide shortcuts** (`main_window.py:261-265`).
22. **`isVisible()` is False on an unshown window**; use `isHidden()` or show the window.
23. **Closing during a send asks, and Yes does not stop the send.** `save_now()` on close ignores the pause and ignores a failed save.
24. **The restore question and the Outlook connection are not part of the constructor.** A "restart" must call `start_background_init()`.
25. **A second `MainWindow` in the same process is not a clean restart**: the logger, the theme manager, the `QApplication` and patches carry over; the in-memory checkpoint record and the Retry button do not.
26. **Clipboard and Explorer are real on the Windows platform** (`Copy Log`, `Copy Path`, `Copy Selected Emails`, `Open File Location`); a preview link opens the browser.
27. **A successful pick in a patched file dialog writes `last_dir/...` into `preferences.json`.**
28. **`QT_QPA_PLATFORM` is set with `setdefault`**; an existing value on the PC wins.
29. **Three extra top-level windows exist per main window** (the completer popups); a "no windows left" check must expect them.
30. **Importing the app writes `__pycache__` into the project folder** unless Python runs with `-B` (git-ignored, but it is a write next to the code).

**Files this report relies on** (all under `C:\Apps-dev\advanced_email_tool\`): `main.py`, `config.py`, `ui\main_window.py`, `ui\tab_excel.py`, `ui\tab_compose.py`, `ui\tab_attachments.py`, `ui\tab_recipients.py`, `ui\tab_preview.py`, `ui\tab_send.py`, `ui\components\dialogs.py`, `ui\components\file_list.py`, `ui\components\progress_log.py`, `ui\components\recipient_list.py`, `ui\components\rich_text_editor.py`, `ui\components\tab_navigation.py`, `ui\components\variable_completer.py`, `core\outlook_sender.py`, `core\email_builder.py`, `core\excel_handler.py`, `core\attachment_matcher.py`, `data\session_manager.py`, `data\checkpoint.py`, `data\template_storage.py`, `data\recipient_lists.py`, `utils\logger.py`, `utils\theme_manager.py`, `utils\file_utils.py`, `resources\style.qss`, `tests\conftest.py`, `tests\test_polish.py`, `tests\test_compose_debounce.py`, `tests\test_tab_send_startup.py`, `tests\test_tab_send_resume.py`, `tests\test_send_ux.py`, `tests\test_tab_send_test_email.py`, `tests\test_tab_excel_async_load.py`, `tests\test_recipient_lists.py`, `tests\test_outlook_sender_attachments.py`, `.build-docs\BUILD_PLAN.md` (lines 117-186), `.build-docs\RESUME_CONTEXT.md` (lines 151-201).
