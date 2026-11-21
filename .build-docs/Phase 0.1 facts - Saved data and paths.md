# Phase 0.1 facts — Saved data and paths

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was re-checked against the code, line by line, by a second reader: the re-check is at the end of this file under "Re-check by a second reader", and where the two differ the re-check is right.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# Fact report: where Advanced Email Tool 1.8.0 keeps its data, and how a test fence can redirect all of it

Read-only. Nothing was run, edited or created. No `.app_data` folder was opened. All paths are relative to `C:\Apps-dev\advanced_email_tool`.

**State of the copy when read:** branch `record-of-a-run`, HEAD `104d267`. The root holds no `.app_data`, no `pytest.ini`, no `__pycache__`, no `.pytest_cache`. There is no `tests/__init__.py` and no root `__init__.py`. `tests/` holds `conftest.py` and 19 test files. Two documents have uncommitted edits (`.build-docs/BUILD_PLAN.md`, `.build-docs/DECISIONS_LOG.md`).

**Where a statement comes from library knowledge and not from this code, it is marked "(library behaviour, not verified here)".**

---

## 1. Path constants in `config.py`, and who binds them when

### 1.1 The constants

| Name | Value expression (exact) | Line | Computed |
|---|---|---|---|
| `APP_DIR` | `Path(os.path.dirname(os.path.abspath(__file__)))` | config.py:21 | once, at import of `config` |
| `USER_DATA_DIR` | `APP_DIR / ".app_data"` | config.py:24 | once, at import |
| `TEMPLATES_DIR` | `USER_DATA_DIR / "templates"` | config.py:27 | once, at import |
| `SESSIONS_DIR` | `USER_DATA_DIR / "sessions"` | config.py:28 | once, at import |
| `LOGS_DIR` | `USER_DATA_DIR / "logs"` | config.py:29 | once, at import |
| `RECIPIENT_LISTS_DIR` | `USER_DATA_DIR / "recipient_lists"` | config.py:30 | once, at import |
| `CHECKPOINTS_DIR` | `USER_DATA_DIR / "checkpoints"` | config.py:31 | once, at import |
| `PREFERENCES_FILE` | `USER_DATA_DIR / "preferences.json"` | config.py:109 | once, at import |

File-name constants (plain strings, no path in them):

- `SESSION_FILE = "current_session.json"` (config.py:59)
- `LOG_FILE_NAME = "app.log"` (config.py:130)
- `CHECKPOINT_FILE = "send_checkpoint.json"` (config.py:139)

Related settings:

- `AUTO_SAVE_INTERVAL = 180` (config.py:56)
- `SEND_INTERVAL = 1.5` (config.py:44)
- `LOG_FORMAT = "%(asctime)s - %(name)s - %(levelname)s - %(message)s"` (config.py:131)
- `LOG_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"` (config.py:132)
- `LOG_MAX_BYTES = 5 * 1024 * 1024` (config.py:133)
- `LOG_BACKUP_COUNT = 3` (config.py:134)
- `APP_VERSION = "1.8.0"` (config.py:14)

`ensure_directories()` (config.py:34-38) has this body:

`for directory in [USER_DATA_DIR, TEMPLATES_DIR, SESSIONS_DIR, LOGS_DIR, RECIPIENT_LISTS_DIR, CHECKPOINTS_DIR]: directory.mkdir(parents=True, exist_ok=True)`

- It looks up the six names in `config`'s globals **at call time**.
- It does not touch `PREFERENCES_FILE` or `APP_DIR`.

**Consequence.** The seven derived values are separate `Path` objects made at import. Changing `config.USER_DATA_DIR` (or `config.APP_DIR`) afterwards moves none of them. A fence must set all seven: `USER_DATA_DIR`, `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR`, `PREFERENCES_FILE`.

- `APP_DIR` is read nowhere except config.py:24.
- `USER_DATA_DIR` is read nowhere outside `config.py` (lines 24, 27-31, 36, 109).
- All seven must stay `pathlib.Path` objects, never `str`. The code uses `/`, `.mkdir`, `.exists()` and `.glob` on them (config.py:38, logger.py:59, session_manager.py:36, checkpoint.py:37, theme_manager.py:49 and 66, recipient_lists.py:52 and 240).

### 1.2 Every import of `config`

There is **no** `from config import …` anywhere in the app or the tests. Every import is the plain module import, so every `config.X` is an attribute look-up at the moment the line runs.

| File:line | Exact line | Where |
|---|---|---|
| core/attachment_matcher.py:15 | `import config` | module level |
| core/outlook_sender.py:17 | `import config` | module level |
| core/validators.py:11 | `import config` | module level |
| data/checkpoint.py:16 | `import config` | module level |
| data/recipient_lists.py:16 | `import config` | module level |
| data/session_manager.py:17 | `import config` | module level |
| data/template_storage.py:16 | `import config` | module level |
| main.py:35 | `        import config` | inside `main()`, inside `try` |
| ui/main_window.py:27 | `import config` | module level |
| ui/tab_attachments.py:21 | `import config` | module level |
| ui/tab_excel.py:24 | `import config` | module level |
| ui/tab_preview.py:429 | `        import config` | inside `_update_attachments_display` |
| ui/tab_send.py:36 | `import config` | module level |
| utils/file_utils.py:13 | `import config` | module level |
| utils/logger.py:13 | `import config` | module level |
| utils/theme_manager.py:13 | `import config` | module level |
| tests/test_polish.py:21 and :169 | `    import config` | inside a fixture / a test |

These modules do not import `config` at all: `core/email_builder.py`, `core/excel_handler.py`, `core/template_engine.py`, `core/__init__.py`, `data/__init__.py`, `ui/__init__.py`, `ui/tab_compose.py`, `ui/tab_recipients.py`, everything in `ui/components/`, `utils/__init__.py`, `utils/html_converter.py`.

No `config.X` is used as a default argument or a class attribute. Every use is inside a function body.

### 1.3 Who reads each path constant, and when the value is frozen

Nothing copies a path at import time. Five places copy a path at first use or at construction, and after that they ignore `config`.

| Constant | Read at | Copied into | Frozen from |
|---|---|---|---|
| `LOGS_DIR` | utils/logger.py:59 `log_file = config.LOGS_DIR / config.LOG_FILE_NAME` | the `RotatingFileHandler` (its file is opened there) | the first `setup_logger()` / `get_logger()` call in the process |
| `CHECKPOINTS_DIR` | data/checkpoint.py:36-37 | `self.checkpoints_dir`, `self.checkpoint_file` | each `CheckpointManager()` construction |
| `SESSIONS_DIR` | data/session_manager.py:36 | `self.session_file` | each `SessionManager()` construction |
| `RECIPIENT_LISTS_DIR` | data/recipient_lists.py:32 | `self.lists_dir` | each `RecipientListStorage()` construction |
| `TEMPLATES_DIR` | data/template_storage.py:32 | `self.templates_dir` | each `TemplateStorage()` construction |
| `PREFERENCES_FILE` | utils/file_utils.py:36, 47, 54; utils/theme_manager.py:49-50, 66-67, 72 | nothing | never frozen: read on every call |
| all six folders | config.py:36-37 inside `ensure_directories()` | nothing | never frozen: read on every call |

Long-lived holders of a copied path inside the window:

- `MainWindow.session_manager` (ui/main_window.py:47)
- `MainWindow.tab_send.checkpoint_manager` (ui/tab_send.py:176)
- `MainWindow.tab_compose.template_storage` (ui/tab_compose.py:46)
- `MainWindow.tab_recipients.list_storage` (ui/tab_recipients.py:42)

Path-like values that do **not** come from `config`:

- `ThemeManager.app_dir = Path(os.path.dirname(os.path.abspath(__file__))).parent` (utils/theme_manager.py:34), with `self._light_stylesheet_path = self.app_dir / "resources" / "style.qss"` (:38) and `self._dark_stylesheet_path = self.app_dir / "resources" / "style_dark.qss"` (:39). Both are read-only.
- `main.py:15` `app_dir = os.path.dirname(os.path.abspath(__file__))`, used only for `sys.path.insert(0, app_dir)` (main.py:16-17, runs at import of `main`).

Other non-path `config` reads at construction: `AutoSaveManager.__init__` copies `self._interval = config.AUTO_SAVE_INTERVAL` (session_manager.py:288); `TabSend._setup_ui` does `self.interval_spin.setValue(int(config.SEND_INTERVAL))` (tab_send.py:226), which gives `1`.

### 1.4 Other names bound at import (they matter when something must be replaced)

- `utils/__init__.py:7` `from .logger import setup_logger, get_logger`. Every app module then does `from utils import get_logger` (for example data/checkpoint.py:14, ui/tab_send.py:34). Each module therefore holds its own reference to the same function object. Replacing `utils.logger.get_logger` or `utils.get_logger` later does **not** reach those modules.
  - The function reads the module global `utils.logger._logger` at call time, so that global is the thing to set.
  - Each object also keeps `self.logger = get_logger()` from its constructor. It is always the one process-wide `logging.getLogger("AdvancedEmailTool")` object.
- `ui/tab_send.py:20` `from core.outlook_sender import OutlookSender, detect_new_outlook`. `detect_new_outlook` therefore exists under two names: `core.outlook_sender.detect_new_outlook` and `ui.tab_send.detect_new_outlook`. `OutlookInitWorker.run` (tab_send.py:124) uses the second. The existing test patches both (tests/test_tab_send_startup.py:40-41).
- Data classes bound into UI modules (the same class objects, so patching a method on the class reaches everywhere; replacing the class needs the module name):
  - `ui.tab_send.CheckpointManager` (tab_send.py:33)
  - `ui.main_window.SessionManager`, `ui.main_window.AutoSaveManager` (main_window.py:24)
  - `ui.tab_compose.TemplateStorage` (tab_compose.py:19)
  - `ui.tab_recipients.RecipientListStorage` (tab_recipients.py:17)
  - `data/__init__.py:8-11` binds all four as `data.X`.
- Imported **inside functions**, so looked up on `utils.file_utils` at call time (patching the module attribute reaches every caller):
  - `write_json_atomic` (checkpoint.py:163, recipient_lists.py:108, session_manager.py:62)
  - `load_preference` / `save_preference` (ui/components/dialogs.py:112, 122; ui/main_window.py:73, 682)
  - `save_preference` itself calls the module global `write_json_atomic` (file_utils.py:54).
- Clock: `from datetime import datetime` at module level in data/checkpoint.py:10, data/session_manager.py:11, data/recipient_lists.py:10, data/template_storage.py:10, core/attachment_matcher.py:11, ui/components/progress_log.py:8. ui/main_window.py imports it inside functions (lines 586, 699).
- `winreg`, `subprocess`, `tempfile`, `pythoncom`, `win32com.client` are all imported inside functions (see section 7). Importing the app's modules never imports pywin32.

---

## 2. What is created on disk, and when

### 2.1 At import time

**Nothing is created by the app's code.**

- `config.py` only defines `ensure_directories()`.
- `utils/logger.py:16` is `_logger: Optional[logging.Logger] = None`.
- No module calls `get_logger()` at module level; every call is inside `__init__` or a function.

Import chains, none of which creates anything:

- `import utils` loads `utils.logger` and `utils.file_utils` (both `import config`).
- `import data` (or any `data.x`) loads all four data modules (data/__init__.py:8-11).
- `import core` (or any `core.x`) loads validators, excel_handler (which imports `openpyxl` at module level, core/excel_handler.py:10-11), template_engine, attachment_matcher, email_builder, outlook_sender (core/__init__.py:8-20). No pywin32.
- `import ui` (or **any** `ui.x`, including `ui.components.dialogs`) runs `ui/__init__.py:7` `from .main_window import MainWindow`. That imports all six tabs, all components, PyQt5, `core`, `data` and `openpyxl` (ui/tab_excel.py:25-26).

Only the interpreter and pytest write at import: `__pycache__` folders in the project, and `.pytest_cache` in the root folder. (Library behaviour, not verified here.)

### 2.2 At first use

| What | Code | Runs when |
|---|---|---|
| Six folders (`.app_data`, `templates`, `sessions`, `logs`, `recipient_lists`, `checkpoints`) | config.py:36-38 `directory.mkdir(parents=True, exist_ok=True)` | every call of `config.ensure_directories()` (callers listed below) |
| Log file `logs/app.log`, created or opened for append | utils/logger.py:60-65 `RotatingFileHandler(filename=log_file, maxBytes=config.LOG_MAX_BYTES, backupCount=config.LOG_BACKUP_COUNT, encoding='utf-8')`. No `delay` is passed, so the file is opened at once (library behaviour) | first `setup_logger()` in the process |
| First log line | utils/logger.py:80 `logger.info(f"Logger initialized - Log file: {log_file}")` | same moment; goes to the file and to the console handler |
| Rotated logs `app.log.1` … `app.log.3` | handler rollover | when `app.log` passes 5 MB |

Callers of `config.ensure_directories()`:

- main.py:36, inside `main()`
- utils/logger.py:39, inside `setup_logger()` on every call where `_logger is None`
- data/checkpoint.py:51 (`_ensure_directory`, called from `__init__` line 38)
- data/session_manager.py:41 (from `__init__` line 37)
- data/recipient_lists.py:37 (from `__init__` line 33)
- data/template_storage.py:37 (from `__init__` line 33)

Constructors that call `get_logger()`. The first one in the process creates the six folders and the log file:

- core: `AttachmentMatcher` (attachment_matcher.py:28), `EmailBuilder` (email_builder.py:79), `ExcelHandler` (excel_handler.py:26), `OutlookSender` (outlook_sender.py:92), `TemplateEngine` (template_engine.py:24)
- data: `CheckpointManager` (checkpoint.py:35), `RecipientListStorage` (recipient_lists.py:31), `SessionManager` (session_manager.py:35), `AutoSaveManager` (session_manager.py:284), `TemplateStorage` (template_storage.py:31)
- ui: `MainWindow` (main_window.py:45), `TabAttachments` (tab_attachments.py:63), `TabCompose` (tab_compose.py:45), `TabExcel` (tab_excel.py:81), `TabPreview` (tab_preview.py:44), `TabRecipients` (tab_recipients.py:41), `TabSend` (tab_send.py:174)
- functions: `log_exception`, `log_send_event`, `log_matching_event` (logger.py:110, 123, 145; no caller in the app), main.py:40 `setup_logger()`, main.py:78-79 `get_logger().critical(...)`, and `substitute_template()` (template_engine.py:296, which constructs `TemplateEngine()`).

These never call the logger and create nothing: the `Email` dataclass, every function in `core/validators.py`, `utils/html_converter.py`, `utils/file_utils.py`, `friendly_send_error`, `detect_new_outlook`, `format_eta`, and every widget in `ui/components/`.

**What `MainWindow()` does to the data folder** (main_window.py:41-56), in order:

1. `get_logger()` creates the folders and the log.
2. `SessionManager()` (path copied; the session is **not** read).
3. `_setup_window` reads `preferences.json` via `load_preference('window_geometry')` (main_window.py:73-74).
4. `_setup_tabs` builds `TabCompose`, which builds `TemplateStorage()` and runs `_refresh_template_list()` (tab_compose.py:73). That reads every `*.json` in the templates folder.
5. `TabRecipients` builds `RecipientListStorage()` and runs `_refresh_lists()` (tab_recipients.py:61). That reads every `*.json` in the lists folder.
6. `TabSend` builds `OutlookSender()` and `CheckpointManager()` (the checkpoint is **not** read; Outlook is **not** contacted).
7. `_setup_auto_save` starts a `QTimer` of 180000 ms (main_window.py:329).

The checkpoint file is first read in `TabSend.set_emails` (tab_send.py:464-470), reached by opening the Send tab (main_window.py:444-445, then 487-488). The session file is first read in `_check_restore_session` (main_window.py:565-572). That runs only from `start_background_init()` (main_window.py:58-64), which only `main.py:66` calls.

### 2.3 Every write and delete

| Target | Code | Atomic? |
|---|---|---|
| `<file>.tmp`, then swapped onto `<file>` | utils/file_utils.py:27-29 (`write_json_atomic`) | yes |
| session | data/session_manager.py:63-66 via `write_json_atomic` | yes |
| checkpoint | data/checkpoint.py:164 via `write_json_atomic` | yes |
| recipient list | data/recipient_lists.py:109 via `write_json_atomic` | yes |
| preferences (general) | utils/file_utils.py:54 via `write_json_atomic` | yes |
| preferences (theme) | utils/theme_manager.py:72-73 direct `open(config.PREFERENCES_FILE, 'w')` | **no** |
| template | data/template_storage.py:103-104 direct `open(template_path, 'w', encoding='utf-8')` | **no** |
| session export (path chosen by caller) | data/session_manager.py:230-231 | no; no caller in the app |
| template export (path chosen by caller) | data/template_storage.py:316-317 | no; no caller in the app |
| profile (path chosen by the user) | ui/main_window.py:755-756 | no |
| blank Excel template (path chosen by the user) | ui/tab_excel.py:970 `wb.save(save_path)` | no |
| match report (path chosen by the user) | core/attachment_matcher.py:462 `wb.save(output_path)` | no |
| inline-image temp file (system temp folder) | core/outlook_sender.py:407-410 | see section 7 |
| delete session | data/session_manager.py:173 `os.remove(self.session_file)` | — |
| delete checkpoint | data/checkpoint.py:336 `os.remove(self.checkpoint_file)` (`clear_checkpoint`; **no caller in the app**) | — |
| delete list | data/recipient_lists.py:222 | — |
| delete template | data/template_storage.py:160 | — |

---

## 3. `utils/logger.py` in full

### 3.1 How the logger is made and cached

- Module global `_logger: Optional[logging.Logger] = None` (logger.py:16).
- `setup_logger(name: str = "AdvancedEmailTool") -> logging.Logger` (logger.py:19-82), step by step:
  1. Lines 35-36: `if _logger is not None: return _logger`.
  2. Line 39: `config.ensure_directories()`. This makes the six folders wherever `config` points **at that moment**.
  3. Lines 42-43: `logger = logging.getLogger(name)`, then `logger.setLevel(logging.DEBUG)`.
  4. Lines 46-47: `if logger.handlers: return logger`. **This early return does not assign `_logger`.**
  5. Lines 50-56: the file formatter uses `config.LOG_FORMAT` and `config.LOG_DATE_FORMAT`; the console formatter is `"%(levelname)s: %(message)s"`.
  6. Lines 59-67: `log_file = config.LOGS_DIR / config.LOG_FILE_NAME`, then the `RotatingFileHandler` at level `DEBUG`.
  7. Lines 70-72: `logging.StreamHandler()` with no stream argument, at level `INFO`. It takes `sys.stderr` as it is at that moment (library behaviour).
  8. Lines 75-78: both handlers are added; `_logger = logger`.
  9. Line 80: logs `Logger initialized - Log file: {log_file}` at INFO.
- `get_logger()` (logger.py:85-99): `if _logger is None: return setup_logger()`, otherwise `return _logger`. It always uses the default name `"AdvancedEmailTool"`.
- `propagate` is never changed, so every record also travels up to the root logger. pytest's `caplog` therefore sees the app's records without attaching anything to the app's logger. (Library behaviour, not verified here.)
- Nothing in the app removes handlers, closes the log, or resets `_logger`.

### 3.2 When the log file path is fixed

At logger.py:59-65, during the **first** `setup_logger()` that gets past both early returns. From then on the handler holds its own absolute path, and the named logger keeps that handler for the life of the process. Changing `config.LOGS_DIR` later changes nothing for it.

### 3.3 What a test run must do so that no line reaches the real log

1. `config.LOGS_DIR` and the other six names must already point at a temporary folder **before the first `get_logger()` / `setup_logger()` in the process**. That means before the first construction of any class listed in 2.2. `setup_logger()` also calls `ensure_directories()`, which is why all six folders must be re-pointed and not only `LOGS_DIR`.
2. Check that nothing set the logger up earlier: `utils.logger._logger is None` and `logging.getLogger("AdvancedEmailTool").handlers == []`. One unfenced `get_logger()` earlier in the process ties every later line to the real `app.log`, whatever `config` says afterwards.
3. Do not attach your own handler to `logging.getLogger("AdvancedEmailTool")` before the app's first call. The early return at lines 46-47 would then give no file handler at all, leave `_logger` as `None`, and run `ensure_directories()` again on every `get_logger()` call.

### 3.4 How to reset between tests

1. For each handler in `list(logging.getLogger("AdvancedEmailTool").handlers)`: `removeHandler(handler)`, then `handler.close()`.
2. Set `utils.logger._logger = None`.
3. Re-point the seven `config` names at the next test's folder. The next `get_logger()` then builds fresh handlers there.

- **Order matters.** With step 2 but not step 1, the next `get_logger()` takes the early return at lines 46-47 and returns the same logger with the **old** file handler. It stays in that state, calling `ensure_directories()` on every call.
- Objects built in an earlier test keep working after a reset: their `self.logger` is the same process-wide logger object, so they log through whatever handlers it has now.
- The file handler keeps `app.log` open until closed. On Windows an open file stops its temporary folder being deleted. (Library and Windows behaviour, not verified here.)

---

## 4. Every saved file

`write_json_atomic` (utils/file_utils.py:16-29), the whole mechanism:

```python
    path = str(path)
    tmp_path = path + '.tmp'
    with open(tmp_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, **json_kwargs)
    os.replace(tmp_path, path)
```

- The temporary name is fixed: the target name plus `.tmp` (for example `send_checkpoint.json.tmp`).
- There is no clean-up and no `try`. If `json.dump` fails part-way, the partly written `.tmp` file stays and the error goes to the caller. If `os.replace` fails, the complete `.tmp` stays.
- There is no flush-to-disk call.

### 4.1 Session: `sessions/current_session.json`

- **Path:** `config.SESSIONS_DIR / config.SESSION_FILE`, copied at `SessionManager.__init__` (session_manager.py:36).
- **Written by** `SessionManager.save_session(state)` (session_manager.py:43-73): `write_json_atomic(self.session_file, state, indent=2, ensure_ascii=False, default=str)`. It first adds `state['_metadata']` to the dictionary it was handed.
- **When:**
  - auto-save every 180 s (`AutoSaveManager._do_save`, session_manager.py:333-343), skipped while paused;
  - on window close (`closeEvent` calls `self.auto_save_manager.save_now()`, main_window.py:678);
  - File › Save Session, `Ctrl+S` (`_save_session`, main_window.py:641-647).
- **Deleted by** `clear_session()` (session_manager.py:164-178), called from File › New Session after its question (main_window.py:626).
- **Atomic:** yes.
- **Shape** (key order as written; from `_get_session_state`, main_window.py:494-507, plus session_manager.py:55-58):

| Key | Type | Example |
|---|---|---|
| `excel_file_path` | str (`""` if none) | `"C:/Made-up/clients.xlsx"` |
| `column_mapping` | object, six keys (below) | |
| `subject_template` | str | `"GST for {Month}"` |
| `body_template` | str (the editor's HTML) | `"<!DOCTYPE HTML …"` |
| `universal_bcc` | str (`""` if none) | `"records@example.com"` |
| `static_attachments` | list of str | `["C:/Made-up/cover.pdf"]` |
| `attachment_folder` | str (`""` if none) | `"C:/Made-up/client files"` |
| `attachment_recursive` | bool | `false` |
| `enable_static_attachments` | bool | `true` |
| `enable_dynamic_attachments` | bool | `true` |
| `selected_recipients` | list of int (0-based row positions, sorted) | `[0, 2, 5]` |
| `selected_account` | str (`""` if none) | `"office@example.com"` |
| `_metadata` | object: `saved_at` (ISO time str), `version` (str) | `{"saved_at": "2026-11-21T10:15:00.123456", "version": "1.8.0"}` |

`column_mapping` (tab_excel.py:772-779):

- `to`, `cc`, `bcc`, `identifier`, `identifier2`: each a str or `null`.
- `identifier_logic`: `"OR"` or `"AND"`.
- With no file loaded it is five `null`s and `"OR"`.

### 4.2 Send checkpoint: `checkpoints/send_checkpoint.json`

- **Path:** `config.CHECKPOINTS_DIR / config.CHECKPOINT_FILE`, copied at `CheckpointManager.__init__` (checkpoint.py:36-37).
- **Written by** `_save_checkpoint` (checkpoint.py:160-167): `write_json_atomic(self.checkpoint_file, data, indent=2)`. `json` defaults apply, so non-ASCII characters are written as `\uXXXX` and there is no `default=`.
- **When:** `start_session`, every `record_success` / `record_failure` (on the **send worker thread**, tab_send.py:70-73), and `complete_session`.
- **Atomic:** yes.
- **Shape:** section 5.

### 4.3 Recipient lists: `recipient_lists/<safe name>.json`

- **Folder:** `config.RECIPIENT_LISTS_DIR`, copied at construction (recipient_lists.py:32).
- **File name** (recipient_lists.py:50-52): keep only characters where `c.isalnum() or c in (' ', '-', '_')`, then `.strip()[:50]`, then add `.json`.
- **Written by** `save_list(name, selected_indices, description="", source_file="", recipient_emails=None)` (recipient_lists.py:54-117): `write_json_atomic(list_path, list_data, indent=2)`.
- **When:** Recipients tab › `Save Selection...` (tab_recipients.py:222-224), which calls `save_list(name, selected, recipient_emails=emails)`. `description` and `source_file` are therefore always `""` from the window.
- **Deleted by** `delete_list` (recipient_lists.py:206-228), from the `Delete` button.
- **Atomic:** yes.
- **Shape:**

| Key | Type | Example |
|---|---|---|
| `name` | str (as typed, not the cleaned name) | `"GST Clients"` |
| `selected_indices` | list of int, `sorted(...)` | `[0, 2, 5]` |
| `count` | int, `len(selected_indices)` | `3` |
| `description` | str | `""` |
| `source_file` | str | `""` |
| `created_at` | ISO time str (kept from the existing file on overwrite, if that file can be read) | `"2026-11-21T10:15:00.123456"` |
| `modified_at` | ISO time str | `"2026-11-21T10:15:00.123470"` |
| `recipient_emails` | list of str; **present only when truthy** (recipient_lists.py:105-106) | `["a@example.com", "c@example.com", "f@example.com"]` |

`recipient_emails` runs parallel to the sorted selected rows (tab_recipients.py:217-220). It is absent when no email column is mapped.

- **Read by:** `list_all()` (`self.lists_dir.glob("*.json")`, recipient_lists.py:240) on Recipients tab construction and after each save or delete; `load_list` (:119-144); `list_exists` (:283).
- **No caller in the app:** `rename_list`, `merge_lists`, `get_statistics`, `get_list_names`, `get_selected_indices`.

### 4.4 Templates: `templates/<safe name>.json`

- **Folder:** `config.TEMPLATES_DIR`, copied at construction (template_storage.py:32). The name is cleaned the same way as for lists (template_storage.py:50-52).
- **Written by** `save_template(name, subject, body, description="")` (template_storage.py:54-112):

```python
            with open(template_path, 'w', encoding='utf-8') as f:
                json.dump(template_data, f, indent=2, ensure_ascii=False)
```

- **When:** Compose tab › `Save` and `Save As...` (tab_compose.py:216-220, 247-251).
- **Deleted by** `delete_template` (template_storage.py:144-166).
- **Atomic:** **no**. The target is truncated in place.
- **Shape:**

| Key | Type | Example |
|---|---|---|
| `name` | str | `"Monthly reminder"` |
| `subject` | str | `"GST for {Month}"` |
| `body` | str (HTML) | `"<!DOCTYPE HTML …"` |
| `description` | str | `""` |
| `created_at` | ISO time str (kept on overwrite) | |
| `modified_at` | ISO time str | |
| `version` | str | `"1.8.0"` |

- **Read by:** `list_templates()` (`glob("*.json")`, template_storage.py:178) on Compose tab construction and after save or delete; `load_template`; `template_exists`.
- **No caller in the app:** `rename_template`, `duplicate_template`, `export_template`, `import_template`, `get_template_names`.

### 4.5 Preferences, including the theme: `preferences.json` directly inside the data folder

- **Path:** `config.PREFERENCES_FILE`, read on every call.
- **Two writers with different methods:**
  - `utils.file_utils.save_preference(key, value)` (file_utils.py:42-56) reads the file (any error gives `{}`), sets the key, then `write_json_atomic(config.PREFERENCES_FILE, prefs, indent=2)`. **Atomic.** The write is wrapped in `except Exception: pass  # preferences are best-effort`.
  - `ThemeManager.save_preference(theme)` (theme_manager.py:57-75) reads with `open(config.PREFERENCES_FILE, 'r')`, sets `prefs['theme']`, then writes:

```python
            with open(config.PREFERENCES_FILE, 'w') as f:
                json.dump(prefs, f, indent=2)
```

  **Not atomic**, and no encoding is given. Any error prints `Warning: Could not save theme preference: {e}`.
- **Shape:** one flat object.

| Key | Type | Written when |
|---|---|---|
| `theme` | `"light"`, `"dark"` or `"system"` | View › Theme action (main_window.py:162-175). Only when a theme manager has been registered, which only `main.py:44-46` does |
| `window_geometry` | str: `bytes(self.saveGeometry().toBase64()).decode('ascii')` | `closeEvent` (main_window.py:682-686) |
| `last_dir/excel` | str (folder) | after a file is picked on the Excel tab (tab_excel.py:369-374) |
| `last_dir/compose_import` | str | Compose › `Import File...` (tab_compose.py:450-455) |
| `last_dir/compose_image` | str | editor › Image › `From File...` (rich_text_editor.py:641-646) |
| `last_dir/attachment_files` | str | `Add Files...` (file_list.py:130-135) |
| `last_dir/attachments_folder` | str | Attachments › `Browse...` (tab_attachments.py:261-263) |
| `last_dir/match_report` | str | `Generate Report` (tab_attachments.py:398-404) |

- The key is built as `f'last_dir/{remember_key}'` (dialogs.py:113, 125). The value is the picked path if it is a folder, otherwise its parent folder (dialogs.py:123).
- The Save Profile, Load Profile and Save Excel Template dialogs pass no `remember_key`, so they write no preference.
- **Read by:** `load_preference('window_geometry')` at `MainWindow` construction; `_initial_dir` before each remembered dialog; `ThemeManager.load_preference()` (theme_manager.py:41-55), reached from `initialize()` (main.py:47) and `_update_theme_menu_state` (main_window.py:183).
- `load_preference` returns the default on **any** error (file_utils.py:38-39).

### 4.6 Profiles: a file the user chooses

- There is **no profiles folder**. Profile › `Save Profile...` (main_window.py:732-770) uses `show_save_dialog(self, "Save Profile", "JSON Files (*.json);;All Files (*.*)", default_name="email_profile.json")`, adds `.json` if missing, then `open(save_path, 'w', encoding='utf-8')` and `json.dump(profile, f, indent=2, ensure_ascii=False)`.
- **Atomic:** no.
- **Shape** (main_window.py:704-730):

```
{
  "_profile_metadata": {"version": "1.8.0", "created_at": "<ISO time>", "description": "Email Tool Profile"},
  "excel": {"file_path": str, "file_name": str, "column_mapping": {…six keys as in 4.1…}},
  "compose": {"subject_template": str, "body_template": str, "universal_bcc": str},
  "attachments": {"static_attachments": [str], "attachment_folder": str, "attachment_recursive": bool, "enable_static": bool, "enable_dynamic": bool},
  "send": {"selected_account": str}
}
```

- It holds no recipient selection. `_apply_profile` (main_window.py:824-896) never reads `send`.

### 4.7 Other files

- **Log:** `logs/app.log` (section 3). Text lines in the format `%(asctime)s - %(name)s - %(levelname)s - %(message)s`. It includes client email addresses, for example the DEBUG line `Checkpoint: sent #{index + 1} to {email}` (checkpoint.py:120).
- **Blank Excel template:** user-chosen path, default name `email_template.xlsx` (tab_excel.py:895-900, 970).
- **Match report:** user-chosen path, default name `match_report.xlsx` (tab_attachments.py:398-404; attachment_matcher.py:462).
- **Nothing else found.** No `QSettings`, no database, no other data file in the app's code.

---

## 5. `data/checkpoint.py`, line by line

### 5.1 Construction (lines 33-47)

- `self.logger = get_logger()`
- `self.checkpoints_dir = config.CHECKPOINTS_DIR`
- `self.checkpoint_file = self.checkpoints_dir / config.CHECKPOINT_FILE`
- `self._ensure_directory()`, which calls `config.ensure_directories()`
- In-memory state: `session_id = None`, `total = 0`, `planned = []`, `completed = []`, `failed = []`, `is_active = False`, `_checkpoint_cache = None`.

### 5.2 Public methods

| Signature (exact) | Lines | What it does | Writes the file? | Returns |
|---|---|---|---|---|
| `start_session(self, planned, excel_file: str = "", sending_account: str = "") -> str` | 57-104 | An `int` means `list(range(planned))`; otherwise `list(planned)`. Sets `session_id` (`datetime.now().strftime("%Y%m%d_%H%M%S")`), `total`, `planned`, `completed = []`, `failed = []`, `is_active = True`. It does **not** clear `_checkpoint_cache` itself. Logs `Send session started: {self.session_id}` | yes, a whole new file of 10 keys | the session id |
| `record_success(self, index: int, email: str = "") -> None` | 106-120 | Returns at once if not active. Appends `index` to `self.completed`, then `_update_checkpoint()`. Logs at DEBUG `Checkpoint: sent #{index + 1} to {email}` | yes | `None` |
| `record_failure(self, index: int, email: str = "", reason: str = "") -> None` | 122-137 | Returns at once if not active. Appends to `self.failed`, then `_update_checkpoint()`. Logs at WARNING `Checkpoint: failed #{index + 1} ({email}): {reason}`. **Neither the email nor the reason goes into the file** | yes | `None` |
| `complete_session(self, success: bool = True) -> Dict[str, Any]` | 181-217 | Returns `{}` if not active. **Re-reads the file** (`_load_checkpoint()`, not the in-memory copy). If that gives data: sets `status` to `'completed' if success else 'interrupted'`, adds `completed_at`, `final_completed`, `final_failed`, and saves. Then `is_active = False`. Logs `Session complete: {n}/{total} sent, {m} failed` | yes, if the file could be read | `{'session_id', 'total', 'completed', 'failed', 'success'}` |
| `suspend_session(self) -> None` | 219-230 | Returns if not active. `is_active = False`. Logs `Session suspended (resumable): {self.session_id}` | **no** | `None` |
| `has_incomplete_session(self) -> bool` | 232-243 | Reads the file; true only if `status == 'in_progress'` | no | bool |
| `get_incomplete_session_info(self) -> Optional[Dict[str, Any]]` | 245-271 | Reads the file | no | `None`, or the keys `session_id`, `started_at`, `last_updated`, `excel_file`, `sending_account`, `total_recipients`, `completed_count`, `failed_count`, `remaining_count` (= total − completed − failed), `progress_percent` (default `0`) |
| `get_remaining_indices(self) -> List[int]` | 273-292 | Reads the file. Planned rows not in completed ∪ failed. If `planned_indices` is missing: `list(range(total_recipients))` | no | list (`[]` if no file) |
| `resume_session(self) -> Tuple[bool, str, List[int]]` | 294-325 | See 5.5 | **no** | tuple |
| `clear_checkpoint(self) -> bool` | 327-351 | Deletes the file and resets all in-memory state. Logs `Checkpoint cleared`. **No caller in the app** | deletes | bool |
| `get_progress(self) -> Dict[str, Any]` | 353-380 | In-memory only. **No caller in the app** | no | dict |

Private helpers: `_ensure_directory` (49-51), `_generate_session_id` (53-55), `_update_checkpoint` (139-158), `_save_checkpoint` (160-167), `_load_checkpoint` (169-179).

`_update_checkpoint` (lines 144-155) takes `self._checkpoint_cache or self._load_checkpoint()`. If that is empty it returns silently. Otherwise it sets `completed_indices` and `failed_indices` (copies), `last_updated`, and:

```python
            checkpoint_data['progress_percent'] = (
                len(self.completed) + len(self.failed)
            ) / self.total * 100 if self.total > 0 else 0
```

and saves. `_save_checkpoint` sets `self._checkpoint_cache = data` only after a successful write.

### 5.3 What is swallowed (every `except` block, quoted)

```python
        except Exception as e:
            self.logger.error(f"Error updating checkpoint: {e}")        # lines 157-158, _update_checkpoint
```
```python
        except Exception as e:
            self.logger.error(f"Error saving checkpoint: {e}")          # lines 166-167, _save_checkpoint
```
```python
        except Exception as e:
            self.logger.error(f"Error loading checkpoint: {e}")
            return None                                                 # lines 177-179, _load_checkpoint
```
```python
        except Exception as e:
            self.logger.error(f"Error clearing checkpoint: {e}")
            return False                                                # lines 349-351, clear_checkpoint
```

So a failed write, a failed read or a damaged file never raises and never reaches the user. The only trace is one ERROR line in the log.

### 5.4 How the Send tab calls it

- **Start** (tab_send.py:609-612): `self.checkpoint_manager.start_session([e.row_index for e in self._emails], sending_account=account_email or "")`. `excel_file` is never passed, so it is always `""`.
- **Per email** (tab_send.py:66-73, worker thread): `to_str = "; ".join(email.to) if email.to else "Unknown"`, then `record_success(email.row_index, to_str)` or `record_failure(email.row_index, to_str, message)`.
- **End of run** (tab_send.py:730-733): `if cancelled or aborted_reason: suspend_session()`, otherwise `complete_session(success=True)`. `True` is passed even when some emails failed. No app code passes `False`, so `"interrupted"` is never written.
- **Worker error** (`_on_error`, tab_send.py:802-816): neither `suspend_session` nor `complete_session` is called. The file stays `in_progress` and `is_active` stays `True`.
- **Resume** (tab_send.py:669): `resume_session()`.
- **Retry** (tab_send.py:792-795): `start_session([e.row_index for e in retry_emails], sending_account=account_email or "")`.
- **Read** (tab_send.py:464-470): on opening the Send tab, `has_incomplete_session()` then `get_incomplete_session_info()`. It shows `Resume Previous` and logs on screen `Found incomplete session: {completed_count}/{total_recipients} sent`.

### 5.5 Exact file content in each situation

The file is written by `json.dump(data, f, indent=2)`:

- two-space indent;
- each list item on its own line;
- an empty list as `[]`;
- non-ASCII as `\uXXXX`;
- no newline at the end;
- keys in the order shown.

`<T…>` stands for a `datetime.now().isoformat()` value such as `2026-11-21T10:15:00.123456`. The fraction is left out when the microseconds are exactly 0 (library behaviour). The examples assume rows 0 to 7 sent in order, and the account `office@example.com`.

**(a) After `start_session` for 8 planned rows** — 10 keys, no `progress_percent`:

```json
{
  "session_id": "20261121_101500",
  "started_at": "<T1>",
  "total_recipients": 8,
  "planned_indices": [
    0,
    1,
    2,
    3,
    4,
    5,
    6,
    7
  ],
  "excel_file": "",
  "sending_account": "office@example.com",
  "completed_indices": [],
  "failed_indices": [],
  "last_updated": "<T2>",
  "status": "in_progress"
}
```

`started_at` and `last_updated` come from two separate `datetime.now()` calls (lines 90 and 97), so they can differ by microseconds.

**(b) After 3 sent** — same first ten keys, with these values changed and one key added at the end (11 keys):

- `"completed_indices": [0, 1, 2]` (in the order sent, not sorted)
- `"failed_indices": []`
- `"last_updated": "<time of the third record>"`
- `"status": "in_progress"`
- `"progress_percent": 37.5` (new, last key)

**(c) Then 1 failed (row 3)**:

- `"completed_indices": [0, 1, 2]`
- `"failed_indices": [3]`
- `"progress_percent": 50.0`
- `last_updated` refreshed; everything else as in (b).

**(d) After Cancel**: `_cancel_sending` (tab_send.py:653-665) only sets a flag. The batch stops at its next check; an email already in flight finishes and is recorded first. Then `suspend_session()` runs, which writes nothing.

- The file is **exactly as the last record left it** — as in (c) if nothing else finished.
- `status` stays `"in_progress"`.
- There is no `completed_at`, `final_completed` or `final_failed`.

**(e) After the three-failure stop**: the batch stops when `consecutive_failures >= self.MAX_CONSECUTIVE_FAILURES` (`MAX_CONSECUTIVE_FAILURES = 3`, outlook_sender.py:438, 511-518). All three failures are recorded first; then `suspend_session()` runs.

- Same shape as Cancel: `status` `"in_progress"`, no completion keys.
- Rows 0, 1, 2 failing from a fresh start gives `"completed_indices": []`, `"failed_indices": [0, 1, 2]`, `"progress_percent": 37.5`.
- Continuing from (c) with rows 4 and 5 failing gives `"failed_indices": [3, 4, 5]`, `"progress_percent": 75.0`.
- The counter is local to one batch call (outlook_sender.py:476), so it starts at 0 again on Resume or Retry.
- The stop check runs even when the third failure is the last email (it comes before the "last one" check), so that run is also left `in_progress`.

**(f) Completion with no failures** — 14 keys. The three new ones are added at the end:

- `"completed_indices": [0, 1, 2, 3, 4, 5, 6, 7]`
- `"failed_indices": []`
- `"last_updated": "<time of the last record>"` (**not** refreshed by `complete_session`)
- `"status": "completed"`
- `"progress_percent": 100.0`
- `"completed_at": "<T>"`
- `"final_completed": 8`
- `"final_failed": 0`

**(g) Completion with failures** (rows 3 and 6 failed, never three in a row):

- `"status": "completed"`, the same as with no failures
- `"completed_indices": [0, 1, 2, 4, 5, 7]`
- `"failed_indices": [3, 6]`
- `"progress_percent": 100.0`
- `"completed_at": "<T>"`
- `"final_completed": 6`
- `"final_failed": 2`
- Because the status is `completed`, `has_incomplete_session()` is false. The failed rows are reachable only through the Retry button, which works from the in-memory `checkpoint_manager.failed` (tab_send.py:769, 779).

**(h) `resume_session`** writes **nothing**.

- No file, or a file that cannot be read: `(False, "No checkpoint found", [])`.
- Status not `in_progress`: `(False, "No incomplete session to resume", [])`.
- Otherwise it restores `session_id`, `total`, `planned`, `completed`, `failed` from the file, sets `is_active = True`, sets `_checkpoint_cache` to the loaded dictionary, logs `Resuming session {self.session_id}: {len(remaining)} emails remaining`, and returns `(True, f"Resuming with {len(remaining)} remaining", remaining)`.
- From state (c) or (d) that is `(True, "Resuming with 4 remaining", [4, 5, 6, 7])`. **Failed rows are not in the remaining list.**
- The file first changes at the next record. Row 4 sent gives `"completed_indices": [0, 1, 2, 4]`, `"failed_indices": [3]`, `"progress_percent": 62.5`, the same `session_id` and `started_at`, a new `last_updated`.
- When the resumed run reaches the end, the file becomes as in (f) or (g), with `final_completed` and `final_failed` counting the whole session.
- In the window (tab_send.py:677-689): if none of the remaining rows is in the current email list, `suspend_session()` is called and the error `Resume Failed` is shown; the file is unchanged.

**(i) After a Retry** (from state (g)): `start_session([3, 6], sending_account=…)` **replaces the whole file**:

```json
{
  "session_id": "<new, or the same if within the same second>",
  "started_at": "<T>",
  "total_recipients": 2,
  "planned_indices": [
    3,
    6
  ],
  "excel_file": "",
  "sending_account": "office@example.com",
  "completed_indices": [],
  "failed_indices": [],
  "last_updated": "<T>",
  "status": "in_progress"
}
```

- No `progress_percent`, `completed_at`, `final_completed` or `final_failed`. **The six earlier successes are no longer in the file.**
- In memory, `completed` and `failed` are reset to `[]`.
- If both retries succeed and the run ends: `"completed_indices": [3, 6]`, `"progress_percent": 100.0`, `"status": "completed"`, `"final_completed": 2`, `"final_failed": 0`.
- The Retry button is shown whenever the last batch had a failure and a failed row is still in the email list (tab_send.py:768-773), including after Cancel and after the three-failure stop. A Retry from there replaces an `in_progress` file, so the rows not yet attempted leave the record too. Pressing `▶ Start Sending` again does the same (tab_send.py:609).

---

## 6. `data/session_manager.py`

### 6.1 Keys saved

The 12 keys of `_get_session_state` plus `_metadata` (table in 4.1).

`SessionManager.create_state_snapshot` (session_manager.py:180-212) builds a different, shorter set (no `enable_static_attachments` / `enable_dynamic_attachments`). It, `export_session` and `import_session` have **no caller in the app**.

### 6.2 When auto-save runs, and when it is paused

- **Set up** in `MainWindow._setup_auto_save` (main_window.py:324-329), during `MainWindow.__init__`:
  - `set_state_getter(self._get_session_state)`
  - `set_pause_check(self.tab_send.is_sending)`
  - `start(config.AUTO_SAVE_INTERVAL)`
- **`start`** (session_manager.py:306-325): `if interval: self._interval = interval`. It creates one `QTimer()` with no parent, connects `timeout` to `_do_save`, and calls `self._timer.start(int(self._interval * 1000))`, which is 180000 ms. It logs `Auto-save started (interval: 180s)`.
- **`_do_save`** (session_manager.py:333-343):

```python
        try:
            if self._pause_check and self._pause_check():
                return
            if self._state_getter:
                state = self._state_getter()
                if state:
                    self.session_manager.save_session(state)
        except Exception as e:
            self.logger.error(f"Auto-save error: {e}")
```

- **Paused** while `TabSend._is_sending` is true. That is set `True` in `_launch_send` (tab_send.py:621) and `False` in `_on_finished` (:721) and `_on_error` (:805). The single test email does not set it.
- **`save_now()`** (session_manager.py:345-356) has no pause check and no `try`. It runs at window close, even during a send, after the user confirms the `Sending in Progress` question (main_window.py:664-678).
- **`stop()`** stops the timer and logs `Auto-save stopped`.
- **`save_session` swallows everything** (session_manager.py:71-73):

```python
        except Exception as e:
            self.logger.error(f"Error saving session: {e}", exc_info=True)
            return False
```

  Only the manual save looks at the result: `show_warning(self, "Warning", "Could not save session.")` on failure; status bar `Session saved` on success.

### 6.3 What restore brings back, and how

**The decision** (`_check_restore_session`, main_window.py:563-615):

1. Only if the session file exists.
2. `state = self.session_manager.load_session()`. If `SessionManager.has_meaningful_content(state)` is false, it returns silently and leaves the file.
3. Asks the question (6.4).
4. On Yes: loads the file again, runs `_restore_session_state(state)`, shows status bar `Session restored`, logs `Session restored`.
5. On No: nothing happens. The file is not deleted.

**`has_meaningful_content`** (session_manager.py:99-123) is true when any of these holds:

- one of `excel_file_path`, `subject_template`, `attachment_folder`, `universal_bcc` is non-blank;
- `static_attachments` is truthy;
- `body_template` still has text after tags (`<[^>]+>`) and `&nbsp;` are removed.

It ignores `selected_recipients`, `column_mapping` and `selected_account`.

**`load_session`** (session_manager.py:75-97) returns `None` for a missing file, for invalid JSON (logs `Invalid session file format: {e}`) and for any other error (logs `Error loading session: {e}`).

**`_restore_session_state`** (main_window.py:509-549):

| Saved key | Restored how |
|---|---|
| `excel_file_path` | `self.tab_excel.load_file_path(excel_path, on_loaded=…)`. The load runs in a worker thread, on the workbook's active sheet, headers at row 1, column 1. If the file is missing it shows the warning `Excel File Not Found` with the text `The Excel file from your last session was not found:\n{excel_path}\n\nClick Browse on the Excel tab to reselect it.` |
| `subject_template`, `body_template`, `universal_bcc` | set straight into the Compose tab |
| `static_attachments` | `set_static_attachments(static)` if non-empty; no check that the files exist |
| `attachment_folder`, `attachment_recursive` | `set_folder(folder, recursive)`; silently skipped if the folder is missing; otherwise it starts a scan in a worker thread |
| `enable_static_attachments`, `enable_dynamic_attachments` | `set_toggles(...)`; default `True` when the key is missing |

**After the Excel data arrives** (`_restore_data_dependent_state`, main_window.py:551-561):

| Saved key | Restored how |
|---|---|
| `column_mapping` | `self.tab_excel.set_column_mapping(mapping)`, matched by column name, case-insensitive |
| `selected_recipients` | `self.tab_recipients.set_selected_indices(selected)`, only `if selected:` — **by row number** |

**"By row number" in detail:**

- `RecipientListWidget.set_selected_indices` is `self._selected_indices = set(indices)` (recipient_list.py:397-405). The numbers are 0-based positions in the loaded data list. There is no range check and no matching by email.
- The data list leaves out rows where every cell is empty (excel_handler.py:170-171).
- An empty saved list is skipped. Loading the data selects every row (tab_recipients.py:294-296), so a saved "nothing selected" comes back as "all selected".

**Not restored at all:** `selected_account`, the chosen worksheet, the `Data starts at` row and column, the selected template name, preview mode, the delay.

### 6.4 The restore question (main_window.py:599-608)

`show_question(self, "Restore Previous Session?", message)` with:

```python
                f"Found a saved session:\n\n"
                f"📁 File: {excel_file}\n"
                f"📝 Template: {template_name}\n"
                f"👥 Recipients: {recipients} selected\n"
                f"🕐 Last saved: {time_ago}\n\n"
                "Do you want to restore this session?"
```

`show_question` is `QMessageBox.question(parent, title, message, QMessageBox.Yes | QMessageBox.No)` and returns `True` for Yes (dialogs.py:53-75).

How the four values are filled:

- **`excel_file`**: the base name of `excel_file_path`. If the saved value is `""`, the line shows nothing after `File: `. `Not set` appears only when the key is missing altogether.
- **`template_name`**: `get_session_info()` reads `state.get('template_name', 'Custom')` (session_manager.py:157). No code saves a `template_name` key, so the line always reads `📝 Template: Custom`.
- **`recipients`**: `get_session_info()` counts `state.get('selected_indices', [])` (session_manager.py:149-150). The session saves the key `selected_recipients`, so the line always reads `👥 Recipients: 0 selected`.
- **`time_ago`** (main_window.py:585-597):
  - `f"{diff.days} day(s) ago"` if `diff.days > 0`;
  - else `f"{diff.seconds // 3600} hour(s) ago"` if `diff.seconds > 3600`;
  - else `f"{diff.seconds // 60} minute(s) ago"`;
  - a bare `except:` falls back to the raw `saved_at` text.
  - Exactly 3600 seconds reads `60 minute(s) ago`.

---

## 7. Everything outside the data folder that the app touches

| What | Exact code | Where | When it runs | Can it run during a test? |
|---|---|---|---|---|
| Temporary file for each inline image | `with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as f:`, with `ext` one of `.png`, `.jpg`, `.gif`, `.bmp` (default `.png`) | core/outlook_sender.py:407-410, in `_process_embedded_images` | each email that has `embedded_images`, inside `send_email` | **Yes**, whenever `send_email` runs against a stand-in Outlook with an inline image. It lands in the system temp folder unless `tempfile.tempdir` is redirected |
| Removal of that file | `os.unlink(temp_path)` inside `try … except: pass` | core/outlook_sender.py:426-429 | only after `mail.Attachments.Add(temp_path)` and `SetProperty` both worked | **The file is left behind** if either raises, if `img['cid']` is missing, or if the base64 text is invalid. The outer `except Exception as e: self.logger.warning(f"Could not embed image: {e}")` (:431-432) catches the error |
| Registry read 1 | `winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Outlook\Preferences")`, then `winreg.QueryValueEx(key, "UseNewOutlook")`; true when `value == 1`; any error gives `False` | core/outlook_sender.py:61-70, in `detect_new_outlook()` | only after the `tasklist` check found nothing | Yes, see next row |
| `tasklist` | `subprocess.run(['tasklist', '/FI', 'IMAGENAME eq olk.exe'], capture_output=True, text=True, timeout=5)`; true when `'olk.exe' in result.stdout`; errors swallowed | core/outlook_sender.py:50-58 | `detect_new_outlook()`, called from `OutlookInitWorker.run` **only when the Outlook connection failed** (tab_send.py:122-126) | **Yes.** Any test that starts `start_outlook_init()` with a failing connection and has not replaced `ui.tab_send.detect_new_outlook` runs the real `tasklist` and reads the registry. If it returns true, the modal warning `New Outlook Detected` opens (tab_send.py:399-410) |
| Registry read 2 | `winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize")`, then `winreg.QueryValueEx(key, "AppsUseLightTheme")`; light when `value == 1`, else dark; any error gives light | utils/theme_manager.py:85-96 | `ThemeManager.apply_theme("system")`. The default theme is `"system"` | Only if a test builds a `ThemeManager` and applies or initialises it. No widget does. The result depends on the PC |
| Explorer | `subprocess.Popen(f'explorer /select,"{path}"')` | ui/components/file_list.py:200-208 | right-click › `Open File Location` on a file list, when the file's folder exists | Only if a test calls `_open_file_location` or drives that menu. It opens a real Explorer window |
| Stylesheets (read) | `open(stylesheet_path, 'r', encoding='utf-8')`, then `self.app.setStyleSheet(stylesheet)` | utils/theme_manager.py:129-133 | `apply_theme` | As registry read 2. The sheet then stays on the shared `QApplication` |
| Clipboard (write) | `QApplication.clipboard().setText(...)` | file_list.py:216-217 (`Copy Path`); progress_log.py:106-107 (`Copy Log`); recipient_list.py:358-359 (`Copy Selected Emails`) | on those actions | Yes, if a test clicks them. Whether the offscreen platform uses the real Windows clipboard: **unsure** |
| Clipboard (read) | `QApplication.clipboard().mimeData()` | rich_text_editor.py:503-504, 653-657 | paste table / image from clipboard | Yes, if driven |
| Links in the preview | `self.body_browser.setOpenExternalLinks(True)` | ui/tab_preview.py:158 | a click on a link in the previewed body; Qt then opens the default browser (library behaviour) | Only on a simulated click |
| Outlook itself | `win32com.client.gencache.EnsureDispatch("Outlook.Application")`, falling back to `win32com.client.Dispatch("Outlook.Application")`; `pythoncom.CoInitialize()` | core/outlook_sender.py:107-121 (`initialize`), 149-157 (`_get_fresh_outlook`); ui/tab_send.py:111-112 | see below | see below |
| Console output | `print(...)` | main.py:75, 111; utils/theme_manager.py:75, 135, 137 | errors only | harmless |
| `QSettings` | **not found** in the app's code | | | |
| `QDesktopServices` | **not found** (only indirectly, the preview-links row above) | | | |
| `webbrowser` | **not found** | | | |
| `os.startfile` | **not found** | | | |
| Environment variables | **none read** by the app's code (no `os.environ` or `getenv` in `core/`, `ui/`, `data/`, `utils/`, `config.py`, `main.py`) | | | Only `tests/conftest.py:12` sets one: `os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")` |

**When Outlook is reached:**

- `initialize()` runs only from `OutlookInitWorker.run`. That starts from `TabSend.start_outlook_init()`, which is called from `MainWindow.start_background_init()` (only `main.py:66` calls it) and from the `Refresh` button when not yet connected (tab_send.py:412-416).
- `_get_fresh_outlook()` runs from `_load_accounts`, `is_online` and `send_email`, the last two only when `_initialized` is true.
- **Building `MainWindow()` or `TabSend()` does not contact Outlook** (tab_send.py:185-189; tests/test_tab_send_startup.py:58-62 checks this).
- `OutlookInitWorker.run` always tries `import pythoncom; pythoncom.CoInitialize()` inside `try … except Exception: pass` (tab_send.py:110-114), even when `initialize` itself is replaced.
- `main._check_dependencies()` does `__import__('win32com.client')` (main.py:98-112), only inside `main()`.

**Further points, all library behaviour and not verified here:**

- `gencache.EnsureDispatch` may write generated wrapper files into pywin32's `gen_py` cache folder, outside the app. Exact location: **unsure**.
- Qt's own file and colour dialogs may keep their state in the Windows registry under `QtProject` when they are actually shown. **Unsure.**
- The dialogs with no `remember_key` start from the process's current folder (dialogs.py:232-235 builds `os.path.join('', default_name)`).

---

## 8. Recipe for `tests/conftest.py`

### 8.1 Names that must be set or patched

**A. The data folder — all seven, as `pathlib.Path`:**

1. `config.USER_DATA_DIR`
2. `config.TEMPLATES_DIR`
3. `config.SESSIONS_DIR`
4. `config.LOGS_DIR`
5. `config.RECIPIENT_LISTS_DIR`
6. `config.CHECKPOINTS_DIR`
7. `config.PREFERENCES_FILE`

(`config.APP_DIR` is read by nothing after import; setting it is optional.)

**B. The logger:**

8. `utils.logger._logger` (to `None`), together with removing and closing every handler on `logging.getLogger("AdvancedEmailTool")`.

**C. Other process-wide state that would leak between tests:**

9. `utils.theme_manager._theme_manager` (to `None`), plus the shared `QApplication`'s stylesheet if a test applied a theme.
10. `tempfile.tempdir` (standard-library global), so inline-image files land inside the test's folder.

**D. Outlook and other programs:**

11. `sys.modules["pythoncom"]`, `sys.modules["win32com"]`, `sys.modules["win32com.client"]` as stand-ins. Or the class attributes `core.outlook_sender.OutlookSender.initialize` and `core.outlook_sender.OutlookSender._get_fresh_outlook`; the same class is also bound as `ui.tab_send.OutlookSender` and `core.OutlookSender`.
12. `ui.tab_send.detect_new_outlook` **and** `core.outlook_sender.detect_new_outlook` (two names for one function).
13. `subprocess.run` and `subprocess.Popen` on the `subprocess` module itself. Both call sites import it inside the function, so the module attribute is what they see.
14. `winreg.OpenKey` on the `winreg` module itself, for the same reason.

**E. Only if a test needs to replace a data class** (not needed for redirection): `ui.tab_send.CheckpointManager`, `ui.main_window.SessionManager`, `ui.main_window.AutoSaveManager`, `ui.tab_compose.TemplateStorage`, `ui.tab_recipients.RecipientListStorage`.

**F. To fix the clock for exact file contents:** `data.checkpoint.datetime`, `data.session_manager.datetime`, `data.recipient_lists.datetime`, `data.template_storage.datetime`.

### 8.2 The order

Steps 1 to 6 run **at module level of `tests/conftest.py`**, not in fixtures. pytest imports this file before it imports any test module in `tests/`. Existing test modules import app modules at their top (for example tests/test_checkpoint.py:12 `from data.checkpoint import CheckpointManager`). A fixture protects only test bodies; module-level code protects everything that comes after the import of `conftest.py`.

1. Keep `os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")`. It must come before any `QApplication` exists (already at conftest.py:12).
2. Make sure the project root is importable: the existing `sys.path.insert` (conftest.py:9), or `pythonpath = .` in the planned `pytest.ini`.
3. Put the Outlook stand-ins into `sys.modules` (item 11) before any app module is imported. The app imports pywin32 only inside functions, so this is early enough. The stand-ins must **record** each use as well as refuse it (8.4 explains why).
4. `import config`. Check that `config.__file__` lies in the project root (the names `config`, `utils`, `data`, `core`, `ui` are generic). Keep the original value of `config.USER_DATA_DIR` in a private variable as "the real folder". Decide what happens if that folder exists: refuse to run, or compare its state before and after. In this copy it does not exist.
5. Create the run's own base folder and assign the seven names (list A) by **plain assignment**. This is the permanent base state. `monkeypatch` later restores to this state, so a fixture's undo can never put the real path back.
6. `import utils.logger` and assert `utils.logger._logger is None` and `logging.getLogger("AdvancedEmailTool").handlers == []`. This proves nothing set the logger up before the fence.
7. Session-wide, before any test body: replace items 12 to 14 with stand-ins that record and refuse.
8. An automatic per-test fixture (using `tmp_path` and `monkeypatch`), in this order:
   1. remove and close every handler on the app's logger;
   2. set `utils.logger._logger` to `None` (via `monkeypatch`);
   3. set the seven `config` names to paths under `tmp_path / ".app_data"` (via `monkeypatch`);
   4. set `utils.theme_manager._theme_manager` to `None`;
   5. set `tempfile.tempdir` to a folder under `tmp_path` that exists;
   6. yield.
9. The same fixture after the test, in this order:
   1. remove and close the logger's handlers again (releases `app.log`);
   2. fail the test if the recorders from steps 3 and 7 saw anything;
   3. check the real folder is as it was at the start;
   4. let `monkeypatch` restore the base state.
10. At the end of the session: check the real folder once more, then remove the run's base folder.

### 8.3 What this guarantees, from the code

- No app module copies a `config` path at import (1.2, 1.3). Every later construction and every `ensure_directories()` call reads the re-pointed values.
- The five places that freeze a path (1.3) freeze it at first use. First use can only happen after step 5.
- The existing tests redirect single attributes **after** construction (tests/test_checkpoint.py:16-20, tests/test_persistence.py:13-16, tests/test_recipient_lists.py:16-18, tests/test_polish.py:239-242). With steps 4 to 5 in place their constructors already use the temporary folder, with no change to those files.

### 8.4 How one test proves it (a decoy folder with fingerprints)

1. **Build a decoy** in a temporary place, shaped like a real data folder:
   - `preferences.json` holding `theme`, `window_geometry` and a `last_dir/excel`;
   - `sessions/current_session.json` with a non-blank `subject_template`;
   - `checkpoints/send_checkpoint.json` with `"status": "in_progress"`;
   - `templates/DECOY TEMPLATE.json`;
   - `recipient_lists/DECOY LIST.json`;
   - `logs/app.log` with one known line.
2. **Fingerprint it:** the sorted list of every relative path, and for each file its size, a SHA-256 of its bytes, and its modified time.
3. **Stand the decoy in for "the real folder":** set the seven names to the decoy, attach a log handler pointing at the decoy's `app.log`, then apply the fence exactly as the per-test fixture does, pointing at an empty folder `F`.
4. **Exercise every touch point** of section 2.3 through the real classes, with message boxes and Outlook answered by stand-ins:
   - build `MainWindow()`;
   - save, load and clear a session;
   - `start_session`, `record_success`, `record_failure`, `complete_session`, `resume_session`;
   - save, load, list and delete a recipient list and a template;
   - `save_preference` and `load_preference`;
   - `ThemeManager.save_preference` and `load_preference`;
   - close the window.
5. **Assert:**
   - the decoy's fingerprint is identical (nothing added, removed or changed);
   - nothing from the decoy shows in the window: the template drop-down lacks `DECOY TEMPLATE`, the lists drop-down lacks `DECOY LIST`, `has_saved_session()` is false, `has_incomplete_session()` is false, `load_preference('window_geometry')` is `None`;
   - the five copied paths all lie under `F`: `win.session_manager.session_file`, `win.tab_send.checkpoint_manager.checkpoint_file`, `win.tab_compose.template_storage.templates_dir`, `win.tab_recipients.list_storage.lists_dir`, and the `baseFilename` of the logger's file handler;
   - `F` holds the expected files and no `*.tmp`.
6. **Show the proof can fail:** repeat with a deliberately incomplete fence — only `config.USER_DATA_DIR` re-pointed — and assert the decoy's fingerprint **does** change. The six derived names still point at the decoy, so its `app.log` grows.

Whole-run proof for the close of the sub-phase: the path kept in step 4 of 8.2 does not exist before the run and does not exist after it.

---

## Traps for the test writer

**Would touch real data**

1. **Building almost any app object creates the data folder.** Even `TemplateEngine()`, `EmailBuilder()` or `ExcelHandler()` calls `get_logger()`, which makes six folders and opens `app.log`.
2. **Re-pointing only `config.USER_DATA_DIR` moves nothing.** All seven names must be set, and as `Path` objects.
3. **Paths are copied at construction.** Changing `config` after an object exists does not move it. The log handler is fixed at the first `get_logger()` in the process.
4. **`monkeypatch` restores the previous value.** If that value is the real path, every fixture teardown re-opens the door. The base state must already be fenced.
5. **Tests placed outside `tests/` do not load `tests/conftest.py`,** so they run unfenced.
6. **The practice window runs outside pytest,** so the conftest fence does not apply to it. It must apply the same fence itself before building anything. `main.main()` on its own calls `config.ensure_directories()`, `setup_logger()`, builds a `ThemeManager` (preferences and registry), imports `win32com.client`, and starts the Outlook connection.
7. **T7 needs the real Outlook.** Its switch must lift only the Outlook block, never the data fence.

**Would pass for the wrong reason**

8. **A fence that only raises is swallowed.** The app catches broad errors in `_save_checkpoint`, `_update_checkpoint`, `_load_checkpoint`, `save_session`, `save_preference` (silently), `OutlookSender.initialize`, `OutlookSender.send_email` and `OutlookInitWorker.run`. A refused Outlook call inside `send_email` comes back as an ordinary failed email and is **written into the checkpoint as a failure**. Record every breach and assert on the record.
9. **Bare `except:` blocks swallow everything:** main.py:80, ui/main_window.py:596, core/outlook_sender.py:428, ui/tab_excel.py:582 and 640.
10. **`load_preference` returns the default on any error.** A test asserting "nothing was restored" passes when the path is simply wrong.
11. **"No `.tmp` file left" does not prove a save is safe.** tests/test_persistence.py:19-26 checks only that. To prove it, make `json.dump` or `os.replace` fail, then check that the old content survives and that the `.tmp` file is what stays.
12. **`progress_percent` is absent until the first record.** The three completion keys exist only after `complete_session`. `last_updated` is not refreshed at completion.
13. **`complete_session` re-reads the file, not memory.** If the file is missing or unreadable it changes nothing on disk, yet still returns a normal summary.
14. **`start_session` does not clear the in-memory copy.** If its write fails, the next record writes the previous session's dictionary with the new rows in it.
15. **The restore question always says `Template: Custom` and `Recipients: 0 selected`** (6.4). A test that expects real values there is describing a different app.
16. **The existing "empty session" test uses a hand-written empty body.** The bug hunt (`.build-docs/BUG_HUNT_advanced_email_tool.md`, note T2) says the real editor's empty HTML still counts as content. Not verified here.

**Would hang**

17. **Unanswered modal boxes freeze the run under the offscreen platform.** On the data paths these are:
    - the restore question (from `start_background_init()` when the folder holds a meaningful session);
    - `Excel File Not Found`;
    - `New Outlook Detected`;
    - `Sending in Progress` at close;
    - `Could not save session.`;
    - every `InputDialog.get_text` (`dialog.exec_()`, dialogs.py:315);
    - every file dialog, `QColorDialog.getColor`, and `menu.exec_`.

    Each tab module holds its own `show_error` / `show_info` / `show_warning` / `show_question` names (ui/tab_send.py:16, ui/main_window.py:21, ui/tab_excel.py:20, ui/tab_compose.py:16, ui/tab_attachments.py:16, ui/tab_recipients.py:15), and several call `QMessageBox` directly.
18. **Blocking Outlook by making the connection fail triggers `detect_new_outlook()`:** the real `tasklist` (up to 5 seconds) and the registry. On a PC running New Outlook it also opens the modal warning. Replace `ui.tab_send.detect_new_outlook`, not only the `core` name.
19. **A real send waits between emails.** The delay box cannot go below 1 (`self.interval_spin.setRange(1, 30)`, tab_send.py:225). A batch of 8 sleeps at least 7 seconds unless `OutlookSender._interruptible_sleep` is replaced.
20. **A worker thread still running when its test ends** can crash the whole run. An uncaught error inside a Qt slot or `QThread.run` can abort the interpreter. (Library behaviour, not verified here.) Wait for every worker to finish.

**Would flake**

21. **The checkpoint is written from the worker thread.** Reading the file while the worker runs can make its `os.replace` fail on Windows; `_save_checkpoint` swallows that, leaving a silently missing update. (Windows behaviour, not verified here.) Read after the worker has finished.
22. **Time values.**
    - `session_id` has one-second resolution, so two sessions started in the same second share an id.
    - `started_at` and `last_updated` come from separate clock reads.
    - The ISO text drops the fraction when microseconds are 0.
23. **The console log handler keeps the `stderr` of the moment it was made.** A logger set up in one test and reused in the next writes to a closed capture stream. (Library behaviour, not verified here.) Reset the logger per test.
24. **The log handler holds `app.log` open.** Close it before the temporary folder is removed.
25. **Setting `_logger = None` without removing handlers** makes `get_logger()` return the old file handler and call `ensure_directories()` on every call. Attaching your own handler to the app's logger first has the same effect.
26. **Theme depends on the PC.** A `ThemeManager` with theme `system` reads the PC's light/dark setting, leaves a stylesheet on the shared `QApplication`, and changes the colours the Excel tab uses (tab_excel.py:578-590).
27. **The lists and templates drop-downs read every `*.json` in their folder.** Files left by another test appear in them. Use a fresh folder per test.
28. **List and template file names are cleaned.**
    - `GST (Q2)` is stored as `GST Q2.json`, while the `name` inside stays `GST (Q2)`.
    - Two names that differ only in removed characters share one file.
    - Names are cut at 50 characters.
    - The Recipients tab recovers the name from the drop-down text with `text.rsplit(" (", 1)[0]` (tab_recipients.py:137).
29. **The inline-image temp file stays behind** whenever the stand-in Outlook refuses the attachment (section 7). Count the files in the redirected temp folder; do not assume they are removed.
30. **`AutoSaveManager.start(0)` keeps the old interval** (`if interval:`). A window that is never closed keeps its 180-second timer alive. `save_now()` at close writes a session even during a send.

---

# Re-check by a second reader

# Re-check of the fact sheet: state-and-paths

Read-only. Nothing was run, edited or created, and no `.app_data` folder was opened. Checked against `C:\Apps-dev\advanced_email_tool` on branch `record-of-a-run`, HEAD `104d267`. Paths below are relative to that root.

**Verdict.** Every quoted user-visible text, log line, dictionary key, constant, signature marked "(exact)" and file:line reference I checked matches the code character for character. The faults are in a few statements of behaviour or order, and in two steps of the recipe (section 8).

The sheet's "state of the copy" paragraph is correct: `.app_data`, `pytest.ini`, `__pycache__`, `.pytest_cache`, `tests/__init__.py` and a root `__init__.py` are all absent; `tests/` holds `conftest.py` and 19 test files; only `.build-docs/BUILD_PLAN.md` and `.build-docs/DECISIONS_LOG.md` have uncommitted edits.

---

## Wrong

1. **Section 8.4, steps 4 then 5: three assertions are false in the order written.** Step 4 ends with "close the window"; step 5 then asserts `has_saved_session()` is false and `load_preference('window_geometry')` is `None`.
   - `closeEvent` always writes both: ui/main_window.py:678 `self.auto_save_manager.save_now()`, and :682-686 `save_preference('window_geometry', bytes(self.saveGeometry().toBase64()).decode('ascii'))`.
   - `has_saved_session()` is only `return self.session_file.exists()` (data/session_manager.py:132), so it is true after any close.
   - `has_incomplete_session()` is false only if `complete_session` ran after the last `start_session`.
   - These three hold only straight after `MainWindow()` is built, before any of step 4's writes.

2. **Section 8.2, step 9.2 ("fail the test if the recorders from steps 3 and 7 saw anything") would turn existing green tests red.**
   - `OutlookInitWorker.run` calls `pythoncom.CoInitialize()` unconditionally (ui/tab_send.py:110-114), even when `initialize` is replaced.
   - Two existing tests run that worker, three times in all: tests/test_tab_send_startup.py:68, :82 and :92.
   - `_get_fresh_outlook` also calls `pythoncom.CoInitialize()` before any dispatch (core/outlook_sender.py:149-151).
   - A `sys.modules["pythoncom"]` stand-in that counts every use as a breach therefore fails those two tests, though neither reaches Outlook. The recorder must tell `CoInitialize` apart from `EnsureDispatch` / `Dispatch`.

3. **Section 2.2: "These never call the logger and create nothing: … `utils/file_utils.py` … and every widget in `ui/components/`" is overstated.**
   - `write_json_atomic` creates `<target>.tmp` and the target (utils/file_utils.py:27-29). `save_preference` creates `preferences.json` (:54).
   - Components reach it after any file pick: ui/components/dialogs.py:117-125 (`_remember_dir`).
   - What is true: none of them calls `get_logger()` or `config.ensure_directories()`.
   - Consequence the sheet lacks: `save_preference` never creates the folder. If the parent of `config.PREFERENCES_FILE` does not exist yet, the write fails and is swallowed (file_utils.py:53-56), so nothing is saved and `load_preference` returns the default.

4. **Section 4.4, "Read by: `list_templates()` … after save or delete."** The plain `Save` path does not refresh the drop-down. ui/tab_compose.py:222-223 is only `self._status_message(f"Template '{name}' saved")`. `_refresh_template_list()` runs after `Save As...` (:253-255) and after Delete (:275-277), and at construction (:73).

5. **Trap 8 and section 4.5: `save_preference` is not always silent.** utils/file_utils.py:52 `prefs[key] = value` sits outside both `try` blocks (:45-50 and :53-56). If `preferences.json` holds valid JSON that is not an object (`[]`, `null`, `"x"`, `3`), it raises `TypeError` to its caller: `closeEvent` (main_window.py:683) or `_remember_dir` (dialogs.py:125).

6. **Section 1.4: "`data/__init__.py:8-11` binds all four as `data.X`"** follows a list of five classes. `AutoSaveManager` is not bound there (data/__init__.py:8-18 names only `SessionManager`, `TemplateStorage`, `RecipientListStorage`, `CheckpointManager`). `data.AutoSaveManager` does not exist; it lives only at `data.session_manager.AutoSaveManager` and `ui.main_window.AutoSaveManager`.

7. **Paraphrases presented as code** (content right, text not verbatim):
   - `ensure_directories()` (config.py:34-38) is not a one-liner. It has the docstring `"""Create all required directories if they don't exist."""` and the list breaks after `SESSIONS_DIR, `.
   - `save_list` really is `save_list(self, name: str, selected_indices: List[int], description: str = "", source_file: str = "", recipient_emails: Optional[List[str]] = None) -> Tuple[bool, str]` (data/recipient_lists.py:54-61).
   - `save_template` really is `save_template(self, name: str, subject: str, body: str, description: str = "") -> Tuple[bool, str]` (data/template_storage.py:54-60).

Nothing else in the sheet was found wrong.

---

## Missing

### A. Existing tests the fence must not break

- **Fixtures in tests/conftest.py to keep** (many existing tests use them):
  - `qapp` (:17-23): `@pytest.fixture(scope="session")`, `app = QApplication.instance() or QApplication([])`, never quit.
  - `wait_until` (:26-40): `_wait(condition, timeout_ms=5000, message="condition")`, failing with `pytest.fail(f"Timed out waiting for: {message}")`.
- **Existing tests write plain files into the top level of their own `tmp_path`,** after construction:

| File | Where |
|---|---|
| `send_checkpoint.json` | test_checkpoint.py:19, test_send_ux.py:29, test_tab_send_resume.py:30, test_tab_send_test_email.py:36 |
| `cp.json` | test_polish.py:242, test_compose_debounce.py:75 |
| `session.json` | test_polish.py:240 |
| `current_session.json` | test_persistence.py:15 |
| `preferences.json` | test_polish.py:23 (via `monkeypatch.setattr(config, "PREFERENCES_FILE", path)`) |
| list files | test_recipient_lists.py:18 and :106 |

- **They also look at `tmp_path` non-recursively:**
  - `assert list(tmp_path.glob("*.tmp")) == []` (test_persistence.py:26);
  - `lists_dir = tmp_path`, then `self.lists_dir.glob("*.json")` (data/recipient_lists.py:240);
  - attachment scans of `tmp_path` with the default `recursive: bool = False` (core/attachment_matcher.py:37-41; tests/test_attachment_matcher.py:13, test_polish.py:202, test_new_session_reset.py:76), where only `entry.is_file()` entries count (utils/file_utils.py:308-310).
  - So a per-test fence may add sub-folders under `tmp_path`, but no plain file at its top level, and above all no `*.json` or `*.tmp`.
- **Objects built today with no redirect at all:**
  - `TabCompose()` (test_compose_debounce.py:18, test_new_session_reset.py:55);
  - `TabRecipients()` (test_recipient_selection.py:12);
  - `TabSend()` (test_tab_send_startup.py:55);
  - `MainWindow()` with only the checkpoint moved (test_compose_debounce.py:73-75; teardown is only `win.auto_save_manager.stop()` at :77, the window is never closed);
  - test_polish.py:239-242 moves session, checkpoint and preferences, but not templates or lists.

### B. Modal boxes on the state paths that trap 17 leaves out

Those marked "direct" call `QMessageBox` itself, so patching a module's `show_*` name does not answer them.

| Where | Kind | Exact text |
|---|---|---|
| ui/tab_send.py:592-597, immediately before `start_session` | direct `QMessageBox.question` | title `f"Confirm {action.title()}"`, giving `Confirm Send` or `Confirm Display`; text `f"Are you sure you want to {action} {len(self._emails)} emails?"`; buttons `QMessageBox.Yes \| QMessageBox.No` |
| ui/main_window.py:665-671 | direct | `"Sending in Progress"`, `"Emails are still being sent. Are you sure you want to exit?\n\n"` + `"Progress will be saved and can be resumed."` |
| ui/main_window.py:619-623, before `clear_session()` | `show_question` | `"New Session?"`, `"This will clear all current data. Continue?"` |
| ui/tab_recipients.py:204-209 | direct | `"Overwrite?"`, `f"List '{name}' already exists. Overwrite?"` |
| ui/tab_recipients.py:240-245 | direct | `"Delete List?"`, `f"Are you sure you want to delete '{name}'?"` |
| ui/tab_compose.py:238-243 | direct | `"Overwrite?"`, `f"Template '{name}' already exists. Overwrite?"` |
| ui/tab_compose.py:266-271 | direct | `"Delete Template?"`, `f"Are you sure you want to delete '{name}'?"` |
| ui/tab_send.py:757 | `show_info` | `"Complete"`, `f"Successfully sent {sent} emails!"` |
| ui/tab_send.py:759-765 | `show_warning` | `"Complete with Errors"`, `f"Sent: {sent}\nFailed: {failed}\n\n"` + `f"Use 'Retry {failed} Failed' to send again to just "` + `f"those recipients."` |
| ui/tab_send.py:753 | `show_warning` | `"Sending Stopped"`, the abort reason (below) |
| ui/tab_send.py:816 | `show_error` | `"Send Error"`, the error text |
| ui/tab_send.py:672 and :682-688 | `show_error` | `"Resume Failed"` |
| ui/tab_send.py:783 | `show_error` | `"Nothing to Retry"`, `"No failed recipients found."` |

- The abort reason is `f"Stopped after {consecutive_failures} consecutive failures — "` + `"Outlook may be unavailable. Fix the problem, then use "` + `"Resume to continue."` (core/outlook_sender.py:512-516).
- The end-of-run boxes open **after** the checkpoint call at tab_send.py:730-733.
- Name prompts: `InputDialog.get_text(self, "Save Recipient List", "Enter list name:", "")` (tab_recipients.py:195-200) and `InputDialog.get_text(self, "Save Template", "Enter template name:", "")` (tab_compose.py:229-234). The value is stripped: `return self.input.text().strip()` (dialogs.py:299).
- `ui.tab_recipients.InputDialog` and `ui.tab_compose.InputDialog` are one class object. The existing patch at tests/test_recipient_lists.py:99-103 therefore changes both.
- Dialog functions imported inside functions (looked up on `ui.components.dialogs` at call time, not on the tab module): `show_file_dialog` (tab_compose.py:448; rich_text_editor.py:639) and `show_files_dialog` (file_list.py:128).
- Not in the app's code: `QInputDialog` and `QProgressDialog` are imported but never called; `.exec_(` appears only at main.py:70, dialogs.py:315 and :478, file_list.py:198, recipient_list.py:333.

### C. Facts the decoy proof (section 8.4) needs

- **Widgets:** `win.tab_compose.template_combo` (tab_compose.py:69) and `win.tab_recipients.lists_combo` (tab_recipients.py:58).
- **First items:** `-- New Template --` (tab_compose.py:72, :180) and `-- Select Saved List --` (tab_recipients.py:60, :117).
- **Template item text:** `template['name']` (tab_compose.py:184), taken from the file's `name` key, else `file_path.stem` (template_storage.py:184).
- **List item text:** `f"{lst['name']} ({lst['count']})"` (tab_recipients.py:121), with `name` defaulting to `file_path.stem` and `count` to `0` (recipient_lists.py:246-247). A decoy list therefore shows as `<name> (<count>)`, not as the bare name.
- **A JSON file that is not an object** is skipped with a WARNING: `Error reading list file {file_path}: {e}` (recipient_lists.py:253) or `Error reading template file {file_path}: {e}` (template_storage.py:191).
- **What a pristine build and close leave behind** (from the code, not run):
  - `MainWindow()` alone leaves the five sub-folders and `logs/app.log`, and no other file.
  - `.close()` adds `sessions/current_session.json` and a `preferences.json` holding only `window_geometry`.
  - No checkpoint file exists until a send starts.
- **`closeEvent` order** (main_window.py:661-689): the sending question; `save_now()`; `stop()` (logs `Auto-save stopped`); `save_preference('window_geometry', …)`; log `Application closing`; `event.accept()`. It waits for no thread and closes no log.
- **`closeEvent` runs on `close()` of a window that was never shown.** Evidence: tests/test_polish.py:259-264 relies on it (not run here).

### D. Return values and log lines of the state classes (for checks that pin today's behaviour)

- **`save_list`:** `(False, "List name is required")`; `(False, "No recipients selected")`; `(True, f"List {action} with {len(selected_indices)} recipients")` with `action` `"updated"` or `"saved"`; `(False, f"Error saving list: {e}")`. Log: `Recipient list {action}: {name} ({len(selected_indices)} recipients)` (recipient_lists.py:76-117).
- **`delete_list`:** `(False, "List not found")`; `(True, "List deleted")`; `(False, f"Error deleting list: {e}")` (:216-228).
- **`save_template`:** `(False, "Template name is required")`; `(False, "Template must have subject or body")`; `(True, f"Template {action} successfully")`; `(False, f"Error saving template: {e}")` (template_storage.py:73-112).
- **`delete_template`:** `(False, "Template not found")`; `(True, "Template deleted")` (:157-162).
- **`clear_session`** returns `True` even with no file; `Session cleared` is logged only when a file was removed (session_manager.py:171-175).
- **`load_session`** logs `Session loaded from disk` at INFO on success (:89). The restore path calls it twice (main_window.py:568, :611).
- **`ThemeManager.save_preference` and a damaged `preferences.json`:** the `json.load` at theme_manager.py:67-68 raises inside the `try`, so the file is **not** rewritten and only the warning is printed. `utils.file_utils.save_preference` on the same file starts from `{}` and overwrites it (file_utils.py:44-54).

### E. Other state facts

- **`MainWindow()` reads `preferences.json` a second time when a theme manager is registered:** `_setup_menu()` calls `_update_theme_menu_state()` (main_window.py:153), which calls `theme_manager.load_preference()` (:181-183). The sheet's step list in 2.2 omits it.
- **The logger has exactly two handlers after set-up, in this order:** the file handler, then the console handler (utils/logger.py:75-76).
- **The literal `.app_data` appears in code only at config.py:24.** Nothing requires the fence's temporary folder to carry that name.
- **`send_email` returns before any Outlook object is touched** when `_initialized` is false: `return False, "Outlook not initialized"` (outlook_sender.py:295-296); and `return False, "No recipients specified"` (:298-299).
- **The wording of a refusal changes which branch runs.**
  - `initialize` returns `"Microsoft Outlook is not installed"` if the error text contains `not registered`, and `"Cannot start Outlook. Please ensure Outlook is properly configured."` if it contains `cannot start`. Neither of these logs anything.
  - Otherwise it logs `Outlook initialization failed: {e}` and returns `f"Failed to connect to Outlook: {e}"` (outlook_sender.py:133-141).
  - `friendly_send_error` maps `-2147467260`, `operation aborted`, `rpc server`, `server unavailable`, `-2147023174`, `not registered`, `invalid class string`, `unknown recipient`, `address is not valid`; anything else becomes `f"Error: {raw_error}"` (:25-38).
- **`EnsureDispatch` failure falls back to `Dispatch`** (outlook_sender.py:117-121 and :152-157), so a stand-in must refuse both.
- **Worker threads.**
  - There are five `QThread` classes: `ScanWorker` (tab_attachments.py:24), `ExcelLoadWorker` (tab_excel.py:29), `SendWorker` (tab_send.py:39), `OutlookInitWorker` (:100), `TestSendWorker` (:131).
  - The app never calls `.wait()`, `.quit()` or `.terminate()` on any of them, `closeEvent` included.
  - `SendWorker` defines its own `finished = pyqtSignal(dict)` (tab_send.py:44) and `ScanWorker` its own `finished = pyqtSignal(int, str)` (tab_attachments.py:27); both are emitted from inside `run()`, before the thread has ended.
  - In the worker, `self.progress.emit(...)` (tab_send.py:67) comes **before** the checkpoint record (:70-73). All records are done before `self.finished.emit(results)` (:91).
  - `start_outlook_init()` returns silently while the previous init worker is still running (tab_send.py:374-375).
- **`_interruptible_sleep` is a `@staticmethod`** (outlook_sender.py:533-534), called as `self._interruptible_sleep(interval, cancel_check)` (:523).
- **Clock targets beyond the four data modules in 8.1 F:** `core.attachment_matcher.datetime` (:11, used at :95 and :358) and `ui.components.progress_log.datetime` (:8, used at :111 for `"[%H:%M:%S]"`). ui/main_window.py takes `datetime` from the standard-library module inside functions (:586, :699), so it has no module attribute to patch.
- **`.gitignore` ignores these names at any depth:** `sessions/` (:75), `checkpoints/` (:76), `logs/` (:81), `*.log` (:82), `recipient_lists/` (:88), `*.tmp` (:93), `*.bak` (:95), `lib/` (:19), `var/` (:23), `build/`, `dist/`, `downloads/`, `.app_data/` (:72). `templates/` is **not** ignored (:85 is a comment).
- **For the practice window:** `resources/style.qss` and `resources/style_dark.qss` both exist. `main.main()` sets the two High-DPI attributes before it creates `QApplication(sys.argv)` (main.py:27-31) and blocks in `app.exec_()` (:70).

---

## Confirmed as especially important

1. **The seven path names are computed once at import** (config.py:21-31, :109). There is no `from config import` anywhere in the app or the tests, and every `config.X` use is inside a function body (full grep).
2. **The five freeze points and their lines:** utils/logger.py:59-65; data/checkpoint.py:36-37; data/session_manager.py:36; data/recipient_lists.py:32; data/template_storage.py:32. `PREFERENCES_FILE` is read on every call (file_utils.py:36, :47, :54; theme_manager.py:49-50, :66-67, :72).
3. **The logger's two early returns** (utils/logger.py:35-36 and :46-47; the second does not set `_logger`; `_logger = logger` only at :78), and that nothing in the app removes handlers, changes `propagate` or resets `_logger`.
4. **Nothing is created at import.** No module-level `get_logger()` call exists; the constructor list in 2.2 and the six `ensure_directories()` callers are complete and correctly numbered.
5. **`write_json_atomic` is quoted verbatim** (file_utils.py:25-29). The two non-atomic writers are also verbatim: template_storage.py:103-104 and theme_manager.py:72-73.
6. **The checkpoint file's keys and order:** ten keys at start (checkpoint.py:88-99); `progress_percent` added as the last key on the first record (:151-153); `completed_at`, `final_completed`, `final_failed` added only by `complete_session` (:197-200), which does not refresh `last_updated`; `suspend_session` and `resume_session` write nothing. The four `except` blocks are verbatim.
7. **The Send tab wiring:** the `start_session` calls at tab_send.py:609-612 and :792-795 never pass `excel_file`; `complete_session(success=True)` at :733 is the only call; `_on_error` (:802-816) calls neither `suspend_session` nor `complete_session`; the three-failure check (outlook_sender.py:511-518) comes before the "last one" test at :522.
8. **The session's twelve keys in order** (main_window.py:494-507) plus `_metadata` (session_manager.py:55-58).
9. **The restore question, verbatim with its four emoji** (main_window.py:599-608), and why it always reads `Template: Custom` and `Recipients: 0 selected` (session_manager.py:157 and :149-150).
10. **Everything outside the data folder is quoted exactly:** `tasklist` and registry (outlook_sender.py:50-70); temp file and its removal (:407-432); theme registry key (theme_manager.py:85-96); Explorer (file_list.py:200-208). pywin32, `subprocess`, `winreg` and `tempfile` are imported only inside functions.

---

## Traps for the test writer (not already in the sheet)

1. **`git status` cannot prove the real folder is untouched.** `.app_data/` is ignored (.gitignore:72). Check the disk.
2. **Committed test data under a folder named `sessions`, `checkpoints`, `logs`, `recipient_lists` or `lib`, or named `*.log` / `*.tmp` / `*.bak`, is silently left out of every commit** (.gitignore:19, :75-93). This matters for `tests/golden/`.
3. **A "send" against a sender whose `_initialized` is false never reaches the stand-in.** Every email "fails" with `Outlook not initialized`, is written to the checkpoint as a failure, and the run stops after three. A test can pass for the wrong reason.
4. **A refusal message containing `not registered`, `cannot start`, `rpc server` and the like** changes the branch and the user text (section E).
5. **Replacing `_interruptible_sleep` on the class with a plain function** changes the call shape (the instance arrives as the first argument). Wrap it in `staticmethod(...)`.
6. **Waiting for the `finished` signal of `SendWorker` or `ScanWorker` is not waiting for the thread.** Use `worker.wait()`. The app itself never waits, so a thread can outlive its test.
7. **A test that reads the checkpoint as soon as a `progress` signal arrives can be one record behind** (emit comes before the record).
8. **`save_preference` then `load_preference` as the first act in a fresh fenced folder returns the default,** because the folder does not exist until the first `get_logger()` or data-class constructor.
9. **`preferences.json` holding non-object JSON makes `save_preference` raise inside `closeEvent`.** An uncaught error inside a Qt virtual method can abort the interpreter (library behaviour, not verified here).
10. **`sys.modules` stand-ins:** `import win32com.client` binds the name `win32com`, and the code then reads `win32com.client.gencache`. The `win32com` stand-in must itself carry a `client` attribute pointing at the `win32com.client` stand-in; otherwise the `AttributeError` is swallowed as an ordinary "Failed to connect to Outlook". (Library behaviour, not verified here.)
11. **A stand-in that calls `pytest.fail()` from inside app code** raises an exception the app's `except Exception:` blocks do not catch, so it can escape `QThread.run`. (Library behaviour, not verified here.) Record the breach and assert on the record afterwards.
12. **Replacing `subprocess.run`, `subprocess.Popen` or `winreg.OpenKey` on the standard-library modules for the whole session** also catches any library that uses them. Whether pytest, PyQt5 or openpyxl do so during this suite: unsure, not verified here.
13. **`RotatingFileHandler` is itself a kind of `StreamHandler`** (library behaviour, not verified here). Picking "the console handler" by `isinstance(h, logging.StreamHandler)` also picks the file handler; use the order in utils/logger.py:75-76 or the exact type.
14. **`class TestSendWorker` (ui/tab_send.py:131) starts with `Test`.** Imported at the top of a test module, pytest tries to collect it and warns. (Library behaviour, not verified here.) Import it inside a function.
15. **Never call `main.main()` under pytest:** it builds a second `QApplication` (main.py:31) and blocks in `app.exec_()` (:70).
16. **A leaked window's 180-second auto-save fires inside a later test.** It writes to the old test's frozen `session_file` and logs through the current test's handlers.
17. **The rules given to helper agents forbid opening any folder named `.app_data`.** If the fence names its temporary folder that, later agents cannot inspect a failing test's data. The code needs no particular name (config.py:24 is the only place it appears).
