# Phase 0.1 facts — Existing tests

> **What this file is.** A fact sheet about the app as it stands in version 1.8.0, gathered on
> 21-11-2026 by a read-only reader (a Claude Fable 5.2 sub-agent) for the plan of sub-phase 0.1,
> `Phase 0.1 Plan - Safety net.md`, which cites it. It describes today's code and decides nothing.
> Line numbers are those of commit `104d267` (the app's code is unchanged since `f5b9511`, v1.8.0).
> It was not re-checked by a second reader.
> Where this sheet and the code differ, the code is right: tell the coder.

---

# The 82 existing tests, and what they do to the machine they run on

**Read to the last line:** all 20 files in `tests/`; `config.py`, `main.py`, `requirements.txt`, `.gitignore`; `utils/logger.py`, `utils/file_utils.py`, `utils/theme_manager.py`; all of `data/`; `core/outlook_sender.py`, `core/attachment_matcher.py`, `core/excel_handler.py`, `core/email_builder.py`; `ui/main_window.py`, every `ui/tab_*.py`, every `ui/components/*.py`. Also weak-test notes T1 to T3 in both bug-hunt files, Codex findings 24 to 28, RESUME_CONTEXT lessons, the 0.1 block and Section 8 of BUILD_PLAN, and Decisions Log Sessions 0 and 2.

**Nothing was run.** Every "what happens" below comes from reading the code. Statements about pytest, PyQt5, pytest-qt or Python's logging that cannot be read in this repository are marked **[lib]**: they are from my knowledge of those libraries, not checked here.

**Not checked:** which packages are installed on this PC (outside my reading area). See section 8.

**State of the working copy:**
- Branch `record-of-a-run`, HEAD `104d267`.
- `git status --short --ignored` lists only two modified documents (`.build-docs/BUILD_PLAN.md`, `.build-docs/DECISIONS_LOG.md`). So there is no `.app_data`, `__pycache__` or `.pytest_cache` here: the tests have apparently never been run in this copy.
- Not found: `pytest.ini`, `pyproject.toml`, `setup.cfg`, `tox.ini`, a root `conftest.py`, `tests/__init__.py`, `requirements-dev.txt`.

---

## 1. `tests/conftest.py` in full

```python
 1  """
 2  Shared pytest fixtures for the Advanced Email Tool test suite.
 3  """
 4
 5  import os
 6  import sys
 7
 8  # Make the app importable from the tests directory
 9  sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
10
11  # Render Qt widgets offscreen so tests never flash windows
12  os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
13
14  import pytest
15
16
17  @pytest.fixture(scope="session")
18  def qapp():
19      """Single QApplication shared by all widget tests."""
20      from PyQt5.QtWidgets import QApplication
21
22      app = QApplication.instance() or QApplication([])
23      yield app
24
25
26  @pytest.fixture
27  def wait_until(qapp):
28      """Spin the event loop until a condition holds (or fail the test)."""
29      import time
30
31      def _wait(condition, timeout_ms=5000, message="condition"):
32          deadline = time.time() + timeout_ms / 1000
33          while time.time() < deadline:
34              qapp.processEvents()
35              if condition():
36                  return True
37              time.sleep(0.01)
38          pytest.fail(f"Timed out waiting for: {message}")
39
40      return _wait
```

| Lines | What it does |
|---|---|
| 5-6 | Standard library only. No app module is imported by conftest. |
| 9 | Puts the project root (the parent of `tests/`) at position 0 of `sys.path`. This is what makes `import config`, `core`, `ui` work. It also means a file at the project root shadows an installed package of the same name (RESUME_CONTEXT lesson 14 relies on this). |
| 12 | `setdefault`: sets `QT_QPA_PLATFORM=offscreen` only if the variable is not already set. It runs at conftest import, before any QApplication exists. |
| 17-23 | `qapp`, session scope. Reuses an existing QApplication or makes `QApplication([])`. Nothing follows the `yield`: the application is never quit or cleaned up. |
| 26-40 | `wait_until`, function scope, needs `qapp`. Returns `_wait(condition, timeout_ms=5000, message="condition")`. It loops until a wall-clock deadline (`time.time()`): process Qt events, test the condition, sleep 10 ms. On timeout it calls `pytest.fail("Timed out waiting for: <message>")`. |

**What conftest does not have:** no autouse fixture, no hook (`pytest_configure` and the like), no `pytest_plugins`, no redirect of any `config` path, no Outlook block, no dialog stand-in, no teardown.

---

## 2. The 20 files

I count **82 test functions**. All are plain module-level `def test_…`; there are no test classes and no parametrising, so 82 items are collected. `git grep -c '^def test_'` gives the same per-file numbers and the same total. There are 27 `@pytest.fixture` definitions (2 in conftest).

"Collection time" means module-level imports, which run when pytest reads the file.

| # | File | Tests | Covers | App modules at collection time | App modules inside fixtures or tests |
|---|---|---|---|---|---|
| – | `conftest.py` | 0 | Path, off-screen platform, `qapp`, `wait_until` | none | `PyQt5.QtWidgets` (20) |
| 1 | `test_attachment_matcher.py` | 2 | Rescan picks up new and deleted files | `core.attachment_matcher` (7) | – |
| 2 | `test_checkpoint.py` | 5 | Checkpoint rows, suspend, resume, complete, old int form | `data.checkpoint` (12) | – |
| 3 | `test_compose_debounce.py` | 5 | 300 ms debounce, flush, pictures not extracted per keystroke | none | `ui.tab_compose` (16); `core.outlook_sender`, `ui.main_window` (65, 71) |
| 4 | `test_excel_handler.py` | 3 | Loaded workbook is not locked; re-read | `openpyxl`, `core.excel_handler` (12-15) | – |
| 5 | `test_new_session_reset.py` | 5 | `reset()` of three tabs; `has_meaningful_content` | `data.session_manager` (12) | `ui.tab_excel` (20), `ui.tab_compose` (53), `ui.tab_attachments` (68) |
| 6 | `test_outlook_sender_attachments.py` | 2 | Failed attachment blocks the send | `core.email_builder`, `core.outlook_sender` (11-12) | – |
| 7 | `test_outlook_thread_safety.py` | 2 | `is_online` and `refresh_accounts` use a fresh connection | `core.outlook_sender` (14) | – |
| 8 | `test_persistence.py` | 3 | Session save and load; auto-save timer and pause | `data.session_manager` (9) | – |
| 9 | `test_polish.py` | 12 | Preferences, drag-drop, validation count, preview position, size warning, Test Matching, step ticks, geometry on close | `PyQt5.QtCore`, `PyQt5.QtGui` (11-12) | `config` (21, 169); `utils.file_utils` (29); `ui.tab_excel` (47-50); `core.email_builder`, `ui.tab_preview` (114-115); `ui.tab_attachments` (190-198); `core.outlook_sender`, `ui.main_window` (231-237) |
| 10 | `test_recipient_lists.py` | 6 | Saved lists store emails; `resolve_selection`; one end-to-end through the tab | `data.recipient_lists` (12) | `ui.tab_recipients` (93-94) |
| 11 | `test_recipient_selection.py` | 4 | Selection kept or lost across `set_data` | none | `ui.tab_recipients` (10) |
| 12 | `test_recipient_table.py` | 8 | Checkable items, debounced search, filter-aware select | `PyQt5.QtCore` (14) | `ui.components.recipient_list` (19) |
| 13 | `test_send_batch.py` | 6 | Batch loop: cancel, before-send callback, three-failure stop, friendly errors | `core.email_builder`, `core.outlook_sender` (9-10) | – |
| 14 | `test_send_ux.py` | 4 | ETA text, cancel without question, retry failed, stopped run stays resumable | `core.email_builder` (8) | `core.outlook_sender` (13), `ui.tab_send` (19, 25, 41) |
| 15 | `test_tab_excel_async_load.py` | 4 | Threaded Excel load | `openpyxl` (12) | `ui.tab_excel` (32-37), `core.excel_handler` (60) |
| 16 | `test_tab_excel_mapping.py` | 2 | `set_column_mapping` round trip | none | `ui.tab_excel` (18) |
| 17 | `test_tab_send_resume.py` | 4 | `_on_finished` and `_resume_sending` against the checkpoint | `core.email_builder` (7) | `core.outlook_sender` (12), `ui.tab_send` (19, 26) |
| 18 | `test_tab_send_startup.py` | 3 | Deferred Outlook connection, reconnect by Refresh | none | `core.outlook_sender` (19), `ui.tab_send` (47, 53) |
| 19 | `test_tab_send_test_email.py` | 2 | Test email uses the chosen account, runs in a worker | `core.email_builder`, `PyQt5.QtWidgets` (14-15) | `core.outlook_sender` (20), `ui.tab_send` (26, 32) |

Facts that follow from the imports:

- **`config` is first imported at collection**, by `test_attachment_matcher.py:7` (through `core/__init__.py` and `core/validators.py:11`). `tests/conftest.py` is loaded before any test file **[lib]**.
- **Importing any app module has no side effect on disk.** Every `get_logger()` and every `config.ensure_directories()` call sits inside a constructor or function; none is at module level. The only module-level state is `utils/logger.py:16` (`_logger`) and `utils/theme_manager.py:182` (`_theme_manager`).
- **No app module uses `from config import …`.** All read `config.X` at call time, so changing attributes on the imported `config` module takes effect.
- **Importing any `ui.*` module imports the whole window** (`ui/__init__.py:7` imports `ui.main_window`, which imports all six tabs and `data.session_manager`).
- **No test imports `main`.** So `main.py`'s start-up never runs: `ensure_directories()`, the logger start line, `ThemeManager`, `_check_dependencies()`, `window.start_background_init()`.
- **Never called by any of the 82:** `MainWindow.start_background_init`, `_check_restore_session`, `_new_session`, `_save_session`, the profile functions; `TabSend._start_sending`; any `SendWorker` or `ScanWorker`; any file dialog; any button `.click()`. Tests call private methods directly.

---

## 3. Fixtures, helpers, QApplication, Outlook and dialogs, file by file

### 3.1 Per file

| File | Fixtures and helpers (lines) | What is patched, and when it is undone |
|---|---|---|
| `test_attachment_matcher.py` | `matcher(tmp_path)` (10-15): `AttachmentMatcher()`, `set_directory(str(tmp_path))`, asserts ok | Nothing. No teardown. |
| `test_checkpoint.py` | `manager(tmp_path)` (15-20): `CheckpointManager()`, then `m.checkpoints_dir = tmp_path` and `m.checkpoint_file = tmp_path / "send_checkpoint.json"` | Plain attribute assignment, never undone (the object is dropped). |
| `test_compose_debounce.py` | `compose(qapp)` (14-18): `TabCompose()`. `window(qapp, tmp_path, monkeypatch)` (63-77): builds `MainWindow()`, points the checkpoint at `tmp_path` and `tmp_path / "cp.json"`, `yield win`, then `win.auto_save_manager.stop()` | `OutlookSender.initialize` at class level (67-69), undone by monkeypatch. Line 82-86: `window.tab_compose.get_embedded_images` on the instance. Session file, preferences, templates and lists are **not** redirected. |
| `test_excel_handler.py` | `_write_workbook(path, rows)` (18-25), sheet title `Clients`. `excel_file(tmp_path)` (28-35): `clients.xlsx` with `[["Email","Name"],["a@x.com","A"],["b@x.com","B"]]` | Nothing. |
| `test_new_session_reset.py` | None of its own | Nothing. |
| `test_outlook_sender_attachments.py` | `FakeAttachments`, `FakeMail`, `FakeOutlook` (15-47). `sender_and_mail(monkeypatch)` (50-61) returns a factory `_make(fail_paths=())`. `_email(attachments)` (64-71) | `sender._initialized = True` (plain). `sender._get_fresh_outlook` on the instance, undone by monkeypatch. |
| `test_outlook_thread_safety.py` | `DeadCOMObject`, `FakeAccount`, `FakeAccounts`, `FakeNamespace`, `FakeOutlook` (17-47). `sender(monkeypatch)` (50-58) | `_initialized = True`; `s.outlook` and `s.namespace` set to `DeadCOMObject()` (plain); `_get_fresh_outlook` on the instance. |
| `test_persistence.py` | `manager(tmp_path)` (12-16): `SessionManager()`, then `m.session_file = tmp_path / "current_session.json"` | Plain assignment. Line 52: `manager.save_session = counting_save` (plain, never undone). `auto.stop()` in a `finally` (68). |
| `test_polish.py` | `prefs_file` (19-25); `excel_tab` (45-52); `_drop_event(path)` (55-62); `preview(qapp)` (112-122), returns `(tab, builder)`; `_preview_rows(n)` (125-126); `attachments_tab` (188-204), writes `PAN001_report.pdf` and scans; `window(qapp, tmp_path, monkeypatch, prefs_file)` (229-244) | `config.PREFERENCES_FILE` by monkeypatch (24). `ui.tab_excel.show_error` (49). `ui.tab_attachments.show_info` and `.show_error` (195-196). `OutlookSender.initialize` at class level (233-235). Plain: `win.session_manager.session_file = tmp_path / "session.json"` (240), checkpoint to `tmp_path / "cp.json"` (241-242). Teardown `win.auto_save_manager.stop()` (244). In tests: `excel_tab._load_file` (67, 82); `config.MAX_ATTACHMENT_SIZE_BYTES = 1024` (177). |
| `test_recipient_lists.py` | `storage(tmp_path)` (15-19): `RecipientListStorage()`, then `s.lists_dir = tmp_path` | Plain. In the tab test (92-136): three `show_*` names and `InputDialog.get_text` by monkeypatch (96-103); `tab.list_storage.lists_dir = tmp_path` plain (106). |
| `test_recipient_selection.py` | `tab(qapp)` (8-12): `TabRecipients()`. `_rows(n)` (15-16). `COLUMNS = ["Email", "Name"]` (19) | Nothing. `lists_dir` is never redirected. |
| `test_recipient_table.py` | `widget(qapp)` (17-34): `RecipientListWidget()` with five rows. `_filter(widget, text)` (37-42) applies the filter directly | Line 112-114: `widget._rebuild_table` on the instance. |
| `test_send_batch.py` | `_emails(n)` (13-17). `sender(monkeypatch)` (20-24): `OutlookSender()`, `_initialized = True` | Per test, on the instance: `send_email` (28, 50, 65, 77-81); `_get_fresh_outlook` raising (108). |
| `test_send_ux.py` | `tab(qapp, tmp_path, monkeypatch)` (11-30). `_emails(indices)` (33-37) | `OutlookSender.initialize` at class level (15-17). `ui.tab_send.show_info/show_warning/show_error` (21-23). Checkpoint to `tmp_path / "send_checkpoint.json"`, plain (28-29). In tests: `QMessageBox.question` (69); `tab._send_worker = FakeWorker()` (71); `tab._launch_send` (91). |
| `test_tab_excel_async_load.py` | `excel_file(tmp_path)` (16-27). `tab(qapp, monkeypatch)` (30-39). `_loaded(tab)` (42-43), **never used** | `ui.tab_excel.show_error` and `.show_info` (34-35). Line 68: `ExcelHandler.load_file` at **class** level, replaced by `slow_load` (sleeps 0.3 s in the worker). |
| `test_tab_excel_mapping.py` | `COLUMNS = ["Email", "PAN", "GST"]` (13). `tab(qapp)` (16-25): `TabExcel()`, `t._columns = list(COLUMNS)`, `addItems(COLUMNS)` on all five combos, with signals not blocked and **without** the `-- None --` entry | Nothing. |
| `test_tab_send_resume.py` | `tab` (10-31), same shape as `test_send_ux`. `_emails` (34-38) | As `test_send_ux`. Plus `tab._launch_send` (71-73, 93-95) and `"ui.tab_send.show_error"` replaced by a recorder (97-99). |
| `test_tab_send_startup.py` | `patched_sender(monkeypatch)` (16-42) returns `(calls, result)`. `tab(qapp, patched_sender, monkeypatch)` (45-55) | Class level on `OutlookSender`: `initialize`, `get_accounts`, `is_online`. Module level: `detect_new_outlook` in both `core.outlook_sender` and `ui.tab_send`. The three `show_*` names (49-51). **The checkpoint is not redirected.** |
| `test_tab_send_test_email.py` | `tab(qapp, tmp_path, monkeypatch)` (18-45): also fills `account_combo` with `Personal (a@x.com)` and `Office (office@firm.com)` and sets one `Email`. `FakeMessageBox` (48-59). `_patch_confirm(monkeypatch, answer)` (62-66) | `OutlookSender.initialize` class level; three `show_*`; checkpoint plain (35-36). `FakeMessageBox.answer = answer` (65) is a plain class attribute, not undone. `ui.tab_send.QMessageBox` replaced by `FakeMessageBox` (66). On `tab.outlook_sender`: `select_account`, `get_selected_account`, `send_email` (73-80, 91-104). |

### 3.2 How a QApplication is obtained

- Always through conftest's session-scoped `qapp`, either asked for directly or through `wait_until`.
- One direct use: `QApplication.instance()` at `test_recipient_table.py:73`.
- These tests use no QApplication at all: all of `test_attachment_matcher`, `test_checkpoint`, `test_excel_handler`, `test_outlook_sender_attachments`, `test_outlook_thread_safety`, `test_send_batch`; the first two of `test_persistence`; the first five of `test_recipient_lists`; the last two of `test_new_session_reset`; `test_preferences_round_trip_and_merge`; `test_format_eta_estimates_time_remaining`.
- No test calls `.show()`, `exec_()` or uses `QTest`. Windows are built and never shown.

### 3.3 How Outlook is replaced (exact attribute)

| Where | Patch | Level |
|---|---|---|
| `test_compose_debounce.py:67-69`, `test_polish.py:233-235`, `test_send_ux.py:15-17`, `test_tab_send_resume.py:15-17`, `test_tab_send_test_email.py:22-24` | `monkeypatch.setattr(OutlookSender, "initialize", lambda self: (False, "disabled in tests"))` | Class |
| `test_tab_send_startup.py:24-41` | `OutlookSender.initialize` replaced by `fake_initialize` (records `"initialize"`, sets `self._initialized = True` on success, returns `result["value"]`). `OutlookSender.get_accounts` returns `[SimpleNamespace(name="Office", email="office@firm.com", index=1)]`. `OutlookSender.is_online` returns `(True, "Online")`. `"core.outlook_sender.detect_new_outlook"` and `"ui.tab_send.detect_new_outlook"` both return `False`. | Class and module |
| `test_outlook_sender_attachments.py:55-58` | `sender._initialized = True`; `_get_fresh_outlook` returns `FakeOutlook(mail)` | Instance |
| `test_outlook_thread_safety.py:53-57` | `_initialized = True`; `_get_fresh_outlook` returns `FakeOutlook()` | Instance |
| `test_send_batch.py` | `_initialized = True`; `send_email` replaced by a lambda | Instance |
| `test_tab_send_test_email.py:73-104` | `tab.outlook_sender.select_account`, `.get_selected_account`, `.send_email` | Instance |

Three things worth knowing:

- In the five "disabled in tests" fixtures the patched `initialize` is **never called**, because no test there calls `start_outlook_init()`.
- **One real COM call happens today.** `OutlookInitWorker.run` executes `import pythoncom; pythoncom.CoInitialize()` itself (`ui/tab_send.py:110-114`, inside `try/except Exception: pass`) before it calls the patched `initialize`. So `test_start_outlook_init_connects_in_background` and `test_failed_init_keeps_start_disabled_and_refresh_reconnects` really initialise COM on a worker thread when pywin32 is installed. It does not reach Outlook.
- The real imports of `pythoncom` and `win32com.client` are lazy: `core/outlook_sender.py:107-108` and `149-150`, `ui/tab_send.py:111`, and `main.py:105`.

### 3.4 How message boxes and file dialogs are answered or avoided

| Where | Patch | Effect |
|---|---|---|
| `test_polish.py:49` | `ui.tab_excel.show_error` | No-op |
| `test_polish.py:192-196` | `ui.tab_attachments.show_info`, `.show_error` | Raise `AssertionError("test matching must not open modal dialogs")` |
| `test_recipient_lists.py:96-103` | `ui.tab_recipients.show_info`, `.show_warning`, `.show_error`; `InputDialog.get_text` (an attribute on the shared class from `ui/components/dialogs.py:245`) | No-ops; `get_text` returns `("Mumbai Clients", True)` |
| `test_send_ux.py:21-23`, `test_tab_send_resume.py:22-24`, `test_tab_send_startup.py:49-51`, `test_tab_send_test_email.py:28-30` | `ui.tab_send.show_info`, `.show_warning`, `.show_error` | No-ops |
| `test_send_ux.py:66-69` | `QMessageBox.question`, set on the **real PyQt5 class** (so global while the test runs) | Raises `AssertionError("cancel must not open a confirmation dialog")` |
| `test_tab_excel_async_load.py:34-35` | `ui.tab_excel.show_error`, `.show_info` | No-ops |
| `test_tab_send_resume.py:97-99` | `"ui.tab_send.show_error"` | Records the message |
| `test_tab_send_test_email.py:48-66` | Module global `ui.tab_send.QMessageBox` replaced by `FakeMessageBox` | `question` returns `cls.answer`; `information` returns `cls.Yes` |

- **Never patched anywhere:** `QFileDialog`, the four `show_*_dialog` functions, `show_question`, `QColorDialog.getColor`, `QMenu.exec_`, `QDialog.exec_`, `QMessageBox.about`. They are avoided only because no test calls the code that opens them.
- **Fixtures with no dialog stand-in at all:** both `window` fixtures, `compose`, the three tab tests of `test_new_session_reset`, `test_recipient_selection`'s `tab`, `test_tab_excel_mapping`'s `tab`, `preview`, and `widget`. Any dialog reached in those tests would be a real one.

**Dialog calls that really happen in a passing run today** (by reading). Every one is met by the test's own stand-in:

1. `test_finish_with_failures_offers_retry_of_only_failed_rows`: `show_warning(self, "Complete with Errors", …)` at `ui/tab_send.py:759-765`.
2. `test_aborted_batch_stays_resumable`: `show_warning(self, "Sending Stopped", …)` at 753.
3. `test_full_run_completes_checkpoint`: `show_info(self, "Complete", "Successfully sent 2 emails!")` at 757.
4. `test_resume_with_stale_email_list_shows_error_not_send`: `show_error(self, "Resume Failed", …)` at 682-688.
5. `test_saved_list_selects_same_clients_after_excel_reorder`: `InputDialog.get_text(self, "Save Recipient List", "Enter list name:", "")` at `ui/tab_recipients.py:195-200`.
6. Both test-email tests: `QMessageBox.question(self, "Send Test Email", …)` at `ui/tab_send.py:540-548`.
7. Conditionally, `test_test_send_runs_off_the_ui_thread`: `show_info(self, "Test Sent", "Test email sent to a@x.com\n\nCheck your inbox!")` at 576. This happens only if the queued result is delivered while the stand-in is still in place (section 5.3).

No test reaches any file dialog.

---

## 4. Weak-test note T1: which tests can read or write the real data folder

The note (`BUG_HUNT_advanced_email_tool.md:240-247`): "The tests are not kept away from the app's real data folder: they write into its log and read real lists. … Only single files (session, send progress, lists, preferences) are redirected, and only after the window or its parts have already been built. Nothing real is overwritten today, but nothing prevents a later test from doing so."

### 4.1 The mechanisms

- **The log is one object for the whole process.**
  - The first `get_logger()` runs `setup_logger()` (`utils/logger.py:19-82`).
  - Line 39 calls `config.ensure_directories()`, which creates `.app_data` and `templates`, `sessions`, `logs`, `recipient_lists`, `checkpoints` (`config.py:34-38`).
  - Lines 59-65 open `config.LOGS_DIR / "app.log"` with a `RotatingFileHandler` (5 MB, 3 backups; `config.py:133-134`).
  - Line 80 writes `Logger initialized - Log file: …`.
  - From then on every app log call in every later test goes to that file.
  - In the default file order the first such test is `test_attachment_matcher.py::test_rescan_picks_up_new_files_for_previously_unmatched_identifier`, through `core/attachment_matcher.py:28`.
- **Rotation can remove an office log [lib].** If the real `app.log` is near 5 MB, a test run's lines can trigger a rollover, which renames the backups and deletes the oldest (`app.log.3`).
- **Each store copies its path at construction and creates the folders:**
  - `SessionManager.__init__`, `data/session_manager.py:33-41`.
  - `CheckpointManager.__init__`, `data/checkpoint.py:33-51`.
  - `RecipientListStorage.__init__`, `data/recipient_lists.py:29-37`.
  - `TemplateStorage.__init__`, `data/template_storage.py:29-37`.
  - None of the four reads its file in the constructor.
- **Real templates are read** whenever a `TabCompose` is built: `ui/tab_compose.py:46`, then 73, then 182, then `data/template_storage.py:178-181`. No fixture anywhere redirects `templates_dir`.
- **Real saved lists are read** whenever a `TabRecipients` is built: `ui/tab_recipients.py:42`, then 61, then 119, then `data/recipient_lists.py:240-243`.
- **Real `preferences.json` is read** whenever a `MainWindow` is built without `prefs_file`: `ui/main_window.py:73-74`, then `utils/file_utils.py:32-39`. The saved geometry is then applied to the test window (75-82).

### 4.2 The complete list

Key to the columns:
- **L**: calls `get_logger()`, so it creates the six folders and opens the real `app.log` if it is the first in the process, and can add lines.
- **T**: reads the real templates.
- **R**: reads the real saved lists.
- **P**: reads the real preferences.
- **S** and **C**: the real session or checkpoint path is held.

| Tests | No. | L | T | R | P | S | C |
|---|---|---|---|---|---|---|---|
| `test_attachment_matcher` (both) | 2 | yes | – | – | – | – | – |
| `test_checkpoint` (all) | 5 | yes | – | – | – | – | until 18-19 |
| `test_compose_debounce`, the 3 `compose` tests (21, 32, 51) | 3 | yes | **yes** | – | – | – | – |
| `test_compose_debounce`, the 2 `window` tests (80, 102) | 2 | yes | **yes** | **yes** | **yes** | **whole test, never redirected** | until 74-75 |
| `test_excel_handler` (all) | 3 | yes | – | – | – | – | – |
| `test_new_session_reset::test_tab_excel_reset_clears_loaded_state` | 1 | yes | – | – | – | – | – |
| `test_new_session_reset::test_tab_compose_reset_clears_content` | 1 | yes | **yes** | – | – | – | – |
| `test_new_session_reset::test_tab_attachments_reset_clears_folder_and_files` | 1 | yes | – | – | – | – | – |
| `test_new_session_reset::test_empty_snapshot_is_not_meaningful`, `::test_snapshot_with_data_is_meaningful` | 2 | no | – | – | – | – | – |
| `test_outlook_sender_attachments` (both) | 2 | yes | – | – | – | – | – |
| `test_outlook_thread_safety` (both) | 2 | yes | – | – | – | – | – |
| `test_persistence` (all) | 3 | yes | – | – | – | until 15 | – |
| `test_polish::test_preferences_round_trip_and_merge` | 1 | no | – | – | patched | – | – |
| `test_polish`: `excel_tab` ×3, `preview` ×4, `attachments_tab` ×2 | 9 | yes | – | – | – | – | – |
| `test_polish`, the 2 `window` tests (247, 259) | 2 | yes | **yes** | **yes** | patched before the window is built | until 240 | until 241-242 |
| `test_recipient_lists`, the 5 `storage` tests | 5 | yes | – | lists folder real until 18, never read | – | – | – |
| `test_recipient_lists::test_saved_list_selects_same_clients_after_excel_reorder` | 1 | yes | – | **yes**, at 105, before the redirect at 106 | – | – | – |
| `test_recipient_selection` (all) | 4 | yes | – | **yes; lists folder real for the whole test** | – | – | – |
| `test_recipient_table` (all) | 8 | no | – | – | – | – | – |
| `test_send_batch`, the 5 tests using `sender` | 5 | yes | – | – | – | – | – |
| `test_send_batch::test_friendly_send_error_maps_common_com_failures` | 1 | no | – | – | – | – | – |
| `test_send_ux`, the 3 tests using `tab` | 3 | yes | – | – | – | – | until 28-29 |
| `test_send_ux::test_format_eta_estimates_time_remaining` | 1 | no | – | – | – | – | – |
| `test_tab_excel_async_load` (all) | 4 | yes | – | – | – | – | – |
| `test_tab_excel_mapping` (both) | 2 | yes | – | – | – | – | – |
| `test_tab_send_resume` (all) | 4 | yes | – | – | – | – | until 29-30 |
| `test_tab_send_startup` (all) | 3 | yes | – | – | – | – | **whole test, never redirected** |
| `test_tab_send_test_email` (both) | 2 | yes | – | – | – | – | until 35-36 |

Totals:
- L: 69 tests yes, 13 no.
- Reads real templates: 8.
- Reads real lists: 9.
- Reads real preferences: 2.

**Writes to real data other than the log: none today**, by reading. This agrees with the note.

**How close each exposure is to a write:**
- **The two `window` tests of `test_compose_debounce`** hold the real `current_session.json` path and the unpatched real `preferences.json`. Adding `window.close()` would run `ui/main_window.py:678-686` and write both. So would letting the test last 180 seconds (`config.AUTO_SAVE_INTERVAL`, timer started at `ui/main_window.py:329`).
- **`test_recipient_selection`'s `tab`**: `_save_list` or `_delete_list` would write or delete real saved lists.
- **`test_tab_send_startup`'s `tab`**: `set_emails()` would read the real checkpoint (`ui/tab_send.py:464`); `start_session()` would overwrite it.
- **Every `TabCompose`**: Save, Save As or Delete would act on real templates.

---

## 5. Timing, and tests that cannot fail

### 5.1 Every place a test depends on time

| # | Test (file:line) | What depends on time | Risk | Condition to wait on instead |
|---|---|---|---|---|
| 1 | `conftest.py:31-38` | Wall-clock deadline of 5 s, 10 ms poll | Used by 9 tests. No false pass. | – |
| 2 | `test_compose_debounce.py:21-29` | 300 ms single-shot timer (`ui/tab_compose.py:52-55`) | Sound. The `== []` check at 27 is deterministic: no events are processed before it. | Already waits on the emission. |
| 3 | `test_compose_debounce.py:32-48` | Fixed 0.5 s spin at 43-46 to "let any stray timers fire", then `== 1` | Can only pass wrongly, never fail wrongly: a stray emission later than 0.5 s is missed. | After the first emission, assert `not compose._change_timer.isActive()`. That timer is the only source of emissions (`ui/tab_compose.py:310-317`). |
| 4 | `test_compose_debounce.py:80-99` | Same 300 ms timer | Sound: waits on `window.email_builder.subject_template == "Dear {Name}"`. | – |
| 5 | `test_persistence.py:38-68` | 50 ms auto-save timer (54); fixed 0.3 s spin at 59-62, then `assert saves == []`; then `wait_until(len(saves) >= 2)` | The "paused" check passes without testing anything if no tick was processed in the 0.3 s. | Give `set_pause_check` a counting function. Wait until it has been called a few times, then assert `saves == []`. `_do_save` asks it on every tick (`data/session_manager.py:333-337`). |
| 6 | `test_recipient_table.py:61-76` | 250 ms timer (`ui/components/recipient_list.py:67-70`); its own loop with a **2 s** cap (71-74) | Waits on the right thing. The cap is the tightest in the suite. | Same condition through `wait_until`. |
| 7 | `test_send_batch.py:27-46` | `elapsed < 2` on the wall clock with `interval=30` | Never flaky today. Does not test what it names (5.2, test 2). | See 5.2. |
| 8 | `test_tab_excel_async_load.py:46-56`, `81-90` | Worker thread plus queued signal | Waits on the outcome. The QThread is never joined. | Also wait for `tab._load_worker.wait(…)` before the test ends. |
| 9 | `test_tab_excel_async_load.py:59-78` | `time.sleep(0.3)` in the worker (65) | The three asserts at 73-75 do not need the sleep: the result cannot arrive until events are processed, and none are. | See 5.2, test 8. |
| 10 | `test_tab_send_startup.py:65-73` | Worker plus queued signal | Sound: the combo is filled before the button is enabled (`ui/tab_send.py:389-391`). Thread not joined. | Also `tab._init_worker.wait(…)`. |
| 11 | `test_tab_send_startup.py:76-96` | **Race, note T3** | Fails now and then. See 5.3. | See 5.3. |
| 12 | `test_tab_send_test_email.py:88-118` | `worker.wait(5000)` at 111 | Bounded. Ends before the window has handled the result. See 5.3. | See 5.3. |

No other test depends on time.

### 5.2 Note T2: eight tests that cannot fail, or do not test what they name

The note (`BUG_HUNT_advanced_email_tool.md:248-257`): "Eight of the 82 tests cannot fail, or do not test what their names say. The app behaves correctly today in the three cases a checker tried: a save cut off half-way keeps the last good session, Cancel during the pause between emails stops within a tenth of a second, and restoring a saved set-up switches AND back to OR. But the tests meant to guard these would not notice if they broke: when the checker deliberately broke each one in a copy, all 82 tests still passed. Five more tests are weak in the same way: the Test Matching test passes when nothing matches, the step-tick test never looks at the Compose tab, the 'empty session' test uses a hand-written empty body that the real editor never produces (so it passes while the real check fails), the column-mapping test never checks CC and BCC, and the 'controls disabled while loading' test really checks only the Browse button."

BUILD_PLAN.md:138-140 puts tests 1 and 2 inside 0.1. Section 8 (line 492) carries "the other six" forward.

#### Test 1: "a save cut off half-way" — `test_persistence.py:19-26`

```python
def test_save_session_is_atomic_no_tmp_left_behind(manager, tmp_path):
    ok = manager.save_session({"excel_file_path": "C:/clients.xlsx"})
    assert ok

    state = manager.load_session()
    assert state["excel_file_path"] == "C:/clients.xlsx"
    # No temp artifacts left next to the session file
    assert list(tmp_path.glob("*.tmp")) == []
```

- **Why it cannot fail:** a plain overwrite of the session file gives the same three results. Nothing is ever cut off, and no earlier session exists to lose.
- **The code it should guard** (`utils/file_utils.py:25-29`): write `<file>.tmp`, then `os.replace(tmp, file)`. `save_session` passes `indent=2, ensure_ascii=False, default=str` (`data/session_manager.py:63-66`) and returns `False` on any exception (71-73).
- **What has to change:**
  1. Save a good state A and check it loads.
  2. Start a second save that breaks part-way inside the write.
  3. Assert the second `save_session` returned `False`.
  4. Assert `load_session()` still returns state A.
- **One way to break the write without touching app code:** put, after at least one ordinary key, a value whose `__str__` raises. `default=str` then makes `json.dump` raise after part of the text has been written **[lib]**. With a direct-overwrite implementation the real file is left truncated and `load_session()` returns `None`, so the test goes red.
- **Today's behaviour the new test must expect:** after the failed save a file `current_session.json.tmp` **is left behind**, with partial content. Nothing cleans it up (`utils/file_utils.py:26-29`). "No `.tmp` left" holds only after a successful save.

#### Test 2: "Cancel during the pause" — `test_send_batch.py:27-46`

```python
def test_cancel_lands_within_a_sleep_slice_not_the_full_interval(sender, monkeypatch):
    monkeypatch.setattr(sender, "send_email", lambda e, d=False: (True, "sent"))

    cancelled = {"flag": False}

    def progress(current, total, email, success, message):
        cancelled["flag"] = True  # cancel right after the first email

    started = time.monotonic()
    results = sender.send_emails_batch(
        _emails(5),
        interval=30,  # the old code slept this long in one chunk
        progress_callback=progress,
        cancel_check=lambda: cancelled["flag"],
    )
    elapsed = time.monotonic() - started

    assert results["sent"] == 1
    assert results["cancelled"] is True
    assert elapsed < 2, f"cancel took {elapsed:.1f}s — sleep is not sliced"
```

- **Why it does not test the pause:** the flag is set in the progress callback (`core/outlook_sender.py:508-509`), **before** the pause begins (522-523). `_interruptible_sleep` (533-542) checks cancel before its first slice and returns at once (538-539). No slice ever runs. Code that checked once and then slept the full 30 s would pass.
- **What has to change:** the cancel must arrive after the pause has started. The deterministic way:
  1. Replace `time.sleep` with a recorder that notes each requested length and sets the flag on, say, its third call. The loop calls `time.sleep(slice_len)` at line 541.
  2. Assert every recorded length is `<= 0.1`.
  3. Assert no sleep was requested after the flag was set.
  4. Assert the recorded total is about 0.3, not 30.
  5. Assert `results["sent"] == 1` and `results["cancelled"] is True`.
  - A single 30-second sleep fails assertion 2. Slicing without checking cancel fails assertion 3.
- **Three facts needed to write it correctly:**
  - Cancel is checked **before** each slice, so the delay is at most one slice.
  - The number of slices is not exactly interval ÷ 0.1. `remaining -= slice_len` leaves a tiny float remainder, so one second gives 11 calls, the last about 1.4e-16 s (my own arithmetic, not run). Do not assert an exact count.
  - `results['cancelled']` is set only at the top of the next loop turn (480-483). A cancel that arrives after the last email's send has started is never reported.

#### Test 3: "restoring a saved set-up switches AND back to OR" — `test_tab_excel_mapping.py:47-50`

```python
def test_set_column_mapping_defaults_to_or_logic(tab):
    tab.set_column_mapping({"to": "Email", "identifier": "PAN"})

    assert tab.get_column_mapping()["identifier_logic"] == "OR"
```

- **Why it cannot fail:** OR is already ticked when the tab is built (`ui/tab_excel.py:303-304`). Deleting the restore branch (746-750) changes nothing the test sees.
- **What has to change:** first `tab.logic_and_radio.setChecked(True)` and assert `get_column_mapping()["identifier_logic"] == "AND"`. Then restore a mapping with no `identifier_logic` (and one that says `"OR"`), and assert `"OR"`. Passes on today's code.

#### Test 4: "the Test Matching test passes when nothing matches" — `test_polish.py:207-213`

```python
def test_enter_key_runs_test_matching_inline(attachments_tab):
    tab = attachments_tab

    tab.test_input.setText("PAN001")
    tab.test_input.returnPressed.emit()

    assert "PAN001" in tab.matched_files_list.title_label.text()
```

- **Why it is weak:** both outcomes put the identifier in the title. A match gives `<b>Matched Files for: PAN001</b>` (`ui/components/file_list.py:382, 416-417`). No match gives `<b>No files match "PAN001"</b>` (`ui/tab_attachments.py:389-390`).
- **What has to change:** assert the exact match title and the matched file: `tab.matched_files_list.get_files()` equals the one path of `PAN001_report.pdf`, and the list has one row reading `PAN001_report.pdf  (1 B)` (two spaces; `file_list.py:423`). Passes today.

#### Test 5: "the step-tick test never looks at the Compose tab" — `test_polish.py:247-256`

```python
def test_completed_steps_get_a_checkmark(window):
    assert "✓" not in window.tab_widget.tabText(0)

    # Simulate the Excel tab having loaded data, then its signal firing
    window.tab_excel._columns = ["Email"]
    window.tab_excel._data = [{"Email": "a@b.com"}]
    window._on_data_loaded(["Email"], [{"Email": "a@b.com"}])

    assert "✓" in window.tab_widget.tabText(0)  # Excel done
    assert "✓" in window.tab_widget.tabText(3)  # Recipients auto-selected
```

- **Why it is weak:** it looks only at tabs 0 and 3.
- **What has to change:** assert all six exact titles. The titles are `1. Excel`, `2. Compose`, `3. Attachments`, `4. Recipients`, `5. Preview`, `6. Send`; the suffix is a space plus `✓` (`ui/main_window.py:207-210, 236`). Only indexes 0 to 3 can get a tick (226-233).
- **Warning:** by G115 (`BUG_HUNT_details…md:2605-2638`) an empty body is never seen as empty, so on today's code `2. Compose` gets its tick here. A test asserting "no tick while empty" would be **red today**. In 0.1 it can only record today's titles: `1. Excel ✓`, `2. Compose ✓`, `3. Attachments`, `4. Recipients ✓`, `5. Preview`, `6. Send`. I derived these by reading plus G115; I did not run it.

#### Test 6: "the 'empty session' test uses a hand-written empty body" — `test_new_session_reset.py:93-104`

```python
def test_empty_snapshot_is_not_meaningful():
    empty_state = {
        "excel_file_path": "",
        "subject_template": "",
        "body_template": "<html><head></head><body><p><br/></p></body></html>",
        "universal_bcc": "",
        "static_attachments": [],
        "attachment_folder": "",
        "selected_recipients": [],
    }
    assert not SessionManager.has_meaningful_content(empty_state)
    assert not SessionManager.has_meaningful_content(None)
```

- **Why it passes for the wrong reason:** line 97 is not what the editor produces. The real empty body is the editor's full HTML (`ui/components/rich_text_editor.py:441-448`). Its style text `p, li { white-space: pre-wrap; }` survives the tag stripping at `data/session_manager.py:121-123`.
- **What has to change:** take the body from a real, untouched `TabCompose().get_body_template()`.
- **Warning:** the result on today's code is then "meaningful" (G115), so a corrected "not meaningful" assertion is **red today**. In 0.1 it can only record today's behaviour.

#### Test 7: "the column-mapping test never checks CC and BCC" — `test_tab_excel_mapping.py:28-44`

```python
def test_set_column_mapping_round_trips_all_fields(tab):
    saved = {
        "to": "Email",
        "cc": None,
        "bcc": None,
        "identifier": "PAN",
        "identifier2": "GST",
        "identifier_logic": "AND",
    }

    tab.set_column_mapping(saved)
    restored = tab.get_column_mapping()

    assert restored["to"] == "Email"
    assert restored["identifier"] == "PAN"
    assert restored["identifier2"] == "GST"
    assert restored["identifier_logic"] == "AND"
```

- **Why it is weak:** it never looks at `cc` or `bcc`, and with this fixture it could not. The fixture fills the CC and BCC combos with the three columns only (16-25). The app puts `-- None --` first (`ui/tab_excel.py:500-503`). So restoring `None`, which selects index 0 (724-728), selects `Email` here.
- **What has to change:** build the combos the way the app does (set `_columns`, then `_populate_column_combos()`). Then assert `cc` and `bcc`, both for `None` and for a named column. Passes today.

#### Test 8: "really checks only the Browse button" — `test_tab_excel_async_load.py:59-78`

```python
def test_controls_disabled_while_load_in_flight(tab, excel_file, wait_until, monkeypatch):
    from core.excel_handler import ExcelHandler

    real_load = ExcelHandler.load_file

    def slow_load(self, *args, **kwargs):
        time.sleep(0.3)
        return real_load(self, *args, **kwargs)

    monkeypatch.setattr(ExcelHandler, "load_file", slow_load)

    tab._load_file(str(excel_file))

    # Worker still running: controls must be disabled, label must say so
    assert not tab.browse_btn.isEnabled()
    assert not tab.reload_btn.isEnabled()
    assert "…" in tab.row_count_label.text() or "..." in tab.row_count_label.text()

    wait_until(lambda: tab.browse_btn.isEnabled(), message="load finished")
    assert len(tab.get_data()) == 2
```

- **Why it is weak:** the Refresh button is disabled from the start (`ui/tab_excel.py:147`) and stays so on a first load, because no file is set yet (429-431). Line 74 is true whatever the code does.
- **What has to change:**
  1. Load once and wait.
  2. Start a second load while one is in flight (for example `tab._reload_file()` with the slow loader).
  3. Assert all five controls of `_set_loading` are disabled: `browse_btn`, `reload_btn`, `validate_btn`, `apply_offset_btn`, `sheet_combo` (426-432).
  4. Assert the label reads `Loading clients.xlsx…` (402).
  5. Wait, then assert all five are enabled again.
  - Passes today.

**In short:** corrected versions of tests 1, 2, 3, 4, 7 and 8 pass on today's code. Corrected versions of 5 and 6 would be red today because of G115.

### 5.3 Note T3: two tests that depend on timing

The note (`BUG_HUNT_advanced_email_tool.md:258-266`): "The reconnect test asks for a retry the instant the Send tab says 'Outlook not available - click Refresh to retry', a moment before the first connection attempt has completely ended; a retry asked in that moment is ignored without a message, and the test then fails after a 5-second wait. It passed 2,000 times out of 2,000 on an idle PC and failed 8 times in 150 on a busy one. The test-email test ends before the window has received the result of the send: today nothing comes of it, but if that test ever failed on a PC without one add-on to the test tool and another test ran after it, a real 'Test Sent' box would open and the unattended test run would freeze instead of reporting a failure."

**(a) `test_tab_send_startup.py:76-96`, the reconnect test**

```python
    tab.start_outlook_init()
    # Wait for the failure to fully settle (worker done, UI updated)
    wait_until(
        lambda: "Refresh" in tab.online_label.text(), message="first init failed"
    )
    ...
    result["value"] = (True, "")
    tab._refresh_accounts()

    wait_until(lambda: tab.start_btn.isEnabled(), message="reconnect")
```

- The worker emits its result as the last line of `run` (`ui/tab_send.py:128`), while its thread is still alive.
- The window then sets the label to `⚠ Outlook not available — click Refresh to retry` (396).
- `_refresh_accounts` calls `start_outlook_init` (412-416). That returns silently if `self._init_worker.isRunning()` (374-375).
- The second wait then times out with `Timed out waiting for: reconnect`.
- **Wait on instead:** the label **and** the end of the first worker. For example `"Refresh" in tab.online_label.text() and tab._init_worker.isFinished()`, or `tab._init_worker.wait(5000)` after the label.

**(b) `test_tab_send_test_email.py:88-118`, the test-email test**

```python
    tab.account_combo.setCurrentIndex(0)
    tab._send_test_email()

    worker = getattr(tab, "_test_worker", None)
    assert worker is not None, "test send should run through a worker thread"
    assert worker.wait(5000)

    assert len(calls) == 1
    ...
```

- It ends once the thread has ended.
- The thread's last act is `finished_with_result.emit(…)` (`ui/tab_send.py:148`). That is queued to the window and only delivered when events are processed.
- `_on_test_send_done` (569-580) then calls `show_info(self, "Test Sent", …)` (576).
- If delivery happens after monkeypatch has put the real `show_info` back, the real `QMessageBox.information` opens (`ui/components/dialogs.py:26`).
- **Wait on instead**, with the stand-ins still in place: `wait_until(lambda: tab.test_btn.isEnabled())`. The button is disabled at 562 and re-enabled at 572, inside the slot that also calls `show_info`. Checking it after `processEvents()` returns means the whole slot has run.

### 5.4 Other observations (mine, not in the bug hunt)

- `test_load_file_path_missing_file_returns_false` (93-94) relies on `C:/nowhere/gone.xlsx` not existing on the PC.
- `test_cancel_takes_effect_without_confirmation_dialog` guards only `QMessageBox.question`. A confirmation made any other way would hang the run instead of failing.
- The asserts at `test_send_ux.py:45` and `49` are loose: `"min" in text`, `"s" in text`.

---

## 6. Which tests could hang an unattended run

Nothing in the repository sets a time limit on a test: no ini file, no marker.

**A real modal box.** Under the off-screen platform a modal `exec_()` never returns **[lib]**. This agrees with the comment at `test_tab_send_resume.py:21`.

- **`test_test_send_runs_off_the_ui_thread`**, by the route in 5.3 (b).
  - Conditions, per the note: no pytest-qt, the test fails after its send has finished, and another test runs after it.
  - It is the last of the 82 in file order today.
- **Any test that starts a worker and fails or times out before the queued result is delivered**, while the tab is kept alive by the failure's traceback. A later test's `processEvents()` then delivers the result with the real dialog functions back in place.
  - `test_tab_excel_async_load`: `_on_load_finished` calls `show_error(self, "Error Loading File", error)` (`ui/tab_excel.py:417-420`). Only on a failed load.
  - `test_tab_send_startup`: `show_warning(self, "New Outlook Detected", …)` (`ui/tab_send.py:399-410`). Only if `new_outlook` is true.
- **No test reaches a real modal box in a passing run.**

**A thread never joined.** None can hang.

- `ExcelLoadWorker` is started and never waited for in three tests (`test_tab_excel_async_load.py:46, 59, 81`).
- `OutlookInitWorker` likewise in two (`test_tab_send_startup.py:65, 76`).
- Each thread ends by itself.
- The risk is a hard crash, not a hang: if the tab is freed while the thread is still inside `run`, Qt aborts the process with "QThread: Destroyed while thread is still running" **[lib]**. The bug hunt measured that gap for the init worker at "0.6 ms idle and up to 60 ms busy". I have not seen such a crash reported.
- `TestSendWorker` is waited for (5 s).
- No `SendWorker` or `ScanWorker` is ever started.

**A wait with no limit.** None.

- `wait_until`: 5 s.
- The three hand-written loops: 0.5 s, 0.3 s, 2 s.
- `worker.wait(5000)`.
- `test_send_batch.py:27` uses `interval=30`. If the cancel logic broke, it would take 30 to 120 seconds, then fail.

---

## 7. What the fence would break among the 82

**By reading, none of the 82 has to break**, on the conditions in 7.2. Not run by me.

Two pieces of evidence already in the repository:
- RESUME_CONTEXT lesson 14 (lines 186-191): with stand-in `win32com/__init__.py` and `pythoncom.py` at the root, "each raising ImportError", "the 82 tests pass that way".
- The bug hunt ran the suite in throwaway copies with no data folder, and 82 passed (`BUG_HUNT_details…md:3402-3404`).

### 7.1 Part by part

**(a) Data paths pointed at a temporary folder**

- No test asserts anything about where the data folder is or what it holds.
- Tests that build `MainWindow`, `TabCompose` or `TabRecipients` would see empty templates and lists, exactly as in a clean copy.
- No test breaks.

Existing fixtures that already redirect a path after the object is built. **All would still work**: each overrides an instance attribute, or monkeypatches `config`, whatever the default was.

| Fixture | Redirects | How |
|---|---|---|
| `test_checkpoint.py:15-20` `manager` | Checkpoint | Instance attributes |
| `test_compose_debounce.py:63-77` `window` | Checkpoint only | Instance attributes |
| `test_persistence.py:12-16` `manager` | Session | Instance attribute |
| `test_polish.py:19-25` `prefs_file` | Preferences | `monkeypatch.setattr(config, "PREFERENCES_FILE", path)`, the only one applied **before** the window is built |
| `test_polish.py:229-244` `window` | Session, checkpoint | Instance attributes |
| `test_recipient_lists.py:15-19` `storage`, and line 106 | Saved lists | Instance attribute |
| `test_send_ux.py:11-30`, `test_tab_send_resume.py:10-31`, `test_tab_send_test_email.py:18-45` `tab` | Checkpoint | Instance attributes |

No fixture redirects the templates folder or the log.

**(b) Importing `win32com`, `win32com.client` and `pythoncom` made to fail**

- Only two tests ever execute such an import: `test_start_outlook_init_connects_in_background` and `test_failed_init_keeps_start_disabled_and_refresh_reconnects`, at `ui/tab_send.py:111`.
- The `ImportError` is swallowed by `except Exception: pass` (113-114).
- Every other Outlook path in the 82 is replaced before any import line is reached (3.3).
- No test breaks.

**(c) Unanswered message boxes and file dialogs fail the test**

- In a passing run every dialog call is met by the test's own stand-in (the list in 3.4).
- No test reaches a file dialog.
- So nothing reaches a fence that sits underneath those stand-ins.
- No test breaks.

### 7.2 The conditions, and what breaks if they are not met

| Condition | Why | What breaks otherwise |
|---|---|---|
| The import block raises `ImportError`, or another `Exception` subclass | `ui/tab_send.py:113` catches `Exception` only, in a worker thread. `pytest.fail` raises something outside `Exception` **[lib]**. | The two start-up tests |
| The fence does not count "an import of pythoncom was attempted" as a failure | The worker always tries, even with `initialize` patched | The same two |
| The dialog fence sits underneath the tests' stand-ins: either as attributes on the real Qt classes, or installed before the tests' own patches so that theirs win | Tests patch `ui.<module>.show_*`, `InputDialog.get_text`, `QMessageBox.question` on the class, and `ui.tab_send.QMessageBox` | Up to 8 tests: the 6 in 3.4, plus `test_cancel_takes_effect_without_confirmation_dialog` and `test_no_match_shows_inline_message_not_modal`, which install their own raising stand-ins |
| `config` stays an ordinary module with settable attributes | `test_polish.py:24` and `177` use `monkeypatch.setattr(config, …)` | `test_preferences_round_trip_and_merge`, `test_size_warning_shows_when_attachments_exceed_limit`, the two `window` tests of `test_polish` |
| The fence sets **all seven** path names, not just the first | `TEMPLATES_DIR`, `SESSIONS_DIR`, `LOGS_DIR`, `RECIPIENT_LISTS_DIR`, `CHECKPOINTS_DIR` (`config.py:27-31`) and `PREFERENCES_FILE` (109) are worked out once at import from `USER_DATA_DIR` (24) | Nothing breaks, but the fence would not hold |
| The paths are set before the first `get_logger()` of the process | The log handler is bound once (`utils/logger.py:35-36, 59-65`) | Nothing breaks, but the log would stay in the real folder |

### 7.3 One interaction to plan for

If the fence flushes pending Qt events at the end of each test, order decides which stand-ins are in force.

- pytest tears fixtures down in reverse order of set-up **[lib]**.
- A fence fixture that is set up first is torn down last, after monkeypatch has removed the test's stand-ins.
- If the fence fixture itself asks for `monkeypatch`, the stand-ins are still in place during its teardown.
- This decides whether the late "Test Sent" result of `test_test_send_runs_off_the_ui_thread` meets the test's no-op or the fence.

---

## 8. Add-ons, options, markers, and `pytest.ini`

### 8.1 Installed add-ons: not checked

It was outside my reading area. `py -3.14 -m pip list`, or the `plugins:` line at the top of any pytest run, will show them.

What the repository says: only one line, `BUG_HUNT_details…md:3474-3475`: "a real box appeared only with pytest-qt switched off". So pytest-qt was installed where that checker ran. `requirements.txt` lists neither pytest nor any add-on.

### 8.2 What pytest-qt changes if it is installed [lib]

From my memory of its source, not read here.

- **Its `qapp` fixture is not used.** conftest's own `qapp` overrides it. No test uses `qtbot`.
- **It processes pending Qt events after set-up, straight after the test body, and around teardown.** The flush after the body happens while the test's monkeypatches are still in place. That is why the late "Test Sent" result meets the no-op stand-in when pytest-qt is present.
- **It installs its own exception hook during each test.** An exception raised inside a slot or timer callback that Qt called is recorded and fails the test with "Exceptions caught in Qt event loop". Without pytest-qt, PyQt5 treats such an exception as fatal and aborts the whole process.
- **It captures Qt's own log messages per test.**
- **It picks one Qt binding.** I am unsure of the order, and unsure which it picks on this PC. I believe PySide6 is tried before PyQt5. If PySide6 is also installed, its event flushing would not act on this app's PyQt5 application. The ini line `qt_api = pyqt5` pins it.

### 8.3 Options and markers the files use

- None: no markers, no `pytestmark`, no `parametrize`, `skip`, `xfail`, `pytest.raises`, `caplog`, `capsys`, no hooks, no `pytest_plugins`, no command-line options.
- Used: `@pytest.fixture` (one with `scope="session"`), the built-in fixtures `tmp_path` and `monkeypatch`, and `pytest.fail`.

### 8.4 Would `pytest.ini` with `pythonpath = .` and `testpaths = tests` change what is collected?

**No.** The same 19 test files and 82 tests are collected.

- I checked by Glob: no file named `test_*.py` or `*_test.py` exists outside `tests/`.
- `.build-docs` and `.app_data` start with a dot, which pytest skips by default **[lib]**.

What it does change **[lib]**:
- `testpaths` stops pytest walking the other folders when started with no arguments from the root.
- The ini file fixes the root folder wherever pytest is started from. `.pytest_cache` is created there.
- `pythonpath = .` puts the project root on the import path before conftest loads, repeating what `conftest.py:9` does. It needs pytest 7 or later.

Sub-folders planned under `tests/` (`support/`, `golden/`, `manual/`) are walked. Any file there named `test_*.py` or `*_test.py` is collected.

---

## Traps for the test writer

**Touching real data, or leaving the fence**

1. **The log is bound once per process.** To point it somewhere else later, remove and close the handlers on `logging.getLogger("AdvancedEmailTool")` **and** set `utils.logger._logger = None`. Doing only the second leaves the old handlers writing to the old file (`utils/logger.py:46-47`). On Windows the open `app.log` also blocks deletion of its folder **[lib]**.
2. **Seven path names, not one** (`config.py:24, 27-31, 109`). Each store copies its path when built, so an object built before a redirect keeps the old one.
3. **One data folder for a whole run makes tests depend on order.**
   - A session file left by one window's `close()` makes a later `_check_restore_session()` ask "Restore Previous Session?", because any saved session counts as meaningful today (G115).
   - A checkpoint left "in progress" shows Resume Previous in the next test (`ui/tab_send.py:464-470`).
   - Saved lists and templates appear in the next test's drop-downs.
4. **A per-test patch of `OutlookSender.initialize` ends at teardown.** A worker thread that calls it later would run the real one. Only a block that lasts the whole run is safe.
5. **`detect_new_outlook()` really runs `tasklist` and reads the registry** whenever `initialize()` fails and the name is not replaced (`ui/tab_send.py:121-126`, `core/outlook_sender.py:41-70`). The result depends on the PC and can raise the "New Outlook Detected" box. Replace `ui.tab_send.detect_new_outlook`: the name is imported directly (`ui/tab_send.py:20`).
6. **A picture in the body writes a temporary file in the system temp folder** (`core/outlook_sender.py:407`). It is left behind unless the fake attachment returned by `Attachments.Add` has `PropertyAccessor.SetProperty` (413-429). The existing `FakeAttachments.Add` returns `None`.
7. **A test run also writes `__pycache__` and `.pytest_cache` into the project [lib].** A proof that nothing was written must leave them out or switch them off.
8. **`.gitignore` swallows some names anywhere in the tree:** `sessions/`, `checkpoints/`, `logs/`, `recipient_lists/`, `lib/`, `build/`, `dist/`, `downloads/`, `var/`, `parts/`, `env/`, `*.log`, `*.tmp`, `*.bak`, `*.spec`, `*.session`, `*.checkpoint`, `*.local`, `~$*`. A made-up data file with such a name would silently not be committed.

**Hangs and crashes**

9. **An exception raised inside a Qt-called slot does not fail the test in the normal way.** With pytest-qt it fails at the end of the phase; without it, PyQt5 aborts the process **[lib]**. So a dialog stand-in should record the call and return a safe value, and the test should be failed afterwards. `pytest.fail` inside a worker thread or slot is the worst case.
10. **Where dialogs enter.**
    - `QMessageBox.information`, `.warning`, `.critical`, `.question`, `.about`.
    - `QFileDialog.getOpenFileName`, `.getOpenFileNames`, `.getExistingDirectory`, `.getSaveFileName`.
    - `QColorDialog.getColor`.
    - `QDialog.exec_` (`InputDialog`, `MultiLineInputDialog`).
    - `QMenu.exec_`.
11. **Six modules import the `show_*` names directly** (`ui/tab_send.py:16`, `tab_excel.py:20`, `tab_compose.py:16`, `tab_attachments.py:16`, `tab_recipients.py:15`, `main_window.py:21`). Patching `ui.components.dialogs.show_*` alone does not reach them.
12. **Do not replace the `QMessageBox` class.** `dialogs.py:57` uses `QMessageBox.StandardButtons` at import, and the app compares replies with `QMessageBox.Yes`.
13. **Return shapes.** The open and save file calls are unpacked as two values (`dialogs.py:148, 176, 237`). `getExistingDirectory` returns text. `InputDialog.get_text` returns `(text, ok)`.
14. **Join every thread a test starts** (`worker.wait(…)`) before the test ends, **and** let the window handle the queued result while the stand-ins are still there. Otherwise there is a crash risk (section 6) or a late dialog (5.3).
15. **File order protects the suite by luck.** `test_tab_send_test_email.py` is last. `test_safety_net_*`, `test_breakit_*`, `test_regressions_*` and `test_office_pc_smoke.py` all sort before it. A file that sorts after it, or any random ordering, removes that protection.

**Passing for the wrong reason, or flaking**

16. **Fixed "nothing happened" windows** (`test_compose_debounce.py:43-46`, `test_persistence.py:59-62`) pass without testing anything on a stalled PC. Count calls or check the timer's state instead.
17. **The Send tab's delay box has a minimum of 1 second** (`ui/tab_send.py:225-226`), and that value goes to the worker (644). A run of N emails through the window takes at least N−1 seconds, unless `OutlookSender._interruptible_sleep` (a static method) is replaced. Do not replace `time.sleep` globally in a window-level test: `wait_until` uses it too, and both threads would be counted.
18. **Tests call private methods directly, so button state is bypassed.**
    - `start_btn` is disabled until an Outlook connection "succeeds" (`ui/tab_send.py:187, 391`).
    - `click()` on a disabled button does nothing **[lib]**.
    - `send_email` returns `(False, "Outlook not initialized")` unless `_initialized` is true (`core/outlook_sender.py:295-296`).
19. **After a failed save, a `<name>.tmp` file remains today.**
    - `_save_checkpoint` swallows the error (`data/checkpoint.py:160-167`).
    - `_update_checkpoint` has already changed the in-memory copy (144-155), so memory is ahead of the file.
    - Templates and the theme setting are written directly, not through the temporary-file swap (`data/template_storage.py:103-104`, `utils/theme_manager.py:72-73`).
20. **G115 makes two "obvious" corrections red on today's code** (5.2, tests 5 and 6).
21. **`wait_until` details.** It uses the wall clock. An exception inside the condition goes straight to the test. A condition that turns true in the last 10 ms is missed.

**Collection and set-up**

22. **The app has a class named `TestSendWorker`** (`ui/tab_send.py:131`). Importing it at module level in a test file makes pytest try to collect it and warn **[lib]**. The existing tests import inside fixtures.
23. **There is no `tests/__init__.py`.** Test file names must be unique across sub-folders, and `tests/` itself goes on the import path **[lib]**.
24. **`QT_QPA_PLATFORM` is set with `setdefault`.** A value already in the environment wins. The screen check of Standard 14 needs the real platform and must set it itself.
25. **Building `MainWindow()` directly skips `main.py`.** No theme (`get_theme_manager()` is `None`), no restore question, no Outlook connection, no dependency check. `start_background_init()` uses two zero-delay timers (`ui/main_window.py:63-64`), so it needs events processed, and it starts the Outlook worker (see trap 5).
26. **Small leaks in the existing files.** `FakeMessageBox.answer` is a class attribute set without monkeypatch (`test_tab_send_test_email.py:65`). `ExcelHandler.load_file` and `OutlookSender.*` are patched at class level, so they affect every instance for the length of that test.
27. **The made-up Windows paths in the tests are never opened** (`C:/clients/list.xlsx`, `C:/files/PAN001_ok.pdf`, `C:/x.pdf`). The one exception is the existence check of `C:/nowhere/gone.xlsx`.

**Files this report relies on:**
- `C:\Apps-dev\advanced_email_tool\tests\` (all 20 files)
- `C:\Apps-dev\advanced_email_tool\config.py`
- `C:\Apps-dev\advanced_email_tool\utils\logger.py`
- `C:\Apps-dev\advanced_email_tool\utils\file_utils.py`
- `C:\Apps-dev\advanced_email_tool\data\session_manager.py`
- `C:\Apps-dev\advanced_email_tool\data\checkpoint.py`
- `C:\Apps-dev\advanced_email_tool\data\recipient_lists.py`
- `C:\Apps-dev\advanced_email_tool\data\template_storage.py`
- `C:\Apps-dev\advanced_email_tool\core\outlook_sender.py`
- `C:\Apps-dev\advanced_email_tool\ui\tab_send.py`
- `C:\Apps-dev\advanced_email_tool\ui\main_window.py`
- `C:\Apps-dev\advanced_email_tool\ui\tab_excel.py`
- `C:\Apps-dev\advanced_email_tool\ui\tab_compose.py`
- `C:\Apps-dev\advanced_email_tool\ui\tab_recipients.py`
- `C:\Apps-dev\advanced_email_tool\ui\tab_attachments.py`
- `C:\Apps-dev\advanced_email_tool\ui\components\dialogs.py`
- `C:\Apps-dev\advanced_email_tool\ui\components\file_list.py`
- `C:\Apps-dev\advanced_email_tool\ui\components\rich_text_editor.py`
- `C:\Apps-dev\advanced_email_tool\.build-docs\BUG_HUNT_advanced_email_tool.md` (lines 235-266)
- `C:\Apps-dev\advanced_email_tool\.build-docs\BUG_HUNT_details_advanced_email_tool.md` (lines 2605-2638, 3386-3485)
- `C:\Apps-dev\advanced_email_tool\.build-docs\BUG_HUNT_codex_reports_advanced_email_tool.md` (findings 24-28, lines 554-597)
- `C:\Apps-dev\advanced_email_tool\.build-docs\RESUME_CONTEXT.md` (lessons 10 and 14)
- `C:\Apps-dev\advanced_email_tool\.build-docs\BUILD_PLAN.md` (lines 117-184, 492)
