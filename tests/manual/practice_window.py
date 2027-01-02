"""
FILE: tests/manual/practice_window.py

PURPOSE: The practice window: the real window of the app, joined to a pretend Outlook and to a data folder and an office
         of its own, so that a person can click through every story with nothing sent (plan of 0.1, 10.11).

CONTAINS:
- main()             — the whole program: both windows, or with --check one printed line; its exit code
- the_application()  — the one Qt application; it comes before anything of the app
- say_why_it_does_not_start() — in a box, because no black window is open; printed with --check
- Practice           — what one start has put up: prepare(), show(), report(), put_away()
- NextStart, empty() — the two wishes of the switches window that hold for the next start; "Start afresh"
- refuse_a_link()    — no start in a practice folder that is only a link to another one
- PracticeSwitches   — the small second window: a made-up campaign at one click, what shall fail, and what the pretend
                       Outlook has taken
- load_the_made_up_campaign() — what its first button does
- clients_by_address(), what_came_of() — whom its ticks name, and the last word of each line of its list

DEPENDS ON:
- tests/support/fence.py         → apply_practice_fence(): the data folder, the log and Outlook; its refusal (F1)
- tests/support/fake_outlook.py  → the pretend Outlook
- tests/support/dummy_office.py  → the made-up workbooks, client folders and letters
- tests/support/app_harness.py   → ProgressSaveSwitch alone
- tests/support/constants.py     → names, titles, exit codes
- the app itself                 → loaded only when the fence stands

USED BY:
- tests/manual/Practice Window.bat → a double-click by the author, in the second working copy
- tests/test_safety_net_tools.py   → off-screen: with --check in a small copy, and inside a run

WHAT A PERSON HAS TO KNOW:
- How to begin: the first button of the small window loads a made-up list with its letter and files. Yes, OK; then tab
  6, Start Sending.
- Its folder, "Advanced Email Tool practice" in the PC's temporary folder, stays between two starts, because some
  stories need closing and opening the app. "Start afresh next time" empties it at the next start.
- Only Outlook is a pretend one. Boxes, file windows, Explorer, a link in Preview and the pause between two emails are
  the real ones: what is chosen in a file window is read or written there, as in the real app. So choose only made-up
  files.
- It is a test tool. It never goes to the office.

CHANGE LOG:
| Date       | Change  | Why                                                                                 |
|------------|---------|-------------------------------------------------------------------------------------|
| 28-12-2026 | Created | Sub-phase 0.1, part E: the author's sittings need the real window with nothing sent |
| 28-12-2026 | Changed | What Codex found (step .7): it refuses a practice folder that is only a link; an    |
|            |         | email is `refused` also when files were added behind the one that is not there      |
| 02-01-2027 | Changed | Sub-phase 1.1 (point 238): a button that loads a made-up campaign, because nothing  |
|            |         | said how to begin, and the author could not load a list in his first sitting        |
"""

# Group 1: Python standard library
import contextlib
import json
import os
import shutil
import sys
import tempfile
import traceback
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, Any
from unittest import mock

# Neither a double-click nor a small copy puts these two on the import path (plan of 0.1, 16.4, ruling 13)
TESTS_FOLDER = Path(__file__).resolve().parents[1]
for _folder in (TESTS_FOLDER.parent, TESTS_FOLDER):
    if str(_folder) not in sys.path:
        sys.path.insert(0, str(_folder))

# Group 2: Third-party libraries
from PyQt5.QtCore import Qt, QTimer
from PyQt5.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

# Group 3: This project's modules. Those of the app come later, behind the fence
from support import constants, fence
from support.app_harness import ProgressSaveSwitch
from support.dummy_office import DummyOffice
from support.fake_outlook import NEVER_ASSIGNED, FakeMailItem, FakeOutlook

if TYPE_CHECKING:
    from ui.main_window import MainWindow

# The two wishes that are kept for the next start, by their names in the file
START_AFRESH = "start_afresh"
NO_OUTLOOK = "outlook_cannot_be_reached"

WIDTH_OF_THE_SWITCHES, HEIGHT_OF_THE_SWITCHES = 760, 600


# =============================================================================
# THE PROGRAM
# =============================================================================
def main(arguments: list[str]) -> int:
    """
    WHAT:
        Starts the practice window and stays until its main window is closed. With --check it builds both windows
        without showing them, prints one line of JSON and ends.

    WHY ADDED:
        The author clicks through the stories of a repair before it goes to the office. Nothing he does there may reach
        a client, the office's data or the real Outlook.

    CALLED BY:
        → the last lines of this file; tests/test_safety_net_tools.py, inside a run

    CALLS:
        → self → the_application(), Practice.prepare(), Practice.show(), Practice.report(), say_why_it_does_not_start()

    EDGE CASES HANDLED:
        - The app's own data folder lies beside the code (F1) → exit code 4, before anything is built or written
        - Any other error before the windows are up → exit code 1
        - --check asks nothing, connects to nothing and closes no window → neither a session nor a window size is
          saved

    ASSUMPTIONS:
        - An error in the app once its windows are up is met as in the real app: there is no hook for it.

    PARAMETERS:
        arguments (list[str]): the words of the command line behind the name of this file.

    RETURNS:
        int: the exit code; 0 when the main window was closed.
    """
    is_check = constants.PRACTICE_CHECK in arguments
    application = the_application(is_check)
    try:
        practice = Practice.prepare(application)
        if is_check:
            print(json.dumps(practice.report()))
            return constants.EXIT_GREEN
        practice.show()
    except fence.RealDataFolderError as refusal:
        say_why_it_does_not_start(refusal, is_check)
        return constants.EXIT_REFUSED
    except Exception as error:
        traceback.print_exc()  # for whoever has started it from a black window; without one it is lost
        say_why_it_does_not_start(error, is_check)
        return constants.EXIT_FAILED
    exit_code = application.exec_()
    practice.put_away()
    return exit_code


def the_application(is_check: bool) -> QApplication:
    """
    WHAT:
        The Qt application: the one that is there, or a new one, made as main.py makes it.

    WHY ADDED:
        It must stand before the fence is asked for: that loads the app, and its refusal is shown in a box. Without an
        application either can end the program without a word (tried).

    CALLED BY:
        → self → main()

    EDGE CASES HANDLED:
        - Inside a run of the checks there is one already → a second one would end that run
        - --check → off-screen, whatever the PC itself has set, so that no window opens; with the PC's own letters

    PARAMETERS:
        is_check (bool): whether --check was asked for.

    RETURNS:
        QApplication
    """
    application = QApplication.instance()
    if application is None:
        if is_check:
            os.environ["QT_QPA_PLATFORM"] = "offscreen"
            os.environ.setdefault("QT_QPA_FONTDIR", os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts"))
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
        application = QApplication(sys.argv[:1])
    return application


def say_why_it_does_not_start(error: Exception, is_check: bool) -> None:
    """
    WHAT: Shows the error in a box, `Practice window`. With --check nobody is there to click it away: it is printed.
    WHY ADDED: No black window is open. Without a box a double-click would simply do nothing.
    CALLED BY: main()
    RETURNS: Nothing, once the box is closed.
    """
    text = str(error) or type(error).__name__
    if is_check:
        print(text)
    else:
        QMessageBox.critical(None, constants.TITLE_PRACTICE_WINDOW, text)


# =============================================================================
# WHAT ONE START PUTS UP
# =============================================================================
class NextStart:
    """What the switches window keeps for the next start: two wishes, both off as long as nobody has said otherwise."""

    def __init__(self, folder: Path) -> None:
        """
        WHAT: Reads the wishes of the start before. Writes nothing.
        CALLED BY: Practice.prepare()
        EDGE CASES HANDLED: there is no such file yet, or it is damaged → nothing is wished
        PARAMETERS: folder (Path): the practice folder; it need not exist.
        """
        self.file = folder / constants.PRACTICE_KEPT_FILE
        self._wishes: dict[str, bool] = {}
        with contextlib.suppress(OSError, ValueError):
            self._wishes = json.loads(self.file.read_text(encoding="utf-8"))

    def is_wished(self, wish: str) -> bool:
        """WHAT: Whether this wish is on. CALLED BY: Practice.prepare(), PracticeSwitches. RETURNS: True or False."""
        return self._wishes.get(wish, False)

    def keep(self, wish: str, on: bool) -> None:
        """WHAT: Keeps a wish for the next start, or takes it back. CALLED BY: PracticeSwitches. RETURNS: Nothing."""
        self._wishes[wish] = on
        self.file.write_text(json.dumps(self._wishes), encoding="utf-8")


def refuse_a_link(folder: Path) -> None:
    """
    WHAT:
        Raises RuntimeError when the practice folder, or one of the two in it, is only a link to another one.

    WHY ADDED:
        Behind such a link may lie real documents: every start would write among them, and "Start afresh next time"
        deleted them all (tried with made-up ones).

    CALLED BY:
        → self → Practice.prepare(), before anything is written there; empty(), before anything is deleted

    EDGE CASES HANDLED:
        - Windows has two kinds of such links to a folder, symbolic links and junctions → both
        - The folder is not there yet → no link
        - The PC's temporary folder is a link itself → no matter: the practice folder in it is a genuine one

    PARAMETERS:
        folder (Path): the practice folder.

    RETURNS:
        None
    """
    for place in (folder, folder / constants.PRACTICE_DATA_FOLDER, folder / constants.PRACTICE_OFFICE_FOLDER):
        if place.is_symlink() or place.is_junction():
            raise RuntimeError(
                "The practice folder is only a link to another one, so nothing was written or deleted there.\n\n"
                f"The link: {place}\nIt leads to: {place.resolve()}\n\nGive the link another name, then start again."
            )


def empty(folder: Path, last: Path) -> None:
    """
    WHAT:
        Removes everything in the practice folder, and the file with the wishes last of all.

    CALLED BY:
        → self → Practice.prepare(), when "Start afresh next time" was clicked

    EDGE CASES HANDLED:
        - Something is still in use (a workbook open in Excel, a second practice window) → says so. The file with the
          wish is still there then, so the next start goes on with it
        - The folder is only a link to another one → nothing is deleted there (refuse_a_link)

    PARAMETERS:
        folder (Path): the practice folder, and never another one.
        last (Path): the file with the wishes.

    RETURNS:
        None. Raises RuntimeError with words for the person.
    """
    refuse_a_link(folder)
    try:
        for entry in list(folder.iterdir()):
            if entry.is_dir():
                shutil.rmtree(entry)
            elif entry != last:
                entry.unlink()
        last.unlink()
    except OSError as error:
        raise RuntimeError(
            f"The practice folder could not be emptied: {error}\n\n"
            "Close its workbooks in Excel, and any other practice window. Then start this one again."
        ) from error


@dataclass
class Practice:
    """
    What one start has put up.

    office     the made-up office; its folder is the current folder, so the file windows open there at first
    outlook    the pretend Outlook
    saves      the switch for saves of the progress that fail
    window     the real main window of the app
    switches   the small second window
    """

    office: DummyOffice
    outlook: FakeOutlook
    saves: ProgressSaveSwitch
    window: "MainWindow"
    switches: "PracticeSwitches"

    @classmethod
    def prepare(cls, application: QApplication) -> "Practice":
        """
        WHAT:
            Puts the fence up, writes what is missing of the made-up office, and builds both windows. Shows nothing.

        WHY ADDED:
            main.main() cannot be used: it makes its own application, shows its window and leaves no room for the title
            and the switches. So the steps of main.py stand here once more ([Window] 6.6).

        CALLED BY:
            → main(); tests/test_safety_net_tools.py

        CALLS:
            → tests/support/fence.py → apply_practice_fence(), first of all: it alone asks whether this may start (F1)
            → self → refuse_a_link(), NextStart, empty(), PracticeSwitches
            → utils/logger.py, utils/theme_manager.py, ui/main_window.py → as in main.py

        EDGE CASES HANDLED:
            - A workbook of the office was changed, or is open in Excel → left alone; only missing files are written
            - Called inside a run of the checks → the place is asked of tempfile, never of the variable TEMP: the fence
              moves only the first (F10), and the person's own practice folder would be used otherwise

        ASSUMPTIONS:
            - When main.py gets another step that the window needs, it is added here too.

        PARAMETERS:
            application (QApplication): the one that stands already.

        RETURNS:
            Practice
        """
        folder = Path(tempfile.gettempdir()) / constants.PRACTICE_FOLDER_NAME
        gate = fence.apply_practice_fence(folder / constants.PRACTICE_DATA_FOLDER)
        refuse_a_link(folder)
        next_start = NextStart(folder)
        if next_start.is_wished(START_AFRESH):
            empty(folder, last=next_start.file)
            next_start = NextStart(folder)
        office = DummyOffice.build(folder / constants.PRACTICE_OFFICE_FOLDER, keep=True)
        os.chdir(office.folder)
        outlook = FakeOutlook()
        gate.use(outlook)

        import config
        from ui.main_window import MainWindow
        from utils import setup_logger
        from utils.theme_manager import ThemeManager, set_theme_manager

        config.ensure_directories()
        setup_logger().info(f"Starting the practice window of {config.APP_NAME} v{config.APP_VERSION}")
        theme_manager = ThemeManager(application)
        set_theme_manager(theme_manager)
        theme_manager.initialize()

        window = MainWindow()
        window.setWindowTitle(f"{constants.PRACTICE_TITLE}{config.APP_VERSION}")
        saves = ProgressSaveSwitch.install()
        return cls(office, outlook, saves, window, PracticeSwitches(office, outlook, saves, next_start, window))

    def show(self) -> None:
        """
        WHAT: Shows both windows, then lets the main one connect and ask for the last session, as main.py does.
        CALLED BY: main(); tests/test_safety_net_tools.py
        RETURNS: Nothing; the connection and the question come a moment later.
        """
        self.window.show()
        self.switches.show()
        self.window.start_background_init()

    def report(self) -> dict[str, Any]:
        """
        WHAT:
            What --check prints: where this start has got to, asked of the app and of Python themselves.

        CALLED BY:
            → main()

        EDGE CASES HANDLED:
            - Whether Outlook is the pretend one is read off the loaded module, never found out by connecting: with the
              fence left out, that would start the real Outlook

        RETURNS:
            dict: `data_folder`, `current_folder`, `title`, `outlook_is_pretend` and `switches`.
        """
        import config

        client = sys.modules.get("win32com.client")
        return {
            "data_folder": str(config.USER_DATA_DIR),
            "current_folder": os.getcwd(),
            "title": self.window.windowTitle(),
            "outlook_is_pretend": client is not None and getattr(client, "__file__", None) is None,
            "switches": self.switches.report(),
        }

    def put_away(self) -> None:
        """
        WHAT: The program is over: the small window goes, and the app's own function for saving is back in its place.
        CALLED BY: main(), once the main window was closed; tests/test_safety_net_tools.py
        RETURNS: Nothing.
        """
        self.switches.put_away()
        self.saves.put_back()


# =============================================================================
# THE SMALL SECOND WINDOW
# =============================================================================
def clients_by_address(office: DummyOffice) -> dict[str, str]:
    """
    WHAT: Every To line of the three made-up lists, just as the app hands it to Outlook, with the names of its clients.
    WHY ADDED: The pretend Outlook refuses by the whole To line. Two clients may share one: then both fail.
    CALLED BY: PracticeSwitches
    CALLS: core/email_builder.py → EmailBuilder: how a cell with several addresses becomes one line is the app's affair
    RETURNS: In the order of the lists; a client without an address is left out.
    """
    from core.email_builder import EmailBuilder

    builder = EmailBuilder()
    builder.set_column_mapping(email_column="Email")
    names: dict[str, dict[str, None]] = {}  # of the inner ones only the keys count: each name once, in its order
    for client in office.flow_clients + office.other_clients + office.golden_clients:
        to_line = "; ".join(builder.build_email(client).to)
        if to_line:
            names.setdefault(to_line, {})[client["Client Name"]] = None
    return {to_line: ", ".join(those) for to_line, those in names.items()}


def what_came_of(item: FakeMailItem) -> str:
    """
    WHAT: sent, displayed or refused; "…" while the app is still putting the email together.
    CALLED BY: PracticeSwitches.look()
    EDGE CASES HANDLED: Outlook has refused a file, or the file is not there → the app adds the others behind it, but
                        hands the email over no more, so that is its end: refused. (Not so for a picture of the letter,
                        which it adds before it sets the letter.)
    RETURNS: The word.
    """
    if item.send_count:
        return "sent"
    if item.display_count:
        return "displayed"
    steps = item.events
    behind_the_letter = steps[steps.index("html_body"):] if "html_body" in steps else []
    is_over = "file refused" in behind_the_letter or (steps and steps[-1].endswith(" refused"))
    return "refused" if is_over else "…"


def load_the_made_up_campaign(window: "MainWindow", profile: Path) -> None:
    """
    WHAT:
        The app's own Profile › Load Profile…, with its question and its box at the end, but without the file window:
        this profile is taken as if somebody had chosen it there. Then tab 1 is in front.

    WHY ADDED:
        Point 238: in the author's first sitting no list was ever loaded, for he would have had to fetch `audit.json`
        through the menu, and nothing said so.

    CALLED BY:
        → PracticeSwitches, at a click on its first button

    EDGE CASES HANDLED:
        - A run is going → nothing happens: the list is held back then, from 1.1 on by the app itself
        - The person says No → the app loads nothing, and whatever tab is in front stays there
        - The person uses the app's own menu afterwards → its file window is there again

    ASSUMPTIONS:
        - The app asks for a file by Qt's own QFileDialog.getOpenFileName, and hands the profile to _apply_profile().

    PARAMETERS:
        window (MainWindow): the app's window.
        profile (Path): the profile, in the made-up office.

    RETURNS:
        None, when the app's boxes are closed. Its readings go on behind it, as in the real app.
    """
    if window.tab_send.is_sending():
        return
    with (
        mock.patch.object(QFileDialog, "getOpenFileName", return_value=(profile.as_posix(), "")),
        mock.patch.object(window, "_apply_profile", wraps=window._apply_profile) as applied,
    ):
        window._load_profile()
    if applied.called:
        window.tab_widget.setCurrentIndex(0)


class PracticeSwitches(QWidget):
    """
    The small second window: a made-up campaign at one click, what shall fail, what the pretend Outlook has taken so
    far, and the practice folder.
    """

    HEADINGS = ("Time", "To", "Subject", "Files", "What came of it")

    def __init__(
        self,
        office: DummyOffice,
        outlook: FakeOutlook,
        saves: ProgressSaveSwitch,
        next_start: NextStart,
        window: "MainWindow",
    ) -> None:
        """
        WHAT:
            Builds the window with every switch off, but for the one that was kept from the last start.

        CALLED BY:
            → Practice.prepare()

        EDGE CASES HANDLED:
            - The main window is closed while this one is open → Qt does not count this one (WA_QuitOnClose), so the
              program ends. Otherwise it would run on unseen and hold its log, and "Start afresh" would fail
            - Somebody wants to close this window alone → its X is greyed out: the switches could not be brought back.
              It can be made small, and it goes with the main window

        PARAMETERS:
            office, outlook, saves: those of this start.
            next_start (NextStart): what is kept.
            window (MainWindow): the app's window, for the first button.
        """
        super().__init__()
        self._outlook = outlook
        self._next_start = next_start
        self.setWindowTitle(constants.TITLE_PRACTICE_SWITCHES)
        self.setAttribute(Qt.WA_QuitOnClose, False)
        without_x = Qt.CustomizeWindowHint | Qt.WindowTitleHint | Qt.WindowSystemMenuHint | Qt.WindowMinMaxButtonsHint
        self.setWindowFlags(Qt.Window | without_x)
        self.resize(WIDTH_OF_THE_SWITCHES, HEIGHT_OF_THE_SWITCHES)

        self.load_button = QPushButton("Load a made-up list, letter and files")
        self.load_button.clicked.connect(lambda: load_the_made_up_campaign(window, office.other_profile))
        self.what_comes_next = QLabel("Then open 6. Send in the big window and click Start Sending.")

        self.clients = QListWidget()
        for to_line, names in clients_by_address(office).items():
            entry = QListWidgetItem(f"{to_line}   ({names})", self.clients)
            entry.setData(Qt.UserRole, to_line)
            entry.setFlags(Qt.ItemIsEnabled | Qt.ItemIsUserCheckable)
            entry.setCheckState(Qt.Unchecked)
        self.clients.itemChanged.connect(self._client_was_ticked)
        self.save_fails = QCheckBox("The save of progress fails")
        self.save_fails.toggled.connect(lambda on: saves.turn(on))
        self.no_outlook = QCheckBox("Outlook cannot be reached")
        self.no_outlook.toggled.connect(self._outlook_was_ticked)
        self.no_outlook.setChecked(next_start.is_wished(NO_OUTLOOK))

        self.emails = QTableWidget(0, len(self.HEADINGS))
        self.emails.setHorizontalHeaderLabels(self.HEADINGS)
        self.emails.setEditTriggers(QTableWidget.NoEditTriggers)
        self.emails.verticalHeader().hide()
        self.emails.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        for column in (0, len(self.HEADINGS) - 1):
            self.emails.horizontalHeader().setSectionResizeMode(column, QHeaderView.ResizeToContents)

        self.workbooks = QLineEdit(str(office.folder))
        self.workbooks.setReadOnly(True)
        self.copy_button = QPushButton("Copy")
        self.copy_button.clicked.connect(lambda: QApplication.clipboard().setText(self.workbooks.text()))
        self.start_afresh = QPushButton("Start afresh next time")
        self.start_afresh.setCheckable(True)
        self.start_afresh.toggled.connect(self._start_afresh_was_clicked)
        self.what_happens_next = QLabel()
        self._start_afresh_was_said(False)

        self._lay_out()
        self._timer = QTimer(self)
        self._timer.timeout.connect(self.look)
        self._timer.start(constants.PRACTICE_LOOK_AGAIN_MILLISECONDS)

    def _lay_out(self) -> None:
        """WHAT: Puts the parts in their places, with words between them. CALLED BY: __init__(). RETURNS: Nothing."""
        kept = QLabel("(kept for the next start, because the window connects as soon as it opens)")
        lines = (
            (self.load_button, self.what_comes_next),
            QLabel("<b>Emails to these clients fail:</b>"),
            self.clients,
            self.save_fails,
            (self.no_outlook, kept),
            QLabel("<b>What the pretend Outlook has taken or refused so far</b> (nothing is really sent):"),
            self.emails,
            (QLabel("The made-up workbooks lie in"), self.workbooks, self.copy_button),
            (self.start_afresh, self.what_happens_next),
        )
        whole = QVBoxLayout(self)
        for line in lines:
            if isinstance(line, tuple):
                beside_each_other = QHBoxLayout()
                for part in line:
                    beside_each_other.addWidget(part)
                beside_each_other.setStretchFactor(self.workbooks if self.workbooks in line else line[-1], 1)
                whole.addLayout(beside_each_other)
            else:
                whole.addWidget(line)
        whole.setStretchFactor(self.clients, 2)
        whole.setStretchFactor(self.emails, 3)

    # -------------------------------------------------------------------------
    # What a person does here
    # -------------------------------------------------------------------------
    def _client_was_ticked(self, entry: QListWidgetItem) -> None:
        """WHAT: From now on the emails with this To line fail, or go through again. CALLED BY: Qt. RETURNS: Nothing."""
        to_line = entry.data(Qt.UserRole)
        if entry.checkState() == Qt.Checked:
            self._outlook.refuse(to_line)
        else:
            self._outlook.accept(to_line)

    def _outlook_was_ticked(self, on: bool) -> None:
        """
        WHAT: From now on every attempt to connect fails, or works again; and so it stays for the next start.
        WHY ADDED: The window connects as it opens, before anybody could set this tick (tried). In a window that is
                   connected already every further email fails, because the app connects afresh for each.
        CALLED BY: Qt, at a click; __init__(), when the tick was kept from the last start
        RETURNS: Nothing.
        """
        if on:
            self._outlook.refuse_connection()
        else:
            self._outlook.allow_connection()
        self._next_start.keep(NO_OUTLOOK, on)

    def _start_afresh_was_clicked(self, on: bool) -> None:
        """WHAT: Keeps the wish for the next start, or takes it back. Nothing is emptied now. CALLED BY: Qt."""
        self._next_start.keep(START_AFRESH, on)
        self._start_afresh_was_said(on)

    def _start_afresh_was_said(self, on: bool) -> None:
        """WHAT: Says beside the button what the next start will do. CALLED BY: self. RETURNS: Nothing."""
        self.what_happens_next.setText(
            "The next start empties the practice folder first. Click once more to keep it."
            if on
            else "As it is, the practice folder stays: workbooks you have changed, the last session, saved lists."
        )

    # -------------------------------------------------------------------------
    # What stands here
    # -------------------------------------------------------------------------
    def look(self) -> None:
        """
        WHAT:
            Brings the list up to date with what the pretend Outlook has been handed.

        CALLED BY:
            → its own timer, five times a second: the emails come from worker threads, which must not touch a window

        EDGE CASES HANDLED:
            - An email is still being put together → its line is there already, and is filled in at a later look
            - The worker finishes an email while it is being read here → what came of it is asked first, so a line that
              says `sent` is complete. Asked last, it could stand there without its files until the next look
            - A picture of the letter → named as such; its file has a random name

        RETURNS:
            None
        """
        for line, item in enumerate(list(self._outlook.items)):
            if line == self.emails.rowCount():
                self.emails.insertRow(line)
                self.emails.setItem(line, 0, QTableWidgetItem(f"{datetime.now():%H:%M:%S}"))
            came_of_it = what_came_of(item)
            files = ["a picture in the letter" if file["content_id"] else file["name"] for file in item.attachments]
            to_line, subject = ("" if text is NEVER_ASSIGNED else text for text in (item.to, item.subject))
            texts = [to_line, subject, ", ".join(files), came_of_it]
            shown = [self.emails.item(line, column) for column in range(1, len(self.HEADINGS))]
            if texts != [cell and cell.text() for cell in shown]:
                for column, text in enumerate(texts, start=1):
                    self.emails.setItem(line, column, QTableWidgetItem(text))
                self.emails.resizeRowToContents(line)
                self.emails.scrollToBottom()

    def report(self) -> dict[str, Any]:
        """
        WHAT: How the switches stand now.
        CALLED BY: Practice.report()
        RETURNS: `clients_that_fail` (their To lines), `save_fails`, `outlook_cannot_be_reached`, `start_afresh`.
        """
        entries = [self.clients.item(place) for place in range(self.clients.count())]
        return {
            "clients_that_fail": [entry.data(Qt.UserRole) for entry in entries if entry.checkState() == Qt.Checked],
            "save_fails": self.save_fails.isChecked(),
            NO_OUTLOOK: self.no_outlook.isChecked(),
            START_AFRESH: self.start_afresh.isChecked(),
        }

    def put_away(self) -> None:
        """WHAT: Looks no more, and hides this window. CALLED BY: Practice.put_away(). RETURNS: Nothing."""
        self._timer.stop()
        self.hide()


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
