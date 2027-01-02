"""
FILE: tests/support/dialog_guard.py

PURPOSE: Answers every message box, file window, input box, colour chooser and pop-up menu of the app in
         the place of a person, and notes it.

CONTAINS:
- ShownDialog       — what is noted about one box
- DialogGuard       — the guard: install(), answer(), answer_file(), answer_menu(), shown, titles(),
                      unanswered(), take_unanswered(), unused_answers(); and, for tests/conftest.py alone,
                      take_unused_answers()

DEPENDS ON:
- PyQt5.QtWidgets → the entry points the guard sits on (plan of 0.1, F7)

USED BY:
- tests/conftest.py → one guard for the whole run, and one for each test on top of it
- the tests → through the fixture `dialogs`

WHY THE GUARD NEVER RAISES:
- A box is mostly opened by a button's code or by a late result. An error raised there never reaches the
  test (tests/support/fence.py, uncaught_errors_noted). So a box nobody answered gets a safe answer, is
  noted, and fails its test afterwards (F9).

WHAT HAPPENS WHILE A BOX STANDS OPEN:
- On the real screen the app goes on behind an open box: a run ends, a reading arrives, a timer fires. Here every box
  is answered at once, so a check says what shall happen before: answer(title, "yes", meanwhile=something_to_do).

CHANGE LOG:
| Date       | Change  | Why                                                         |
|------------|---------|-------------------------------------------------------------|
| 26-12-2026 | Created | Sub-phase 0.1, part A: off-screen, an unanswered box ends   |
|            |         | the whole run or blocks it for ever                         |
| 27-12-2026 | Changed | Only descriptions: what five checkers found (plan, 16.4)    |
| 02-01-2027 | Changed | Sub-phase 1.1: something can happen while a box stands open |
"""

# Group 1: Python standard library
import sys
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any, NamedTuple

# Group 2: Third-party libraries
from PyQt5.QtGui import QColor
from PyQt5.QtWidgets import (
    QAction,
    QColorDialog,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QLabel,
    QLineEdit,
    QMenu,
    QMessageBox,
    QTextEdit,
)

# The words of answer() for the buttons of a box. The numbers of QMessageBox and QDialogButtonBox agree.
_BUTTONS = {
    "yes": QMessageBox.Yes,
    "no": QMessageBox.No,
    "cancel": QMessageBox.Cancel,
    "ok": QMessageBox.Ok,
}
_SAFE_WORDS = ("cancel", "no", "ok")  # the safe answer: the first of these that the box offers (F7)
_YES_OR_NO = QMessageBox.Yes | QMessageBox.No  # what Qt offers when a question names no buttons


class _Reply(NamedTuple):
    """What answer() has announced for one box: its words, and what shall happen while that box stands open."""

    words: str | None  # None: nothing was announced
    meanwhile: Callable[[], Any] | None = None


@dataclass(frozen=True)
class ShownDialog:
    """
    What the guard notes about one box, file window or menu.

    kind          information, warning, critical, question, about, open file, open files, folder,
                  save file, colour, dialog, menu
    title         the title of its window; a pop-up menu has none
    text          its text; for a file or folder window the place it opens in, exactly as the app hands it
                  over; for a menu its entries, one on each line; a colour chooser has none
    reply         what the app was given, also when nobody answered: yes, no, cancel or ok; a list of paths
                  (empty for Cancel); the text of an input box; the name of a colour; the entry of a menu;
                  None where nothing was given
    was_answered  False when the test had announced no answer, or one that the box does not offer
    """

    kind: str
    title: str
    text: str
    reply: str | list[str] | None
    was_answered: bool


class DialogGuard:
    """Stands in the place of Qt's own boxes: answers them as announced, and notes every one."""

    def __init__(self) -> None:
        """WHAT: A guard with nothing announced and nothing noted. CALLED BY: tests/conftest.py."""
        self._replies: list[tuple[str, _Reply]] = []
        self._paths: list[tuple[str, list[str]]] = []
        self._entries: list[str] = []
        self._shown: list[ShownDialog] = []
        self._unanswered: list[ShownDialog] = []

    # -------------------------------------------------------------------------
    # What a test announces
    # -------------------------------------------------------------------------
    def answer(self, title: str, reply: str, times: int = 1, meanwhile: Callable[[], Any] | None = None) -> None:
        """
        WHAT:
            The next box with exactly this title gets this reply; before that `meanwhile` is done, if there is one.

        WHY ADDED:
            A check says beforehand which box it expects and how a person would answer it.

        CALLED BY:
            → the tests; from part B on the driver of the window

        EDGE CASES HANDLED:
            - Several answers for one title → used in the order in which they were announced
            - A reply the box does not offer → is used up and counts as no answer
            - An answer that is never used → fails the test (P23)
            - `meanwhile` brings boxes of its own → each gets the answer announced for its title. They stand behind this
              one in `shown`, for it is noted first; only an input box is noted when it is closed, after them
            - `meanwhile` fails → the app, which might catch it like an error of its own, never hears of it. It goes to
              Python's hook for errors nobody has caught, which the fence holds (F8): so the test is red, whatever the
              app does then. The box gets its reply all the same

        PARAMETERS:
            title (str): the title of the box, best taken from tests/support/constants.py.
            reply (str): yes, no, cancel or ok; for an input box the text to type, confirmed with OK
                (cancel is a click on Cancel there too); for a colour chooser the name of the colour.
            times (int): for how many boxes of this title it holds.
            meanwhile (Callable[[], Any] | None): done while the box stands open, such as the release() of a hold and
                the wait for what comes of it, or a look at the window. What it gives back is not used.

        RETURNS:
            None
        """
        self._replies.extend([(title, _Reply(reply, meanwhile))] * times)

    def answer_file(self, title: str, paths: list[Path]) -> None:
        """
        WHAT:
            The next file, folder or save window with this title returns these paths.

        WHY ADDED:
            Windows' own file windows cannot be used in a test.

        CALLED BY:
            → the tests; from part B on the driver of the window

        EDGE CASES HANDLED:
            - An empty list → a click on Cancel: the window counts as answered, nothing is chosen
            - More paths than the window can return → counts as no answer

        PARAMETERS:
            title (str): the title of the window.
            paths (list[Path]): handed to the app with "/", as Qt's own windows write them.

        RETURNS:
            None
        """
        self._paths.append((title, [Path(path).as_posix() for path in paths]))

    def answer_menu(self, entry: str) -> None:
        """
        WHAT: In the next pop-up menu that has this entry, the entry is chosen, as by a click.
        CALLED BY: the tests.
        PARAMETERS: entry (str): its text; the sign & for the underlined letter may be left out.
        RETURNS: Nothing.
        """
        self._entries.append(entry)

    # -------------------------------------------------------------------------
    # What it has noted
    # -------------------------------------------------------------------------
    @property
    def shown(self) -> list[ShownDialog]:
        """WHAT: Every box so far, in order. RETURNS: A copy, so that no check can empty the record."""
        return list(self._shown)

    def titles(self) -> list[str]:
        """WHAT: The titles of all boxes so far, in order. CALLED BY: the tests. RETURNS: A new list."""
        return [box.title for box in self._shown]

    def unanswered(self) -> list[ShownDialog]:
        """WHAT: The boxes nobody answered; each fails its test (F7). RETURNS: A copy."""
        return list(self._unanswered)

    def take_unanswered(self) -> list[ShownDialog]:
        """
        WHAT: The same, and forgives them; they stay in `shown`.
        CALLED BY: tests/conftest.py at the end of a test; the fence's own checks.
        RETURNS: The boxes nobody answered.
        """
        taken, self._unanswered = self._unanswered, []
        return taken

    def unused_answers(self) -> list[str]:
        """WHAT: Titles and menu entries that were announced and never came (P23). RETURNS: A new list."""
        return [title for title, _ in self._replies + self._paths] + list(self._entries)

    def take_unused_answers(self) -> list[str]:
        """
        WHAT: The same, and forgets them, so that they are reported once.
        CALLED BY: tests/conftest.py at the end of a test.
        RETURNS: What was announced and never came.
        """
        taken = self.unused_answers()
        self._replies, self._paths, self._entries = [], [], []
        return taken

    # -------------------------------------------------------------------------
    # Putting it in place
    # -------------------------------------------------------------------------
    def install(self, monkeypatch: Any) -> None:
        """
        WHAT:
            Puts this guard on every entry point of Qt by which the app opens a box or a menu.

        WHY ADDED:
            On Qt's own classes the guard reaches every call, whichever module makes it. A stand-in that
            a test puts into a module of the app lies above it and still wins.

        CALLED BY:
            → tests/conftest.py → once for the whole run, and once more for every test

        EDGE CASES HANDLED:
            - PyQt5 has two spellings, exec_ and exec → both are covered
            - The class QMessageBox itself is never replaced: ui/components/dialogs.py uses it while it is
              being loaded, and the app compares the replies with its values
            - Not covered: the menu of the picture button (rich_text_editor.py:227), which Qt opens itself

        PARAMETERS:
            monkeypatch (Any): whatever offers setattr(target, name, value): a test's monkeypatch, or the
                plain assignment of tests/conftest.py.

        RETURNS:
            None
        """
        ok = QMessageBox.Ok
        entry_points: list[tuple[type, str, Callable[..., Any]]] = [
            (QMessageBox, "information", self._message_box("information", ok)),
            (QMessageBox, "warning", self._message_box("warning", ok)),
            (QMessageBox, "critical", self._message_box("critical", ok)),
            (QMessageBox, "question", self._message_box("question", _YES_OR_NO)),
            (QMessageBox, "about", self._about_box),
            (QFileDialog, "getOpenFileName", self._open_file_window),
            (QFileDialog, "getOpenFileNames", self._open_files_window),
            (QFileDialog, "getExistingDirectory", self._folder_window),
            (QFileDialog, "getSaveFileName", self._save_file_window),
            (QColorDialog, "getColor", self._colour_chooser),
        ]
        for owner, name, stand_in in entry_points:
            monkeypatch.setattr(owner, name, staticmethod(stand_in))

        # These are called on a dialog or a menu of the app, so the dialog or the menu comes first
        for name in ("exec_", "exec"):
            monkeypatch.setattr(QDialog, name, lambda dialog: self._run_dialog(dialog))
            monkeypatch.setattr(QMenu, name, lambda menu, *_place, **_options: self._run_menu(menu))

    # -------------------------------------------------------------------------
    # The stand-ins themselves. Their arguments bear Qt's own names, so that the app may name them.
    # -------------------------------------------------------------------------
    def _note(self, kind: str, title: str, text: str, reply: str | list[str] | None, was_answered: bool) -> None:
        """WHAT: Writes one box down. CALLED BY: every stand-in below. RETURNS: Nothing."""
        box = ShownDialog(kind, title, text, reply, was_answered)
        self._shown.append(box)
        if not was_answered:
            self._unanswered.append(box)

    @staticmethod
    def _take(announced: list[tuple[str, Any]], title: str) -> Any:
        """
        WHAT: The first thing announced for this title, taken off the list; None if there is none.
        CALLED BY: _take_reply(), and the stand-ins for file windows
        RETURNS: The reply or the paths.
        """
        for position, (announced_title, reply) in enumerate(announced):
            if announced_title == title:
                del announced[position]
                return reply
        return None

    def _take_reply(self, title: str) -> tuple[str | None, Callable[[], None]]:
        """
        WHAT: The words announced for this title, and what is to be done while the box stands open. Taken off the list
              before anything of it is done, so that a second box of this title gets the next answer.
        CALLED BY: the stand-ins for message boxes, dialogs and the colour chooser
        RETURNS: When nothing was announced None, and a function that does nothing.
        """
        announced = self._take(self._replies, title) or _Reply(None)

        def let_it_happen() -> None:
            """WHAT: Does what the check has asked for. An error goes to Python's hook (F8). RETURNS: Nothing."""
            if announced.meanwhile is None:
                return
            try:
                announced.meanwhile()
            except (KeyboardInterrupt, SystemExit):
                raise
            except BaseException:  # pytest.fail() is no ordinary Exception
                sys.excepthook(*sys.exc_info())

        return announced.words, let_it_happen

    def _message_box(self, kind: str, usual_buttons: Any) -> Callable[..., Any]:
        """
        WHAT:
            The stand-in for one of the four kinds of message box that return a button.

        WHY ADDED:
            They differ only in their kind and in the buttons they have when the app names none.

        CALLED BY:
            → self → install()

        EDGE CASES HANDLED:
            - Nobody answers, or the reply is no button of this box → Cancel, else No, else OK
            - A box with none of these three → no button at all, as when it is closed by its X

        PARAMETERS:
            kind (str): information, warning, critical or question.
            usual_buttons (Any): the buttons of Qt's own default.

        RETURNS:
            Callable: takes what Qt's function takes, gives back the button.
        """

        def message_box(
            parent: Any, title: str, text: str, buttons: Any = usual_buttons, *_rest: Any, **_options: Any
        ) -> QMessageBox.StandardButton:
            """WHAT: One message box, answered at once. CALLED BY: the app. RETURNS: The button."""
            offered = [word for word, button in _BUTTONS.items() if int(buttons) & int(button)]
            reply, let_it_happen = self._take_reply(title)
            was_answered = reply in offered
            if not was_answered:
                reply = next((word for word in _SAFE_WORDS if word in offered), None)
            self._note(kind, title, text, reply, was_answered)
            let_it_happen()
            return _BUTTONS[reply] if reply else QMessageBox.NoButton

        return message_box

    def _about_box(self, parent: Any, caption: str, text: str) -> None:
        """WHAT: The stand-in for QMessageBox.about: one button, OK. CALLED BY: the app. RETURNS: Nothing."""
        reply, let_it_happen = self._take_reply(caption)
        self._note("about", caption, text, "ok", reply == "ok")
        let_it_happen()

    def _choose(self, kind: str, title: str, place: str, most: int | None) -> list[str]:
        """
        WHAT: What a file or folder window gives back: the paths announced for its title.
        CALLED BY: the four stand-ins below
        PARAMETERS: most: how many paths this window can return; None for any number.
        RETURNS: The paths; none when nobody answered, and none for Cancel.
        """
        paths = self._take(self._paths, title)
        was_answered = paths is not None and (most is None or len(paths) <= most)
        chosen = paths if was_answered else []
        self._note(kind, title, place, chosen, was_answered)
        return list(chosen)

    def _open_file_window(
        self, parent: Any = None, caption: str = "", directory: str = "", filter: str = "", *_rest: Any, **_options: Any
    ) -> tuple[str, str]:
        """WHAT: The stand-in for getOpenFileName. CALLED BY: the app. RETURNS: The path and the filter."""
        chosen = self._choose("open file", caption, directory, most=1)
        return (chosen[0], filter.partition(";;")[0]) if chosen else ("", "")

    def _open_files_window(
        self, parent: Any = None, caption: str = "", directory: str = "", filter: str = "", *_rest: Any, **_options: Any
    ) -> tuple[list[str], str]:
        """WHAT: The stand-in for getOpenFileNames. CALLED BY: the app. RETURNS: The paths and the filter."""
        chosen = self._choose("open files", caption, directory, most=None)
        return (chosen, filter.partition(";;")[0]) if chosen else ([], "")

    def _folder_window(
        self, parent: Any = None, caption: str = "", directory: str = "", *_rest: Any, **_options: Any
    ) -> str:
        """WHAT: The stand-in for getExistingDirectory. CALLED BY: the app. RETURNS: The folder, or ""."""
        chosen = self._choose("folder", caption, directory, most=1)
        return chosen[0] if chosen else ""

    def _save_file_window(
        self, parent: Any = None, caption: str = "", directory: str = "", filter: str = "", *_rest: Any, **_options: Any
    ) -> tuple[str, str]:
        """WHAT: The stand-in for getSaveFileName. CALLED BY: the app. RETURNS: The path and the filter."""
        chosen = self._choose("save file", caption, directory, most=1)
        return (chosen[0], filter.partition(";;")[0]) if chosen else ("", "")

    def _colour_chooser(
        self, initial: Any = None, parent: Any = None, title: str = "", *_rest: Any, **_options: Any
    ) -> QColor:
        """
        WHAT: The stand-in for QColorDialog.getColor.
        CALLED BY: the app
        RETURNS: The colour announced by its name, or one that is not valid, as after a click on Cancel.
        """
        reply, let_it_happen = self._take_reply(title)
        colour = QColor(reply) if reply is not None else QColor()
        was_answered = colour.isValid() or reply == "cancel"
        self._note("colour", title, "", colour.name() if colour.isValid() else None, was_answered)
        let_it_happen()
        return colour

    def _run_dialog(self, dialog: QDialog) -> int:
        """
        WHAT:
            The stand-in for exec_() on a dialog of the app, such as the box that asks for a name.

        WHY ADDED:
            Off-screen such a dialog would wait for ever.

        CALLED BY:
            → the app (ui/components/dialogs.py, InputDialog.get_text)

        EDGE CASES HANDLED:
            - An input box: the reply is typed into its field and confirmed by a real click on OK. When
              the dialog does not take the text, it counts as no answer
            - A dialog without a field: the button of the reply is clicked
            - Nobody answers, or there is no such button → the dialog is left as by its X

        PARAMETERS:
            dialog (QDialog): the dialog itself.

        RETURNS:
            int: the result of the dialog, QDialog.Accepted or QDialog.Rejected.
        """
        title = dialog.windowTitle()
        text = "\n".join(label.text() for label in dialog.findChildren(QLabel) if label.text())
        field = dialog.findChild(QLineEdit) or dialog.findChild(QTextEdit)
        reply, let_it_happen = self._take_reply(title)
        let_it_happen()

        is_text = field is not None and reply not in (None, "cancel")
        if is_text:
            field.setText(reply) if isinstance(field, QLineEdit) else field.setPlainText(reply)
        was_answered = reply is not None and self._click(dialog, "ok" if is_text else reply)
        if not was_answered:
            dialog.reject()

        given = reply if was_answered and (is_text or field is None) else None
        self._note("dialog", title, text, given, was_answered)
        return dialog.result()

    @staticmethod
    def _click(dialog: QDialog, word: str) -> bool:
        """
        WHAT:
            Clicks the button of a dialog that stands for this word.

        WHY ADDED:
            A click runs the dialog's own code; calling its accept() would pass over what that code refuses.

        CALLED BY:
            → self → _run_dialog()

        EDGE CASES HANDLED:
            - The dialog has no such button, or it is greyed out → not clicked
            - The dialog stays open after the click, because it does not take the answer → no answer

        PARAMETERS:
            dialog (QDialog): the dialog.
            word (str): yes, no, cancel or ok; any other word stands for no button.

        RETURNS:
            bool: whether the click has closed the dialog.
        """
        button_box = dialog.findChild(QDialogButtonBox)
        if button_box is None or word not in _BUTTONS:
            return False
        button = button_box.button(QDialogButtonBox.StandardButton(int(_BUTTONS[word])))
        if button is None or not button.isEnabled():
            return False
        ends: list[int] = []
        dialog.finished.connect(ends.append)
        button.click()
        dialog.finished.disconnect(ends.append)
        return bool(ends)

    def _run_menu(self, menu: QMenu | list[QAction]) -> QAction | None:
        """
        WHAT:
            The stand-in for exec_() on a pop-up menu.

        WHY ADDED:
            Off-screen a menu would wait for ever.

        CALLED BY:
            → the app (ui/components/file_list.py:198, ui/components/recipient_list.py:333)

        EDGE CASES HANDLED:
            - The entry announced is not in this menu → it waits for the next menu, and this one counts as
              unanswered
            - The entry is greyed out → a person could not click it: unanswered
            - Qt's other form, QMenu.exec_(list of entries, place) → the same

        PARAMETERS:
            menu (QMenu | list[QAction]): the menu, or its entries.

        RETURNS:
            QAction | None: the entry chosen, as Qt gives it back.
        """
        actions = menu.actions() if isinstance(menu, QMenu) else list(menu)
        by_text = {action.text().replace("&", ""): action for action in actions if not action.isSeparator()}
        texts = "\n".join(by_text)

        for entry in self._entries:
            action = by_text.get(entry.replace("&", ""))
            if action is not None and action.isEnabled():
                self._entries.remove(entry)
                self._note("menu", "", texts, entry, True)
                action.trigger()
                return action
        self._note("menu", "", texts, None, False)
        return None
