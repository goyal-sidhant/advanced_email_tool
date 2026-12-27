"""
FILE: tests/support/small_copy.py

PURPOSE: Runs pytest, or another Python program, in a small throwaway copy of the project, and tells
         what became of it.

CONTAINS:
- SmallCopy     — the copy: make(), run(), run_program(), folder, temp_folder
- CopyRun       — what became of one program: exit code, output, outcomes, new files
- InnerOutcome  — what became of one test of such a run

DEPENDS ON:
- tests/support/fence.py → where the project lies; the leave to start a program (F6 refuses it to all others)
- tests/support/constants.py → the time limit, what a copy holds, which settings of the PC are kept from it

USED BY:
- tests/test_safety_net_fence.py → checks that have to see a whole run stop, fail or stay clean
- tests/test_safety_net_support.py (part B), tests/test_safety_net_tools.py (part E)

WHY A COPY:
- A run cannot watch itself end, and a break or a switch that goes wrong must never reach the project,
  the data folder beside it or the real Outlook (plan of 0.1, P21 and P35).

CHANGE LOG:
| Date       | Change  | Why                               |
|------------|---------|-----------------------------------|
| 26-12-2026 | Created | Sub-phase 0.1, part A (the fence) |
| 27-12-2026 | Changed | What five checkers found (plan,   |
|            |         | 16.4): the second lock on Outlook |
|            |         | also holds for a program started  |
|            |         | by its path; the time limit holds |
|            |         | when it has started another one   |
| 27-12-2026 | Changed | What three more found (point 46): |
|            |         | a Ctrl+C is heard at once         |
"""

# Group 1: Python standard library
import os
import shutil
import subprocess
import sys
import time
import xml.etree.ElementTree as ElementTree
from dataclasses import dataclass, field
from pathlib import Path

# Group 3: This project's modules
from support import constants, fence


@dataclass(frozen=True)
class InnerOutcome:
    """
    What became of one test of a run in a copy.

    word      passed, failed or skipped; an error before or after the test's body counts as failed
    message   the whole report of a failure, or the reason of a skip; empty for a test that passed
    """

    word: str
    message: str = ""


@dataclass(frozen=True)
class CopyRun:
    """
    What became of one program started in a copy.

    exit_code   None when it had to be ended after its time limit
    output      everything it printed, the error output included
    outcomes    the tests of a run by their names, without the file; empty when the run died, was refused
                or was no test run
    new_files   what it left in the copy, by the path inside it; compiled files are left out
    """

    exit_code: int | None
    output: str
    outcomes: dict[str, InnerOutcome] = field(default_factory=dict)
    new_files: list[str] = field(default_factory=list)


class SmallCopy:
    """A copy of the app with the fence around its tests, but with tests of its own."""

    def __init__(self, folder: Path) -> None:
        """
        WHAT: Names the places of a copy; writes nothing.
        CALLED BY: make()
        PARAMETERS: folder (Path): a folder for this copy alone.
        """
        self.folder = Path(folder) / "copy"
        self.temp_folder = Path(folder) / "temp"
        self._lock_folder = Path(folder) / "outlook_lock"
        self._reports_folder = Path(folder) / "reports"
        self._programs = 0

    @classmethod
    def make(cls, folder: Path, inner_tests: dict[str, str], with_data_folder: bool = False) -> "SmallCopy":
        """
        WHAT:
            Writes a small copy of the project into this folder.

        WHY ADDED:
            A whole run of its own needs the app, the settings of pytest and the fence, and nothing else.

        CALLED BY:
            → the tests

        EDGE CASES HANDLED:
            - tests/manual/ does not exist before part E → left out
            - Compiled files of the project → left out
            - The project folder could hold a data folder → only named parts are copied, never that one

        PARAMETERS:
            folder (Path): an empty folder, or one that does not exist yet; best the tmp_path of a test.
            inner_tests (dict[str, str]): the only test files of the copy: name and text.
            with_data_folder (bool): also a made-up data folder with one file, beside the code.

        RETURNS:
            SmallCopy: the copy, ready for run().
        """
        copy = cls(folder)
        copy.temp_folder.mkdir(parents=True)
        copy._reports_folder.mkdir()

        (copy.folder / "tests").mkdir(parents=True)
        for part in constants.SMALL_COPY_APP_PARTS + constants.SMALL_COPY_TEST_PARTS:
            source, target = fence.PROJECT_FOLDER / part, copy.folder / part
            if source.is_dir():
                shutil.copytree(source, target, ignore=shutil.ignore_patterns(constants.COMPILED_FOLDER_NAME))
            elif source.exists():
                shutil.copyfile(source, target)

        texts = {copy.folder / "tests" / name: text for name, text in inner_tests.items()}
        for name in constants.BLOCKED_MODULE_FILES:
            texts[copy.folder / name] = texts[copy._lock_folder / name] = constants.BLOCKED_MODULE_TEXT
        if with_data_folder:
            texts[copy.folder / constants.MADE_UP_DATA_FILE] = constants.MADE_UP_DATA_TEXT
        for target, text in texts.items():
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(text, encoding="utf-8")
        return copy

    def run(
        self, *options: str, switches: dict[str, str] | None = None, time_limit: float = constants.SMALL_COPY_SECONDS
    ) -> CopyRun:
        """
        WHAT:
            A whole test run in the copy, as a program of its own.

        WHY ADDED:
            Only from outside can a check see a run being refused, dying or leaving files behind.

        CALLED BY:
            → the tests

        CALLS:
            → self → _start(), _read_outcomes()

        EDGE CASES HANDLED:
            - The run dies → it writes no report, so `outcomes` stays empty
            - What the run says about each test comes from pytest's own report file. It lies beside the
              copy, so it is never taken for a file the run has left behind

        PARAMETERS:
            options (str): more words for the command line of pytest.
            switches (dict[str, str] | None): environment variables for this run alone.
            time_limit (float): seconds until the run is ended.

        RETURNS:
            CopyRun: what became of it.
        """
        report = self._reports_folder / f"run_{self._programs + 1}.xml"
        run = self._start(["-m", "pytest", f"--junitxml={report}", *options], switches, time_limit)
        return CopyRun(run.exit_code, run.output, _read_outcomes(report), run.new_files)

    def run_program(
        self, *arguments: str, switches: dict[str, str] | None = None, time_limit: float = constants.SMALL_COPY_SECONDS
    ) -> CopyRun:
        """
        WHAT: The same for another program: Python with these arguments. `outcomes` stays empty.
        CALLED BY: the tests; in part E for `tests/manual/practice_window.py --check`
        PARAMETERS: arguments (str): the words behind `python -B`; switches, time_limit: as in run().
        RETURNS: CopyRun: what became of it.
        """
        return self._start(list(arguments), switches, time_limit)

    def _start(self, arguments: list[str], switches: dict[str, str] | None, time_limit: float) -> CopyRun:
        """
        WHAT:
            Starts Python in the copy, waits for its end and gathers what it left.

        WHY ADDED:
            The one place of the whole suite that starts a program (F6).

        CALLED BY:
            → self → run(), run_program()

        CALLS:
            → tests/support/fence.py → small_copy_starts_a_program()
            → self → _files()

        EDGE CASES HANDLED:
            - The PC's own PYTEST_... settings, T7's switch and the others of constants.py → taken out, unless
              `switches` gives them
            - A program started by its path, whose import path does not hold the top of the copy → the second
              lock on Outlook lies in a folder of its own, which every program has on that path. The top of
              the copy itself is not put there: a program that forgets to do so must fail here as it would
              for the person who starts it
            - The program outlives its time limit → it is ended, and its exit code is None
            - The person stops the run (Ctrl+C) → heard at the next look, and the program is ended too. One long
              wait hears nothing on Windows until the program has ended by itself (tried)
            - It has started another one, which lives on → nobody waits for that: what they print goes into a
              file, and not through a pipe that stays open until the last of them has ended
            - Signs that this PC's own code page does not have → the output is UTF-8 on both sides, and what
              is printed here holds their numbers in their place
            - No window: neither a console nor anything that waits for a key

        ASSUMPTIONS:
            - -B, as in the documented command: no compiled files are written (F12).

        PARAMETERS:
            arguments (list[str]): the words behind `python -B`.
            switches (dict[str, str] | None): environment variables for this program alone.
            time_limit (float): seconds until it is ended.

        RETURNS:
            CopyRun: without outcomes.
        """
        environment = {
            name: value
            for name, value in os.environ.items()
            if not name.upper().startswith("PYTEST_") and name.upper() not in constants.KEPT_FROM_A_SMALL_COPY
        }
        environment.update(TEMP=str(self.temp_folder), TMP=str(self.temp_folder), PYTHONIOENCODING="utf-8")
        environment.update(switches or {}, PYTHONPATH=str(self._lock_folder))  # no switch takes the lock away

        self._programs += 1
        output_file = self._reports_folder / f"output_{self._programs}.txt"
        files_before = self._files()
        with output_file.open("wb") as output, fence.small_copy_starts_a_program():
            program = subprocess.Popen(
                [sys.executable, "-B", *arguments],
                cwd=self.folder,
                env=environment,
                stdin=subprocess.DEVNULL,
                stdout=output,
                stderr=subprocess.STDOUT,
                creationflags=subprocess.CREATE_NO_WINDOW,
            )
        ends_at = time.monotonic() + time_limit
        try:
            while program.poll() is None and time.monotonic() < ends_at:
                time.sleep(constants.LOOK_AGAIN_SECONDS)
            exit_code = program.returncode  # None: it still runs, and its time is over
        finally:
            if program.returncode is None:
                program.kill()
                program.wait()

        text = output_file.read_text(encoding="utf-8", errors="replace")
        code_page = sys.stdout.encoding or "utf-8"
        # pytest shows it when the check that started this program is red
        print(text.encode(code_page, "backslashreplace").decode(code_page))
        return CopyRun(exit_code, text, new_files=sorted(self._files() - files_before))

    def _files(self) -> set[str]:
        """WHAT: Every file of the copy, compiled ones left out. CALLED BY: _start(). RETURNS: Their paths."""
        paths = (path.relative_to(self.folder) for path in self.folder.rglob("*") if path.is_file())
        return {path.as_posix() for path in paths if constants.COMPILED_FOLDER_NAME not in path.parts}


def _read_outcomes(report: Path) -> dict[str, InnerOutcome]:
    """
    WHAT:
        Reads pytest's own report file of one run.

    WHY ADDED:
        What the terminal shows is made for people and changes with every option.

    CALLED BY:
        → SmallCopy.run()

    EDGE CASES HANDLED:
        - No report, because the run died or was refused → nothing
        - One test stands there twice (its body failed and its end as well) → one outcome, both messages

    PARAMETERS:
        report (Path): the file named with --junitxml.

    RETURNS:
        dict[str, InnerOutcome]: by the name of the test, its variant included.
    """
    if not report.exists():
        return {}
    outcomes: dict[str, InnerOutcome] = {}
    for case in ElementTree.parse(report).iter("testcase"):
        name = case.get("name", "")
        word, messages = "passed", []
        for tag, meaning in (("skipped", "skipped"), ("failure", "failed"), ("error", "failed")):
            for entry in case.findall(tag):
                word = meaning
                messages.append(f"{entry.get('message', '')}\n{entry.text or ''}")
        earlier = outcomes.get(name)
        if earlier is not None:
            word = "failed" if "failed" in (word, earlier.word) else word
            messages.insert(0, earlier.message)
        outcomes[name] = InnerOutcome(word, "\n".join(messages))
    return outcomes
