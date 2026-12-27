"""
FILE: conftest.py

PURPOSE: Refuses a test run that asks for anything outside the folder tests, because the fence stands only there.

CONTAINS:
- pytest_configure() — the refusal, before any test file is loaded

DEPENDS ON:
- nothing: for a file outside tests, pytest never loads tests/conftest.py, which puts up the fence

USED BY:
- pytest, for every file and folder of this project that is named on its command line

CHANGE LOG:
| Date       | Change  | Why                                                                                 |
|------------|---------|-------------------------------------------------------------------------------------|
| 27-12-2026 | Created | Sub-phase 0.1, part A: a quick try beside the code ran with no fence at all; it     |
|            |         | read and wrote the data folder beside the code and was on its way to the real       |
|            |         | Outlook                                                                             |
"""

# Group 1: Python standard library
from pathlib import Path

# Group 2: Third-party libraries
import pytest

TESTS_FOLDER = Path(__file__).resolve().with_name("tests")
REFUSAL = (
    "Not started: {outside} does not lie in {tests}. Only there does the fence keep a test away from the office's "
    "data, the real Outlook and other programs. Put the test file there; for all tests, name that folder or nothing."
)


def pytest_configure(config: pytest.Config) -> None:
    """
    WHAT:
        Ends the run before a test file is loaded when a file or folder on its command line lies outside tests.

    WHY ADDED:
        pytest loads tests/conftest.py, and with it the fence, only for files in that folder. A test file beside
        the code ran without any of it, and the run was green (tried).

    CALLED BY:
        → pytest, once, after the command line has been read

    EDGE CASES HANDLED:
        - Nothing is named → pytest.ini fills in the folder tests
        - The whole project is named (`pytest .`) → refused as well, because it holds more than tests; the line
          says how to ask for all of them
        - Several are named → one outside is enough

    ASSUMPTIONS:
        - Not covered, because pytest does not read this file then (all tried): a test file outside the project
          folder; a script that is started without pytest; a subfolder with a settings file of its own, such as a
          second pytest.ini, or one named with -c; the options --noconftest and --confcutdir.

    PARAMETERS:
        config (pytest.Config): holds what was asked for.

    RETURNS:
        None. Raises pytest.UsageError for a refused run: one plain line, exit code 4.
    """
    started_in = config.invocation_params.dir
    for argument in config.args:
        asked_for = (started_in / argument.split("::")[0]).resolve()
        if not asked_for.is_relative_to(TESTS_FOLDER):
            raise pytest.UsageError(REFUSAL.format(outside=asked_for, tests=TESTS_FOLDER))
