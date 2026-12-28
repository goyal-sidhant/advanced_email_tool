# Phase 0.1 — Proof of the fence and of the whole suite (step .3, 28-12-2026)

> **What this file is.** The runs that the plan of 0.1 asks for before the sub-phase may go on (Section 13, step .3; Section 14,
> points 1 to 3 and 8). They are made once more at the close (.9), after what Codex's check has changed. Written by the coder.

**In plain words:** the whole suite was run three times in a row in a fresh copy of the project. Each time every check passed, nothing
was left behind, and no file was touched. Then a made-up data folder was put where the office's real one would lie. The run
refused to start and left that folder as it was.

**Made on:** commit 3b55063, nothing unsaved, on the author's PC (Windows 11, Python 3.14.10, PyQt5 5.15.11, pytest 9.1.1), by the
documented command `py -3.14 -B -m pytest`, everything in one program, while other programs were at work.

| Run | Exit code | Last line | New, gone or changed files in the copy | `.app_data`, `.pytest_cache` |
|---|---|---|---|---|
| 1 | 0 | 852 passed, 1 skipped in 284.32s | none | not there |
| 2 | 0 | 852 passed, 1 skipped in 433.00s | none | not there |
| 3 | 0 | 852 passed, 1 skipped in 308.80s | none | not there |
| beside a decoy | 4 | `Not started: the data folder … lies beside the code and may hold the office's real data. Use the second working copy …` | none; the decoy byte for byte as before | the decoy alone |

- The one skipped is T7: it opens a made-up email in the real Outlook, and only the author runs it.
- 852 are the 82 tests of version 1.8.0, 109 of the fence, 193 of the helpers and 468 of the app itself.
- No folder of a test run was left in the PC's temporary folder.
- **No file of the app differs from version 1.8.0** (`git diff f5b9511 -- core data ui utils resources config.py main.py
  requirements.txt` is empty), and nothing lies there that git does not know.
