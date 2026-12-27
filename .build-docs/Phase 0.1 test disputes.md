# Phase 0.1 — Test disputes

> **What this file is.** Where a check and today's app, or a check and the Brief, disagree, the test writer rules
> here, with the evidence (plan of 0.1, Section 13). It is also the place for a difference between a fact sheet and
> the code or the PC: that is a fault of the sheet, not a dispute (plan, Section 1, rule 2).

---

## Part A: the fence (26 and 27-12-2026)

**Disputes: none.** Every check of part A is green on version 1.8.0. None of them writes down a fault of the app, so
none carries a marker. The holes in the fence itself, two found by the test writer and the others by fifteen independent
checkers in five rounds, are no disputes. They are repaired, as Section 13 of the plan asks, one of them with the author's yes
(a test file outside `tests/`), but for a few that stand among the limits of the fence, each with its reason; all of them stand
in the plan, Sections 16.4 and 16.6.

**Where the sheets differ from what happens** (tried on this PC, off-screen, without any guard):

| Sheet | It says | What happens |
|---|---|---|
| [Tests], Section 6; [Window], Section 7; [Data], trap 17 (the first two mark it as not run) | A box that nobody answers blocks the run for ever | Right for the app's own dialogs, the pop-up menus and the file windows. A message box (`QMessageBox.question` and its kin) does not block: it ends the whole program at once, with exit code 3221225477. P6 of the plan has it right |

---

## Part B: the helpers (27 and 28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_support.py` is green on version 1.8.0. What was red on the
way was a mistake in a check, or a point the plan leaves open (the second kind of the plan's Section 13); each is
corrected or decided, and the rulings stand in the plan, Section 16.7. Three variants write down a fault of the app,
as the plan's Section 10.3 says, and carry the marker `pins_today`:
`test_pretend_outlook_refuses_what_it_is_told_to[mailbox]` (G7, Change 8) and the two restarts of
`test_restart_and_kill_differ` (G10, 1.1, question 4).

**Where the sheets differ from what happens:** nothing came up beyond the table of part A.
