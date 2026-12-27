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

---

## Part B: the send flow (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_send_flow.py`, and the corrected "Cancel during the pause", was
green on version 1.8.0 as the plan's rows describe it. The rows that write down a known fault carry the marker
`pins_today` with the gap and the word of the plan's table; what was decided on the way stands in the plan, Section 16.

**Two faults that nobody had written down** came to light while the checks were written (the third kind of the plan's
Section 13). Each has a check with a marker.

#### G205 — A mailbox for which Outlook gives no address can be chosen in "Send from", but is passed over without a word

- **What happens:** The app takes a chosen mailbox over by its address only. For a mailbox without one, "Send from" shows an
  entry such as ` (Local)` that can be chosen like any other; but every email goes from the mailbox used before, or from the
  first one if none was used yet. So does the test email, whose question names that other address. No box, no line of the
  progress list and no line of the log says so, and the record of the run names no mailbox.
- **When:** 1. Outlook has two mailboxes, and gives no address for the second. 2. Choose it in "Send from". 3. Start Sending.
- **How serious, how often:** MEDIUM · rarely · a defect. (The harm is that of G7, G104 and G200: emails leave from another
  mailbox, and nobody notices.)
- **How it was confirmed:** With the pretend Outlook, by the check `test_mailbox_without_an_address_is_passed_over`. That
  Outlook can give no address stands in Microsoft's own description: "If the account does not have an SMTP address,
  SmtpAddress returns an empty string" (`Account.SmtpAddress`). Whether an office PC has such a mailbox is not known.
- **Nearest known:** G7, G104 and G200 (the wrong mailbox by another way). Contract C24 forbids the result, but Change 8 does
  not name this way into it. The marker therefore says Change 8, as with G104 and G200.
- **The repair (an idea):** Take the mailbox over by its place in the box, look afterwards whether it is the chosen one, and
  do not start when it is not; or leave such a mailbox out of the box.
- **Where in the code:** ui/tab_send.py:425-430 (the entry), 603-605 (Start), 527-529, 691-693 and 787-789 (test email, Resume,
  Retry); core/outlook_sender.py:170-175

#### G206 — A run can be started while a test email is still going out; when that one ends, the status line says "Ready" in the middle of the run

- **What happens:** While a test email is on its way only its own button is switched off. Start Sending can be clicked, and so
  can Resume Previous and Retry Failed: two workers then hand emails to Outlook at the same time. When the test email has
  gone, the status line says `Ready: 8 emails to send`, although the run is going, until the next email goes out. The run
  itself is not disturbed: each client gets one email.
- **When:** 1. Send Test Email First, Yes, while Outlook is slow. 2. Start Sending, Yes, at once.
- **How serious, how often:** LOW · rarely (Outlook must need longer for the test email than the next click takes) · a defect.
- **How it was confirmed:** With the pretend Outlook, by the check `test_run_begun_during_a_test_email`.
- **Nearest known:** G40, which is the same the other way round: a test email sent during a run. The repair that is proposed for
  it (1.1, question 2: switch the test button off during a run) does not cure this half. The marker says `not decided`; if
  question 2 is asked about both halves, it becomes `1.1`.
- **The repair (an idea):** One thing at a time: no run begins while a test email is going out, and the end of a test email
  leaves the status line of a run alone.
- **Where in the code:** ui/tab_send.py:562 (only the test button is switched off), 573 (the status line), 582-651 (Start asks
  nobody whether a test email is going out)

**Where the sheets differ from what happens:** nothing came up beyond the table of part A.

---

## Part B: the first repair's own faults (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_record_of_a_run.py` is green on version 1.8.0, and the 48 of the
plan's Section 10.5 were so at their first run, as their rows say. So nothing was red that had to be ruled.

**New faults of the app:** none. Every behaviour these checks met has its number already.

**Where the plan differs from what happens** (a fault of the plan, not a dispute):

| Place | It says | What happens |
|---|---|---|
| 10.5, `test_today_g71_failed_saves_to_the_end_offer_the_run_again`, its break | "`:167` alone leaves this check green: `:157` catches the error again" | That holds for the row above it, not for this one. The last of its seven saves is that of the end of the run, which the window makes itself (`ui/tab_send.py:733`, `data/checkpoint.py:201`), and nobody catches its error: with `:167` alone the check is red, because the error reaches only the fence (F8). The break the row asks for, `:158` and `:167` together, is red for the right reason |

**Where the sheets differ from what happens:** nothing came up.

---

## Part C: the emails themselves (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_golden_emails.py` and `tests/test_safety_net_contracts.py`,
and the corrected test in `tests/test_persistence.py`, is green on version 1.8.0. The golden emails were worked out
before the app was asked, and the app agreed in all 180 values (plan, Section 16).

**Where a check and the Brief touch.** Contract C8 is kept for the session, the progress, the saved lists and the
preferences that `utils/file_utils.py` saves, and is not kept for the theme, which stands in the same preferences file
(`utils/theme_manager.py:72`): that is known, G109, and has its check with a marker
(`test_save_cut_off_half_way_destroys_the_earlier_file[theme]`). Contract C3 is checked as far as today's app keeps it;
what it does not keep (G43 to G45, G71, G145) stands in 10.5.

**Behaviour nobody had written down** (the third kind of the plan's Section 13): none.

**Where the sheets differ from what happens:** nowhere. Three places they mark as "not run" are confirmed on this PC:

| Sheet | It says | Seen |
|---|---|---|
| [Outlook] 4.7 and trap 12 | On an NTFS disk the files come by name, so `1010_GSTR3B.pdf` stands before `101_GSTR3B.pdf` | So it is, in whatever order the files were made; capitals do not count in that order |
| [Outlook] trap 11 | The body is Qt's own page, whose exact text depends on the Qt version and the fonts | On this PC it is the same page in every run, also without any letters and at another size of the screen; another Qt version was not tried |
| [Tests] 5.2, test 1 | A value whose `__str__` raises breaks the save off after a part of the text has been written, and the `.tmp` stays behind | So it does |
