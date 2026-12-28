# Phase 0.1 — Test disputes

> **What this file is.** Where a check and today's app, or a check and the Brief, disagree, the test writer rules
> here, with the evidence (plan of 0.1, Section 13). It is also the place for a difference between a fact sheet and
> the code or the PC: that is a fault of the sheet, not a dispute (plan, Section 1, rule 2).

---

## Part A: the fence (26 and 27-12-2026)

**Disputes: none.** Every check of part A is green on version 1.8.0. None of them writes down a fault of the app, so
none carries a marker. The holes in the fence itself, two found by the test writer and the others by sixteen independent
checkers in six rounds, are no disputes. They are repaired, as Section 13 of the plan asks, one of them with the author's yes
(a test file outside `tests/`), but for a few that stand among the limits of the fence, each with its reason; all of them stand
in the plan, Sections 16.4, 16.6 and 16.8.

**Where the sheets differ from what happens** (tried on this PC, off-screen, without any guard):

| Sheet | It says | What happens |
|---|---|---|
| [Tests], Section 6; [Window], Section 7; [Data], trap 17 (the first two mark it as not run) | A box that nobody answers blocks the run for ever | Right for the app's own dialogs, the pop-up menus and the file windows. A message box (`QMessageBox.question` and its kin) does not block: it ends the whole program at once, with exit code 3221225477. P6 of the plan has it right |

---

## Part B: the helpers (27 and 28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_support.py` is green on version 1.8.0. What was red on the
way was a mistake in a check, or a point the plan leaves open (the second kind of the plan's Section 13); each is
corrected or decided, and the rulings stand in the plan, Section 16.7. What checkers then found in the helpers was no
dispute either: each point is settled in Section 16.8, and where a row of 10.3 looks at something else since then, that
stands there (points 99 and 128). Three variants write down a fault of the app,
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
  it (1.1, question 2: switch the test button off during a run) does not cure this half. The marker says `1.1`, question 2, which asks about both halves
  since 28-12-2026.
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

---

## Part D: Excel reading (T3) (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_excel_reading.py` is green on version 1.8.0 as its row of the
plan's Section 10.8 is worded; none was red at first. The faults of the app it writes down have their numbers already, and
each such check carries the marker `pins_today` the plan names.

**Behaviour of today's app that nobody had written down:** none came to light in this part. Three things looked new and stand in the lists already: a sheet that is added in Excel is not offered after Refresh
(G121), a heading that is a date cannot be used as a `{variable}` (G52), and a code read as `201.0` finds no file (G101).

**Where the sheets differ from what happens:** nothing came up.

---

## Part D: matching (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_matching.py` is green on version 1.8.0, and no row of 10.9 had to
be bent to make it so. The checks that write down a known fault carry the marker `pins_today` with the gap and the closing
word their row names. The checks the plan does not name carry one where they meet a fault: G14, G59, G63, G65, G69, G97, and
G207 below.

**Two faults of the app that nobody had written down** (the third kind of the plan's Section 13):

#### G207 — After a client folder without files the next list is not counted: no red line comes, or that of the list before stays

- **What happens:** The Attachments tab counts a new list against the client folder only when that folder holds at least one
  file. After a folder without any, a list that is loaded brings neither the line "0/8 identifiers matched" nor the red line
  "8 identifier(s) have NO matching files", although nobody has a file. When another list was in the window before, its red
  line stays, and View List names the codes of clients who are not in the list any more. In the same state Test Matching
  says "Scan a folder first (Browse… above)", although a folder was read. What stands there is "Found 0 files (0 B)".
- **When:** 1. Attachments tab, Browse… to a client folder without files, for example one that holds only subfolders while
  "Include subfolders" is not ticked, or a new one for the month. 2. Then load the list. A click on Rescan, or the list first
  and the folder after it, brings the right lines. Load Profile and "Restore Previous Session?" read the folder and the
  workbook at the same time: when the folder is done first, as it will be with a large workbook, the lines are missing too.
- **How serious, how often:** LOW · rarely · a defect. Nothing goes to a wrong client, and the line above says 0 files; but
  the warning made for just this case does not come, and with a file for everyone the Send tab says "All have attachments"
  as well (G41).
- **How it was confirmed:** `test_list_after_a_folder_without_files_is_not_counted[no list, another list]`, through the real
  window. A profile and a restore were tried in a throwaway copy in both orders, by holding the other reading back: folder
  first, and neither line came, while the Send tab said "All have attachments" for eight clients with the notice alone; list
  first, and both lines were right.
- **Nearest known:** G118 (the lines stay when no column of codes is chosen), G16 (a folder that cannot be read counts as one
  without files), G184. None speaks of a new list after a folder without files.
- **The repair (an idea):** Ask whether a folder was read, not whether it held files.
- **Where in the code:** `ui/tab_attachments.py:491` (a new list renews the lines only when `total_files` is above 0) and
  `:382` (Test Matching asks the same way); `core/attachment_matcher.py:94`.

#### G208 — With the client files switched off, Rescan and Generate Report can be clicked again after every reading of the folder

- **What happens:** The switch "Enable Dynamic Attachments" greys out its whole half of the Attachments tab, Rescan and
  Generate Report with it. But whenever a reading of the client folder ends, these two are switched on again without a look
  at the switch. The rest of the half stays grey. Generate Report then names every client's files, and the match line says
  100%, although no email holds one of them.
- **When:** The switch is off and a folder is set. Then "Restore Previous Session?" with Yes, or Load Profile; or the switch
  is taken away while the folder is being read. Using the switch once more, off and on, puts the buttons right.
- **How serious, how often:** LOW · now and then · a defect of what is shown. No email changes, and the empty box beside the
  switch says what counts.
- **How it was confirmed:** tried in a throwaway copy through the real window, in all three ways. No check writes it down: it
  is of the kind that 10.14 leaves out (G119, G184), and `test_switches_grey_out_their_half` goes round it.
- **Nearest known:** G119 (New Session leaves both switches as they were).
- **The repair (an idea):** Ask the switch as well in these two lines.
- **Where in the code:** `ui/tab_attachments.py:306` and `:309`; also `:551`, where a restore or a profile sets the folder.

**Known faults, seen once more or for the first time by running them:**

- **G59, a filler in the second column with AND** (the bug hunt marks it as not run): it is as that entry says. The client
  with a real code and a "-" beside it gets no file at all, not even the own one, and the match line says 100%. With OR the
  "-" brings the files of others. `test_filler_beside_a_real_code[OR, AND]`.
- **G65, by the other two buttons that send:** Retry Failed and Send Test Email First do not wait for the reading of the
  client folder either. `test_retry_and_test_email_during_a_folder_read_go_without_the_files`.
- **G14, by one single look:** a look at one client in Preview, or that client's code asked for in Test Matching, while the
  folder is read again: this client goes without its file, and all others get theirs. The audit names Preview, not Test
  Matching. `test_a_look_during_a_rescan_takes_the_file_away[preview, test matching]`.
- **G63, with a folder from a profile,** and **G97, with a folder that is there but closed to this person,** by Browse… and
  from a profile: they are as those entries say. `test_folder_of_a_profile_during_a_read_is_never_read`,
  `test_closed_folder_keeps_the_old_files[browse, profile]`.
- **G69, a third way:** of one file Windows tells the name, but not the size. The file is passed over, and nobody says so.
  `test_file_whose_size_cannot_be_read_is_left_out[not ticked, ticked]`.
- **G63, the size beside the number:** when the same folder is chosen again while it is being read, the line says
  "Found 5 files" with the size of all eight, because a new folder sets neither the number of files nor their size back
  ([Tabs], 3.1). It belongs to G63 and has no number of its own.

**Where the sheets differ from what happens:** nothing came up.

---

## Part D: the saved state (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_state.py` was green on version 1.8.0 as the rows of 10.10
describe it. The rows that write down a known fault carry the marker `pins_today` with the gap and the word of the plan's
table; what was decided on the way stands in the plan, Section 16.

**One fault that nobody had written down** came to light while the checks were written (the third kind of the plan's
Section 13). It has a check with a marker.

#### G209 — A save while Outlook is not connected empties the mailbox in the saved session

- **What happens:** The session names the mailbox that stands in "Send from" at the moment of the save. Until Outlook has
  answered nothing stands there, and while classic Outlook cannot be reached nothing ever does. So every save at such a
  time (the automatic one, Save Session, closing the window) writes "no mailbox" over the one that was saved before. A
  profile saved at such a time names none either. Nothing says so. Today that does no harm, because the app never reads the
  saved mailbox (G7). Once Change 8 remembers it, one start in which the window is closed again before Outlook has answered
  would be enough to forget it, and everything would leave from the first mailbox again.
- **When:** 1. Outlook has two mailboxes; choose the second in "Send from" and close the app. 2. Start it, Yes to the
  restore, and close it again before Outlook is connected; or start it while classic Outlook cannot be reached. 3. The saved
  session names no mailbox any more.
- **How serious, how often:** LOW · now and then · a defect, without harm today.
- **How it was confirmed:** With the pretend Outlook, by the check `test_save_without_outlook_forgets_the_mailbox` (the
  automatic save, while Outlook refuses). A window closed while Outlook was still connecting, and a profile that was loaded
  and saved again without Outlook, gave the same in a trial.
- **Nearest known:** G7 (the saved mailbox is never read) and G200 (another way to the wrong mailbox). Neither names it. The
  marker says `not decided`, with the note `matters once Change 8 is built`: if Change 8 keeps the mailbox somewhere else
  than in the session, this check stays green.
- **The repair (an idea):** Write the mailbox only when one is chosen, and otherwise keep the one that was saved before.
- **Where in the code:** ui/main_window.py:506 (session) and 728 (profile); ui/tab_send.py:818-820 (what stands in the box)

**One way of a known fault, G53, is now shown.** The bug hunt knew "closed while the restored workbook is still loading"
from reading the code only. It is so: when the window is closed (or the automatic save comes) before the list of the
restored session has been read, the session is saved without workbook, columns and ticks; only letter and files are still
there. After a close that is for good. It takes a slow reading: a large workbook, or one on a slow server. The check is
`test_closed_while_the_saved_list_is_read_loses_it`; its marker says G53, Change 11. The decided answer BH4 speaks only of a
workbook that is not found, so the plan of Change 11 should name this way as well; the repair the bug hunt proposes for G53
("Do not let the automatic save or closing overwrite those parts of the saved session before then") covers it.

**Where the sheets differ from what happens:** nothing came up.

---

## Part E: the author's two tools (28-12-2026)

**Disputes: none.** Every check of `tests/test_safety_net_tools.py` is green on version 1.8.0, and T7 is skipped. What was
red on the way was a mistake in a check, or a point the plan leaves open (the second kind of the plan's Section 13); each is
corrected or decided, and the rulings stand in the plan, Section 16. One variant writes down a fault of the app in passing,
as the plan's Section 10.11 says, and carries the marker `pins_today`: `test_practice_switches_do_what_they_say[save fails]`
(G71, 1.3: a run goes on to its end although nothing of it is saved).

**New faults of the app:** none came to light in this part.

**Where the sheets differ from what happens:** nothing came up beyond the table of part A.
