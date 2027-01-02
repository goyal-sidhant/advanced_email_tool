# Phase 0.1 facts — The check of 26-12-2026

> **What this file is.** The result of a fresh, read-only check of the app as it stands (version
> 1.8.0), made on 26-12-2026, when the author asked for the whole code base and the bug hunt files
> to be read, and for the next step towards an app that works smoothly. It serves the plan of
> sub-phase 0.1 and the choice of the second repair. It decides nothing: no app file was changed,
> and no repair named here is planned until the author says so.
>
> **Numbers.** The 55 new points are numbered G144 to G198, going on from the bug hunt (G44 to
> G143). Six more, G199 to G204, came to light later the same day, while Codex's check of the plan was
> worked through: Section 7; and five, G205 to G209, while the checks were written (28-12-2026): Section 9. They all stand only in this file, not in the bug hunt's index; the Brief and
> the bug hunt only point here.
>
> Line numbers are those of version 1.8.0 (commit `f5b9511`). **Repaired since, with version 1.9.0 (sub-phase 1.1,
> 02-01-2027):** G146, G160, G181, G206 and the Preview-mode case of G145. One more point, **G210**, stands in the plan of 1.1,
> Section 14.

**Contents:** 1 How the check was made · 2 What it means for the plan · 3 Index of the new points ·
4 The ways something can reach the wrong person · 5 Habits that hold until the repairs are in ·
6 The new points in full · 7 Found later the same day: G199 to G204 · 8 G71 can happen without another
fault (27-12-2026) · 9 Found while the checks were written: G205 to G209 (28-12-2026)

---

## 1. How the check was made, and its limits

- **Read in full by the coder:** all code of the app, the 82 tests, both style sheets, the three bug
  hunt files, the Brief, the Build Plan, RESUME_CONTEXT, the draft plan of 0.1 and the audit's list
  of gaps. That reading alone gave no new defect.
- **Eight sub-agents, all on Opus 5.6; none failed.** Three read and tried the app afresh, each from
  one side: from the Excel cell to the finished email; tabs, background work and restarts; a whole
  campaign as office staff would do it. Each reader's points went to a checker who made them happen
  again with scripts of their own. One more tested 17 statements about the plan and about safe
  habits, and one weighed the possible next steps.
- **Result:** 60 points. One was known already (G8). 59 were confirmed; four of them repeat another
  one, so 55 are left: **5 HIGH, 20 MEDIUM, 30 LOW**. 31 are defects. 24 are friction or slowness:
  the app does what it was built to do, but makes a mistake easy or costs time.
- **The five HIGH ones** (G144 to G148) the coder then made happen once more, with other lists and
  other scripts. The faults named in Section 2 are marked *tested* or *read*.
- **Where:** in throwaway copies with the real Outlook blocked, a pretend Outlook, made-up clients
  and hidden windows. The scripts and pictures were not kept.
- **Limits.** The real Outlook, Excel and Word were never used. Two PCs were imitated by two windows
  on one PC. Slow reads of a workbook or a folder were slowed on purpose. How often something
  happens is a judgement; nobody has watched the office at work. One helper command, which only
  looked up a library, was probably started in the project folder by mistake; it opened no file of
  the project, and git shows no change there.

---

## 2. What it means for the plan

### 2.1 What the present 82 tests would notice

Faults were planted in throwaway copies, one at a time, and the 82 tests were run:

| Planted fault | Result |
|---|---|
| None (control) | 82 passed |
| Every client with a code gets every client's files | **82 passed** |
| Every email goes to one stranger | **82 passed** |
| Start Sending sends although the person clicked No | **82 passed** |
| An email without an address counts as sent | **82 passed** |
| The folder scan and the whole run work in the window's own thread, so the window freezes (C11) | **82 passed** |
| A restore or a profile no longer brings back CC, BCC and OR (C12) | **82 passed** |
| The progress file forgets who was sent (planted to show that the tests can fail) | 5 failed, 77 passed |

So the safety net comes first, whichever repair follows it.

### 2.2 For finishing the plan of 0.1

1. *Tested.* The first run of the 82 tests ("before .2" in Section 13) leaves a data folder in the
   folder it runs in. From part A on, the fence (F1, P4) refuses to start there. Do that first run
   in a throwaway copy with Outlook blocked, as Section 6 of the Build Plan asks anyway.
2. *Read.* Section 13, row .3, wants one run "in a copy that holds a decoy data folder". F1 ends such
   a run at once. Say that this run must show the refusal and an untouched decoy.
3. *Read.* Section 12, point 2: the second working-out of the expected emails is given Section 9, but
   the golden list is to be designed in Section 10, C, so it would have no list to work from. It is
   also given [Outlook] 4, which describes the app's code line by line, although it must not have
   seen the code. Give it the list and the Brief's rules instead.
4. *Tested.* P12 compares the body as "plain text (what a reader sees)". The app's own converter puts
   the line `p, li { white-space: pre-wrap; }` in front of the letter. Name the method: Qt's own
   plain text (`QTextDocument.toPlainText()`), which gives the letter alone.
5. *Read.* P13: each marked check names the sub-phase that closes its fault. T2 to T6 also write down
   faults that no sub-phase closes yet (such as G12, G14 and G25) and two the author accepted (G11,
   G20). Say what the marker names then.
6. *Read.* Section 9.2: the other list has eight clients, like the first, so the check of G48 cannot
   show a wrong number in the question. Give it another length.
7. *Tested.* Contracts C11 and C12 have no test that can fail (table above). T1 needs a check for
   each.
8. *Read.* Section 14, point 8: the proof that no app file changed leaves out `resources/` and
   `requirements.txt`.
9. *Read.* Say from which folder the author starts T7: the second working copy. In the usual project
   folder F1 refuses it.
10. *Read.* Section 1, rule 3, says that the drafters of Section 10 read their sheets in full. That
    section is not drafted yet, so the sentence becomes true only then.
11. Marked checks to add: G145 and G146 (the same code as the first repair, P16). To the tests of
    Excel reading (T3): G144, G147, G148, G159. To the tests of matching (T4): G144, G154, G155,
    G177, G178, G179. To the Send tab's tests (T6): G162.

**First answers to the plan's open trials** (the test writer still repeats them):

| Trial | Answer on this PC |
|---|---|
| SP1 | Yes. Under the planned `pytest.ini` the `plugins:` line no longer names pytest-qt, and the 82 tests pass |
| SP2 | Yes. With a hook in place, an error inside a button's code fails that one test and the run goes on; without one the whole run dies |
| SP3 | Yes. Three separate runs gave the same plain text, and the same HTML |
| SP4 | `1010_…` comes before `101_…` |
| SP5 | Yes: `101` reads back as `101`, and so does 101.0 |
| The fence (a rough trial of F1 and F2) | The 82 tests pass behind it, nothing is left in the folder, and a run beside a data folder is refused |

### 2.3 For 1.1, 1.2 and the releases

12. *Tested.* **1.1 would lose failed clients sooner than today.** It clears the Send tab's leftovers
    when another list, sheet or profile is opened, "Retry N Failed" included. Today that button
    survives: after another list was opened and then the first one again, Retry still sent to the
    right two clients. The failed clients are remembered nowhere else until 1.2. Ask before clearing
    while failed clients are left, and add the point to "What stays unsafe after 1.1".
13. *Tested.* **Question 3 of 1.1 does not go far enough.** Waiting while the client folder is being
    read cures G65, not G14 and G50. After a profile was loaded and the folder had been read to the
    end, all 60 emails were without the client's own file, and the Send tab said "All have
    attachments" (G41). Offer these three HIGH gaps with that question.
14. *Read.* G61 (HIGH, decided with Change 3) sits in the code that 1.1 rewrites, but the Build Plan
    (Section 8) names only G4 for Change 3. After 1.1 the Universal BCC box would still be the one
    place where what is on screen is not what is sent. Offer it as an extra question.
15. *Read.* Question 1 of 1.1 holds back New Session, Load Profile and another Excel file during a
    run, but not corrections of the letter, the files and the ticks (G160).
16. *Tested.* G146 is closed by Assumption X for runs started with the new version. The staff note
    for 1.1 already says not to continue an old Preview-mode run with Resume Previous; it should add
    that such a run would really send.
17. *Tested.* All PCs share one saved session. In the trial the session saved at the start of a run
    was overwritten, with an empty one, by the automatic save of a second window that merely stood
    open. Until Change 9, G70 and contract C33 therefore hold for one PC only; C30 has that limit in
    writing, C33 and G70 do not.
18. *Tested.* G145: after a stop, any other Start Sending replaces the only record of the run. One
    record for each list (1.2, Assumption W) cures it for another list. For a few clients of the
    same list, neither choice of Q22 fits ("continue it", "start again for everyone"): a question
    for 1.2, for example a third choice, "send only these now and keep the stopped run waiting".
    Until 1.2 the point belongs in "What stays unsafe after 1.1".
19. *Read.* Question 5 of 1.2 recommends that the file's name decides what "the same list" is, with a
    comparison of the clients as the safeguard. Monthly lists often have the same name and the same
    clients, so October's unfinished run could be taken for November's. The question before Resume
    should also show the date and the subject of the run.
20. *Read.* G165 (nothing says that a campaign has already gone out) could be carried by the record
    of 1.2, but question 12 there removes the record when a run is closed.
21. *Read.* Section 7 asks only before the first release whether the server runs exactly version
    1.8.0, while 0.1 writes down 1.8.0 as what the office has. Ask it now: the version in the window
    title on an office PC, and a copy of the server's app folder, without `.app_data`, to compare.

### 2.4 What stays open after the first repair, and a suggestion for the second

- **Counted:** after 1.3, 35 of the audit's gaps (10 HIGH), 86 of the bug hunt's defects (21 HIGH)
  and the 55 points of this sheet (5 HIGH, two of them in the first repair's own code) are still
  open. Some of the 86 are partly covered by Changes 2 to 12, which are decided but in no plan.
- **The first repair is about each client getting exactly one email.** It is not about the right
  papers. Of the 45 known ways in Section 4 it closes five, and one more in part.
- **Suggestion, not decided: the second repair is "the right files to the right client"**, and it
  could come straight after 1.1, before 1.2. Papers in the wrong hands cannot be taken back, a
  letter sent twice can be explained, and this happens in an ordinary run in which nothing goes
  wrong. It needs 1.1 first, because the list of doubtful rows shown before sending must come from
  the emails as they stand at the click. In it:
  - G59, G30 with G144, G12: a filler, a number shown as 001, or an empty code with AND brings other
    clients' files;
  - G61 with G4 (Change 3, decided): an address taken out of the Universal BCC box still gets
    every client's papers;
  - G60: "Remove" on the Test Matching list changes only the screen;
  - G63, G64, G97, G17: files of an earlier folder, or of a subfolder, go out;
  - G86 with G155 and G178: lock files, empty files and shortcuts are attached;
  - G14, G50, G69, G41 with G162: a client's own files are missing while the Send tab shows all is
    well.
- **To be asked first:** what the code cells hold (a number shown as 001, or text), how long the
  shortest code is (BH9), what staff type for a client without a code, and what AND should do when
  one of the two codes is empty.
- **If the codes turn out to be numbers shown with zeros, or fillers are in use,** the bare rule
  "this is not a code" should come straight after 0.1, before 1.1.

---

## 3. Index of the new points

"Where it could be repaired" is a suggestion, not a decision: 1.1 and 1.2 are the sub-phases of the
Build Plan, the Changes are those of the Brief, "right files" is the second repair suggested in
Section 2.4, and "everyday use" is one small round of friction points, not planned either.

### HIGH (G144 to G148)

| No. | What goes wrong | How often | Where it could be repaired |
|---|---|---|---|
| G144 | A client code that Excel shows as 001 but keeps as the number 1 brings other clients' files | rarely | Right files (suggested) |
| G145 | After a stopped run, sending anything else makes the app forget the clients still waiting | now and then | 1.2, with one more question |
| G146 | A run that was only a Preview-mode look sends real emails when it is continued after a restart | rarely | 1.1 (closed there for new runs) |
| G147 | Excel errors such as #N/A and #REF! go to clients as text, with no warning | now and then | Change 5 |
| G148 | A merged cell counts only for its first row: the other clients get gaps, no file or no email | rarely | Reading the list |

### MEDIUM (G149 to G168)

| No. | What goes wrong | How often | Where it could be repaired |
|---|---|---|---|
| G149 | A column hidden in Excel can be picked by the app as the To address | rarely | Reading the list, near Changes 11 and 12 |
| G150 | A misspelt address such as asha@gmial.com is shown as valid, although the app knows the slip | now and then | Change 7 |
| G151 | Nobody is told when a cell used in the letter is empty: 'Dear ,' and 'Rs.  is due' go out | now and then | Changes 5 and 7 (the same list before a run) |
| G152 | The app does not notice that the workbook was saved again after it was read, and sends the old figures | now and then | Change 2, or a question at 1.1 |
| G153 | The CC column of the app's own blank template is not used unless it is chosen by hand | now and then | Reading the list |
| G154 | An old version or a second copy of a client's file goes out beside the right one | now and then | Right files (suggested) |
| G155 | An empty file (0 bytes) is attached and sent as if it were the document | rarely | Right files (suggested), with G86 |
| G156 | A personal link pasted from Word shows the client's code, but leads every client to the same broken address | rarely | Change 5 |
| G157 | Lists from other programs can put '_x000D_' into the letter, the address or the client code | rarely | Reading the list |
| G158 | Rows and columns hidden in Excel can show up when a table is pasted into the letter | rarely | The letter; first one check on an office PC |
| G159 | Rows that only look empty are loaded as clients, and three of them in a row stop the run | rarely | Reading the list, with Change 7 |
| G160 | Corrections made while a run is going look accepted, but the run carries on with the old letter, files and ticks | rarely | 1.1 (question 1 there, widened) |
| G161 | 'Save Session' keeps no separate copy: New Session deletes it and the automatic save writes over it | now and then | Sessions, near BH21 and Change 11 |
| G162 | The Send tab says 'All have attachments' for a file that is no longer there; the run then stops and blames Outlook | now and then | Right files (suggested); the stop message in 1.2 |
| G163 | Only a file's name is shown, so 'clients.xlsx' of October and of November look the same | rarely | Sessions; question 5 of 1.2 covers a part |
| G164 | Loading a profile for the list already on screen ticks every client again | now and then | Change 2 |
| G165 | After a campaign has gone out and the app was closed, nothing says so: the same emails stand there as 'Ready' | now and then | 1.2 (its record could carry it) |
| G166 | Searching or highlighting on the Recipients tab looks like choosing clients, but every ticked client gets the email | now and then | Everyday use (suggested) |
| G167 | The tick boxes on the Recipients tab ignore a click on their left half | now and then | Everyday use (suggested) |
| G168 | Clients with a problem (no files, wrong address) are not marked on the Recipients tab and cannot be left out in one go | now and then | Right files (suggested), with Change 7 |

### LOW (G169 to G198)

| No. | What goes wrong | How often | Where it could be repaired |
|---|---|---|---|
| G169 | Words typed after a link become part of that link, and no button can undo it | now and then | The letter |
| G170 | When Outlook refuses an email, staff read a wrong reason or a line of code numbers | only when something else fails | 1.2 (its window shows these reasons) |
| G171 | The warning for large files counts neither their growth in an email nor the pictures in the letter | rarely | Right files (suggested), with G18 |
| G172 | With a scan or photo in the letter, typing beside it lags and each client in Preview takes a moment | now and then | With G95 |
| G173 | Invisible characters copied from web pages: the address or code looks right but is refused, and no message says why | rarely | Reading the list |
| G174 | A line break can get into the subject; the Subject box shows it as a space | now and then | The letter, with G120 |
| G175 | {Column_4} changes its meaning when another column without a heading is put in before it | rarely | Change 5 |
| G176 | A list whose headings take up two rows cannot be read properly, whichever row number is set | rarely | Reading the list, near Change 11 |
| G177 | A file that is both among the files for everyone and in the client's folder is attached twice | rarely | Right files (suggested) |
| G178 | Shortcuts and half-finished downloads with a client's code in the name are attached like documents | rarely | Right files (suggested), with G86 |
| G179 | Two codes in one cell, or a code with a slash, never find any file, and the app does not say why | rarely | Right files (suggested), with G59 |
| G180 | The list that opens after '{' adds a space, so letters go out with 'Dear Ramesh ,' | now and then | The letter, with G72 and G99 |
| G181 | Preview stays on the old list when a profile, a Refresh or a restore finishes while Preview is open | now and then | 1.1 (the same cause as G48) |
| G182 | The Saved Lists box goes on naming a list that is no longer in force | now and then | Change 2 |
| G183 | Ticks and column choices made while a slow Refresh is still reading are thrown away when it ends | rarely | Change 2 |
| G184 | After another client folder is chosen, the Attachments tab still shows the previous one in two places | now and then | Right files (suggested), with G119 |
| G185 | Right-click, 'Copy Selected Emails' copies every ticked client, not the rows that are highlighted | rarely | Everyday use (suggested), with G82 |
| G186 | Switching Bold, Italic or Underline off straight after a word takes it away from that word | now and then | The letter, with G51 |
| G187 | If Outlook stops answering in the middle of a run, the Send tab stands still without saying so | only when something else fails | Everyday use (suggested) |
| G188 | The delay between emails goes back to 1 second at every start | now and then | Change 8 |
| G189 | Save Profile and Load Profile do not remember where the profiles are kept | now and then | Everyday use (suggested) |
| G190 | The last question before sending names only the number, not the mailbox, the subject or the clients without files | now and then | 1.1 (its word sheet, question 9) |
| G191 | Files listed in Preview cannot be opened to check that they are the right ones | now and then | Everyday use (suggested) |
| G192 | Ctrl+S on the letter does not save the letter, and nothing shows that the template is out of date | now and then | The letter, with G91 and G127 |
| G193 | In a small window, or on a 1080p screen at 150%, the column boxes on the Excel tab lie over each other | now and then | Everyday use (suggested), with G135 |
| G194 | The app does not tell a once-a-month user what to do first or next | now and then | Everyday use (suggested) |
| G195 | Preview has two look-alike pairs of Previous / Next buttons and lists clients only by email address | now and then | Everyday use (suggested) |
| G196 | One thing has three names, and some failed emails are explained in code numbers | now and then | Everyday use (suggested), with G170 |
| G197 | Hard to read: small grey explanations, a cut-off 'View List' button, pale text in the dark theme | now and then | Everyday use (suggested), with G117 and G134 |
| G198 | Bold, Italic and Underline do not show whether they are switched on | now and then | Everyday use (suggested), with G126 |

---

## 4. The ways something can reach the wrong person

Every known gap (audit and bug hunt) through which an email, a copy or a file can reach somebody it
was not meant for, clients who had been left out on purpose included. The first repair closes five
of the 45 and one in part. 17 more wait for Changes 2 to 12, which are decided but in no plan; two
are accepted by the author; 20 have no decided change, although for six of these the author's
answers BH1 to BH29 say how. Of the new points G144, G146, G149, G164 and G183 belong here too.

| No. | What can happen | How often | First repair | Decided change |
|---|---|---|---|---|
| G1 | Resume Previous goes by row number, so with another list loaded, or rows added or sorted, it sends the letter on screen to whoever now sits on the old rows. | now and then, whenever a run was left unfinished (a judgement; the audit gives only HIGH) | yes | Change 1 (sub-phase 1.2; from 1.1 on it at least asks first) |
| G2 | Resume Previous and Retry Failed send at once without a question, so one click by mistake sends whatever is on screen, an unfinished letter included. | at every click (audit: HIGH) | yes | Change 1 (sub-phase 1.1) |
| G6 | An address cell that holds a person's name is handed to Outlook as typed, and Outlook may pick another person of that name from its address book; not tried with real Outlook. | not known; needs a name typed instead of an address (audit: MEDIUM) | no | Change 7 |
| G11 | A client code that is part of another client's file name (101 in 1010_ITR.pdf) attaches that other client's file. | depends on the office's codes (audit: HIGH) | no | accepted by the author (Q3) |
| G12 | With Identifier 2 and AND, a client whose code cell is empty is matched on Identifier 2 alone and can get every other client's file. | not known; only lists with two identifier columns, AND and an empty cell (audit: MEDIUM; made to happen in this check) | no | none |
| G17 | Unticking 'Include subfolders' without a Rescan changes nothing, so a paper from a subfolder, such as an internal note, that carries the client's code still goes to that client. | rarely (a judgement; audit: LOW; made to happen in this check) | no | none |
| G19 | Refresh on the Excel tab ticks every client again, so clients who had been unticked get the email. | at every Refresh after unticking (audit: HIGH) | no | Change 2 |
| G20 | Restoring a session ticks row numbers, not clients, so after rows were added or sorted in Excel other clients are ticked. | now and then (a judgement; audit: HIGH) | no | accepted by the author (Q5) |
| G22 | A profile without a file for everyone, or without a folder, leaves the last campaign's file and folder in place, and they go out with the new campaign. | now and then (a judgement; audit: HIGH) | no | Change 4 |
| G23 | A restored session or profile opens the sheet last in view in Excel, with headings in row 1, so another sheet's clients can get the letter; in the trial December's letter was addressed to November's clients. | now and then: workbooks with several sheets, or headings below row 1 (audit: MEDIUM) | no | Change 11 |
| G24 | All PCs share one data folder, so a second person is offered Resume Previous for somebody else's run, and one click sends the second person's own letter to their own clients on those row numbers. | whenever two people have the app open and a run is going or unfinished (audit: HIGH) | partly | Change 9 (the first repair makes Resume ask first and, from 1.2, refuse another list; two PCs with the same list can still both continue it) |
| G26 | When a list has two columns headed 'Email', the right-hand one is used without a word, so the email can go to an address nobody meant. | lists with repeated headings, which the office has (audit: MEDIUM) | no | Change 10 |
| G28 | The app guesses the columns when a list loads; until somebody corrects a wrong guess (To = 'CC Email', or the client code = a 'Paid' column) emails go to the wrong address or carry other clients' files. | now and then: lists with such headings (a judgement; audit: MEDIUM) | no | none |
| G30 | A code such as 00123 that Excel keeps as the number 123 is also found in 01234_Return.pdf, so that client gets another client's file. | rarely (a judgement; audit: LOW; made to happen in this check) | no | none |
| G42 | The Worksheet box can name another sheet than the one read, and Refresh or Apply then switches to that sheet's clients, all ticked, even if the sheet is hidden in Excel. | now and then: workbooks last saved with another sheet in view (audit: HIGH) | no | Change 12 |
| G47 | The 'Retry N Failed' button stays after New Session or another list, and one click sends the letter on screen to the new list's clients on the old row numbers, without a question. | now and then | yes | Change 1 (sub-phase 1.1) |
| G48 | After Load Profile with the Send tab in front, Start Sending sends the earlier campaign to its clients again. | now and then | yes | Change 1 (sub-phase 1.1) |
| G49 | A number left in the 'Data starts at' box makes Refresh read the list from the wrong row: the first clients are dropped and, in a list with two address columns, the emails can move to the other column, such as the CC person. | now and then | no | Change 11 (partly) |
| G53 | When the saved workbook was renamed or moved and is then chosen with Browse, every client is ticked again and To and CC go back to the app's guess. | now and then | no | Change 11 (as widened by the author's answer BH4) |
| G54 | Pressing Apply or choosing another worksheet puts the columns back to the app's guess, so the email can go to the 'CC Email' person instead of the client. | now and then | no | Change 11 (as widened by BH5) |
| G55 | Text left in the Recipients search box decides who is ticked after Refresh or a new list, so a client nobody had ticked gets the email and the chosen ones do not. | now and then | no | Change 2 (partly) |
| G56 | Loading a saved list ticks every row with the same address, so a second company at that address gets an email that was not meant to go. | now and then | no | none (the author's answer BH6 says how) |
| G57 | A saved list made before 5 July 2026 ticks whoever now sits on the old row numbers, with no warning. | now and then; whether the office still has such lists is not known | no | none (BH7 says how) |
| G58 | Apply, or choosing another sheet and coming back, ticks every client again. | now and then | no | Change 2 (as widened by BH8) |
| G59 | A filler such as 0, '-', '.' or NA in the code cell attaches other clients' files to that client's email. | now and then | no | none (BH9 says how; one fact from the author is still missing) |
| G60 | 'Remove' on the Test Matching list changes only the list on screen, so a wrong file the user took out still goes to the client. | now and then | no | none |
| G61 | A Universal BCC address that was removed or replaced still gets a copy of every client's email and papers. | now and then | no | Change 3 (fully) |
| G62 | A 'View HTML' box left open can put an earlier letter back over the new one, so the right clients get a letter written for others. | now and then | no | none |
| G63 | When another folder is chosen while the first is still being read, the first folder's files (such as last month's) go out although the new folder is shown. | rarely | no | none |
| G64 | After New Session during a folder read, the old folder's files stay in use although no folder is shown, and go out with the next campaign. | rarely | no | none |
| G66 | Load Profile while another workbook is still loading keeps the other workbook's clients, who then get the profile's letter and files. | rarely | no | none |
| G67 | With two headings that differ only in capitals (Email, EMAIL), the email goes to the left-hand column although the app and Preview show the other address. | rarely | no | Change 10 (as widened by BH10) |
| G70 | After a crash in the middle of a run, Restore and Resume can carry on with an older campaign and send it to its clients again. | only when something else fails | yes | Change 1 (sub-phase 1.1) |
| G77 | A profile whose workbook is missing or not named leaves the earlier list in place, and those clients get the new letter and file. | now and then | no | Change 4 (partly; a profile that names no workbook is still an open point) |
| G81 | When the heading of the chosen To or CC column was changed in Excel, the app quietly uses its own guess, so the email goes to another address of that client. | now and then | no | Change 11 (as widened by BH17) |
| G83 | A session saved with nobody ticked comes back with everybody ticked. | now and then | no | none |
| G84 | Rows hidden or filtered out in Excel are loaded and ticked, so clients who had been filtered out get the email. | now and then | no | none (BH18 says how) |
| G85 | With a search in the box, the lower 'Clear Selection' clears only the rows shown, so the hidden clients stay ticked and get the email. | now and then | no | none (BH19 says how) |
| G86 | The hidden lock file that Excel or Word keeps beside an open document is matched like a real file, so a client can get a stray file holding a staff member's name; not tried with real Outlook. | now and then | no | none |
| G89 | CC, BCC and Universal BCC are never checked, so a name or a mistyped address is handed to Outlook as typed and a copy may go to somebody else; not tried with real Outlook. | now and then | no | Change 7 (as widened by BH20) |
| G97 | If the new client folder cannot be opened, the box shows its name but the earlier folder's files go out. | rarely | no | Change 4 (partly: only when the folder comes from a profile) |
| G98 | After New Session while a workbook is still loading, the old list comes back by itself with everyone ticked, and the next letter can go to it. | rarely | no | none |
| G106 | Two saved lists whose names differ only in punctuation (A&B Traders, AB Traders) share one file, so another PC can tick the other list's clients. | rarely | no | none (BH25 says how) |
| G108 | One turn of the mouse wheel over the To Email or Worksheet box changes it without a click, so emails go to another column's addresses or another sheet's clients. | rarely | no | none |
| G132 | The box says 'Data starts at: Row' but wants the row of the headings; typing the first client's row drops that client and, with two address columns, can send the emails to the CC person. | now and then | no | none |

---

## 5. Habits that hold until the repairs are in

Each was tried in the real window with a pretend Outlook (number 1 with two windows on one data
folder). They can become a one-page note for staff, if the author wants one (an open point since
21-11-2026). They repair nothing, and they depend on people remembering them.

1. **One person sends at a time.** While one PC is sending, and after it has stopped, the app on
   another PC offers Resume Previous for that run. One click, without a question, sent the second
   person's draft to four of their own clients; with the same list open, the waiting clients got
   the email twice (G24).
2. **The cells with the client code hold the code itself.** Click on a code in Excel: the formula bar
   above the sheet must show the same as the cell. If the cell shows 001 and the bar shows 1, the
   app works with 1 and brings other clients' files (G144). The cure, tried: a column with
   `=TEXT(A2,"000")` for every row, saved in Excel, and chosen as Identifier 1 on tab 1.
3. **A client without a code: leave the cell empty.** Never "-", "NA" or 0, which bring other
   clients' files (G59). An empty cell is safe only while Identifier 2 is not in use: with AND the
   app then goes by the other code alone (G12).
4. **After Load Profile, look at tab 1 first.** It must show the profile's own workbook and its
   number of rows. If that workbook is missing, or the profile names none, the earlier clients stay
   in the list and would get the new letter (G48, G77). A file for everyone from the earlier
   campaign stays too when the profile has none (G22).
5. **After Refresh, Apply or a change of worksheet, check the ticks and the columns again.** Everyone
   is ticked again, or, with text left in the search box, only the clients it shows. Apply and a
   change of worksheet also put the columns back to the app's guess. Look at the worksheet, the
   number of rows and a few names as well (G19, G42, G49, G54, G55, G58).
6. **Client folder: when the list and the folder are both in place, click Rescan once more.** Touch
   nothing until "Found N files" is back, then check the line "identifiers matched". Never choose
   another folder while one is being read (G14, G50, G63).
7. **To hold back a wrong file, move it out of the folder and click Rescan.** "Remove" on the Test
   Matching list does not hold it back (G60).
8. **Make the whole {Name} bold, both brackets included.** With only the name in bold, clients read
   "Dear {Name}" (G51).
9. **After changing the Universal BCC box, type one space in the letter.** Until then the old address
   gets every email, even one that was taken out. Neither Preview nor the test email shows it (G4,
   G61).
10. **Before the last Yes:** the number in the question must be the number you mean, and "Send from"
    must be the right mailbox. The app takes the first mailbox at every start (G7).
11. **After a run that stopped or was cancelled, send nothing else first** (G145). Click Copy Log and
    keep the text. With Outlook connected and the ticks unchanged, click Resume Previous: it sends
    to the clients not yet tried. (If that run stops too, click Copy Log again.) Then send to the
    failed ones: empty the search box, click Clear Selection, tick only them, and check the number
    in the question. When only failed clients are left, Retry Failed is the right button (G44, G45).
12. **Click Resume Previous only when Outlook is connected.** Each earlier click marks up to three
    waiting clients as failed (G46).
13. **A Preview-mode run ends with "Successfully sent" although nothing was sent** (G73). Never
    continue one with Resume Previous after a restart: that really sends (G146).
14. **For a clean start, close the app, open it and answer No** to the restore question. No wipes the
    saved set-up for good, so save a profile first. Resume Previous still appears if a run was left
    unfinished (G93).

---

## 6. The new points in full

The form is that of `BUG_HUNT_details_advanced_email_tool.md`. HIGH, MEDIUM and LOW, and "how
often", mean what they mean there. "How it was confirmed" is in the words of the independent
checker. The repairs are ideas; none is decided.

### HIGH (G144 to G148)

#### G144 — A client code that Excel shows as 001 but keeps as the number 1 brings other clients' files

- **What happens:** When the code cells hold plain numbers that Excel only shows as 001, 002, the
  app works with 1, 2, and a client can be sent many other clients' files while every line stays
  green. It can be noticed: the Data Preview and Recipients tab show 2, and Preview and the match
  report list the extra files.
- **When:** 1. A list whose Client Code cells hold the numbers 1 to 12 with the cell format 000, so
  Excel shows 001 to 012 (a mix of such cells and text codes looks the same in Excel). 2. A folder
  with 001_ITR_AY2026-27.pdf to 012_ITR_AY2026-27.pdf. 3. Load the list, choose the folder, write
  the letter, Start Sending.
- **How serious, how often:** HIGH · rarely · a defect.
- **How it was confirmed:** Own list in Excel's file layout: 12 number codes with cell format 000,
  and 12 files named 001_ITR_AY2026-27.pdf and so on, in the real (hidden) window with a pretend
  Outlook. Clients 002, 006 and 007 were each sent all 12 files and client 001 got four; '12/12
  identifiers matched (100%)', 'All have attachments', '12 sent, 0 failed'. The signs that were
  there: the Data Preview and the Recipients tab show 2, Preview lists 4 files for the very first
  client and 12 for the second, and the match report shows the counts. I say 'rarely' because it
  needs number codes with a zero-adding cell format. Made to happen once more by the coder, with
  another list and another script.
- **Note:** The coder's own trial with names such as 003_GSTR3B.pdf: client 003 was sent all twelve
  clients' files, because GSTR3B holds a 3. With the codes as text every client got only their own
  file.
- **Nearest known:** None as such. It extends G30 (which blames Excel itself for the lost zeros) and
  G11. Fact sheet 'Outlook and emails', case 34, already notes that 007 typed as a number becomes 7
  and matches every file name with a 7. The repair note of G101 would keep this fault, and Change 6
  covers only the email text.
- **The repair (an idea):** Take the client code as the cell shows it when the format adds zeros or
  letters (000, "CL-"000), and settle this together with G101, which asks for the opposite for
  101.00. Until then, warn when the list loads if the code column holds numbers with such a format,
  and warn before sending when one file goes to several clients.
- **Where in the code:** core/excel_handler.py:55-59, 143 and 173-177 (only the stored number is
  read, never how the cell shows it); core/email_builder.py:270-277;
  core/attachment_matcher.py:122-134; ui/main_window.py:371-377
- **Found as:** content-01

#### G145 — After a stopped run, sending anything else makes the app forget the clients still waiting

- **What happens:** After a run is stopped, the next Start Sending of any kind (another list, a few
  clients of the same list, or only a Preview-mode look) replaces the app's single record of runs.
  Resume Previous disappears for good, nothing says that the waiting clients never got their email,
  and Start Sending for the full list emails the first clients a second time.
- **When:** 1. Load a list of 10, write the letter, Start Sending, Cancel after 4. 2. Then one of
  these: (A) load another list and send it; (B) tick one client, tick 'Preview mode', Start Sending;
  (C) tick one client and Start Sending. 3. Go back to the full list and open the Send tab: no
  Resume Previous. 4. Close and start the app again: still none.
- **How serious, how often:** HIGH · now and then · a defect.
- **How it was confirmed:** Own script on the real window with a pretend Outlook. A list of 10 was
  cancelled after 4, then (A) an urgent list of 2 was sent, (B) one client was only displayed in
  Preview mode, or (C) one real email went to one client. Each time the record was replaced and
  marked completed, and Resume Previous was gone, also after a restart. Clients 5-10 had nothing (in
  C: 5-8 and 10). Start Sending then asked for 10 and emailed 4 clients twice (in C: 5). The
  control, only visiting other tabs, kept Resume. After the app's own three-failure stop, Retry 3
  Failed vanished as well. A further case: cancel after 4, correct the letter, look at one email in
  Preview mode with everyone ticked, cancel, Resume Previous. Clients 2-4 got the email twice. Made
  to happen once more by the coder, with another list and another script.
- **Note:** Assumption X of the Build Plan (a Preview-mode run records nothing, 1.1) settles the
  Preview-mode case and Assumption W (one record for each list, 1.2) the other list. A small send to
  a few clients of the same list still needs an answer: see Section 2.3, point 18.
- **Nearest known:** None as a gap. Nearest: G5, G45, G75. Audit 7.8 has half a line and the Send
  tab fact sheet (4.2, step 5) a plain fact. Contract C29 (Change 1, planned for 1.2) forbids the
  result. Plan assumptions W (one record per list) and X (a Preview-mode run records nothing) would
  close cases A and B. Only case C needs a further answer in the plan.
- **The repair (an idea):** Never overwrite the record of an unfinished run. Keep one record per
  list, as planned; let a Preview-mode run leave every record alone; and when Start Sending is
  clicked for a few clients of a list with an unfinished run, offer a third choice: 'send only these
  now and keep the stopped run waiting'.
- **Where in the code:** ui/tab_send.py:607-614 (every Start opens a new record; nothing looks for
  an unfinished one), 589-597 (the question does not mention it), 70-73 and 730-733 (a Preview-mode
  look is recorded and closed as 'completed'), 463-470 (Resume is offered only while the file says
  in_progress); data/checkpoint.py:81-101 (start_session overwrites the only record); config.py:139
  (one file for all runs)
- **Found as:** state-01

#### G146 — A run that was only a Preview-mode look sends real emails when it is continued after a restart

- **What happens:** If a Preview-mode run is cancelled and the app is closed, the Preview mode box
  is unticked at the next start and nothing shows that the earlier run was only a look; one click on
  Resume Previous then really sends the remaining emails, without a question and with the letter as
  it stands. In the same sitting the box stays ticked and Resume only displays them.
- **When:** 1. Load a list of 10, tick Preview mode, Start Sending, Cancel after 3. 2. Close the
  app. 3. Start it, answer Yes to Restore Previous Session, open the Send tab. 4. Click Resume
  Previous.
- **How serious, how often:** HIGH · rarely · a defect.
- **How it was confirmed:** Own script. List of 10, Preview mode ticked, cancelled after 3: 3
  displayed, 0 sent. Closed, started again, answered Yes to the restore question. The box was
  unticked, the Progress line said 'Found incomplete session: 3/10 sent' and Resume Previous was
  offered. One click, with no question, handed over 7 real emails with the draft subject and ended
  'Successfully sent 7 emails!'. Neither the run record nor the session says it was a preview.
  Control: Resume in the same sitting, box still ticked, only displayed the rest. Made to happen
  once more by the coder, with another list and another script.
- **Note:** Closed for new runs by Change 1 (a) and (c) and Assumption X (1.1).
- **Nearest known:** None in full. Nearest: G3, whose text already says that a later Resume with
  Preview mode off sends the rest, and G2 (Resume does not ask). That the box is not remembered
  stands only in the fact sheets (Send tab 4.10; Saved data 6.3). Change 1 (a) and (c) and plan
  assumption X close it for new runs. The planned staff note for 1.1 already says not to continue an
  old Preview-mode run with Resume Previous.
- **The repair (an idea):** As planned, a Preview-mode run should leave nothing to resume. The staff
  note for 1.1 should also say that an old preview run would be continued as a real one.
- **Where in the code:** ui/tab_send.py:237-243 (the box starts unticked every time), 618 (read
  again at launch), 667-696 (Resume); data/checkpoint.py:88-99 (the record does not say it was a
  preview); ui/main_window.py:490-507 (the session does not keep the box)
- **Found as:** state-06

#### G147 — Excel errors such as #N/A and #REF! go to clients as text, with no warning

- **What happens:** When a formula in the list has failed, the client receives the error itself,
  such as 'Your balance is Rs. #N/A.' or 'Dear #REF!,', and no line or message warns. It can be seen
  only by looking at the Data Preview or that client's own Preview.
- **When:** 1. A list with formula columns (a VLOOKUP to a ledger or master sheet) where one or two
  results are #N/A, #REF! or #DIV/0!. 2. Use those columns in the subject or body. 3. Start Sending
  without paging to those clients in Preview.
- **How serious, how often:** HIGH · now and then · a defect.
- **How it was confirmed:** Own list with #N/A, #REF! and #DIV/0! saved as Excel saves a failed
  formula. Handed to the pretend Outlook: 'Your balance is Rs. #N/A.', subject 'Balance due - #REF!'
  with 'Dear #REF!,', and 'Rs. #DIV/0!'. 'All 4 emails valid', green line under the letter, Preview
  opened on the good first client, 'Successfully sent 4 emails!', and Validate Emails found nothing.
  An error in the address column was marked invalid. The author has said that columns used in emails
  hold formulas (Q13). Made to happen once more by the coder, with another list and another script.
- **Nearest known:** None. Nearest: G27 (formulas never calculated), and G31 with Change 5, which
  would not stop it because the heading exists. Change 6 ('as Excel shows it') would keep the error
  text.
- **The repair (an idea):** Treat an Excel error value as 'not filled in': list the clients and
  columns, and block the run exactly as decided for {MISSING}. Mark such cells red in the Data
  Preview.
- **Where in the code:** core/excel_handler.py:55-59 and 173-177 (an error result is taken as
  ordinary text); core/template_engine.py:80-85; ui/tab_compose.py:330-354 (the line under the
  letter checks headings only)
- **Found as:** content-03

#### G148 — A merged cell counts only for its first row: the other clients get gaps, no file or no email

- **What happens:** The app gives a merged cell's value only to its first row and reads the other
  rows as empty, so a second partner gets a letter with gaps and without the firm's file, and a firm
  sharing a merged address gets no email. The missing address shows as '1 failed', and the missing
  file shows on the Send tab only if no file for everyone is attached.
- **When:** 1. A list in which the code, firm name and due date are merged over two rows (two
  partners of one firm), and one address is merged over two firms. 2. Load it, read the client
  folder, add a cover letter for everyone. 3. Use {Firm}, {Partner} and {Due date} in the letter. 4.
  Start Sending.
- **How serious, how often:** HIGH · rarely · a defect.
- **How it was confirmed:** Own list with code, firm and due date merged over two partners and one
  address merged over two firms. The second partner got the subject ' - return', the text 'The
  return of  is attached. Pay by .' and no firm file; the firm under the merged address failed with
  'No recipients specified'. Before sending: 'All 4 emails valid', '3/3 identifiers matched (100%)',
  green line under the letter. Run again without a cover letter, the Send tab did say '1 without
  attachments'. I say 'rarely': merged cells are unusual in a list with one row per email. Made to
  happen once more by the coder, with another list and another script.
- **Nearest known:** None. Nearest: G6 with Change 7 (would list only the row without an address)
  and G41 (a file for everyone hides missing client files).
- **The repair (an idea):** When reading the list, give a merged cell's value to every row it covers
  and say so in one message. If the office prefers, refuse merged cells below the headings and name
  them.
- **Where in the code:** core/excel_handler.py:55-59 (opened in a way that does not report merged
  cells), 143, 166-179 (177: the covered cells become blank); core/email_builder.py:221-223, 246-251
  and 269-277; ui/tab_excel.py:611-620 (blank addresses are not counted)
- **Found as:** content-02

### MEDIUM (G149 to G168)

#### G149 — A column hidden in Excel can be picked by the app as the To address

- **What happens:** If a column hidden in Excel, such as 'Old Email', stands to the left of 'Email',
  the app chooses it by itself and sends to the old addresses without a warning. The wrong choice
  can be seen in the To Email box, the Data Preview, the Recipients tab and Preview, but nobody is
  told that the column is hidden in Excel.
- **When:** 1. A list with the columns Client Code, Name, Old Email (hidden in Excel), Email. 2.
  Load it and leave the column choices as the app set them. 3. Write the letter and click Start
  Sending.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Own list with a hidden column 'Old Email' to the left of 'Email'. The
  app chose 'Old Email', said 'All 2 emails valid' and both emails went to the old addresses with
  'Successfully sent 2 emails!'. With the hidden column to the right of 'Email' the right one was
  chosen. Several places show it: the Recipients tab has 'Old Email' as its first column, and
  Preview and the progress lines show the old addresses. So I rate it MEDIUM, like G28.
- **Nearest known:** None in either list. Nearest: G28 (the app's guess can be the wrong column,
  MEDIUM). Fact sheet 'Outlook and emails' 5.5 says in one line that hidden columns are not looked
  at. The author decided on hidden rows (G84) and hidden sheets (G121), not columns.
- **The repair (an idea):** Never choose a hidden column by itself, and mark hidden columns '(hidden
  in Excel)' in the drop-downs and the Data Preview. Ask the author whether hidden columns should be
  offered at all.
- **Where in the code:** ui/tab_excel.py:520-534 (first heading containing 'email' wins), 505-508
  (hidden columns are offered like all others); core/excel_handler.py:55-59 and 157-163 (nobody
  looks whether a column is hidden)
- **Found as:** content-04

#### G150 — A misspelt address such as asha@gmial.com is shown as valid, although the app knows the slip

- **What happens:** An address at gmial.com or rediffmal.com is counted in the green 'All N emails
  valid' and is sent, although the app knows the slip; only a click on 'Validate Emails' points it
  out. Common slips such as gmail.con or yahoo.con get no hint at all.
- **When:** 1. A list with asha@gmial.com and bharat@rediffmal.com in the Email column. 2. Load it
  and look at the line above the Data Preview. 3. Write the letter and click Start Sending.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own list with gmial.com and rediffmal.com addresses: 'All 3 emails
  valid', no red cell, no message on the whole route, all three handed over. Only Validate Emails
  said 'Did you mean ...', and the green line stayed after that. I tried 14 misspelt endings: all
  count as valid, and only the two on the app's list of 17 got a hint (gmail.con, gmail.cm,
  gnail.com, yahoo.con and hotmail.con got none).
- **Nearest known:** None as a gap. Rule R3 and audit feature F3 record that the suggestions appear
  only on request; nearest gap G88. That CC is never checked is G89.
- **The repair (an idea):** Show known slips in amber with the suggested address, count them in the
  line above the Data Preview, and include them in the list shown before a run (Change 7). Extend
  the list, for example with addresses ending in .con.
- **Where in the code:** core/excel_handler.py:432-439 (the hint exists only behind the Validate
  Emails button); ui/tab_excel.py:599-620 and 649-651 (red cells and the green line do not use it);
  config.py:65-83 (17 slips); core/validators.py:33 and 115-136
- **Found as:** content-05

#### G151 — Nobody is told when a cell used in the letter is empty: 'Dear ,' and 'Rs.  is due' go out

- **What happens:** A client whose name or amount cell is empty is sent 'Dear ,' and 'Rs.  is due',
  and nothing before, during or after the run says so. The gap can be found only by eye, in the list
  on screen or in that client's Preview.
- **When:** 1. A list where one client's Name and Due cells are empty (or hold only a space). 2. Use
  {Name} and {Due} in the letter. 3. Look at the first client in Preview, then click Start Sending.
- **How serious, how often:** MEDIUM · now and then · friction, not a defect.
- **How it was confirmed:** Own list of 20 clients, one with empty Name and Tax cells and one with
  only a space in them. They were sent 'Dear ,' with 'Rs.  is due by 20-04-2026.' and subject 'Tax
  due - '. 'All 20 emails valid', green line under the letter, 'All have attachments', '20 sent, 0
  failed', and Validate Emails found nothing. The check over all clients in the Preview code is
  called by nothing. The empty cells can be seen in the Data Preview table (first 100 rows), so
  paging through Preview is not the only way.
- **Nearest known:** None as a gap. Rules R12 and R17 record that an empty cell puts in nothing.
  Changes 5 and 7 and answer BH16 (blank subject or body) do not cover it.
- **The repair (an idea):** Before a run, list the clients for whom a column used in the subject or
  body is empty, and ask whether to send, leave them out or go back. It fits in the same list as
  Changes 5 and 7.
- **Where in the code:** core/template_engine.py:80-85 (an empty value is put in silently);
  core/excel_handler.py:177; ui/tab_compose.py:330-354; ui/tab_preview.py:479-519 (a check over all
  clients exists, but nothing calls it and it looks only for missing addresses)
- **Found as:** content-06

#### G152 — The app does not notice that the workbook was saved again after it was read, and sends the old figures

- **What happens:** After a correction is saved in Excel, the app goes on checking and sending the
  old address and amount until someone clicks Refresh, and nothing says that the file has changed.
  One click on Refresh puts it right.
- **Also:** The app goes on using the list as it was last read: a correction saved in Excel is not
  used until Refresh on the Excel tab is clicked, and neither Preview, its 'Refresh Preview' button
  nor the Send tab says that the workbook is newer. The only pointer is that button's hover text,
  though anyone who looks at Preview again can see that the old value is still there.
- **Also:** 'Refresh Preview' only draws the same data again: a name corrected in Excel or a file
  added to the folder is not picked up, and nothing says so. Preview still shows exactly what would
  be sent, so the old text can be seen in time; the real cure is Refresh on tab 1 (which ticks
  everybody again) or Rescan on tab 3.
- **When:** 1. Load a list. 2. Correct an address and an amount in Excel and save. 3. Do not click
  Refresh; click Validate Emails, then go to Send and click Start Sending.
- **How serious, how often:** MEDIUM · now and then · friction, not a defect.
- **How it was confirmed:** Loaded a list, corrected an address and an amount in the file, did not
  click Refresh. Validate Emails still complained about the old address, Preview showed the old
  figures, and the run handed over the old address and 'Rs. 2500' where the file said 9900, ending
  'Successfully sent 2 emails!'. After Refresh the new values went out. With Excel's lock file
  beside the workbook, Refresh gave no hint. No code looks at the file's date.
- **Nearest known:** None as a gap. Audit Section 6 lists 'Refresh picks the saved change up' as
  handled, which is true only if someone clicks it. R9 and G27 touch on saved formula results.
- **The repair (an idea):** Remember the file's saved time when loading. When Validate Emails,
  Preview or Send is opened, compare it and offer 'The list was changed in Excel at 11:42. Refresh
  now?'. Show 'saved in Excel on ...' beside the file name, and say when the workbook seems to be
  open in Excel.
- **Where in the code:** core/excel_handler.py:45-59 (a copy taken at loading; saved formula
  results); ui/tab_excel.py:661-686 (Validate Emails checks the old copy), 688-715;
  ui/main_window.py:473-488 (emails are built from the loaded copy, the file's date is never looked
  at); also ui/main_window.py:439-445, 454-488 (Preview and Send use the rows held in memory);
  ui/tab_excel.py:688-715 (the only place that reads the file again); ui/tab_preview.py:116-118,
  341-344 (Refresh Preview redraws only); also ui/tab_preview.py:116-118 and 341-344 (only draws the
  same data again); the real re-reading is in ui/tab_excel.py:688-715 and
  ui/tab_attachments.py:282-300; ui/main_window.py:439-471 (new data reaches Preview only when the
  tab is opened)
- **Found as:** content-07, state-05, everyday-05

#### G153 — The CC column of the app's own blank template is not used unless it is chosen by hand

- **What happens:** A list made from the app's own blank template loads with To Email and Identifier
  1 chosen but CC left on '-- None --', so no copies go out and nothing warns. It can be seen on the
  Excel tab, where the CC box is just below To Email, and choosing it by hand works.
- **When:** 1. Excel tab > Export Blank Template. 2. Fill in two clients, each with an address in
  the CC column. 3. Load the file, write the letter, Start Sending.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Exported the template with the button, filled in two clients with CC
  addresses and loaded it: To Email and Identifier 1 were set, CC stayed on '-- None --', both
  emails were handed over without a copy, and the run ended 'Successfully sent 2 emails!'. With CC
  chosen by hand the copies went out. The Instructions sheet does call CC the 'CC email address'. A
  picture of the tab shows the CC box directly below To Email.
- **Nearest known:** In neither list. Two fact sheets ('Driving the window', 'Outlook and emails')
  note that the app never chooses CC or BCC by itself. Nearest: G28 and G54.
- **The repair (an idea):** Set CC and BCC by themselves when a heading is exactly 'CC' or 'BCC' (or
  'CC Email'), or show 'This list has a CC column that is not in use'.
- **Where in the code:** ui/tab_excel.py:520-546 (only To and Identifier 1 are set by the app),
  500-503, 916 and 949 (the template's CC heading and its instruction)
- **Found as:** content-08

#### G154 — An old version or a second copy of a client's file goes out beside the right one

- **What happens:** With 'Include subfolders' ticked, a client is sent the current file and also an
  old file of the same name from another sub-folder; copies named '(1)' or '- Copy' go out too, even
  in a single folder. Preview shows two attachments, but with identical lines, so nobody can tell
  which is the old one without resting the pointer on them.
- **When:** 1. A client folder with 2026-27\C101_ITR.pdf and Old - do not send\C101_ITR.pdf. 2. Tick
  Include subfolders and choose the folder. 3. Preview, then Start Sending.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own folder with 2026-27\K101_ITR.pdf and 'Old - do not
  send'\K101_ITR.pdf, 'Include subfolders' ticked: both went to the client. A picture of Preview
  shows two identical lines; the folder appears only when the pointer rests on them; the match
  report reads 'K101_ITR.pdf; K101_ITR.pdf'. In one folder, 'K101_ITR (1).pdf' and 'K101_ITR -
  Copy.pdf' went out beside the original. '100%' and 'All have attachments' throughout. The
  subfolder tick is off when the app starts.
- **Nearest known:** None. Nearest: rule R25 (each email gets every matching file) and G11 (another
  client's files).
- **The repair (an idea):** When a client matches two files with the same name, or names that differ
  only by '(1)' or '- Copy', list them before sending and ask. Show the sub-folder beside the file
  name in Preview and in the report.
- **Where in the code:** utils/file_utils.py:294-305; core/attachment_matcher.py:131-134 and 178-193
  (repeats are recognised by full location only), 448-453 (the report gives names without folders);
  ui/tab_preview.py:400-408 (name only, folder in the tooltip)
- **Found as:** content-09

#### G155 — An empty file (0 bytes) is attached and sent as if it were the document

- **What happens:** An empty file, for example from a failed download, counts as the client's
  document and is attached and sent; the only sign is '(0 B)' behind its name. What the real Outlook
  does with an empty file is not known.
- **When:** 1. A client folder in which C102_ITR.pdf has a size of 0 bytes. 2. Choose the folder and
  start the run. The same applies to an empty file among the files for everyone.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Own folder with one file of 0 bytes: '4/4 identifiers matched (100%)',
  'All have attachments', the empty file was handed to the pretend Outlook, 'Successfully sent 4
  emails!'. Preview showed only '(0 B)', with no warning. A 0-byte file for everyone also gave no
  warning. Whether the real Outlook takes an empty file was not tested.
- **Nearest known:** None. Nearest: G86 (stray files) and G69 (a folder only partly read).
- **The repair (an idea):** Count empty files when the folder is read, name them in red on the
  Attachments tab, and list the clients concerned before sending.
- **Where in the code:** utils/file_utils.py:300-302 and 310-313 (the size is read but not judged);
  core/attachment_matcher.py:131-134; ui/tab_preview.py:400-408; core/outlook_sender.py:340-349
- **Found as:** content-10

#### G156 — A personal link pasted from Word shows the client's code, but leads every client to the same broken address

- **What happens:** If the address behind a pasted link holds {Client Code} in the coded form that
  Word is known to use, the app fills in the visible text but not the address, so every client gets
  the same broken link while Preview looks right. This was shown with a hand-made copy, not a real
  one from Word.
- **When:** 1. In Word, type a link containing {Client Code}; Word codes the curly brackets in the
  hidden address as %7b and %7d. 2. Paste it into the body with Ctrl+V. 3. Preview, then Start
  Sending. As the app has no button for links, pasting or importing is the only way to get one in.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Pasted a copy written by hand in Word's style with %7bClient%20Code%7d
  behind the visible text. Preview and both emails showed code=K1 and code=K2 in the text, while the
  address behind it stayed code=%7bClient%20Code%7d for both; the line under the letter was green.
  With plain brackets behind the text the link was filled in correctly. That Word codes the brackets
  this way is generally known, but Word itself was not used.
- **Nearest known:** None. Nearest: G52 with answer BH3 (unfilled curly-bracket text blocks the
  run), which would not see the coded form.
- **The repair (an idea):** Turn %7B, %7D and %20 inside link addresses back into { } and spaces
  before filling in the variables, and let the check before sending look at link addresses as well
  as at the text.
- **Where in the code:** core/template_engine.py:28 and 71-90 (looks only for the characters { and
  }); core/email_builder.py:249-251; ui/tab_compose.py:330-354
- **Found as:** content-12

#### G157 — Lists from other programs can put '_x000D_' into the letter, the address or the client code

- **What happens:** If another program or a macro has left an invisible line-end mark in a cell, the
  app prints it as '_x000D_' in the subject and letter without a warning. In a code cell the
  client's file is then not found and in an address cell the address is marked invalid, and both of
  these are shown in red.
- **When:** 1. A list whose cells were filled by a macro, a database export or another program with
  Windows line ends; Excel stores that mark as _x000D_ inside the file. 2. Load it, use the column
  in the letter or as client code. 3. Start Sending.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Own list with the mark stored the way the Excel file format prescribes.
  Handed over: subject 'Return of Asha Stores_x000D_' and 'Flat 4_x000D_' in the letter. In the code
  cell the client's file was not found, and in the address cell the address was handed on with the
  mark. The app did signal the last two ('1 invalid email(s)', '1 unmatched', '1 without
  attachments'); the text in the letter gave no warning, though the mark shows in the Data Preview.
  The reading library's code confirms that it is not turned back. No file from a real outside
  program was available.
- **Nearest known:** None. Nearest: G120 (an ordinary line break in a cell, letter only).
- **The repair (an idea):** When reading the list, turn _x000D_ (and other codes of that form) back
  into a line break, and trim line breaks from the ends of addresses, codes and headings.
- **Where in the code:** core/excel_handler.py:45-59, 143 and 173-177 (the text is taken as the
  reading library gives it, and the library does not turn _x000D_ back)
- **Found as:** content-13

#### G158 — Rows and columns hidden in Excel can show up when a table is pasted into the letter

- **What happens:** If a copied table carries cells marked as hidden, the app puts them into the
  letter for everyone to read, where the writer can see them before sending. Whether a real copy
  from Excel brings its hidden rows and columns along in this way still needs one check on an office
  PC.
- **When:** 1. In Excel, hide a column and a row inside a small table and copy the table. 2. Compose
  tab > Table button, or Ctrl+V. 3. Look at the table in the body.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Put a hand-made copy in Excel's style on the hidden window's own
  clipboard, with one column and one row marked as hidden: both the Table button and Ctrl+V placed
  the hidden column and row in the letter, and a picture shows them in plain sight. The letter box
  ignores the 'do not display' mark, and the app's clean-up does not remove such cells. Not shown:
  that a real copy from Excel hands the hidden cells over in this form. Excel was not started, so
  that half rests on general knowledge.
- **Nearest known:** None. Nearest: G113 and G107 (look of a pasted table) and G84 (hidden rows of
  the client list).
- **The repair (an idea):** Before inserting a copied table, leave out rows, columns and cells
  marked as hidden or with zero height or width, for the Table button and for Ctrl+V. Check once
  with a real copy from Excel on an office PC.
- **Where in the code:** ui/components/rich_text_editor.py:501-524 and 534-577 (hidden cells are not
  taken out; line 556 strips only styles written in double quotes); the editor itself ignores the
  'do not display' mark, so Ctrl+V does the same
- **Found as:** content-14

#### G159 — Rows that only look empty are loaded as clients, and three of them in a row stop the run

- **What happens:** Rows that hold only an empty text or a space are loaded and ticked as clients,
  so 5 clients can become 200, and three such rows in a row stop the run with a false hint at
  Outlook. The wrong count is visible before sending, and no real client is missed as long as the
  empty rows are at the bottom.
- **When:** 1. A list with formulas such as =IF(A7="","",...) copied down to row 200. 2. Copy it and
  use Paste Special > Values. 3. Save, load it, Start Sending. Rows 'cleared' with the space bar
  behave the same way.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Own list of 5 clients plus 195 rows holding an empty text, and again
  with a single space: '200 rows', 'All 200 emails valid', '200 of 200 recipients selected'; after 5
  emails and 3 failures the 'Sending Stopped ... Outlook may be unavailable' box appeared. With the
  formulas still in place the rows were skipped correctly. Signs were on screen: '200 rows', 'send
  200 emails?', '195 without attachments'. That Excel saves pasted empty results this way was not
  checked. I say 'rarely', as the hunt did for G100.
- **Nearest known:** In neither list as its own point. Two fact sheets ('Other tabs' 2.5, 'Outlook
  and emails' 5.3) note that a cell with an empty text or a space keeps its row; G100 mentions one
  such row in passing. The false alarm itself is G6, which Change 7 would stop.
- **The repair (an idea):** Skip a row when every cell is empty after trimming spaces, and say how
  many such rows were left out.
- **Where in the code:** core/excel_handler.py:170-177 (a row is skipped only when its cells hold
  nothing at all); ui/tab_excel.py:611-620 (blank addresses are not counted);
  core/outlook_sender.py:511-518
- **Found as:** content-18

#### G160 — Corrections made while a run is going look accepted, but the run carries on with the old letter, files and ticks

- **What happens:** While emails are going out, tabs 1 to 5 accept corrections without saying that
  the run in progress does not use them. The remaining clients still get the old letter and the old
  file, and clients unticked meanwhile get theirs too. The Send tab does show that a run is going
  (progress count, active Cancel button), but its summary shows the new numbers and nothing explains
  the difference.
- **When:** 1. Start a run of 8 with a typing mistake in the subject and a wrong static file. 2.
  After 3 emails correct the subject and body on Compose, Clear All on the static files, untick
  clients 7 and 8. 3. Open Preview, then Send. 4. Let the run end and compare.
- **How serious, how often:** MEDIUM · rarely · a defect.
- **How it was confirmed:** Own script. Run of 8. After 3 emails I corrected the subject and body,
  cleared the wrong file and unticked clients 7 and 8. Preview showed the corrected email with no
  attachments, 1 of 6. All 8 clients still got the old subject, old text and wrong.pdf, and the end
  box said 'Successfully sent 8 emails!'. Cancel, correct, come back and Resume did send the
  corrected letter. At the default 1-second delay: 'Ready: 6 emails to send' stood for under a
  second, then 'Sending: 4/8' returned. 'Progress: 3/8' and an active Cancel button were there all
  along, while 'Recipients: 6' stayed to the end.
- **Nearest known:** None in full. Nearest G78, which already records that queued emails go out
  unchanged and that the status line and summary show the new numbers. Contract C31 makes 'what is
  on screen at the click' the rule. Not listed: tabs 1 to 5 accept changes without a word, and
  Preview confirms them.
- **The repair (an idea):** While a run is going, show one line on tabs 1 to 5: 'Emails are going
  out. Changes made here do not change this run. To correct it: Cancel, correct, then Resume
  Previous.' Or lock those tabs until the run ends.
- **Where in the code:** ui/tab_send.py:616-651 (the run keeps the list built at Start; only the
  Send tab's own controls are locked, 621-629); ui/main_window.py:426-445, 454-488 (Preview and Send
  are rebuilt from the edited tabs in the middle of the run); nothing in ui/tab_compose.py,
  ui/tab_attachments.py or ui/tab_recipients.py asks whether a run is going
- **Found as:** state-02

#### G161 — 'Save Session' keeps no separate copy: New Session deletes it and the automatic save writes over it

- **What happens:** File > Save Session keeps no separate copy: it writes the same single file as
  the automatic save, which File > New Session deletes without saying so and which the next
  automatic save, or closing the app, replaces with whatever is on screen then. Only Save Profile
  keeps a separate copy, and it leaves out the ticked clients.
- **When:** Route 1: prepare a campaign, File > Save Session, File > New Session > Yes, send an
  urgent email, close, start again. Route 2: Save Session, load the next workbook with Browse, wait
  for the automatic save.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own script. 'Session saved' appeared, and the file held the list,
  letter, CC column and ticks [0, 2, 5]. File > New Session asked only 'This will clear all current
  data. Continue?', and after Yes the sessions folder was empty; the next start offered urgent.xlsx.
  Second route: after Browse to another workbook, the app's own automatic save (interval shortened)
  replaced the list, CC column and ticks. The File menu holds only New Session, Save Session and
  Exit. Read in the code: Save Profile keeps a separate copy of the set-up, but without the ticks.
- **Nearest known:** None as a gap. Nearest G93, G92 and G53. That New Session deletes the file
  stands as a plain fact in the fact sheets. The second route, the next campaign written over the
  saved one, matches what the author accepted in BH21 for a declined session: it is kept 'until real
  new work replaces it'.
- **The repair (an idea):** Say in the New Session question that the saved session is deleted too,
  and offer to keep the work first (under a name, or as a profile). Better: let Save Session keep
  named copies with an 'Open Session...' command, separate from the automatic safety copy.
- **Where in the code:** ui/main_window.py:617-626 (New Session deletes the saved file; the question
  at 619-623 does not say so), 641-647 (Save Session writes the same single file as the automatic
  save), 324-329 and 677-679, 88-108 (no command to open one); data/session_manager.py:164-175,
  333-343; config.py:59
- **Found as:** state-03

#### G162 — The Send tab says 'All have attachments' for a file that is no longer there; the run then stops and blames Outlook

- **What happens:** When a file meant for everyone has been renamed, moved or deleted, the Send tab
  still says 'All have attachments' in green, and the run then stops after three failures with a
  message that blames Outlook, while the true reason stands only in Progress lines that are out of
  sight at the default window size. Nothing wrong is sent, but following the message's advice leaves
  out the first three clients (known gap G44).
- **When:** 1. Load a list of 8 and add a cover letter with Add Files. 2. Rename the cover letter in
  Explorer. 3. Open tab 3, Preview and Send, then Start Sending. 4. Replace the file on tab 3 and
  click Resume Previous, as the box says.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own script, with a pretend Outlook that refuses a file that is not
  there. Cover letter renamed after adding it: tab 3 unchanged, Preview '0 B' without a warning,
  Send 'With attachments: 8' and 'All have attachments'. The run stopped after 3 failures with
  'Outlook may be unavailable', nothing sent. After the file was put right, Resume sent clients 4-8
  only and showed no Retry button. After a restore with the file deleted, tab 3 showed it in red but
  Send still said 'All have attachments', with the same stop. Picture at the default window size:
  the only readable Progress line is the one blaming Outlook, and the lines with the true reason
  have scrolled out of sight (G135).
- **Nearest known:** None in full. The restore half is noted in G90 (read from the code only; its
  repair would name missing static files). The fixed stop text is known from G6 and G44, and the
  clients left out after Resume from G44. Not listed: nothing checks before a run that the files
  still exist, the green line is untrue, and the stop message names the wrong cause.
- **The repair (an idea):** Check every file when the emails are put together and again at the
  click; name the missing ones and do not start. Word the stop message from the real last error, for
  example 'Three emails in a row could not be sent: could not attach cover letter.pdf'.
- **Where in the code:** ui/tab_send.py:481-498 (counts entries, never looks whether the files
  exist); ui/components/file_list.py:280-298 (red only if the file is missing at the moment it is
  added); ui/tab_preview.py:400-415 ('0 B', no warning); core/outlook_sender.py:340-356 (the true
  reason) and 511-516 (one fixed text that blames Outlook)
- **Found as:** state-04

#### G163 — Only a file's name is shown, so 'clients.xlsx' of October and of November look the same

- **What happens:** The Excel tab, the restore question and the static files list show only a file's
  name, so equally named files of two months look the same unless the mouse rests on the name.
  Sending last month's figures under this month's letter also needs the user to restore the old
  session and never choose the new list, and the folder on tab 3, the age in the restore question
  and the amounts on tab 1 and in Preview would show it.
- **When:** 1. Send a campaign from '2026-10 Oct/clients.xlsx' with October's Returns folder and
  cover.pdf; close. 2. Next month start the app, answer Yes, change 'October' to 'November' in the
  letter, Start Sending.
- **How serious, how often:** MEDIUM · rarely · friction, not a defect.
- **How it was confirmed:** Own script, with pictures. The label reads 'clients.xlsx' for October
  and November alike, the restore question 'File: clients.xlsx ... Last saved: 31 day(s) ago', the
  static list 'cover.pdf (1 B)'. After Yes, with only the subject changed to November, the email
  went out with amount 100 (October) and the October return and cover letter. The pictures show some
  clues: the Folder box visibly ends '2026-10 Oct/Returns', and October's amounts stand in the table
  on tab 1 and in Preview.
- **Nearest known:** None as a gap. The fact sheets state it as a plain fact (name only, full path
  as hover text). Question 5 of sub-phase 1.2 would show the full location only in the question
  before Resume or Retry.
- **The repair (an idea):** Show the folder beside the name on the Excel tab, in the restore
  question and in the static list, for example 'clients.xlsx, in 2026-10 Oct', and name the workbook
  with its folder in the question before Start Sending.
- **Where in the code:** ui/tab_excel.py:442-447 (name only, path as hover text);
  ui/main_window.py:574-578 and 599-608 (restore question); ui/components/file_list.py:280-292
  (static list)
- **Found as:** state-07

#### G164 — Loading a profile for the list already on screen ticks every client again

- **What happens:** Loading a profile that names the workbook already on screen ticks every client
  again, so an earlier choice of 3 of 8 becomes 8 of 8, and neither message box mentions it. The new
  number does show on the Recipients tab, in the status line and in the question before sending.
- **When:** 1. Load a list, save two profiles with different letters. 2. Tick 3 of 8 clients. 3.
  Profile > Load Profile, choose the second one, Yes. 4. Look at Recipients and Send.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own script. A saved list of 3 of 8 was loaded, then a profile naming the
  same workbook. Recipients went from 3 of 8 to 8 of 8 and Send offered 8 emails. The two boxes said
  only that the settings are replaced and 'Profile loaded successfully!', and the Saved Lists box
  still read 'Quarterly filers (3)'. The status line at the bottom did say '8 recipients selected'.
- **Nearest known:** None as a gap. A plain fact in the sheet 'Other tabs' (4.8). G19 and G58 are
  the same cause by other routes. G58's repair ('treat every re-read of the list the way Change 2
  treats Refresh') would cover it, but Change 2 and the author's answer BH8 do not name Load
  Profile.
- **The repair (an idea):** When the profile names the workbook already loaded, keep the ticked
  clients by the same rule as BH8 (address plus client code), or say plainly: 'All 8 clients are
  ticked now; your earlier choice of 3 was cleared.'
- **Where in the code:** ui/main_window.py:837-847 (the workbook is read again) and 331-344;
  ui/tab_excel.py:998-1003, 473-489; ui/tab_recipients.py:292-296 (every read ticks everyone)
- **Found as:** state-08

#### G165 — After a campaign has gone out and the app was closed, nothing says so: the same emails stand there as 'Ready'

- **What happens:** Once the app has been closed, nothing on screen says that a campaign already
  went out: after Yes to the restore question the Send tab reads 'Ready: 60 emails to send', and one
  click and one Yes send all 60 a second time. While the app stays open the Progress box still shows
  'Done: 60/60' and the 'Sent to' lines, so the risk is the next day or a colleague who does not
  know.
- **When:** 1. Load the list, letter and files. 2. Start Sending, Yes, wait for 'Successfully sent
  60 emails!'. 3. Close the app. 4. Open it and answer Yes to the restore question. 5. Open 6. Send.
  6. Start Sending, Yes.
- **How serious, how often:** MEDIUM · now and then · friction, not a defect.
- **How it was confirmed:** Own script: two separate starts, 60 made-up clients, pretend Outlook.
  Day 1: 60 handed over, then another tab and back. Day 2: Yes to the restore question, every word
  on the Send tab read, Start Sending, one Yes: 60 handed over again. Rated MEDIUM, not HIGH:
  nothing goes out without a person clicking Start Sending and Yes, and G5, with the same harm, is
  MEDIUM.
- **Nearest known:** No number anywhere. Audit 7.8 says in one line that a second run on the same
  data emails everyone again. G5 / Q22 / Change 1 (i) cover only a run that stopped part-way, and
  G75 only failed clients. As planned, the record of a run in sub-phase 1.2 would not help, because
  it is to be removed when the run is closed (BUILD_PLAN 1.2, question 12).
- **The repair (an idea):** Read the finished run's record back. Show on the Send tab 'This list was
  sent on 26-12-2026 at 10:15 from accounts@...: 60 emails', tick '6. Send', and let Start Sending
  ask 'These clients already got this email. Send again to everyone?'. Sub-phase 1.2 builds a record
  for each list and could carry this. What counts as 'the same campaign' (same list, or same list
  and same letter) is a question for the author.
- **Where in the code:** ui/tab_send.py:450-470 (writes 'Ready: N emails to send' and looks only for
  an unfinished run), 589-600 (the question), 733-736 (Start is switched on again);
  data/checkpoint.py:195-201 (the finished run IS recorded), 232-243 (only 'in_progress' is ever
  read back); ui/main_window.py:226-237 (ticks for tabs 1 to 4 only)
- **Found as:** everyday-01

#### G166 — Searching or highlighting on the Recipients tab looks like choosing clients, but every ticked client gets the email

- **What happens:** On the Recipients tab a search only changes which clients are shown, and
  highlighting rows chooses nobody: every client who is ticked gets the email, also those the search
  hides (15 shown, 60 sent). The counts on screen are right in several places ('60 of 60 selected
  (showing 15)', and 60 again in the last question), but nothing explains it, and the column
  searched by is not shown unless it is among the five columns in the table.
- **When:** 1. Load a list with a Status column. 2. On Recipients choose Status, type Pending: 15
  ticked rows are shown. 3. Next, Next, Start Sending, Yes. For highlighting: Ctrl+click three rows,
  read the count, then right-click > Copy Selected Emails.
- **How serious, how often:** MEDIUM · now and then · friction, not a defect.
- **How it was confirmed:** Own script: 60 clients, 15 of them 'Pending' in the seventh column.
  After the search 15 rows were shown, all ticked, with '60 of 60 selected (showing 15)'. Next,
  Next, Start, Yes: 60 handed over, 45 of them not Pending. Three highlighted rows: '0 of 60
  selected' and nothing copied. One highlighted row with everybody ticked: 60 addresses copied. No
  hint on the tab explains any of this. Select None, search, Select All (15 shown) did give 15.
- **Nearest known:** None. Nearest are G85 (the uncaptioned second pair of Select All / Clear
  Selection buttons) and G55 (a search left in the box when the list is read again). The fact sheet
  'Other tabs' (5.1) states the counters and the tick rules as facts, not as a fault.
- **The repair (an idea):** Beside a search result offer one button 'Write only to these 15' that
  ticks them and unticks the rest. While a search hides ticked clients, say '45 more ticked clients
  are hidden and will get the email too', also when leaving the tab. Say 'ticked' instead of
  'selected', let Space or the right-click menu tick the highlighted rows, and show the column being
  searched.
- **Where in the code:** ui/components/recipient_list.py:262-313 (a search changes only what is
  shown), 200-218 (five columns), 315-359 (the right-click menu works on ticks, not on highlighted
  rows); ui/main_window.py:473-485 (every ticked row gets an email); ui/tab_recipients.py:88-101
- **Found as:** everyday-02

#### G167 — The tick boxes on the Recipients tab ignore a click on their left half

- **What happens:** In the Recipients table the place that reacts to a click lies a little to the
  right of the tick box you see: a click on the left 6 of its 13 dots does nothing and the tick
  stays (every row in the light theme, every second row in the dark theme). The tick and the count
  stay visible, so a careful user notices, but someone unticking clients quickly can leave some of
  them in the send.
- **When:** Load a list, open 4. Recipients, and click on the left part or the middle of any tick
  box.
- **How serious, how often:** MEDIUM · now and then · a defect.
- **How it was confirmed:** Own scripts: simulated clicks on every dot across the tick cell. Light
  theme: box drawn from dot 3 to 15, a click works from 9 to 21. Dark theme: the same on every
  second row, the other rows are right. Without the app's look: 3 to 15 for both. For the Windows
  drawing style I filled in the box size (13) by hand, because a hidden window cannot ask Windows
  for it. Clicks scattered round the middle of the box: 34 to 44% did nothing in the light theme,
  about 20% in the dark one; that share depends on the steadiness of hand I assumed. Not tried with
  a real mouse on a visible screen.
- **Nearest known:** none
- **The repair (an idea):** Take the padding out of the table-cell rule in both style sheets and
  give the space through row height and column width instead, or let a click anywhere in the first
  column tick and untick. Add a test that clicks the left edge, the middle and the right edge with
  the style sheet switched on; today's tests never switch it on.
- **Where in the code:** resources/style.qss:222-224 and resources/style_dark.qss:236-238 ('padding:
  6px' for table cells moves the place that reacts 6 px to the right, but not the drawn box);
  ui/components/recipient_list.py:169-185 (the tick cell), 220-235
- **Found as:** everyday-03

#### G168 — Clients with a problem (no files, wrong address) are not marked on the Recipients tab and cannot be left out in one go

- **What happens:** The Recipients tab does not mark clients without files or with a wrong address,
  and leaving 8 of them out takes 17 steps, code by code; tab 3 lists them by code, the Send tab by
  address, and a file that belongs to no client is named nowhere. Preview does say 'No attachments'
  (unless a file for everyone is attached) or '(no recipients)', and Generate Report writes the
  codes without files to an Excel sheet, so nobody has to note them by hand.
- **Also:** The app lists the clients without files (by address on the Send tab, by code on tab 3
  and in the Excel file from Generate Report) but offers no way to untick them together, so each has
  to be found with the search box and unticked by hand. The Send tab's warning follows the ticks
  correctly; tab 3's red count ignores them and stays.
- **When:** 1. Load 60 clients and choose a folder in which 8 clients have no files. 2. Click View
  List, note the codes, OK. 3. On Recipients search each code and untick it. 4. Compare with the
  Send tab's View List. For the left-over file: rename one client's file with a digit missing, then
  click Generate Report.
- **How serious, how often:** MEDIUM · now and then · friction, not a defect.
- **How it was confirmed:** Own scripts: 60 clients, 8 without files, one blank and one wrong
  address, one file with a digit missing in its code. All 60 rows on Recipients look the same, and
  leaving out the 8 took 17 steps. The left-over file is named on no sheet of the report. But the
  report has a sheet 'Unmatched' with the 8 codes, Ctrl+C copies the text of the list box, Preview
  says 'No attachments' or '(no recipients)', and tab 1 said '1 invalid email(s)'. Height of the box
  worked out, not seen: 60 codes make 1,154 dots, and from 52 codes on it is taller than a 1080p
  screen leaves.
- **Nearest known:** Partly. Change 7 and BH20 (wrong or blank addresses are listed before a run and
  left out), BH9 (rows without a code are listed before sending) and G41 (files for everyone hide
  missing client files). In neither list: no mark on the Recipients tab, no way to leave out all
  clients without files in one go, left-over files, two lists that name clients differently, and the
  over-tall list box.
- **The repair (an idea):** On Recipients add a column 'Check' with the words 'No files', 'Wrong
  address' or 'OK', and a button 'Untick the 8 clients without files'. Show the same words in
  Preview, with a 'Next problem' button. Let both View Lists show code, name and address in a
  scrolling window with Copy, and list the files that belong to no client.
- **Where in the code:** ui/tab_attachments.py:356-373 (codes only, in a message box);
  ui/tab_send.py:500-517 (addresses only); ui/components/recipient_list.py:175-193 (no mark on any
  row); ui/tab_preview.py:362-438 (no word about a missing file or a wrong address), 479-519 (a
  ready-made check that is never used); core/attachment_matcher.py:273-303 (finds left-over files,
  never used), 401-461 (the report leaves them out); also ui/tab_send.py:488-517 (a message box with
  the first address only); ui/tab_attachments.py:325-373; ui/main_window.py:362-378 (codes of all
  rows are counted, ticked or not); ui/components/recipient_list.py:94-114 and 200-218 (only All,
  None and Invert; no column about files)
- **Found as:** everyday-04, state-09

### LOW (G169 to G198)

#### G169 — Words typed after a link become part of that link, and no button can undo it

- **What happens:** If a letter ends with a link, whatever is typed directly after it becomes part
  of that link, and this even carries over into the first text typed after New Session; no button
  can undo it. Normally it shows at once as blue underlined text, and it is invisible only if the
  user had already switched off the underline and the colour.
- **When:** 1. Load a template whose signature ends with office@example.com as a link (or paste such
  a letter from Word). 2. Click at the end, press Enter, type 'Note: tax of Rs. 5,000 is to be paid
  by 20 April.' 3. Send. For the second part: switch off the underline and choose black, then File >
  New Session, click into the body and type a new letter.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Real letter box with imitated clicks and keys. Text typed after a link
  at the very end, on the same line, the next line or two lines down, became part of the link, also
  straight after pasting. With a full stop or any text after the link it did not happen. No button
  removes a link. After New Session, a click and a new letter, the whole letter was a link to the
  old address, but a picture shows it plainly blue and underlined; it is hidden only if underline
  and colour had been switched off before. Bold, colour and size carry over in the same way. I rate
  it LOW, like G126, because it shows while typing.
- **Nearest known:** None. Links are mentioned in neither list; nearest is G126 (a list cannot be
  switched off, LOW).
- **The repair (an idea):** Let typing after a link go on as ordinary text, add a 'Remove link'
  button (best together with an 'Insert link' button, which is also missing), and make New Session,
  Load and a cleared body start with plain formatting.
- **Where in the code:** ui/components/rich_text_editor.py:114-228 (no button for links), 357-363,
  432-439 and 468-470 (loading and clearing keep the look, and the link, at the cursor);
  ui/tab_compose.py:288-298
- **Found as:** content-11

#### G170 — When Outlook refuses an email, staff read a wrong reason or a line of code numbers

- **What happens:** When Outlook refuses a file, the app always suggests that the file may be open,
  moved or renamed and keeps the real reason in the log; when Outlook does not know a name, staff
  read a line of codes. The email is correctly not sent and is shown as failed, so only the
  explanation is wrong.
- **When:** 1. A client whose file is larger than Outlook allows, or a file of a type Outlook
  blocks. 2. Or a To cell with a name instead of an address. 3. Start Sending and read the Progress
  lines.
- **How serious, how often:** LOW · only when something else fails · friction, not a defect.
- **How it was confirmed:** Imitated two Outlook refusals. 'The attachment size exceeds the
  allowable limit' was shown as 'Not sent - could not attach: K2_books.pdf (file may be open, moved,
  or renamed)', with the real reason only in the log. 'Outlook does not recognize one or more names'
  was shown as a raw line starting 'Error: (-2147352567, ...', with the reason buried in it. The
  app's plain sentence appears only for two other wordings. The real Outlook was not used. I rate it
  LOW, like G130: the email is rightly held back and shown as failed.
- **Nearest known:** None as a gap. Rules R27 and R37 and several fact sheets record the wordings.
  G130 (LOW) is the same kind of fault for a workbook.
- **The repair (an idea):** Show Outlook's own reason behind the file name, with a plain sentence
  for the common ones (too big, blocked type, file not found), and add 'does not recognize one or
  more names' to the wordings that give 'The recipient's email address was rejected by Outlook'.
- **Where in the code:** core/outlook_sender.py:344-356 (one fixed reason in brackets, the real one
  goes only to the log at 348), 33-38 (the plain sentence waits for 'unknown recipient' or 'address
  is not valid')
- **Found as:** content-15

#### G171 — The warning for large files counts neither their growth in an email nor the pictures in the letter

- **What happens:** Preview warns only when a client's files pass 25 MB on disk, and counts neither
  the extra third they gain when emailed nor pictures in the letter. Whether an email with 19 to 25
  MB of files would really be refused is not known, and for files sent to everyone the Attachments
  tab does warn from 20 MB.
- **When:** 1. A client with one 21 MB or 24 MB PDF. 2. Open that client in Preview: no warning. 3.
  Send.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Files of 19, 21 and 24.9 MB gave no warning in Preview and became 25.7,
  28.4 and 33.6 MB when put into an email; 25.1 MB gave the warning. A 4.1 MB picture added to 24.9
  MB of files gave none. Files for everyone did get an 'approaching 25MB limit' warning at 21 MB;
  clients' own files did not. That such an email is then refused was not shown; as far as I know
  (not tested), the usual Gmail and Microsoft 365 limits leave room for this growth, while classic
  Outlook itself may stop at about 20 MB.
- **Nearest known:** Largely G18 (emails over 25 MB are only warned about, LOW) and rule R26. New is
  only that the growth of the files and the pictures in the letter are not counted.
- **The repair (an idea):** Warn from about 18 MB of files per client, count the pictures in the
  letter, and bring the warning to the Send tab with the clients' names.
- **Where in the code:** config.py:47-50; ui/tab_preview.py:428-438; ui/tab_attachments.py:465-480;
  core/email_builder.py:404-450 (pictures in the letter are left out of the sum)
- **Found as:** content-16

#### G172 — With a scan or photo in the letter, typing beside it lags and each client in Preview takes a moment

- **What happens:** With a large scan or photo in the letter, typing lags on the picture's own line
  and a little on the line next to it, but nowhere else in the letter. In Preview each step to the
  next client takes a quarter to half a second with a scan, and over a second with a large photo.
- **Also:** With a photo or scan placed inside the letter, each click on Next or Previous in Preview
  holds the window up for a moment: about a quarter of a second with a 1.5 MB picture and just under
  half a second with 2.7 MB. With a logo or no picture there is no wait, so an office that attaches
  its papers instead of pasting them into the letter will hardly meet it.
- **When:** 1. Compose tab > Image > From File with a scan or photo of 1.5 MB or more. 2. Go on
  typing. 3. Open Preview and page through the clients.
- **How serious, how often:** LOW · now and then · slowness, not a defect.
- **How it was confirmed:** Timed imitated keys at several places in the letter, in four separate
  runs. On the picture's own line: 50 to 100 ms per key with a 1.2 to 2.2 MB scan, 300 to 390 ms
  with a 6 to 7 MB photo. On the line next to it: about 20 to 30 ms and 100 to 145 ms. From the
  second line on: under 1 ms, as without a picture. Putting the photo in took 0.9 to 1.5 s. Next in
  Preview took 0.24 to 0.56 s with a scan and 1.1 to 1.5 s with a photo. Hidden window on this PC;
  an office PC may be slower.
- **Nearest known:** None as a gap. Audit Section 6 lists typing lag with pictures as solved; G95
  covers only opening the Send tab with a large picture.
- **The repair (an idea):** Keep the picture once beside the letter under a short name instead of
  writing it into the text, as also suggested in G95; that cures typing, Preview and the Send tab
  together. Offer to shrink very large photos when they are put in.
- **Where in the code:** ui/components/rich_text_editor.py:701-708 and 733-739 (the whole picture is
  written into the letter as one very long address, which the editor works through again at every
  key); ui/tab_preview.py:375; also ui/tab_preview.py:346-380 (line 375 reads and draws the whole
  letter with its picture anew for each client); core/email_builder.py:400-402. For very large
  lists: ui/tab_attachments.py:311-332 with core/attachment_matcher.py:107-141 and 231-260 (every
  code is compared with every file in the window's own thread), 195-229 (with AND nothing is
  remembered, so each visit to Send compares everything again)
- **Found as:** content-17, everyday-15

#### G173 — Invisible characters copied from web pages: the address or code looks right but is refused, and no message says why

- **What happens:** An address, code or heading that carries an invisible character looks right but
  is marked invalid, finds no file or counts as a missing column, and no message gives the cause.
  The app does flag each case in red, so it mainly costs time.
- **When:** 1. A list where one address and one code end in a zero-width space, or a heading has a
  hard space between two words. 2. Load it, click Validate Emails and View List, and type {Client
  Name} in the letter.
- **How serious, how often:** LOW · rarely · friction, not a defect.
- **How it was confirmed:** Own list with a zero-width space, a direction mark, a soft hyphen and a
  byte-order mark in addresses: all four were marked 'Invalid email format', although a picture
  shows that they look perfect. A code with a zero-width space was listed under 'NO matching files'
  although its file was there. A heading with a hard space gave 'Missing columns: Client Name' when
  typed by hand but worked with the Insert buttons. Hard spaces at the ends of addresses and codes
  were trimmed correctly. I say 'rarely', because such characters are unusual data.
- **Nearest known:** None. Nearest: G88 (valid addresses marked invalid), G52 and G31 (headings that
  differ by a space) and G96 (an invisible character from a text file).
- **The repair (an idea):** Take characters that cannot be seen out of addresses, codes and headings
  when the list is read, and turn hard spaces into ordinary ones. If one is left, say 'contains a
  hidden character'.
- **Where in the code:** core/validators.py:29-43; core/email_builder.py:270-276 and 331;
  core/attachment_matcher.py:122-134 (trimming takes away ordinary and hard spaces only);
  core/excel_handler.py:162; ui/tab_attachments.py:356-373
- **Found as:** content-19

#### G174 — A line break can get into the subject; the Subject box shows it as a space

- **What happens:** A line break pasted into the Subject box, or sitting in a cell used in the
  subject, looks like a space in the box but is handed to Outlook as a line break. Preview does show
  the subject on several lines, and how Outlook and clients see it still needs one check on an
  office PC.
- **When:** 1. Copy a two-line heading, or simply one cell from Excel, and paste it into the Subject
  box. 2. Or use {Name} in the subject for a client whose Name cell has two lines (Alt+Enter). 3.
  Send.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Pasted a one-cell copy and a two-line heading into the Subject box with
  Ctrl+V: the box draws them as one line with spaces, but the line breaks stay in and were handed to
  the pretend Outlook. The same happened with a two-line name in the list. The break is hidden only
  in the Subject box: a picture of Preview shows the subject on three separate lines. What the real
  Outlook makes of it was not tested.
- **Nearest known:** None. Nearest: G120, which covers a line break from a cell in the letter only.
- **The repair (an idea):** Turn every line break in the finished subject into one space and trim
  the ends.
- **Where in the code:** ui/tab_compose.py:113-121 and 392-394; core/template_engine.py:80-85;
  core/email_builder.py:246-248; core/outlook_sender.py:330
- **Found as:** content-20

#### G175 — {Column_4} changes its meaning when another column without a heading is put in before it

- **What happens:** A column without a heading is known only by its position, such as {Column_4}; if
  another column without a heading is later put in before it, the letter silently takes the wrong
  column, even an internal remark. Giving the column a heading in Excel avoids it.
- **When:** 1. Use {Column_4} in a letter and save it as a template. 2. In Excel, insert a column
  without a heading to the left of that column and fill it. 3. Refresh or load the list, load the
  template and send. Changing 'Data starts at: Column' shifts the names too.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Own list with an unnamed fourth column used as {Column_4}: 'refund:
  500'. After another unnamed column was put in before it and Refresh was clicked, the clients got
  'refund: internal: pays late', with the line under the letter still green and 'Successfully sent 2
  emails!'. Changing 'Data starts at: Column' to 2 renumbered the names as well.
- **Nearest known:** None. Rule R11 records the name Column_N. Nearest gap: G81 (a saved column
  whose heading is gone), whose message would not catch this.
- **The repair (an idea):** Do not offer columns without a heading as variables, or warn when a
  letter uses one: 'Give this column a heading in Excel first'.
- **Where in the code:** core/excel_handler.py:158-163
- **Found as:** content-21

#### G176 — A list whose headings take up two rows cannot be read properly, whichever row number is set

- **What happens:** A list whose headings take up two rows cannot be read properly with either row
  number: Row 1 makes the second heading row a ticked client without an address, and Row 2 loses the
  merged headings, including Email, and mixes up the two Tax columns. With Row 2 a red line shows
  that the addresses are wrong.
- **When:** 1. A list with two heading rows, some headings merged downwards. 2. Load it with Row 1.
  3. Set Row to 2 and press Apply. Compare.
- **How serious, how often:** LOW · rarely · friction, not a defect.
- **How it was confirmed:** Own list with GSTR-3B and ITR above Tax and Interest, and three headings
  merged downwards. Row 1: '3 rows', 'All 3 emails valid', the second heading row ticked as a
  client, and Column_5 and Column_7 invented. Row 2: Client Code, Name and Email became Column_1 to
  Column_3, the codes became the To address, and {Tax} gave the ITR figure 2000 instead of 100. With
  Row 2 the tab did show a red '2 invalid email(s)'.
- **Nearest known:** None. Nearest: G23 with Change 11 (headings below row 1) and G26 with Change 10
  (repeated headings). Change 10 would cure only the wrong {Tax} figure.
- **The repair (an idea):** Use the heading above when the cell in the chosen heading row is empty
  (join both when both are filled: 'GSTR-3B Tax'), or say plainly that a list needs exactly one
  heading row.
- **Where in the code:** core/excel_handler.py:157-181 (one heading row only);
  ui/tab_excel.py:520-546 and 870-891
- **Found as:** content-22

#### G177 — A file that is both among the files for everyone and in the client's folder is attached twice

- **What happens:** A file that is both in the files for everyone and matched in the client folder
  is attached twice to that client's email, and nothing warns. Preview shows both lines.
- **When:** 1. Add C104_ITR.pdf from the client folder with 'Add Files...' under Static Files. 2.
  Keep that folder as the client folder. 3. Look at client C104 in Preview, then send.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Added a client's file from the client folder under 'Add Files...' and
  kept that folder as the client folder: that client was handed the same file twice, and Preview
  listed it twice, once with a paper clip and once with a link sign. As the tab says, the added file
  also went to all the other clients.
- **Nearest known:** In neither list; described exactly in two fact sheets ('Other tabs and T1 to
  T7' 3.2, and 'Outlook and emails' 4.7 and case 23).
- **The repair (an idea):** Attach each file once per email, comparing the full location without
  regard to slashes or capitals. Also warn when a file for everyone carries a client's code in its
  name: it goes to all clients.
- **Where in the code:** core/email_builder.py:257-289 and 407-450 (the two halves are never
  compared)
- **Found as:** content-23

#### G178 — Shortcuts and half-finished downloads with a client's code in the name are attached like documents

- **What happens:** Shortcuts and unfinished downloads whose names hold a client's code are attached
  like documents. The client cannot open them, and some mail providers may refuse the whole email
  because of a shortcut file.
- **When:** 1. A shortcut or an unfinished download lies in the client folder. 2. Choose the folder
  and send.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Own folder with 'K203_ITR.pdf - Shortcut.lnk',
  'K204_AIS.pdf.crdownload', 'K204_26AS.pdf.part' and a .url file: all were matched and handed over
  beside the real files, with '100%' and 'All have attachments'. The setting for allowed file types
  is used nowhere. That Gmail and others refuse a whole email because of a shortcut file is general
  knowledge, not tested.
- **Nearest known:** None exactly. It extends G86 (hidden Office lock files, temporary files,
  Thumbs.db); as worded, that repair would leave these ordinary visible files in. Rule R24 records
  that every file type is taken.
- **The repair (an idea):** When repairing G86, also leave out .lnk, .url, .crdownload, .part and
  .tmp files, and say how many were left out.
- **Where in the code:** utils/file_utils.py:293-315 and 325-340 (every kind of file is taken);
  config.py:118 (a setting for allowed file types exists but nothing uses it);
  ui/tab_attachments.py:297
- **Found as:** content-24

#### G179 — Two codes in one cell, or a code with a slash, never find any file, and the app does not say why

- **What happens:** Two codes in one cell, or a code with a slash, never find any file; the
  Attachments tab lists them in red as having no matching files but does not say why. Several
  addresses in one cell do work, so staff may expect the same of codes.
- **When:** 1. Put 'D201; D202' or 'GST/101' in the code cell. 2. Files D201_ITR.pdf, D202_ITR.pdf
  and GST-101_ITR.pdf are in the folder. 3. Look at the Attachments tab and Preview.
- **How serious, how often:** LOW · rarely · friction, not a defect.
- **How it was confirmed:** Own list with 'D201; D202', 'D201, D202', the two codes on two lines,
  and 'GST/101': none found a file, although D201, D202 and GST-101 files were in the folder. The
  Attachments tab showed '4 unmatched' in red, and View List showed the cell texts without a reason.
  With a cover letter attached, the Send tab said 'All have attachments'. A ready-made check for
  slashes exists in the code but is never used.
- **Nearest known:** None. Nearest: G59 (fillers in the code cell) and G41 (a file for everyone
  hides missing client files).
- **The repair (an idea):** Ask the author whether several codes separated by ';' should be allowed.
  In any case say in the unmatched list: 'contains / - a file name cannot hold this' or 'looks like
  several codes'.
- **Where in the code:** core/email_builder.py:269-277; core/attachment_matcher.py:122-134;
  core/validators.py:237-261 (a check for slashes and line breaks in codes exists but is never
  used); ui/tab_attachments.py:342-373
- **Found as:** content-25

#### G180 — The list that opens after '{' adds a space, so letters go out with 'Dear Ramesh ,'

- **What happens:** Choosing a column from the list that opens after '{' adds a space behind it, so
  a comma typed next gives 'Dear Asha ,' for every client. It can be seen while typing and in
  Preview, and the Insert button does not do it.
- **When:** 1. Load a list. 2. In the body type 'Dear {', choose a column with Enter and type ','.
  3. Preview.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Imitated keys in the real letter box: 'Dear {', a choice with Enter,
  then a comma gave 'Dear {Name} ,', and every email read 'Dear Bharat Mills ,'. The Subject box
  adds the space too; the Insert button does not. A name with a space at its end in Excel gave the
  same gap. The code adds the space on purpose.
- **Nearest known:** None. G72 and G99 are other faults of the same list.
- **The repair (an idea):** Put in {Name} without the space, as the Insert button does, and trim
  spaces at both ends of a value when it is put into the letter.
- **Where in the code:** ui/components/variable_completer.py:398-399 (body) and 253 (subject);
  core/template_engine.py:85 (the value is put in with its spaces)
- **Found as:** content-26

#### G181 — Preview stays on the old list when a profile, a Refresh or a restore finishes while Preview is open

- **What happens:** Preview is filled only when its tab is opened, so if a profile, a Refresh or a
  restore brings in a list while Preview is in front, it keeps the old clients or stays empty, and
  'Refresh Preview' or 'Next' can show the old clients under the new letter. Opening another tab and
  coming back corrects it, the emails sent are right, and the Refresh and restore routes need a slow
  workbook.
- **When:** (a) Preview in front, Profile > Load Profile with another list, OK, then Refresh
  Preview. (b) Refresh on the Excel tab, or Yes to the restore question, then open Preview before
  the workbook has been read.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Own script. (a) Load Profile with Preview in front: Preview kept '1.
  g1@example.com (1 / 5)'. Refresh Preview then showed 'Audit fees for {MISSING}' and '(no
  recipients)'. The three emails sent were the right new ones. (b) With the read slowed to 1 second:
  Preview opened during a Refresh kept 101 although the list said 999, and Preview opened during a
  restore stayed at '0 / 0' while Recipients said '5 of 5'. Leaving the tab and coming back put all
  of them right.
- **Nearest known:** None. G48 is the same cause on the Send tab and does not mention Preview.
- **The repair (an idea):** Fill Preview again whenever the list, the letter or the folder behind it
  has changed, and show 'The list is being read...' while a workbook is loading.
- **Where in the code:** ui/main_window.py:439-441 (Preview is filled only when the tab is opened),
  331-348 (an arriving list does not refresh it), 772-822 (Load Profile neither changes tab nor
  refreshes); ui/tab_preview.py:198-205, 341-365 (old rows with the new letter)
- **Found as:** state-10

#### G182 — The Saved Lists box goes on naming a list that is no longer in force

- **What happens:** The Saved Lists box goes on naming the last list picked after Refresh, a
  profile, another workbook, changes made by hand or New Session, and clicking Load before a
  workbook is loaded does nothing and does not say why. The counts beside it are always right.
- **When:** 1. Load a saved list of 3, then Refresh on the Excel tab, load a profile, or use New
  Session. 2. Or, straight after starting: choose the list, click Load, then Browse to the workbook.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script. 'Quarterly filers (3)' stayed in the box after a profile (8
  of 8), Refresh (8 of 8), ticks changed by hand (7 of 8), another workbook (5 of 5) and New Session
  ('No data loaded'). After a fresh start, Load with no workbook gave '0 of 0 recipients selected'
  and no message box. Choosing the workbook afterwards ticked all 8 while the box still named the
  list of 3.
- **Nearest known:** None. G91 is the same weakness in the Template box; G19 and G58 explain why
  everyone is ticked.
- **The repair (an idea):** Set the box back to '-- Select Saved List --' whenever the ticks no
  longer come from that list. Without a workbook, answer Load with 'Load the Excel file first'.
- **Where in the code:** ui/tab_recipients.py:58-66, 130-171 (with no rows Load ticks nobody and
  gives no message, 143-155), 262-298 and 322-325 (new rows and New Session never touch the box)
- **Found as:** state-11

#### G183 — Ticks and column choices made while a slow Refresh is still reading are thrown away when it ends

- **What happens:** While Refresh or a profile is still reading a workbook, the column boxes, the
  ticks and the saved lists can be used, but whatever is chosen then is undone when the read ends:
  everyone is ticked and the columns go back. It needs a read lasting some seconds, such as a very
  large list or a slow server.
- **When:** 1. Click Refresh on a slow workbook. 2. While 'Loading ...' shows, tick two clients by
  hand and change CC. 3. Wait for the read to end.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Own scripts, with the read slowed to 1.2 seconds. During the read, the
  column boxes and the Recipients table could be used. 2 of 8 ticked and CC 'Partner' became 8 of 8
  and CC 'None' when the read ended, with only 'Refreshed - 8 rows reloaded from file'. A saved list
  of 3 loaded during a profile's read became 8 of 8. Controls: the same choices made after the read
  stayed, and a CC column chosen before the click was kept.
- **Nearest known:** None. G19 and Change 2 cover ticks made before the click on Refresh, not
  choices made while the list is being read.
- **The repair (an idea):** While a workbook is being read, grey out the column boxes and the
  Recipients tab with the note 'The list is being read...', or take the ticks and column choices as
  they stand at the end of the read.
- **Where in the code:** ui/tab_excel.py:426-432 (only Browse, Refresh, Validate, Apply and
  Worksheet are switched off), 694-705 (the columns are remembered at the click), 473-489;
  ui/main_window.py:331-344; ui/tab_recipients.py:292-296
- **Found as:** state-12

#### G184 — After another client folder is chosen, the Attachments tab still shows the previous one in two places

- **What happens:** After another client folder is chosen, the Test Matching box keeps showing the
  file found in the previous folder until Test is clicked again, and after a profile the hover text
  of the Folder box still names the earlier folder. The folder really in use is the one written in
  the box, so this misleads only on screen.
- **When:** (a) Test an identifier, then Browse to another folder. (b) Choose October's folder with
  Browse, load a profile that names November's folder, rest the mouse on the Folder box.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Own script. After testing 502 in October's folder and choosing
  November's, the Test Matching box still listed 502_oct.pdf, also after a Rescan; clicking Test
  again gave 'No files match'. After a profile naming November's folder, the box showed November
  while its hover text said October. After a restore the hover text was only the general help. The
  folder in use was the one written in the box.
- **Nearest known:** None for a change of folder. G119 covers the Test Matching box only after New
  Session; G97 is the opposite case, where the Folder box names a folder that is not in use.
- **The repair (an idea):** Empty the Test Matching list whenever the folder changes or is read
  again, and set the hover text wherever the Folder box is filled.
- **Where in the code:** ui/tab_attachments.py:266-267 (Browse sets the hover text) against 546 (a
  restore or a profile does not); 236, 302-315 and 375-390 (the test list changes only when Test is
  used)
- **Found as:** state-13

#### G185 — Right-click, 'Copy Selected Emails' copies every ticked client, not the rows that are highlighted

- **What happens:** On the Recipients tab, 'Copy Selected Emails' copies the addresses of all ticked
  clients, not of the rows highlighted by clicking. 'Selected' means 'ticked' throughout that tab,
  so it is a confusing name rather than a fault, and clients would see each other's addresses only
  if someone pasted the whole list unread into an ordinary email.
- **When:** 1. Load a list (all ticked). 2. Highlight two rows. 3. Right-click > Copy Selected
  Emails, then paste somewhere.
- **How serious, how often:** LOW · rarely · friction, not a defect.
- **How it was confirmed:** Own script, with simulated mouse clicks and a right-click event, and a
  picture. Rows 2 and 5 highlighted, all ten ticked: the menu's 'Copy Selected Emails' put all ten
  addresses on the clipboard. With only clients 1 and 10 ticked and rows 2 and 5 highlighted, it
  copied 1 and 10. The line under the table reads '10 of 10 selected'.
- **Nearest known:** None. G82 is the same command closing the app after the list has become
  shorter; audit F13 only names the command.
- **The repair (an idea):** Name it 'Copy addresses of the 10 ticked clients', and add 'Copy
  addresses of the highlighted rows' and 'Tick the highlighted rows'.
- **Where in the code:** ui/components/recipient_list.py:86 (whole rows can be highlighted), 315-333
  (menu), 345-359 (copies the ticked rows), 302-313 ('N of M selected')
- **Found as:** state-15

#### G186 — Switching Bold, Italic or Underline off straight after a word takes it away from that word

- **What happens:** When Bold, Italic or Underline is switched on or off straight after a word, that
  word changes as well, so typing '20 November' in bold and switching bold off leaves only '20'
  bold. It shows on screen at once, and it does not happen if a space is typed first or the words
  are selected before clicking.
- **When:** Compose tab, in the body: type 'Pay by ', click B, type '20 November', click B, type '
  without fail'.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Own script, with simulated typing, button clicks and Ctrl+B, I and U,
  and a picture. 'Pay by ', B, '20 November', B, ' without fail' left only '20' bold; Italic and
  Underline did the same. Bold switched on straight after 'Pay by' made 'by' bold too. Controls:
  with a space typed before switching off, or with the words selected first, the result was right.
- **Nearest known:** None for this effect. G51 notes in passing that with nothing selected the
  buttons act on the word the cursor is in, but only for what that does to a {variable}.
- **The repair (an idea):** With nothing selected, let the buttons change only what is typed next,
  as Word does at the end of a word.
- **Where in the code:** ui/components/rich_text_editor.py:357-363 (with nothing selected the change
  is applied to the word at the cursor), 318-339
- **Found as:** state-16

#### G187 — If Outlook stops answering in the middle of a run, the Send tab stands still without saying so

- **What happens:** If Outlook stops answering in the middle of one email, the Send tab stays at
  'Sending to ... (4/10)' without any hint to look at Outlook, and Cancel waits as well; when
  Outlook answers again everything carries on correctly. This was shown only with a pretend Outlook,
  so whether the real one hangs like this, and for how long, is not known.
- **When:** Start a run; Outlook stops answering inside one email; wait; click Cancel.
- **How serious, how often:** LOW · only when something else fails · friction, not a defect.
- **How it was confirmed:** Own script, with a pretend Outlook that does not answer inside email 4
  of 10. Five seconds later the status and Progress lines had not changed. After Cancel the tab
  still read 'Sending to c4@example.com (4/10)...', with 'Cancelling - finishing the email currently
  being sent...' as the last line. The window stayed usable. When Outlook answered again: 4 sent,
  the run cancelled correctly, Resume offered. The sending code sets no time limit. Not seen with
  real Outlook.
- **Nearest known:** None. G141 covers only connecting to Outlook, G124 only Refresh and the online
  check. The Brief (Section 6) lists 'Outlook stuck mid-batch' as handled, which holds only when
  Outlook answers with an error.
- **The repair (an idea):** After about 30 seconds on one email show 'Outlook has not answered for
  30 seconds. Look at the Outlook window; it may be waiting for you.'
- **Where in the code:** core/outlook_sender.py:303-364 (no time limit), 478-489 (Cancel is looked
  at only between emails); ui/tab_send.py:653-665, 698-701
- **Found as:** state-17

#### G188 — The delay between emails goes back to 1 second at every start

- **What happens:** The delay between emails starts at 1 second every time the app is opened, and no
  session, profile or preference keeps another choice, although the box's own hover text recommends
  2 to 5 seconds. Nothing goes wrong by itself; staff who want a longer pause have to set it each
  time.
- **When:** Set the delay to 5 seconds, close the app, start it again with Restore = Yes, open the
  Send tab.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script. Set to 5 seconds, closed, started again with Yes to the
  restore question: '1 seconds'. Loading a profile saved while it stood at 5 also gave 1. Neither
  the session, the profile nor the preferences file holds the delay. 'Recommended: 2-5 seconds' is
  hover text, seen only when the mouse rests on the box.
- **Nearest known:** None as a gap. Rule R30, which the Brief keeps as it is, holds the default of 1
  second. That the choice is not saved stands only in the fact sheets (Send tab 4.11; Saved data
  6.3).
- **The repair (an idea):** Remember the last delay with the other preferences, together with the
  Send from account of Change 8, and start at a value inside the recommended range.
- **Where in the code:** ui/tab_send.py:224-232; config.py:44 (1.5 seconds, cut down to 1);
  ui/main_window.py:490-507 and 704-730 (neither the session nor the profile holds it)
- **Found as:** state-18

#### G189 — Save Profile and Load Profile do not remember where the profiles are kept

- **What happens:** Unlike the app's other file windows, Save Profile, Load Profile and Export Blank
  Template remember no folder, and Save Profile always suggests 'email_profile.json', whichever
  profile was used last. Which folder opens on an office PC is not known; it depends on where the
  desktop shortcut starts the program.
- **When:** Profile > Save Profile and Profile > Load Profile after a fresh start; compare with
  Browse on the Excel tab.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script, which noted what the app hands to the file windows. Save
  Profile: 'email_profile.json' with no folder, again after a profile had just been saved as
  gst.json elsewhere and loaded. Load Profile: nothing. Export Blank Template: a bare file name.
  Select Excel File: the folder used last. Which folder Windows then opens was not seen.
- **Nearest known:** None as a gap. Only the fact sheets note it, as a plain fact (Saved data 4.5
  and 7; Driving the window, 2.2).
- **The repair (an idea):** Remember the last profile folder, as the other windows do, and suggest
  the name of the profile loaded last instead of the same name for everyone.
- **Where in the code:** ui/main_window.py:738-743 and 778-782 (no remember_key);
  ui/components/dialogs.py:107-114, 232-239 (the starting place is then just the bare file name);
  ui/tab_excel.py:895-900 (Export Blank Template has the same fault)
- **Found as:** state-19

#### G190 — The last question before sending names only the number, not the mailbox, the subject or the clients without files

- **What happens:** The last question before sending gives only the number of emails, not the
  mailbox, the subject, the list or the clients without files. The mailbox and the count of clients
  without files do stand on the same tab, while the subject, the list's name and a wrong address do
  not; the delay also starts at 1 second although its own hint recommends 2 to 5.
- **When:** 1. Prepare a campaign with two mailboxes in 'Send from', one address without @ and two
  clients without files. 2. Click Start Sending and read the question. 3. Point at the 'Delay
  between emails' box.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script: two mailboxes, one wrong address, two clients without files.
  The whole question was 'Are you sure you want to send 60 emails?'. The Send tab itself shows the
  mailbox and '2 recipient(s) have no attachments', but not the subject, the list or the wrong
  address. The delay box shows '1 seconds' and its hint says 'Recommended: 2-5 seconds.'. Rated LOW:
  it is a missing last check, not wrong behaviour.
- **Nearest known:** None as a fault. The wording is still open in BUILD_PLAN 1.1, question 9 (the
  word sheet). G7 / Change 8 cover the choice of mailbox and Change 7 the wrong addresses. The fact
  sheet 'Send tab' records the question and the delay hint (2.6) without pointing out the
  contradiction.
- **The repair (an idea):** Show the facts to check: 'Send 60 emails from accounts@...? List:
  Clients Nov 2026.xlsx. First subject: GSTR-3B for November 2026 - Bina Traders. 2 clients have no
  files of their own.' with the buttons 'Send 60 emails' and 'Go back'. Put it on the word sheet of
  1.1. Start the delay at 2 seconds, or change the hint.
- **Where in the code:** ui/tab_send.py:588-600 (the question), 224-233 with config.py:44 (the delay
  and its hint); compare 539-548, where the test-email question does show To and Subject
- **Found as:** everyday-06

#### G191 — Files listed in Preview cannot be opened to check that they are the right ones

- **What happens:** Files listed in Preview or on the Attachments tab cannot be opened from the app:
  a double-click does nothing, and Preview has no right-click menu. The only short cut is on tab 3,
  one client at a time: type the client's code under Test Matching, right-click the file and choose
  'Open File Location'.
- **When:** 1. Open 5. Preview on any client with files. 2. Double-click, then right-click a file.
  3. Do the same in the Test Matching list on tab 3.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script, with every way of starting a program replaced by a
  note-taker. In Preview a double-click, the Enter key and a right-click opened nothing and gave no
  menu. Under Test Matching and in the Static Files list a double-click opened nothing, and the menu
  held only Open File Location, Copy Path and Remove. For a matched file, Open File Location would
  have started Windows Explorer on that very file. Rated LOW: a convenience, with a way round.
- **Nearest known:** None as a fault. The audit lists the unused double-click signal only as dead
  code, and G123 is about 'Open File Location' for files sent to everyone.
- **The repair (an idea):** Open the file in its usual program on a double-click, and with 'Open' in
  a right-click menu, in Preview and in both lists on the Attachments tab. Take care that a file
  left open cannot block that client's email (rule R27), for example by opening a temporary copy.
- **Where in the code:** ui/tab_preview.py:170-171 and 400-410 (a plain list, the location only as a
  hint when pointed at); ui/components/file_list.py:34, 89, 219-223 (the double-click is noticed and
  passed on, but nothing listens), 169-198 (menu without 'Open')
- **Found as:** everyday-07

#### G192 — Ctrl+S on the letter does not save the letter, and nothing shows that the template is out of date

- **What happens:** Ctrl+S saves the session, not the template: the changed letter comes back at the
  next start, but the template keeps its old text and nothing on the Compose tab shows the
  difference. Load then replaces the changed letter with the old one without asking, and Ctrl+Z
  cannot undo it.
- **When:** 1. Compose tab: save a letter as a template. 2. Change the subject and press Ctrl+S. 3.
  Look at the message and at the saved template. 4. Type a new letter and click Load while the
  template is chosen.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script: saved a template for October, changed subject and body to
  November, pressed Ctrl+S. The bottom line said 'Session saved', the template file still held
  October, and nothing on the tab had changed except the letter. The saved session did hold the
  November subject. Load then put October back without a question, and Ctrl+Z brought back neither
  subject nor body. Rated LOW, as G127 is for the same loss.
- **Nearest known:** None for Ctrl+S. G127 covers Load wiping the letter only while '-- New Template
  --' is shown, and G91 is the opposite slip (Save writes into the wrong template). README and
  QUICKSTART do list Ctrl+S as 'Save session'.
- **The repair (an idea):** While the Compose tab is open, let Ctrl+S save the letter into its
  template as well (asking for a name the first time) and say so. Show 'changed, not saved' beside
  the drop-down, and ask before Load replaces a changed letter. Build it with the repair of G91 and
  G127.
- **Where in the code:** ui/main_window.py:98-101 and 641-647 (Ctrl+S saves only the session);
  ui/tab_compose.py:193-207 (Load replaces at once), 209-225 (only the Save button writes the
  template)
- **Found as:** everyday-08

#### G193 — In a small window, or on a 1080p screen at 150%, the column boxes on the Excel tab lie over each other

- **What happens:** At the size the app first opens with, the column boxes on the Excel tab overlap
  by only 3 to 4 dots, and everything can still be read. On a 1080p screen set to 150% they cover
  almost half of each other, and on the Send tab the red warning line and the words on View List,
  Copy Log and Clear are cut away; maximised at 100% or 125% nothing overlaps, so it depends on the
  office's display scale, which is still to be checked.
- **When:** Open the app at its own starting size (1100x750) and look at the left side of the Excel
  tab. Then make the window smaller, or use a 1080p screen at 150%.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Own script, in two drawing styles and with the letter size of a normal
  Windows screen. At 1100x750 the tab gets 644 dots of height and needs 701, and the boxes overlap
  by 3 to 4 dots. 1080p at 150%, maximised: 16 to 17 of 38 dots; smallest window: 21. Maximised at
  125% or 100%: no overlap. The app remembers its last window size, so the opening size applies only
  until someone changes it. Measured in a hidden window, not on a real screen. Rated LOW like G135;
  on a PC set to 150% it would be MEDIUM.
- **Nearest known:** Extends G135, which covers only the Progress list on the Send tab. The Brief
  (Section 7) and office-PC check 12 ask whether the window fits at 150% scale, but do not mention
  boxes lying over each other.
- **The repair (an idea):** Put the contents of each tab in an area that scrolls when there is too
  little room, or do not let the window become smaller than the tabs need. Reduce the paddings and
  open the app a little taller. Do it together with G135.
- **Where in the code:** ui/tab_excel.py:212-360 (the left box cannot scroll);
  ui/main_window.py:69-70 with config.py:91-94 (the opening and smallest sizes are below what the
  tabs need); resources/style.qss:45-52, 64-70, 139-145 (wide paddings)
- **Found as:** everyday-09

#### G194 — The app does not tell a once-a-month user what to do first or next

- **What happens:** The app gives little help to someone who opens it once a month: the first screen
  says only 'Ready', Help holds only About, no button stands out, and for a folder that holds only
  sub-folders it says 'Found 0 files. Use 'Rescan' to refresh' without pointing to the 'Include
  subfolders' box just above. The way through is shown, though: the tabs are numbered 1 to 6 with
  Next buttons, most finished steps get a tick, and the bottom line says what each tab is for once
  you change tabs.
- **When:** 1. Open the app with nothing loaded and go through the six tabs. 2. Open the Help menu.
  3. Choose a client folder that contains only sub-folders and follow the line shown there.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script. First screen: 'Ready' and 'No file selected' beside Browse.
  Help holds only About; none of the 55 buttons has the blue look and 31 have no hint. A folder with
  60 client sub-folders gave 'Found 0 files (0 B). Use 'Rescan' to refresh.', and the same again
  after Rescan; ticking Include subfolders and then Rescan found all 60. Also seen: every tab except
  the sixth has a Next button, and the bottom line explains each tab once you change tabs.
  QUICKSTART does name 'Scan Folder' and 'Deselect All', which do not exist.
- **Nearest known:** Partly. G17 (the sub-folder tick works only after Rescan) and audit 7.9 / Q15
  (correcting the guides is already approved). The missing guidance and the misleading 'Found 0
  files' line are in neither list; the audit notes the unused main-button look only as dead code.
- **The repair (an idea):** Put one sentence on each empty tab that names the next step and its
  button. Give one button per tab the blue look (Browse..., Next, Start Sending). Add Help > 'How to
  send a campaign' with the six steps. When a folder has no files but has sub-folders, say so and
  offer to include them.
- **Where in the code:** ui/main_window.py:239-243 (only 'Ready' at the start), 426-437 (the hints
  appear only when you change tabs), 155-160 (Help); ui/tab_send.py:457-458;
  ui/tab_attachments.py:307-309 (the Rescan hint, also for 0 files); resources/style.qss:87-94 (a
  blue look for the main button is ready, but no button uses it); QUICKSTART.md:32, 37
- **Found as:** everyday-10

#### G195 — Preview has two look-alike pairs of Previous / Next buttons and lists clients only by email address

- **What happens:** Preview has two look-alike pairs of buttons: the upper Previous / Next change
  the client, the lower ones change the tab, so the lower Next jumps to the Send tab. Names or codes
  can be shown through 'Display as', but that choice is forgotten when the app closes, and typing a
  name or code finds nobody because every line starts with a number.
- **When:** 1. Open 5. Preview with 60 clients. 2. Press 'Next >' at the bottom right to see the
  next client. 3. Go back, click the drop-down and type the first letters of a client's name. 4.
  Choose 'Name (Email)', close and reopen the app.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script, two starts. The upper Next went to client 2 of 60; the lower
  Next went to '6. Send' while Preview stayed at client 2. Only the lower pair has hints. Typing a
  name or a code in the list, in all three display forms, left the first client chosen, while typing
  the number 17 worked. After a restart 'Display as' was 'Email only' again.
- **Nearest known:** None. The audit (Section 10) and the fact sheet 'Other tabs' (5.2) describe the
  buttons and the list as facts; G133 is about the arrow keys.
- **The repair (an idea):** Call the upper buttons 'Previous client' and 'Next client', and the
  lower ones 'Back to Recipients' and 'Go to Send'. List clients by code and name with the address
  behind, let staff type part of a name or code to find one, and remember 'Display as'.
- **Where in the code:** ui/tab_preview.py:64-75 (upper pair), 192-196 with
  ui/components/tab_navigation.py:36-48 (lower pair); ui/tab_preview.py:90-96 (address only is the
  starting choice, not remembered), 304-309 (every line starts with a number)
- **Found as:** everyday-11

#### G196 — One thing has three names, and some failed emails are explained in code numbers

- **What happens:** Each client's own files are called 'Dynamic' at the tick box and in the bottom
  line, 'Variable' in the heading and 'matched' in Preview. Several failures are explained in plain
  words (a file that cannot be attached, a blank address, a security prompt, Outlook not answering),
  but other refusals by Outlook appear as a row of code numbers with Outlook's own sentence in the
  middle.
- **When:** 1. Read tab 3 from top to bottom, then the attachment line in Preview. 2. Write a letter
  without fields and read the small line below it. 3. Let one email fail with an Outlook error and
  read the red line.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own scripts, with a picture of a failed line. Of six typical Outlook
  refusals two came out in plain words (security prompt, Outlook not answering) and four as rows of
  numbers. A blank address and a file that cannot be attached also get plain words. The Outlook
  texts are examples of its usual wording; real Outlook was not used.
- **Nearest known:** None. The Brief (Section 7) keeps the words Identifier and Static / Variable
  attachments, so only 'Dynamic' and 'matched' are stray. The fact sheets state which send errors
  are put into plain words, as a fact and not as a fault; G130 is the same fault for workbooks.
- **The repair (an idea):** Use one name everywhere, at the least 'Variable' instead of 'Dynamic'
  and 'matched', better 'Files for everyone' and 'Each client's own files'. Reword the programmer
  lines. Take the plain sentence out of Outlook's error ('Outlook does not recognise this address')
  and keep the numbers for the log file.
- **Where in the code:** ui/tab_attachments.py:77, 85, 98, 120, 123-126; ui/tab_preview.py:405,
  417-426; ui/main_window.py:428-437; ui/tab_compose.py:342-354; core/outlook_sender.py:20-38 (only
  four kinds of Outlook errors are put into plain words)
- **Found as:** everyday-12

#### G197 — Hard to read: small grey explanations, a cut-off 'View List' button, pale text in the dark theme

- **What happens:** The explanations on tabs 1 to 3 are printed at three quarters of the normal
  size, mostly in pale grey, and 'View List' loses a sliver of its first and last letter but can
  still be read. In the dark theme, letter text that carries its own black or dark blue colour (as
  some signatures do) is hard to read or almost invisible in Compose and Preview, and the red
  'Failed' lines are weak too; text without a colour of its own shows normally.
- **When:** 1. Look at the small lines on tabs 1 to 3 and at the 'View List' button on tab 3. 2.
  View > Theme > Dark. 3. Put black and dark blue text in the letter; look at Compose, at Preview,
  and at a failed line on the Send tab.
- **How serious, how often:** LOW · now and then · friction, not a defect.
- **How it was confirmed:** Own script in both themes, with pictures. Small lines 10 dots high
  against 13, grey on white 3.9 to 1. 'View List' has 46 dots of room for 50. Dark theme: black
  letter text 1.9 to 1, dark blue 1.1 to 1, red 'Failed' lines 2.4 to 1, brown note 3.0 to 1 (4.5 to
  1 is the usual lower limit). Word-like text without a colour of its own came out at 8.4 to 1. The
  coloured letter was written by hand; no real paste from Word.
- **Nearest known:** None for these places. G134 covers the Subject line in Preview and the pop-up
  list in the dark theme; G117 covers the drop-down arrows, the size box and the title of the open
  tab.
- **The repair (an idea):** Print the explanations at normal or nearly normal size in a darker grey.
  Let 'View List' be as wide as its text. Show the letter and the preview on white in both themes,
  as the client will see them. Give the Progress list its own set of colours for the dark theme.
- **Where in the code:** ui/tab_excel.py:223, 320; ui/tab_compose.py:165, 346-354;
  ui/tab_attachments.py:105, 127 (10 px print); ui/tab_attachments.py:209-210 and
  ui/tab_send.py:290-291 (button fixed at 80 px); ui/components/progress_log.py:132-180 and
  ui/tab_send.py:270 (colours chosen for a white background); resources/style_dark.qss:124-132 (dark
  background for the letter)
- **Found as:** everyday-13

#### G198 — Bold, Italic and Underline do not show whether they are switched on

- **What happens:** The Bold, Italic and Underline buttons look the same whether they are on or off,
  in both themes, so you can tell only from the text itself. The tick boxes are a smaller matter:
  ticked is a solid blue square without a tick mark, unticked is empty, and the two are easy to tell
  apart.
- **When:** 1. Compose tab: select some text and click B, I and U. 2. Compare the buttons before and
  after. 3. On tab 3 compare 'Enable Static Attachments' ticked with 'Include subfolders' unticked.
- **How serious, how often:** LOW · now and then · a defect.
- **How it was confirmed:** Own script, both themes and two drawing styles (off above, on below).
  With all three switched on and the text bold, italic and underlined, the buttons showed no 'on'
  look; B and U only became 3 to 4 dots narrower. Without the app's own look the same buttons turn
  grey when on, so the app's style sheet causes it. A ticked box is one solid blue square, an
  unticked one empty and white.
- **Nearest known:** None. G126 is about the list buttons and G117 about drop-downs and the size
  box.
- **The repair (an idea):** Add a look for 'switched on' (darker background or blue frame) for the
  toolbar buttons in both style sheets, and a tick mark for ticked boxes.
- **Where in the code:** resources/style.qss:323-337 and resources/style_dark.qss:344-359 (a look
  for 'pointed at' and 'pressed', none for 'switched on'); ui/components/rich_text_editor.py:134-162
  and 280-288 (the buttons do know their state); resources/style.qss:196-206 and
  resources/style_dark.qss:209-219 (ticked box without a tick mark)
- **Found as:** everyday-14

---

## 7. Found later the same day: G199 to G204

On 26-12-2026 Codex checked the plan of 0.1. While its points were tried on version 1.8.0 (plan, Section
16.3), six more faults of the app came to light: 2 MEDIUM, 4 LOW. The form is that of Section 6. They come on
top of the counts in Sections 1 and 2.4. Nothing about them is decided, except that Change 1 (h) covers G201
already. None is repaired in 0.1.

| No. | What goes wrong | How serious | How often | Where it could be repaired | Its check in 0.1 |
|---|---|---|---|---|---|
| G199 | A profile can be replaced without a question when its name is typed without `.json` | LOW | rarely | Everyday use (suggested), with G189 | none (plan, 10.14) |
| G200 | When Refresh beside "Send from" brings no mailbox, the app goes on with the mailbox used before, or with the first one | MEDIUM | only when something else fails | Change 8 | `test_no_mailbox_found` |
| G201 | Nothing says that the clients of one run got two versions of the letter | LOW | now and then | 1.3 (Change 1 (h), decided) | `test_letter_changed_after_start` |
| G202 | A faulty profile file is taken over by half, although the app says that it could not be loaded | MEDIUM | rarely | Change 4 | `test_profile_that_breaks_off_leaves_half_of_itself` |
| G203 | Validate Emails names a wrong Excel row when the headings are not in row 1, or an empty row stands above | LOW | now and then | Reading the list, near Change 11 | `test_validate_emails_names_the_wrong_excel_row` |
| G204 | Test Matching keeps the file of the client tested before when nothing is typed | LOW | now and then | Right files (suggested), with G119 and G184 | none (plan, 10.14) |

#### G199 — A profile can be replaced without a question when its name is typed without `.json`

- **What happens:** The app puts `.json` behind the name only after the save window has closed. If the window
  hands back `campaign`, it had nothing to ask about, and an existing `campaign.json` is then replaced without a
  word; the box says "Profile Saved".
- **When:** 1. A profile `campaign.json` exists. 2. Profile › Save Profile, type `campaign`, Save.
- **How serious, how often:** LOW · rarely · a defect.
- **How it was confirmed:** Own script, with the save window played by the script: the old profile was gone, no
  question came. Whether Windows' own save window hands back a name without its ending was not tried.
- **Nearest known:** G109 and G189 are other faults of the same place.
- **The repair (an idea):** Add the ending first, look whether that file exists, and then ask.
- **Where in the code:** ui/main_window.py:738-755; ui/components/dialogs.py:237
- **Found as:** on the way, while point 1-3 was tried

#### G200 — When Refresh beside "Send from" brings no mailbox, the app goes on with the mailbox used before

- **What happens:** If Outlook does not answer the Refresh, or the mailbox is gone, the box says `No accounts
  found`. Yet Send Test Email First and Start Sending go on: with the mailbox used before, or with the first one
  if none was used yet. No line on the screen says so, and the record of the run names no mailbox.
- **When:** 1. Two mailboxes, the second chosen. 2. Refresh beside "Send from" while Outlook does not answer.
  3. Outlook answers again; Start Sending.
- **How serious, how often:** MEDIUM · only when something else fails · a defect.
- **How it was confirmed:** Own script, pretend Outlook: the question of the test email named the first mailbox,
  and all eight emails left from it. The only trace was `Error loading accounts: …` in the app's log. The same
  happened with a single mailbox that was gone. The coder read the lines in the code as well.
- **Nearest known:** G7, G103 and G104 (the wrong mailbox by another way). Contract C24 forbids the result, but
  Change 8 does not name this way into it.
- **The repair (an idea):** Forget the chosen mailbox together with the old list, and leave Start off until one is
  chosen.
- **Where in the code:** core/outlook_sender.py:161, 177-182, 310-317; ui/tab_send.py:412-434, 527-537, 602-612
- **Found as:** Codex, point 2-14, made wider

#### G201 — Nothing says that the clients of one run got two versions of the letter

- **What happens:** After a stopped run, or a run with failures, somebody corrects the subject, the letter or the
  files. Resume Previous or Retry Failed then sends the corrected email to the clients who are left, while the
  first ones had the old one, and nothing on the screen says so.
- **When:** 1. Cancel after a few emails. 2. Correct the letter. 3. Resume Previous.
- **How serious, how often:** LOW · now and then · a defect. Nobody gets a wrong email.
- **How it was confirmed:** Own script, by Resume and by Retry: no box and no line in the progress list speaks of
  the change.
- **Nearest known:** Decided already as Change 1 (h), Q24 and contract C31, and planned for 1.3; it had no number.
- **The repair (an idea):** That of 1.3: the question before Resume or Retry says that the email is another one now.
- **Where in the code:** ui/tab_send.py:677-696, 779-797
- **Found as:** Codex, points 2-11 and 2-12

#### G202 — A faulty profile file is taken over by half, although the app says that it could not be loaded

- **What happens:** When one part of a profile file is faulty, for example after a change by hand, the app says
  `Could not load profile`, but the parts before the fault are already in place. With the attachments part emptied,
  the new list and its letter are there, together with the previous campaign's file for everyone and its client
  folder. Whoever opens the Send tab and clicks Start sends the old notice to the new clients.
- **When:** 1. A campaign is on the screen. 2. Load Profile with a file whose part `attachments` holds `null`.
- **How serious, how often:** MEDIUM · rarely (the app itself never writes such a file) · a defect.
- **How it was confirmed:** Own script, eight faulty values tried; `null` for `attachments`, `static_attachments`,
  `compose` or `enable_static` stops the loading half-way. The coder read the lines in the code as well.
- **Nearest known:** G22 and G77 (a profile that loads, but leaves old things in place).
- **The repair (an idea):** Look at every part of the profile before anything is changed.
- **Where in the code:** ui/main_window.py:820-822, 834-897
- **Found as:** Codex, point 3-19

#### G203 — Validate Emails names a wrong Excel row

- **What happens:** The box counts the rows of the loaded list, plus 2, not the rows of the sheet. When the headings
  stand below row 1, or an empty row stands among the clients, it names a wrong row. The faulty address stands
  beside the number, so it can be noticed.
- **When:** 1. Headings in row 3, an empty row 5, a client with a wrong address in row 6. 2. Apply with row 3.
  3. Validate Emails.
- **How serious, how often:** LOW · now and then (some of the office's lists have their headings below row 1) · a
  defect.
- **How it was confirmed:** Own script: the client in Excel's row 6 was called `Row 3`, the row of the headings.
- **Nearest known:** The audit mentions it (Section 7.7) without a number.
- **The repair (an idea):** Note the number each row has in the sheet, and say that one.
- **Where in the code:** core/excel_handler.py:166-179, 419-431
- **Found as:** Codex, point 3-18

#### G204 — Test Matching keeps the file of the client tested before when nothing is typed

- **What happens:** A click on Test (or Enter) with an empty box changes only the title, to "Enter an identifier to
  test". The file found for the code tested before stays in the list, with "1 file" beside it.
- **When:** 1. Test 201. 2. Empty the box and click Test.
- **How serious, how often:** LOW · now and then · a defect, on the screen only: no email changes.
- **How it was confirmed:** Own script; read in the code by the coder.
- **Nearest known:** G119 (after New Session) and G184 (after another folder).
- **The repair (an idea):** Empty the list together with the title.
- **Where in the code:** ui/tab_attachments.py:377-380
- **Found as:** on the way, while point 3-22 was tried

---

## 8. G71 can happen without another fault (27-12-2026)

G71 of the bug hunt: a save of the progress that fails is only written into the app's log; sending goes on,
and Resume later sends the same emails again. Its line there says "only when something else fails". A
checker of the safety net's part A has seen it with nothing else wrong. The app's own code saved the
progress file again and again, in a made-up data folder on the author's PC:

| Between two saves | Saves | Refused by Windows |
|---|---|---|
| no pause (three trials) | 26,606 · 37,380 · 35,870 | 3 · 5 · none |
| 2 or 10 milliseconds | 37,640 | none |

Windows said "access denied" (`WinError 5`) at the moment in which the finished new file was to take the
place of the old one (`utils/file_utils.py:29`). In one of 11,089 runs of eight emails it was the last save:
all eight had gone, and the file still said `in_progress`.

**What it means.** On this PC it is very rare: in a real run at least a second lies between two emails, and
only the last two saves of a run follow each other without a pause. How often it happens in the shared
folder on the office's server nobody has tried. The plan of 1.3 takes it into account (plan of 0.1, Section
15): a second try after a moment would probably cure most of it.

---

## 9. Found while the checks were written: G205 to G209 (28-12-2026)

While the test writers wrote the checks of 0.1, five more faults of version 1.8.0 came to light: 1 MEDIUM, 4 LOW. Their full
entries, in the form of Section 6, stand in `Phase 0.1 test disputes.md`, under the part named here. They come on top of the
counts in Sections 1 and 2.4. Nothing about them is decided, and none is repaired in 0.1.

| No. | What goes wrong | How serious | How often | Where it could be repaired | Its check in 0.1 | Full entry |
|---|---|---|---|---|---|---|
| G205 | A mailbox for which Outlook gives no address can be chosen in "Send from", but every email goes from another one, and nothing says so | MEDIUM | rarely | Change 8 | `test_mailbox_without_an_address_is_passed_over` | Part B, the send flow |
| G206 | A run can be started while a test email is still going out; when that one ends, the status line says "Ready" in the middle of the run | LOW | rarely | 1.1, question 2 (the other half of G40) | `test_run_begun_during_a_test_email` | Part B, the send flow |
| G207 | After a client folder without files the next list is not counted: the red line that somebody has no file does not come, or that of the list before stays | LOW | rarely | Right files (suggested), with G16, G118 and G184 | `test_list_after_a_folder_without_files_is_not_counted` | Part D, matching |
| G208 | With the client files switched off, Rescan and Generate Report can be clicked again after every reading of the folder | LOW | now and then | Right files (suggested), with G119 | none (plan, 10.14) | Part D, matching |
| G209 | A save while Outlook is not connected empties the mailbox in the saved session; no harm today, because nobody reads it (G7) | LOW | now and then | Change 8 | `test_save_without_outlook_forgets_the_mailbox` | Part D, the saved state |

**Known faults that were seen by running them for the first time, or by a way nobody had named:** G82 by a row number below 0 in
a session file that was damaged or changed by hand (then the last client gets the email twice, so "sending is safe" does not
hold there; found by Codex), G53 (a window closed before
the restored list has been read), G59 with AND, G65 by Retry Failed and by Send Test Email First, G14 by one look in Preview
or Test Matching, G63 with a folder from a profile, G97 with a folder closed to this person, and G69 when Windows does not
tell a file's size. Each has a check, or is part of one; the words stand in the same disputes file.
