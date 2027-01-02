# Phase 1.1 — Codex's check of the plan (02-01-2027)

> Word for word, as Codex gave it. It read a clean copy of the project, read-only, on GPT-6.3-Astra at Ultra. Its line numbers are those of the draft (commit 5589c47). What became of each point stands in the plan, Section 15.

---

**I would not pass this draft to the test writer yet.** I found eight blocking points, including ways to lose a failed client, send an email twice and restore the wrong campaign.

I changed no files. Python 3.14 ran, but pytest could not create its temporary directory. I used in-memory probes with the existing code, PyQt5 and stand-in senders to check several doubtful points. No real Outlook was involved.

Line numbers below refer to the supplied copy. **Plan** means `.build-docs/Phase 1.1 Plan - Safe buttons.md` and **Brief** means `.build-docs/REBUILD_BRIEF_advanced_email_tool.md`.

## Blocking points

1. **[BLOCKING] §§5, 8.8, 9, 10.4 — Save Session can replace the campaign being sent.**

   Start campaign A. After two emails, change the letter, attachments and ticks, as Q27 permits. Press Ctrl+S. The app dies. Restore now brings back the edited campaign alongside A's unfinished record. Resume can send the wrong documents or leave clients out.

   **Evidence.** Plan lines 81, 312–321, 340, 431–432. `ui/main_window.py:98–101,324–329,490–507,641–647`. Only automatic saving is paused. I confirmed that the manual handler saves the edited state while sending.

   **Correction.** Protect the recovery session throughout the run, including manual saves and forced closing. Test Ctrl+S during a parked run, followed by a crash, restore and Resume.

2. **[BLOCKING] §§5 P51, 8.6, 8.8 — The 30-second exit can interrupt the recording of an email that Outlook has already sent.**

   Outlook accepts email three. The worker begins saving its success to a slow disk. The timeout expires. The person answers Yes to 13. An immediate exit can leave only two successes recorded. Resume sends the third email again. Outlook had already answered.

   **Evidence.** Plan lines 93, 253–257, 315–322, 473. `ui/tab_send.py:65–73`, `core/outlook_sender.py:485–509`, `data/checkpoint.py:139–165`. My probe received the progress signal while the checkpoint write was still held.

   **Correction.** Distinguish waiting for Outlook from recording its answer. Permit forced exit only while Outlook itself remains outstanding. Check again when answering 13 and before exiting. Test a delayed successful write and an Outlook answer arriving during the question. This leaves failed writes to 1.3.

3. **[BLOCKING] §§5 P58, 8.6, 8.8 — A folder reading that ends during a run can bring G78 back.**

   Asha's email fails. While the run continues, untick Asha and start a Rescan. Return to Send before the Rescan ends. The tab-entry rule protects the run, but P58 then rebuilds the tab when the reading ends. Today's finishing code looks for failures among the replacement emails. Asha can lose her Retry button and the warning before another list is opened.

   **Evidence.** Plan lines 100, 269–270, 289–290, 310, 448. `ui/tab_send.py:450–470,767–773`. The same loss through tab entry is demonstrated in `tests/test_safety_net_record_of_a_run.py:1465–1495`.

   **Correction.** Give the active-run rule precedence over P58, including after Cancel. Keep the run's emails and failed clients independently of the next selection. Repeat G78 with the reading ending while Send is in front.

4. **[BLOCKING] §§8.6–8.8, 10.4 — Retry can return for the wrong list after a Preview.**

   Rows 1 and 4 fail in A. Agree to leave A and open B. `clear_leftovers()` hides Retry, but the checkpoint manager still holds A's failed rows. Start a Preview of B. Restoring Retry from those rows can offer B's clients 1 and 4 for a real Retry. The proposed check starts a real run on B immediately, which replaces the evidence.

   **Evidence.** Plan lines 258–259, 285–288, 313–314, 438, 480. `ui/tab_send.py:767–780`, `data/checkpoint.py:81–86,219–230`.

   **Correction.** Explicitly discard the old list's in-memory Retry entitlement and failure addresses on an accepted replacement, while preserving the unfinished disk record. Check B's Preview, then another list change. Neither Retry nor a second warning about A should appear.

5. **[BLOCKING] §§8.6, 10.4 — Preview after a worker error can still count displayed emails as sent.**

   A real worker fails unexpectedly after two emails. Its error handler leaves the checkpoint manager active. A Preview that merely skips opening and closing a record still runs today's progress callback. Displaying row 2 records that row as sent. Resume then skips it.

   **Evidence.** Plan lines 281–288, 438–439. `ui/tab_send.py:65–73,803–816`, `data/checkpoint.py:114–118,131–135`. My in-memory probe reproduced this exact change from completed rows `[0, 1]` to `[0, 1, 2]`.

   **Correction.** Prohibit both checkpoint callbacks during Preview and suspend recording on a real worker error. Add real worker error → Preview → real Resume to the record-preservation checks.

6. **[BLOCKING] §§8.6, 8.8 — The letter visible in the HTML editor can differ from the letter sent.**

   Open View HTML, correct a client's private details in the editable source, leave it open and go to Send. Flushing the compose timer does not apply that edit. The underlying editor still supplies the earlier letter.

   **Evidence.** Plan lines 80, 276, 308–309, 418. `ui/components/rich_text_editor.py:397–414,432–448`, `ui/tab_compose.py:319–328,396–398`. `tests/test_breakit_0_1_client_mail.py:233–261` also shows why blindly applying an old source pane after a profile change is dangerous.

   **Correction.** Define what happens to unapplied HTML before any of the four clicks. The smallest safe rule is to prevent sending until the edit has been resolved. Check a corrected source left open and a profile replacement separately.

7. **[BLOCKING] §§5 P52, 8.1, 8.4, 8.6–8.8 — A worker's result is not proof that its thread has ended.**

   Folder A gives up and emits its result. The window handles it immediately and tries to start B. A can still be running, so today's guard can discard B. Replacing the worker or destroying the window after an unsuccessful two-second wait is also unsafe. The opposite interval matters too. A thread can have ended while the window still holds the old rows or files.

   **Evidence.** Plan lines 94, 190, 233–239, 257, 296–299, 317. `ui/tab_attachments.py:24–40,282–300`, `ui/tab_send.py:39–45,91–94`, `ui/tab_excel.py:398–424`. My Qt probe observed `isRunning()` true after receiving the custom `finished` signal.

   **Correction.** Specify actual thread termination separately from result delivery. Retain workers until termination, defer replacement or destruction if a wait expires, and keep the reading guard through window takeover. Test both intervals, including a send click after thread exit but before the queued result is handled.

8. **[BLOCKING] §§6, 10.3, 13 — The locked order cannot meet its own green gates.**

   Step 3 must pass the folder-window checks needing no Send button. `test_numbers_follow_the_reading` and the Preview refresh checks need no such click, but depend on the main-window connections introduced only at step 5. The final file gate also excludes the required new tests, changed helpers, practice window and renamed golden file.

   **Evidence.** Plan lines 114–125, 393, 398, 535–536, 550. `ui/main_window.py:289–305,439–445`, `ui/tab_send.py:457–461`.

   **Correction.** Assign every check needing live refresh of tabs 5 or 6 to step 5. Limit the file restriction in gate 6 to application files.

## Other corrections needed

9. **[should-fix] §§5 P54, 8.8, 9, 10.3 — The exception for switched-off client files contradicts Q30 and C31.**

   Start a Rescan, then switch client files off. The plan permits all four buttons to proceed during the reading. The Brief requires all four to wait. The proposed check also switches files off before trying Rescan, which disables that button.

   **Evidence.** Plan lines 96, 311, 337, 397. Brief lines 302–304, 574–578, 848. `ui/tab_attachments.py:435–442`, `tests/support/app_harness.py:1863–1884`.

   **Correction.** Remove P54's exception. Hold the Rescan first, switch files off, check the four refusals, then release and verify that only the common file goes.

10. **[should-fix] §§7.2, 8.5–8.8, 10.4 — Preview cancellation and closing can tell an untrue story.**

    Hold the third Display, click Cancel and release it. Three emails open, but only two opened before Cancel. Closing through the X involves no Cancel click at all. The existing cancellation line, the proposed closing line and the forced-exit log also describe sending during Preview. A fresh Preview cannot satisfy the closing check's requirement to Resume the remainder.

    **Evidence.** Plan lines 166, 171–176, 315–321, 440, 469. `ui/tab_send.py:653–665`, `core/outlook_sender.py:478–523`, `tests/support/fake_outlook.py:294–307`. The late third Display was confirmed in memory.

    **Correction.** Report the final opened count without attributing it to the instant of the click. Specify Preview variants for cancellation, waiting and forced exit. For a fresh Preview require no record and a subsequent real Start for everyone. For an existing real record require its original remainder.

11. **[should-fix] §§7.2, 8.2, 8.6 — Counting addresses can hide the warning about omitted clients.**

    Two clients are waiting. Only Chandra is ticked, and Chandra has two To addresses. Flattening the addresses produces two entries, suppressing Attention. Deduplicating addresses causes the opposite error for two clients sharing a mailbox. A failed row removed by Refresh also cannot be restored by following the instruction to tick it.

    **Evidence.** Plan lines 161–163, 204–208, 331, 410. `core/email_builder.py:220–223,315–332`, `tests/support/dummy_office.py:91–105`, `tests/test_safety_net_record_of_a_run.py:1266–1289`.

    **Correction.** Define one address entry per client row, joining that row's To values and preserving duplicates and blanks. Count rows throughout. Distinguish a missing row from an unticked one in the additional explanation.

12. **[should-fix] §§8.6, 9, 10.1, 10.4 — No need not leave the session byte-for-byte unchanged.**

    Leave Confirm Resume open until the three-minute timer fires, then answer No. The run has not started, so automatic saving is still permitted and rewrites `saved_at`. The current dialog helper answers immediately and cannot expose this sequence by itself.

    **Evidence.** Plan lines 278–280, 330, 408. `ui/main_window.py:324–329`, `data/session_manager.py:54–66,333–342`, `tests/support/dialog_guard.py:296–306`.

    **Correction.** Pause automatic saving through the decision and restore it on every exit. Give the dialog helper a before-answer action. Use it also for the closing questions, including a run ending while 13 is open followed by **No**.

13. **[should-fix] §§8.6, 11 — The rules for showing Resume disagree with today's suite.**

    A connected Retry of three refused emails stops with an unfinished record. Resume is still clickable, contrary to §11. Separately, a worker error leaves an unfinished record but hides Resume today. The new general visibility rule changes two unlisted checks.

    **Evidence.** Plan lines 269–270, 509–515. `tests/test_safety_net_record_of_a_run.py:681–697,1429–1454`, `tests/test_safety_net_send_flow.py:130–134,374,441–449,1145–1159`.

    **Correction.** Keep the connected G45 Resume click with `answer=None`, consistently with G76. State the worker-error visibility rule and name both affected checks. Preserve the existing G71 exceptions while they await 1.3.

14. **[should-fix] §§8.6, 10.4, 11 — The test email needs its mailbox before the question.**

    Select the second mailbox and click Send Test Email First. Step 5 must name the recipient, but step 7 first takes the selected mailbox. Resolving it only after Yes can show the wrong recipient. An existing test expressly requires selection even when the answer is No.

    **Evidence.** Plan lines 274–283. `ui/tab_send.py:525–559`, `tests/test_tab_send_test_email.py:69–85`.

    **Correction.** Give the test email an explicit exception. Resolve the selected account before its question, handle no account there, and use that same account for the test.

15. **[should-fix] §§8.4, 11 — The description of an inaccessible profile folder is wrong.**

    Read folder A, then load a profile naming an existing but inaccessible B. Browse reports the error. The profile route silently retains A's files. The plan says a box appears in both cases. It also leaves unclear whether a still-running A may take over after B is refused.

    **Evidence.** Plan lines 236–240. `ui/main_window.py:879–890`, `ui/tab_attachments.py:531–554`, `tests/test_safety_net_matching.py:1324–1344`.

    **Correction.** State the existing G97 distinction accurately and specify which reading survives a rejected replacement. Add the in-flight case without bringing forward the whole Change 4 repair.

16. **[should-fix] §§10.1, 10.4 — Several timing checks can pass with the intended fault present.**

    Saving immediately after launching the worker can still leave the session visible when the first held email is inspected. Similarly, the driver keeps worker references and waits for threads during cleanup, concealing a missing wait in the app. The initial harness window is already hidden, so hidden state alone proves no close.

    **Evidence.** Plan lines 359–360, 429–430, 469–474. `tests/support/app_harness.py:650–684,1330–1359,1422–1437,2524–2538`.

    **Correction.** Record the order of successful session save, checkpoint opening and worker launch. Observe an accepted close before driver cleanup. Hold a worker after its result. For the locked file use the existing in-process Windows technique in `tests/test_safety_net_state.py:1409–1433`. Also check P55's failed end save.

17. **[should-fix] §§10.3–10.4 — Several proposed breaks do not distinguish old emails or old files from fresh ones.**

    Asking the same cached code twice can conceal an early change to `file_index`. Choosing the unchanged folder again can return identical files even if the second request is discarded. The common notice alone gives `With attachments: 8`. Finally, P58 can refresh the cached emails before the click test, and `app.compose()` itself flushes the pending edit.

    **Evidence.** Plan lines 386, 394–398, 418–419. `core/attachment_matcher.py:124–138`, `tests/support/app_harness.py:423–435,759–775,1041–1065`, `ui/tab_send.py:481–486`.

    **Correction.** Ask an uncached code, change the folder contents between requests, inspect individual filenames without the common notice, and change the letter with its timer still pending after the last refresh. Verify the actual handed emails without reopening Send.

18. **[should-fix] §10.4 — The golden campaign cannot display every row.**

    Eshan has no To address. The sender refuses that row before creating an Outlook item. Preview therefore opens nine and fails one. In the Resume/Retry story, accepting everything in fake Outlook still cannot make Eshan's address appear. The existing golden comparator also expects a real Send.

    **Evidence.** Plan lines 420–421. `tests/support/dummy_office.py:90–105`, `core/outlook_sender.py:295–307`, `tests/test_safety_net_golden_emails.py:68–84,124–137`.

    **Correction.** Specify nine successful displays and one pre-Outlook failure, with the corresponding Preview ending. Compare successful items by row and content, reversing the expected Send and Display counts. State the failures and remaining Retry state at each stage of the real story.

19. **[should-fix] §§10.4, 11 — Retry connection protection and point 178 are not actually covered.**

    The check named for Resume and Retry restarts with waiting clients only. Restart loses Retry today. The No checks omit real Start with both buttons present, and a held test email on a clean campaign cannot prove that either button survives. The reading check also asks for no record where Resume necessarily needs one.

    **Evidence.** Plan lines 408, 450–451, 493, 518. `tests/test_safety_net_record_of_a_run.py:1324–1342`, `.build-docs/Phase 0.1 points left open.md:37`. The driver's button list also omits mailbox Refresh (`tests/support/app_harness.py:1627–1646`).

    **Correction.** Start with three consecutive failures and test both buttons through No to real Start and a held test email. Exercise Retry reconnecting in the same window. Inspect mailbox Refresh explicitly. During reading require the existing record to remain unchanged.

**May the tests be written once the blocking points are settled?** Yes, provided the conflicting expected results and helper instructions above are settled in the same revision, so the test writer does not have to decide them.
