# Phase 1.1 — Codex's code review (step .6)

> **What this file is.** The review of all code of sub-phase 1.1 by Codex (02-01-2027, commit `26c3529`), word for word. Codex ran on GPT-6.3-Astra at Ultra (seen in its four session
> logs), read-only, in a clean copy, without a time limit. The answers of the coder stand below it (step .7). For the author: nothing here needs an answer from you, but for point 7,
> whose words you see in the sitting.

---

## The review, word for word

**Two blocking defects remain.** One can send a client the same email twice. The other can end the program during New Session.

I reviewed the supplied diff at `88a5390`, the plan, contracts and new checks. I changed no files. Python 3.14 ran, but pytest could not create its temporary directory in the read-only sandbox. I used in-memory probes with the actual application code, offscreen PyQt5, simulated Outlook, storage and dialogs. The working copy remains clean.

## Blocking findings

### 1. [BLOCKING] Outlook can answer during the final log write

`ui/main_window.py:1025–1033`, `ui/tab_send.py:69–83`, `utils/logger.py:60–76`

The repair of break-it check 1 moves the window-position save before the last look at Outlook. A potentially slow log write still follows that look.

1. Start a run. Outlook takes a long time over the third client.
2. Close the app and answer Yes to both questions.
3. Outlook finishes while the app writes the warning into its log. The worker begins recording the success.
4. The app ends immediately, cutting off that recording. Restore and Resume.

**Run.** Four clients received five emails. The third received two. At forced exit the worker reported no email in hand, and only the first two successes were saved.

**Smallest correction.** Check the worker again after logging, immediately before `_end_program()`. If Outlook has answered, wait for recording to finish. Correct the warning if the app consequently stays open. Extend break-it check 1 to cover the log write.

### 2. [BLOCKING] New Session can leave a successful Excel result with no worksheet

`ui/tab_excel.py:478–488,950`, `core/excel_handler.py:443–448`

1. Open a large workbook.
2. Choose New Session and answer Yes while its rows are being read, or just after the worker finishes.
3. The reset closes the workbook and clears `worksheet`.
4. The successful result arrives. The new code reads `worksheet.title` and raises an uncaught exception in the Qt callback.

**Run.** I reproduced `AttributeError: 'NoneType' object has no attribute 'title'` at line 479 in both timings. The old file path returned, the screen said `No file selected`, and `reading_ended` never arrived. I caught the exception with a temporary exception handler. The application has no such handler.

This is a new failure introduced by the worksheet comparison. G98 pins the earlier behaviour of a list returning after New Session.

**Smallest correction.** Discard a successful result whose worksheet was already closed, before assigning `_file_path`. Finish the waiting state and emit `reading_ended`. Add a check for each timing.

## Other findings

### 3. [should-fix] A brief lock on the progress file still gives false explanations

`ui/tab_send.py:943–960,985–992`, `data/checkpoint.py:280–282,300–325`

Cancel after two of four clients, leave everybody ticked and click Resume. Let the progress file be temporarily unavailable on just one of the successive reads.

**Run.** The result depended on which read failed.

| Read refused | Result |
|---|---|
| First | Correct message asking the person to try again |
| Second | Incorrectly says the remaining clients are absent from the list |
| Third | Says `No checkpoint found` after confirmation |
| Fourth | Logs zero emails remaining, then sends two |

**Smallest correction.** Obtain the counts and remaining rows from one successful reading. Distinguish a later read failure from a missing record, using the approved `RUN_CANNOT_BE_READ` message. Extend break-it check 2 to refuse each read separately.

### 4. [should-fix] A second close can defeat No at the timeout question

`ui/main_window.py:900–902,1016–1024`

1. Close while Outlook holds the last email. Answer Yes.
2. Let the timeout question appear.
3. Outlook finishes, and Complete opens over that question.
4. Deliver another close request during Complete. Then answer No to the timeout question.

**Run.** With nested Qt dialogs and an injected second close request, the window accepted the close and remained closed after No. `_set_closing(False)` had already removed the protection added for break-it check 11. I have not established whether Windows delivers this request through the taskbar.

**Smallest correction.** Keep a separate guard against another close request throughout the timeout question, including any completion box that opens over it.

### 5. [should-fix] A second question can replace the first click's saved letter

`ui/tab_send.py:613,635–638,789–810`

1. Click Start with letter A.
2. While confirmation is open, deliver a pending edit to letter B and a test-email request. Answer No to the test.
3. Answer Yes to the original Start.

**Run.** The worker sent letter A. The session saved at its start contained letter B. A crash could therefore restore the wrong letter for Resume.

This combines the injected events used by break-it check 4 and `test_nothing_starts_beside_what_began_meanwhile`. I found no ordinary manual route through the modal question.

**Smallest correction.** Keep the saving function local to each click and pass it to `_save_session_first()`. The shared `_save_session_of_click` can be overwritten by another request.

### 6. [should-fix] The folder reports ready before its files are taken over

`ui/tab_attachments.py:372–376,434–441`

Choose another client folder and let its reading finish. At the entry to `take_over()`, the application has already cleared `_is_scanning`, although the new files have yet to count.

**Run.** An injected Start at this point passed the waiting check and handed over four emails without attachments. The new folder contained a matching document for the first client. I found no ordinary mouse-click opportunity in this interval.

This is the folder equivalent of break-it check 8, which was repaired for Excel.

**Smallest correction.** Keep the reading flag set through `take_over()`, clearing it reliably afterwards. Handle an abandoned reading separately when starting its replacement.

### 7. [should-fix] Preview Stopped can direct the person to the wrong clients

`ui/send_texts.py:83–86`, `ui/tab_send.py:1204–1206`

1. Send to the first of four clients and stop.
2. Tick Preview mode and click Resume.
3. Let Outlook refuse all three remaining drafts.
4. Follow the instruction to click Start Sending again.

**Run.** Resume attempted drafts for clients 2–4. Following the instruction opened drafts for clients 1–4, including the client who had already received the email. Retry has the same problem.

The wording follows approved message 17. Its instruction assumes the run began with Start.

**Smallest correction.** Ask the author to approve wording directing the person back to the button they used.

### 8. [should-fix] The end-of-run save check cannot detect lost corrections

`tests/test_safe_buttons.py:944–969`

The check uses identical ticks at the beginning and end of the run. Saving the original session again at the end would satisfy its assertions.

**Read and in-memory comparison.** I simulated that faulty save. With unchanged ticks and letter, both implementations produced identical saved values. With a mid-run correction, the faulty implementation lost both changes. The application currently saves them correctly.

**Smallest correction.** Change the subject and ticks during the pause. Verify that the original values remain saved during the run and that the corrected values are saved before the completion box closes.

### 9. [minor] Cancel describes an email that does not exist

`ui/send_texts.py:317–333`, `ui/tab_send.py:908`, `tests/test_safe_buttons.py:1314–1320`

Cancel or close during the delay between two emails.

**Run.** The worker reported no email in hand. The window nevertheless said `Finishing the email being opened` and the progress list said the same. The approved wording and the check both assume an email is in hand.

**Smallest correction.** Use neutral cancellation and closing words when `get_address_in_hand()` returns `None`, subject to the author's approval.

**Yes, sub-phase 1.1 may go to the author's sitting once both blocking defects are repaired and their regression checks pass.**

Codex session ID: 01a2d570-d2de-7643-9c3c-99cbc1463ebe
Resume in Codex: codex resume 01a2d570-d2de-7643-9c3c-99cbc1463ebe
