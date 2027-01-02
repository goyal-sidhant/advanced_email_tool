# Phase 1.1 — Codex's break-it checks (step .5)

> **What this file is.** The report of Codex on its attempt to break the finished code of sub-phase 1.1 (02-01-2027, commit `80ef791`), word for word, and above it how the
> coder sorted each failure. Codex ran on GPT-6.3-Astra at Ultra (seen in its four session logs), in a clean copy. Its 14 checks stand unchanged in
> `tests/test_breakit_1_1_client_mail.py`. For the author: nothing here needs an answer from you.

## How each failure is sorted

Run by the coder in the second working copy before any repair: 10 failed, 4 passed, the same ones as in Codex's own run.

| No. | The failure, in short | Sorted as | Can a person bring it about? |
|---|---|---|---|
| 1 | Outlook answers while the app, closed for good, still saves the place of its window: that email is not noted, and Resume sends it again | real defect, serious | yes, with bad luck: a second Yes while Outlook hangs, and a slow disk |
| 2 | The progress file is held by another program at the first click on Resume after a restart: the box says `Resuming with 6 remaining`, and later the clients who had failed before are forgotten | real defect, serious | yes (a virus scanner, OneDrive, another PC) |
| 3 | The Preview tick is read a second time after the question | real defect | not by hand: the question blocks the window. Repaired all the same |
| 4 | The session is saved as it stands after the Yes, not as at the click | real defect against 8.6 | not by hand, for the same reason. Repaired all the same |
| 8 | `is_reading_list()` says no a moment before the saved ticks are there | real defect against 8.7 | no: nothing can come in between. Repaired all the same |
| 10 | After an error of the worker the app still takes the email for one in Outlook's hands, and ends at once | real defect | hardly: an error of the worker and a closing app at the same time |
| 11 | A second request to close, while the box at the end of the run stands open, closes the window under it | real defect against 8.8 | perhaps from the taskbar |
| 12 | A run in Preview mode that breaks off does not say how many emails were opened and that nothing was sent; its bar stays | real defect against 8.6 and 7.2 | only after an error of the worker |
| 13 | Another list during a test email: the status line says `Ready` | plan silent; hardened | yes |
| 14 | The client files are switched off during a Rescan: at its end *Rescan* and *Generate Report* can be used again | plan silent, and older than 1.1; hardened, because 1.1 rewrote that place | yes |

None is an error of a check. The two concerns without a check (a second click while a question stands open; `send_started` told before the new worker stands there) cannot be brought about by a person either; both
places get a second lock at step .6.

---

## The report, word for word

Added **14 break-it checks** in [tests/test_breakit_1_1_client_mail.py](tests/test_breakit_1_1_client_mail.py).

**10 failed, 4 passed.** Eight failures concern explicit rules. Two are marked `# SPEC-SILENT`.

The most serious findings are two distinct ways to send Chandra's email twice, a failed client disappearing from Retry without warning, and a restored run continuing with a different letter.

Only the new test file was added. The application, existing checks, helpers and Outlook stubs are untouched.

## Failed checks

### 1. Outlook answers during the final window save
[Check, line 29](tests/test_breakit_1_1_client_mail.py#L29) · Q32, P51, §8.8

1. Start sending to eight clients. Outlook takes a long time over Chandra, the third.
2. Close the window, answer Yes and, after the timeout, Yes again.
3. Outlook finishes while the app saves the window position.
4. Restart, restore and Resume.

**Observed:** Nine emails went out. Chandra received two. The saved record contained only Asha and Bharat before restart.

**Cause:** [ui/main_window.py:1001–1010](ui/main_window.py#L1001) checks whether Outlook has answered before saving the window position, then ends the program unconditionally.

**Smallest correction:** Recheck the worker after the slow writes, immediately before forced exit. If Outlook has answered, wait for its result to be recorded.

### 2. A brief file lock makes a failed client disappear
[Check, line 74](tests/test_breakit_1_1_client_mail.py#L74) · P62, Q34, §8.6

1. Bharat's email fails. Cancel after two clients and restart.
2. Click Resume while another program briefly holds the progress file. Only the first read fails.
3. Click Resume again normally, then cancel after Chandra.
4. Open New Session.

**Observed:** The first error box said `Resuming with 6 remaining`, although nobody had confirmed anything. Afterwards Retry was absent and New Session gave no warning about Bharat.

**Cause:** [ui/tab_send.py:924–927](ui/tab_send.py#L924) calls `resume_session()` for an explanation. Its second read succeeds and [data/checkpoint.py:309–316](data/checkpoint.py#L309) activates the record. The later confirmed Resume consequently skips recovering failures at lines 966–972.

**Smallest correction:** Report the original read failure without calling the state-changing `resume_session()`.

### 3. Confirming Preview can send a real email
[Check, line 124](tests/test_breakit_1_1_client_mail.py#L124) · C4, C16, §8.6

1. Cancel after two successful emails.
2. Choose Preview and Resume.
3. Deliver a pending change that unticks Preview while the confirmation stands open. Answer Yes.
4. Cancel after the next client, then Resume normally.

**Observed:** The question promised “Nothing is sent.” Chandra's email was sent, no draft was opened, and the record stayed unchanged. The subsequent Resume sent Chandra's email again.

**Cause:** [ui/tab_send.py:945–974](ui/tab_send.py#L945) uses one Preview value for confirmation and recording. [Line 840](ui/tab_send.py#L840) reads the checkbox again for the worker.

**Smallest correction:** Use the confirmed Preview value throughout the operation, including worker creation. Apply the same correction to Start and Retry.

### 4. A crash restores a different letter
[Check, line 158](tests/test_breakit_1_1_client_mail.py#L158) · C31, C33, §8.6

1. Select three clients and click Start with the GST return subject.
2. Deliver a pending subject edit while confirmation is open. Answer Yes.
3. Let Asha's email go, then simulate a crash.
4. Restore and Resume.

**Observed:** Asha received `GST return`. Bharat and Chandra received `Next quarter`.

**Cause:** [ui/tab_send.py:775–795](ui/tab_send.py#L775) retains the emails from the click, while [ui/main_window.py:672–689](ui/main_window.py#L672) collects the subsequently edited session for saving.

**Smallest correction:** Capture the session alongside the emails at the click. Save that snapshot after Yes. Keep the ordinary end-of-run save.

Checks 3 and 4 deliberately inject pending control changes through the dialog helper. They establish what happens if such a change arrives during confirmation. They do not establish that a person can click through a native modal box.

### Other failed checks

| Check and rule | Steps and observed result | Cause and smallest correction |
|---|---|---|
| [8. Restoring saved ticks](tests/test_breakit_1_1_client_mail.py#L309) · C31, §8.7 | Save two selected clients, restart and observe the list arriving. The app reports reading finished while all eight are temporarily ticked. The eventual send correctly reaches the two saved clients. | [ui/tab_excel.py:467–484](ui/tab_excel.py#L467) clears the busy flag before applying the restored state. Keep it set through the success callback and saved ticks. |
| [10. Finished worker mistaken for hung Outlook](tests/test_breakit_1_1_client_mail.py#L370) · P51 | Start Preview, close and wait for the second question. Let Outlook finish and the worker encounter an error before answering Yes. The app forces exit despite the thread having finished. | [ui/tab_send.py:85–105](ui/tab_send.py#L85) leaves `address_in_hand` set on the exception path. Clear it before reporting the error. |
| [11. Second close during Complete](tests/test_breakit_1_1_client_mail.py#L408) · §8.8 | Send to one client, request closing, then deliver another close request while Complete stands open. The window accepts it and closes early. | [ui/main_window.py:878–881](ui/main_window.py#L878) checks `_is_closing` only while sending. Check it first, including during the final box. |
| [12. Broken Preview loses its accounting](tests/test_breakit_1_1_client_mail.py#L433) · §§7.2, 8.5–8.6 | Open two drafts, encounter one refusal, then interrupt the worker. The progress bar remains visible at `3/8 (38%)`. The status says `Error occurred`, with no final opened count or assurance that nothing went. | [ui/tab_send.py:1273–1283](ui/tab_send.py#L1273) bypasses Preview finalisation. Retain the counts and finish the Preview summary on error as well. |
| [13. Ready during a test email](tests/test_breakit_1_1_client_mail.py#L461) · `SPEC-SILENT` | Start a test email, leave Outlook waiting, browse another workbook and return to Send. It says `Ready` while the test is still going. | [ui/tab_send.py:1212](ui/tab_send.py#L1212) writes `Ready` unconditionally. Preserve the active test status when clearing the previous list. |
| [14. Switched-off attachment controls return](tests/test_breakit_1_1_client_mail.py#L479) · `SPEC-SILENT` | Start Rescan, switch client files off and let the reading finish. Rescan and Generate Report both become usable again. | [ui/tab_attachments.py:377–380](ui/tab_attachments.py#L377) enables controls without consulting the switch. Apply the current switch state on completion and error. |

## Passed checks

| Check | What held |
|---|---|
| [5. Preview between restart and recovery](tests/test_breakit_1_1_client_mail.py#L187) · P62, C16, C7 | Two clients sharing a mailbox remained distinct. Preview with different ticks did not lose the earlier failure. Retry delivered the correct letters and documents, including the client with two addresses. |
| [6. Abandoned folder reading reports an error](tests/test_breakit_1_1_client_mail.py#L231) · P52, C7, C31 | Retry waited for the replacement folder and attached its corrected document, despite identical filenames and a late error from the previous reader. |
| [7. Worker error before New Session](tests/test_breakit_1_1_client_mail.py#L277) · P63, Q34 | New Session warned about Bharat even though he had been unticked and the Send tab had not been reopened. Retry subsequently named him correctly. |
| [9. Two changes of mind after Cancel](tests/test_breakit_1_1_client_mail.py#L338) · P65, §8.8 | Two successive close attempts and timeout refusals restored the window correctly. Both warnings named the full two-address recipient, cancellation appeared once, and Resume reached only the remaining client. |

## Other concerns without new checks

- [ui/tab_send.py:598](ui/tab_send.py#L598) checks for competing work before confirmation. A second request delivered during the question could get past that check before the first worker starts.
- [ui/tab_send.py:862–885](ui/tab_send.py#L862) announces `send_started` before assigning the new worker. A Cancel delivered synchronously by a listener could reach the previous worker or none.

These are code-review concerns whose practical reachability I have not established.

## Execution

All 14 checks ran together twice with the same outcomes. The final run took **6.67 seconds**.

Windows denied access to pytest's default temporary folder when I used the requested command directly. I therefore ran pytest through an in-memory Python 3.14 launcher with inherited temporary-folder permissions. The project safeguards remained in place. I ran only the new file, with pretend Outlook and offscreen Qt.

The ten failing assertions remain in place for the coder to investigate. No application fixes were made.

Codex session ID: 01a2d55a-af67-7463-ac0b-10ef3f066ccc
Resume in Codex: codex resume 01a2d55a-af67-7463-ac0b-10ef3f066ccc
