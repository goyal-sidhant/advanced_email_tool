# Phase 1.1 — Test disputes

> **What this file is.** Where the coder takes a check for wrong, the check stays red and stands here with the reason; the test writer
> rules (Build Loop, steps .3 and .4). For the author: nothing here needs an answer from you.

---

## D1 — After a Resume in which nobody fails: is a button left for a client whose email had failed before it?

**The check:** `tests/test_safety_net_record_of_a_run.py::test_today_g44_resume_skips_failed_clients_and_says_successfully_sent`, all three variants
(`same sitting`, `after a restart`, `after Cancel`). Only its last line is red: `assert on_offer(app) == []`. Everything before it is green: who gets
an email, the words of the box, the closed record with its failed clients.

**What it asserts.** It writes down the fault G44 of version 1.8.0, to be closed in 1.2. A run stops with some emails failed and some clients not tried;
Resume sends to the latter, nobody fails now, and the button *Retry N Failed* does not come back.

**What the code does now.** The button comes back: `['↻ Retry 3 Failed']`. `TabSend._close_record()` keeps every client whose email failed in the
run, also before a Resume, and does not ask whether somebody failed in the Resume itself (version 1.8.0 did: `if failed > 0`).

**Why the coder takes the last line for wrong:**

1. *The plan of 1.1, Section 8.6*, as corrected after the ruling of the test writers: "**Retry** sends to the clients of the last real run whose email failed and who
   are ticked now. That run is the run together with the Resumes that went on with it: a client whose email failed before a Resume stays behind Retry,
   also when this client was not ticked at that Resume (and the question then says so)." The same section on which buttons are shown: "Retry after a real run in which an email failed, until the next
   real run or `clear_leftovers()`." A Resume is not the next run, it is the same one.
2. *The reason of that ruling* (report of the joining test writer, ruling 4): "Otherwise somebody would fall out without a word." That holds just as much when nobody fails in
   the Resume. `test_retry_counts_those_who_failed_before_a_resume` looks only at a Resume in which one more email fails.
3. *The Brief*, the author's answer BH1 to this very fault: "Resume does not retry the clients whose emails failed: they stay on 'Retry Failed', which stays on offer, also after the
   app is closed, until they are sent or you dismiss them". Change 1 (d): "Nobody falls out of a run."
4. *The plan of 1.1, its six lines for the author:* "Nobody whose email failed is left behind without a question." Without the button these clients are either forgotten
   without a word, or message 14 offers to keep them "for Retry" while no such button is there.

**What speaks for the check.** The plan of 1.1, Section 2, puts G44 and G45 into 1.2: "after a stop that left both groups each button still loses the other one (G44, G45)". Section 11: "Nothing
else of the 865 may turn red."

**If the check stands,** the coder changes this: a real run in which no email failed leaves nobody behind Retry (`_close_record()` then empties `_failed_clients`), as in version 1.8.0, and the
plan's Section 8.6 says so.

**If the check is wrong,** its last line holds the button, and the rest of it goes on writing down G44 (the words "Successfully sent", the run closed with failed clients left, and after the app has
been closed once more nobody on offer): all that is still 1.2's.

**Ruling (the test writer, step .4, 02-01-2027): the test is wrong, in its last line.** The button stays, and the code is right as it is built. The rest of the check stands and goes on
writing down G44.

*Why:*

1. **The rule is written down, and it has no exception.** Plan of 1.1, Section 8.6: Retry is shown "after a real run in which an email failed, until the next real run or `clear_leftovers()`", and
   "That run is the run together with the Resumes that went on with it: a client whose email failed before a Resume stays behind Retry". A Resume in which nobody fails is such a Resume. The check is older
   than this rule. When the rule was made, in step .2, the test writers did not notice that this check contradicts it; that is why Section 11 does not name it.
2. **The author has decided it,** BH1 and BH2: these clients "stay on 'Retry Failed', which stays on offer", and "Resume Previous leaves the failed ones for Retry Failed". So nothing new is decided here; one part of
   that answer comes a step earlier than the Build Plan says.
3. **Without the button 1.1 would break a rule of its own,** Q34: before another list is opened the app names the clients who have no email yet, and asks. It names those who are behind Retry. Tried with the change that
   the coder offers in case the check stands: after such a Resume the other list opens without any question, and three clients without an email are forgotten.
4. **What speaks for the check does not carry it.** Section 2 and the Build Plan say what 1.1 leaves undone, as a warning; they do not ask for the loss. And "Nothing else of the 865 may turn red" is there so that no change
   passes unnoticed. This one was noticed, and is settled here.

*Seen in the built code* (pretend Outlook; the app stops after three failures; Resume, nobody fails): `↻ Retry 3 Failed` is there; message 14 names the three; the question of Retry names them as well, and after a Yes each of the
eight clients has exactly one email. It is the same when the app was closed and opened again before the Resume. When that Resume is cancelled, both buttons stand there.

*So the rule is:* a client whose email failed in a run stays behind Retry through every Resume of that run, whether somebody fails in it or not. This ends when Retry sends, when Start Sending begins another run, when these
clients are left with a Yes (Q34), or when the app is closed. If the run was still unfinished then, its next Resume brings them back, as far as they are ticked.

*What is left of G44 for 1.2:* the words `Successfully sent 3 emails!` and `Complete: 3 sent, 0 failed` while three clients of the run have no email; the run is closed over them; and once the app is closed, nobody offers them
any more.

*What I have changed:*

- **The check in dispute:** its last line now says that Retry is still there; then the app is closed and opened again, and no button is left. Its name and its marker (G44, 1.2) stay.
- **New:** `tests/test_safe_buttons.py::test_retry_stays_when_nobody_fails_in_the_resume`, in the same sitting and after a restart: the button, the three names, and by Retry everybody's one email. Until now no check turned
  red when this rule was lost: with that fault planted, these two are the only red ones in the nine files that were run whole.
- **`Phase 1.1 shown able to fail.md`:** both checks have their line. Eight faults were planted in the finished code, one at a time, and each was noticed.

*Beside the dispute, for the coder:* after a restart only those come back behind Retry who are ticked at the first Resume (P62). A failed client who is not ticked then is gone, and ticking him later does not bring him back; in
the same sitting he stays, as 8.6 says. I take that for a part of G75, because closing the app forgets the failed clients anyway (Section 14). So the code may stay as it is, but Sections 8.6 and 14 have to say it.
