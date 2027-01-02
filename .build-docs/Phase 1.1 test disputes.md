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

**Ruling:** *(to come, step .4)*
