# Phase 0.1 — The golden emails, worked out twice

> **What this file is.** The expected emails of the made-up golden list (plan of 0.1, Section 9.3) were worked out twice, by two
> helpers who knew nothing of each other, and then compared with each other and with what the app really does (plan, Section
> 12). This file says what was compared, what came out, and how each difference was settled. Written by the coder at step .3.

## In plain words

Ten made-up clients, two campaigns: twenty emails, or the reason why a client gets none. For each of them nine things are written
down: which client it is, whether an email goes out, To, CC, BCC, the subject, the letter as a reader sees it, the files for
everyone, and the client's own files. That makes 180 values. **Both workings-out and the app agree in all 180.**

## Who worked out what, and from what

| | First working-out | Second working-out |
|---|---|---|
| Made by | the test writer of part C, 28-12-2026, about 01:18 | a sub-agent of its own, 27-12-2026, 22:32 to 22:42 |
| Made from | the plan's Section 9.3 and the rules in words (the audit's Section 5; the Brief), before it had read the app's code or a fact sheet and before the app was asked | four texts and nothing else: Section 9 of the plan, choice P12, the Brief, and the audit's Section 5 |
| How | by hand, and with a small script of its own, compared with each other | with a script that quotes the rule behind every step |
| Where it stands | `tests/golden/emails_v1_8_0.json`, unchanged since then | `Phase 0.1 golden re-count script.py`, which writes its answer beside itself |
| Did it see the other one? | No: that one lay sealed in another folder, and the test writer was told not to look there | No: it was finished two and a half hours before the first one was begun |

What the second helper opened was read afterwards in its own record: the four texts, its script and its answer, nothing else. Both
helpers are Claude Opus 5.6, each with a clean slate; a mistake both would make in the same way cannot be excluded by them, but
the app is the third voice.

## What was compared

| | Entries | Values | Differences |
|---|---|---|---|
| First working-out and second working-out | 20 and 20 | 180 | none |
| First working-out and version 1.8.0 (`test_golden_emails[or, and]`, through the real window and the pretend Outlook) | 20 | 180 | none |

Nothing had to be settled: no fault in either working-out, none in the golden file, none in the app.

## 22 values that no rule in words settles

The second helper marked 22 of the 180 as open: no rule says what the app has to do there. It took the likelier answer, and that is
what the app does. So the golden file writes down today's behaviour in these places, and nobody's fault (plan, Section 12,
point 3). Whoever changes one of them later breaks no written rule, but the check will ask for the author's word.

- **CC or BCC without any address (21 values).** The app leaves the field of the email alone; it does not set it to an empty text.
  For the client that is the same.
- **A client without any code (1 value).** Isha Stores, in the campaign that looks for files by the client code alone, gets the
  notice for everyone and no file of its own. To the letter of rule R22 it would get every file in the folder, because an empty
  text "stands in" every file name; contract C7 ("nothing else is attached") says otherwise, and so does the app.

One thing was settled by a method, not by a rule: in the letter of `Bharat & Sons <Exports>` the greeting reads `Dear Bharat & Sons ,`.
The part in angle brackets disappears when Qt reads the letter as a reader would see it (P12). Both workings-out use Qt for that
step, so their agreement says nothing about it. What happens to such a name is known: G33 of
the audit, not decided.
