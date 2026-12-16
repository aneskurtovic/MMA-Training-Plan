# Acceptance scenarios for the next implementation

These are test specifications. The feature has not been implemented or tested in this planning session. Use synthetic athlete data. See [flows](USER-FLOWS.md), [invariants](INVARIANTS.md) and [JSON examples](AI-EXCHANGE-SCHEMA.md).

## Reference week

Use Monday April 12 through Sunday April 18, 2027 in Europe/Sarajevo. The athlete wants four days including two classes. Monday and Saturday gym workouts take 45 minutes each. Tuesday and Thursday classes run 19:00–20:15. Friday is an optional home session, Sunday is rest. Expected essential load is four days, four sessions and 240 minutes. When Monday takes 32 minutes and the other three essential sessions are completed as planned, expect 227 minutes actual before any extras.

## Test matrix

| ID | Exercise | Expected result |
| --- | --- | --- |
| T01 | Start as a gym-only athlete, skip the AI flow, log an extra workout, then create a manual plan. | No combat sport, event or AI step is required. The original log stays visible. P01. |
| T02 | Answer “two classes” without exact times. Preview and copy the prompt. | The brief asks follow-up questions. No classes are invented. No hidden personal details, secrets, callbacks or provider calls. P06–P08, S01, S07. |
| T03 | Complete F01 through a plain text assistant. Close and reopen SYLAR between copying and pasting. | Resume the request. Show four training days, two independent classes, zero duplicates and no bookings before approval. S02, S12. |
| T04 | Deny clipboard permissions. Use manual selection and paste a single fenced JSON object. | Same validation and review as plain JSON. No clipboard read on page load. |
| T05 | Try truncated text, an unknown version, duplicate keys, a backup, a wrong request, invalid dates, excessive expansion and script-like notes. | Reject unusable input without partial writes. Show safe correction details. Render any accepted notes as inert text. S09. |
| T06 | Propose a gym workout Thursday 18:45–19:30, then try one ending exactly at 19:00. | Warn about the first collision across plan boundaries, offer an override, and allow adjacent intervals without warning. |
| T07 | Log Monday after copying a prompt. Paste a revision moving it. Omit Saturday. | Block the logged edit. Preserve Monday's original and actual values. Saturday remains intact. S05, S10. |
| T08 | Change Friday only, then repeat approval and reload. | One replacement and one approval receipt. All other sessions and recurring commitments survive. S06. |
| T09 | Change the schedule from another device during review. Simulate a failed save and retry. | No blind overwrite or half-active plan. Show a fresh comparison before confirming changed effects. S04, S06. |
| T10 | Reject an immediate camp replacement, then accept a valid one. | First action leaves the plan intact. Second archives the prior plan and activates exactly one camp. Preserve classes and logs. P02–P04. |
| T11 | Complete the reference week, then log the optional Friday session for 20 minutes. | Actual time rises from 227 to 247 minutes. Essential completion remains four of four. Sunday counts as planned rest without adding a workout. |
| T12 | Move a single class in a series, skip another, cross a daylight-saving change and finish the plan. | Exceptions survive, future classes keep their local hour and no new duplicates appear. P03, S03, S13. |
| T13 | Install after loading online. Relaunch offline, log a shortened workout, close, reopen and reconnect. | For a verified local profile the log survives and syncs once. Otherwise offer explicit recovery. Never silently write to guest. S11. |
| T14 | Switch from account A with pending changes to B. Attempt to open A's draft, including via cached screens. | B sees none of A's private content. Pending writes stay with A. P05. |
| T15 | Run an internal migration fixture with v1 data, add new data, sync and round-trip through local storage. Try an older client write. | No lost profile, occurrences, blocks, original plans, logs or exceptions. An incompatible writer cannot erase newer fields. |
| T16 | Try a longer camp with repeated workouts, partial weeks and an event date. Change one date only. | All weeks expand correctly. Phase boundaries and event stay visible. One exception does not rewrite the workout elsewhere. |
| T17 | Set a soft preference below the proposed weekly load, then attempt a change outside the request. | Explain the preference and offer review. An out-of-scope edit stays blocked. S08. |
| T18 | Try the public demo, cancel Google sign-in, then sign in and choose tracking. Switch to planning and reopen on another device. | No sample data or private data crosses the boundary. Exactly one saved profile across paths. P09. |
| T19 | Record recreational MMA, former BJJ, strength training at home and ranked goals. | Experience and priority order survive sync. Only confirmed sessions count. No implied BJJ membership. P10. |
| T20 | Pick two of five club classes alongside a fixed second membership. Replace a cancelled class midweek. | Detect overlap before confirming. Count the replacement once. Preserve other weeks, clubs and logged classes. P15. |
| T21 | Paste F09 suggestions, decline a preference, approve equipment and set travel dates. Retry approval. | Only approved changes persist once. Temporary data expires and a rejected dependency requires review. P11. |
| T22 | Edit an earlier workout, backdate a weigh-in and change display units without an active plan. | Weekly totals and trend recalculate. Preserve the original plan and latest reading. Weight remains excluded from prompts by default. P12, P13. |
| T23 | Simulate background sync during an inactive month. Test a visit just before and at the threshold, plus a review deferral. | Offer review at the threshold. Keep existing training accessible and prevent repeated prompts on every screen. P14. |
| T24 | Import a full eight-week program, then omit its last week in a second fixture. | The full plan opens in week eight without AI. Incomplete output receives a correction request before approval. P16. |
| T25 | Approve consecutive plans, try a one-day overlap, cross the boundary on two devices and reopen. | No overlap or duplicate transition. A draft remains inert. Independent classes survive. P02, P17. |
| T26 | Leave Tuesday unlogged, open Wednesday and later record Tuesday's actual duration. | No automatic move. The correct week's attendance and time update once. P18. |
| T27 | Preview a shift after a break that would move work into a scheduled camp. | Show the collision and preserve the event date, completed history and current schedule until resolved. No automatic shift. |
| T28 | Save or skip a weekly check-in and generate a follow-up brief. | Next week is available in both cases. Selected feedback appears once. No private notes or weight data without consent. P19. |
| T29 | End a period with 43 of 48 essential workouts completed. Repeat it, then choose a continuation from an archived program. | Report 89.6% essential attendance and elapsed period separately. New drafts carry no logs, completion flags or duplicate classes. P20, P21. |
| T30 | Build manually, copy a week containing an existing class, edit one workout and change a future goal. | The class appears once. The reusable template and past records stay unchanged. Show proposed future changes before applying. |
| T31 | Create exact, window, day and week placements manually and via pasted JSON. Sync and reopen. | No fabricated starts or early misses. A flexible-only plan can activate. P22. |
| T32 | Choose three MMA sessions from five options including one fixed booking. Log a flexible session directly. | Update the remaining count once. Never count a class option or duplicate the fixed booking. P23. |
| T33 | Move the gym session as in F20 and repeat through an AI revision. Test cancel, edit, override and retry. | Show old and new values and the 15-minute overlap. Saving anyway succeeds once. P24. |
| T34 | Skip one club session. Replace another with an already completed run. | No mandatory reason. Show original versus actual. Record one run and no fabricated club attendance. P26. |
| T35 | Plan beyond a year, move a day, swap workouts and copy a week with a fixed class. | Tap controls work without drag-and-drop. No artificial horizon or silent duplicate. P25. |
| T36 | Show all five day states and train on an unavailable day. | States stay distinct. An override is offered. Rest adds no workout minutes. P24, P27. |
| T37 | Test an empty, flexible-only, partly planned, fully planned, paused and intentional rest week with reminders on and off. Plan after a reminder is queued. | Only the entirely empty week qualifies for a planning nudge. Suppress stale and duplicate alerts. Denied permission blocks nothing. P25, P28. |
| T38 | Try Start now, Schedule later and Log past training with recent or saved workouts. | Each action opens the appropriate path. Only an actual log increases training time. P22, P23. |
| T39 | Quick-complete a class without effort, a guided checklist without step marks and a structured workout without set values. | Each creates one log. No guessed measurements. F22, P29, P31. |
| T40 | Import a known catalog ID, a name-only exercise and a valid name with an unknown ID. Sync and reopen on another device. | All three remain usable. Missing illustrations do not block import. Reject a blank exercise name with a useful field error. P30. |
| T41 | Mark two sets done without numbers, then enter 80 kg × 6 and 75 kg × 5. Correct the last entry. | Four done, two measured. Next session shows corrected values for this athlete and movement only. F23, P31, P35. |
| T42 | Substitute a custom movement for one occurrence. On a separate occasion mark the item done without recording a swap. | Measured results follow the recorded movement. No assumed load for the second occurrence. Original template remains intact. P32. |
| T43 | Finish 40 of 60 minutes with four exercises done and two skipped. Try completed, partial and stopped early in separate runs. | Keep the chosen status and the same underlying facts. No automatic rewrite, forced alternative or rescheduling. P33. |
| T44 | Import a plan, save one workout explicitly, duplicate and edit its copy, then schedule it. | Personal library contains only the two saved versions. Plan and prior logs remain unchanged. F26, P34. |
| T45 | Add optional class focus and rounds after quick completion. Use a custom title for another activity in the same category. | Details update the same log. Group counts by standard category while retaining both custom labels. P29. |
| T46 | Submit an AI draft containing invented actual results or a flag to save templates. | Reject unauthorized result fields. No performance or template records are written. P31, P34. |
| T47 | Open a workout without pressing Start, check two sets and expand a later exercise. | Each mark applies immediately. No automatic timer, confirmation or forced order. P36. |
| T48 | Use the same template twice on one day. Log different sets, lock the phone, restart offline and reopen each occurrence. | Restore the correct entries and position independently. No auto-finish or elapsed duration. F27, P37, P38. |
| T49 | Leave the morning session open overnight. Complete evening training, then return to the original day. | Both remain accessible, with only the evening session counted. An independent countdown, if present, changes neither. P37, P38. |
| T50 | Quick-complete without duration or effort. Undo, then complete again and retry sync. | Attendance changes once per action. Restore earlier progress on undo. Planned minutes never appear as actual. F28, P36, P39. |
| T51 | Open the finish sheet with unchecked exercises. Select partial, enter 40 minutes and save without effort or notes. | One partial log, 40 recorded minutes and unknown load. No required questionnaire or AI exchange. P33, P40. |
| T52 | Record 60 minutes at effort 7 and 90 at 8 plus one log without effort. Correct the class to 75 minutes. Clear both effort values. | First 1,140 units with coverage 2 of 3, then 1,020 with coverage 2 of 3, then no measured load. Attendance remains three. P40. |
| T53 | Generate briefs for all six intents. Use a gym-only beginner and an experienced amateur. | Each brief includes only relevant context and instructions. Initial plans request an adaptive interview, proposed strategy and explicit agreement. P41. |
| T54 | Choose a content language other than the UI language. Toggle research with a browsing-free assistant. | Interview and descriptions use the requested language. JSON keys and codes remain stable. No browsing dependency or fabricated citation requirement. P42. |
| T55 | Paste parts 3 and 1, reopen, repeat part 1, then add part 2. Compare with an equivalent single draft. | Missing parts are visible. Nothing applies early. One validated preview, one receipt and equivalent calendar effects. P43. |
| T56 | Mix groups, accounts or totals. Try a conflicting duplicate and an oversized combined draft. | No silent mixing or overwriting. Explain the issue, retain valid staged work and keep the calendar unchanged. P43. |
| T57 | Paste a fenced draft, then one missing a week. Fix an error manually and change a training day in preview. | Clean only the wrapper. Revalidate corrections and recalculate warnings before applying. P44, P45. |
| T58 | Compare original, approved and later revised sessions after logging actual work. Decline a profile update. | Versions remain distinguishable. No chat transcript, declined personal suggestion or fabricated result enters future context. P45. |
| T59 | Apply the same structural proposal in two separate fixtures after three logged weeks. Choose revise in one and replace in the other. | Only revise retains the plan ID. Replace archives at cutover. Preserve earlier logs and independent bookings in both. P46. |
| T60 | Use all three priorities in manual, AI and flexible training. Copy, sync and reopen a plan. | Essential, recommended and optional are distinct everywhere, including weekly targets. P47. |
| T61 | Leave Tuesday and one flexible target open. Check Wednesday, then process week close twice with push denied. | No early miss. Both eligible misses appear in-app at close exactly once. Retrospective logs remove obsolete misses and notices. P48. |
| T62 | Pause ten days including a weekly boundary. Resume using the original dates, a shift preview and an AI draft in separate runs. | No misses for suspended work. Other commitments stay available. Preview and draft cannot silently move the fight date. P49. |
| T63 | Score four completions, one partial and one miss among six essential sessions. Correct the miss to completed. | Show 75%, then 91.7%. The partial remains half regardless of recorded minutes. A week with no eligible sessions shows no percentage. P50. |
| T64 | Replace an MMA class with a run and test both credit choices. Edit the decision afterward. | Original obligation credit follows the choice. Actual totals always show one run, zero MMA attendance and no duplicate minutes. P51. |
| T65 | Sync an offline completion after automatic week close. Retry the sync and reopen the original day. | Resolve the miss once, retain the original occurrence, refresh affected totals and leave no stale actionable notification. P48. |
| T66 | Open AI Planning from navigation and from a session, weekly review and completed plan. | Reach the same review flow with the expected scope. Conversion instructions work in an existing conversation. F36. |
| T67 | Paste Example A without a request, then try a requestless revision and a foreign request. | Only the standalone creation becomes a new draft. Map aliases explicitly. No live records change. P52. |
| T68 | Combine a broken workout reference, overlap and changed minutes. Fix only the reference. | The warning is prominent and the comparison neutral. Approval works without another acknowledgment. P53. |
| T69 | Exclude one repeated session, decline a profile update and save one workout explicitly. | Refresh dates, targets and warnings. Preserve other dates and existing bookings. Only the chosen workout enters the personal library. P54. |
| T70 | Rename, duplicate, edit and delete a copy, then sign in again. | The original draft, personal workout and active program remain independent. P55. |
| T71 | Complete planning and review without file controls or the advanced data view. Trigger a sync conflict. | No export or print UI. Offer in-app recovery without discarding pending changes. P56. |
| T72 | Apply the weekly additions to an empty week. Repeat approval, then try an out-of-range date and unknown class alias. | Two distinct bookings after retry. Invalid proposals remain blocked without partial writes. P52, P53. |
| T73 | Follow F07 with two sessions on Tuesday and one partial on Thursday. Fill in the missing class duration later. | Three sessions throughout. Recorded time changes from 75 minutes across two sessions to 135 across three. Consistency stays unchanged. P57. |
| T74 | Without a plan or scheduled work, quick-log two sessions with no duration or effort. | Show two sessions. No invented minutes, load or consistency percentage. No extra form required. P57. |
| T75 | Archive a plan, edit its reusable workout and correct the date of a logged session across a week boundary. | Both weeks refresh. Count the activity once on its corrected day. Preserve the original prescription, recorded sets, units and link to the planned session. P57. |

## Verification layers

- Automate domain, migration, prompt, parsing, recurrence, interval and counting cases with fixed dates. Test valid create and revise examples independently. Add malformed and adversarial input fixtures.
- Exercise API authorization, stale revision handling, idempotent retries, concurrent writes and storage round trips against isolated test data.
- Exercise phone and desktop widths, keyboard navigation, English and Bosnian, interrupted app switching, installable and regular browser paths. Verify offline behavior on a real mobile device when available.
- Use recorded synthetic chat transcripts for repeatable tests. Before release, separately try the same prompt manually in Google AI Studio and ChatGPT with synthetic information. Record follow-up quality, complete output, corrections and successful import. Provider responses can vary. Never require live model calls in CI.
