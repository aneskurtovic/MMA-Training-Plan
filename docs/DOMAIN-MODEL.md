# Athlete, schedule and plan

The central distinction is between **what usually happens**, **what the athlete intends for a period** and **what actually happened**. These concepts define behavior. The storage layout is a separate [architecture decision](ARCHITECTURE.md).

| Concept | Lifetime and responsibility |
| --- | --- |
| Athlete profile | One per personal account. Saved even when the athlete has no plan. Owns self-assessment, ranked priorities, free-text ambition, usual availability and preferences. |
| Activity background | Discipline, experience, current or past participation, and whether current training is club-based, independent or both. A primary focus does not imply additional memberships. |
| Membership and class option | One athlete can use multiple clubs. A club can offer more classes than an athlete selects. Only confirmed choices and fixed commitments enter the calendar. |
| Weight entry | A dated measurement and unit independent of plan or camp. Keep comparable values for trends and preserve the original input. A target is separate from recorded measurements. |
| Objective | A priority and desired outcome for this planning request. Can differ from a long-term aspiration. |
| Training environment | A reusable location alias, available equipment and optional access restrictions. A home workout can be feasible when a gym visit is impossible. |
| Availability | Windows when training is possible. Does not reserve time or count toward attendance. |
| Commitment | A chosen class or other booking, independent of any plan. A club timetable may offer many more options than the athlete attends. |
| Series and occurrence | A repeat rule and one scheduled instance. Changing Thursday once keeps future Thursdays intact. |
| Plan | A dated goal and related sessions. At most one active primary plan per athlete. References independent commitments without owning their future. |
| Phase | Optional named interval within a plan, with a focus the athlete can understand. |
| Camp | A plan organized around a competition date. Reuses the same calendar, sessions and logging model. |
| Workout | Reusable ordered instructions for a session. Preserve enough detail for the athlete to follow it at the gym. |
| Weekly target | A quantity and qualifying activity or workout for a particular week. It can be met by existing commitments, newly placed sessions or matching logs. |
| Session | One training intention with original and current details. Can belong to a plan or stand alone. Placement can be as broad as a week. |
| In-progress work | Saved marks, entered results, notes and last open exercise for one athlete and session occurrence. Several can coexist. No running clock or automatic finish. |
| Log | Athlete-selected outcome, recorded actuals, optional detail and an optional link to a session. Independent of later plan changes. An extra session can have a log alone. |
| Exercise | A named movement with either a catalog match or a personal identity. A name alone is enough to include a movement in a workout. |
| Prescription | Ordered instructions and targets for this occurrence. A planned set can specify repetitions, load and rest without implying they happened. |
| Exercise result | An optional completion mark, replacement or set details attached to a session log. Never an additional session. |
| Saved workout | A personal, reusable copy made by explicit action. Separate from the plan's internal workout definitions. |
| Planning request | Saved scope, allowed aliases and baseline for checking a reply. Separate from a live plan. |
| Draft | Proposed plan or changes awaiting validation and approval. Never contributes to weekly counts. |

## Session structure

Use standard categories for reporting. The initial list is combat sports, strength, conditioning, endurance, mobility, recovery, sport and recreation, and other. Keep the activity label and session title editable. For example, “Combat sports” groups the activity “MMA” and the session “Wednesday evening class”. Club attendance describes the setting. A strength session can also be club-led.

| Detail provided | What the athlete sees |
| --- | --- |
| Title and duration | A simple session with a quick log action. |
| Ordered steps | A guided checklist, such as warm-up, run and cooldown. |
| Steps with exercises | Prescribed sets, reps or a range, weight, rest and exercise history where available. |

All levels may coexist in one workout. Show only relevant details. Keep timing, distance, effort targets, equipment, coaching cues and alternatives optional. Tempo, percent of maximum and repetitions in reserve can be expressed as notes initially. Written instructions can describe a circuit or superset without a dedicated execution engine.

### Recording rules

1. Preserve the agreed workout. Track the athlete's outcome independently of the number of boxes checked. **Skipped session** means the athlete did not train. **Stopped early** means some training happened.
2. Distinguish done, explicitly skipped and unrecorded items. Quick completion leaves unreported sets unknown. A check mark by itself supplies no actual load, rep count or effort.
3. If an athlete records a substitute, keep the intended movement visible and attribute set results to the performed movement. Proposed default is to change this occurrence only. Without a recorded swap, retain the completion mark and avoid inventing performance details.
4. Show previous recorded performance for that athlete and exercise, including date, actual reps, load and units when present. A more recent check mark can indicate attendance without obscuring the last measured result. Recalculate history after corrections.
5. A session with four recorded exercises and two skips can still be marked completed. Report the selected outcome and recorded detail side by side. The effect of partial and stopped sessions on adherence remains a progress decision.

## From checklist to training history

| Athlete action | Result |
| --- | --- |
| Open instructions | Show any existing progress. Reading alone leaves attendance unchanged. |
| Start or make the first edit | Create or reuse progress for that occurrence, even without an explicit start. |
| Mark a set, exercise or step done | Accept the mark immediately. Keep entered measurements. Unentered targets remain prescriptions. |
| Leave and return | Reopen the same checklist with previous entries and position. The athlete may work on another session in between. |
| Finish in detail | Save the selected outcome and reported facts once. Completing the last checkbox alone never closes the session. |
| Quick complete | Create one completed log, retaining existing details and skips. Do not require an interview or the detailed finish screen. |
| Undo quick completion | Restore the prior session state, including unfinished progress, and reverse its contribution to totals. |
| Reopen a finished session | Edit its log without creating a second attendance record. |

No elapsed-time counter means no duration inferred from opening, closing or locking the phone. A planned 90 minutes is a suggestion. If the athlete skips duration, report the completion with actual minutes unknown. A session left open overnight remains reachable on its original day. Unfinished work is never silently converted into a completed log.

## Training load in Progress

Use the session rating of perceived exertion (RPE) method. Multiply actual training minutes by the athlete's reported session effort on the existing 1–10 scale. For example, 60 minutes at 7 gives 420 arbitrary units. Only count actual training with both values, including partial work with reported minutes. Do not substitute a planned duration, target intensity, elapsed app time or a default effort. Missing load is unknown, never zero.

Show the period sum and coverage together. A 60-minute session at 7, a 90-minute class at 8 and a completed session without effort produce **1,140 units from 2 of 3 sessions**. If no session qualifies, show insufficient data. Corrections and undo update the total. Use it as a descriptive trend only. Do not infer medical readiness or change the plan automatically.

## When a session happens

| Placement | Example | Calendar rule |
| --- | --- | --- |
| Exact | Tuesday 19:00, 75 minutes | Compare actual intervals for overlap. Adjacent sessions can meet at a boundary. |
| Window | Tuesday between 07:00 and 10:00 | User-defined window or editable preset. A workout needs a suitable gap, not the entire window. Flag a possible timing issue if it cannot fit. |
| Day | Tuesday, anytime | Show on Tuesday without an hour. Do not infer midnight or reserve the whole day. |
| Week | Once this week | Keep visible in Week until placed or completed. No fabricated day or exact start. |

Changing placement preserves identity. A flexible workout can go straight from Week to a log dated today. Removing a date returns it to the same week's flexible list. A completed log needs a training date, never an exact start. Apply the original time zone to local boundaries. Don't mark work missed while its available period is still open.

### Counting one weekly target

A club offers five classes. The athlete wants three and already attends a fixed Monday class. They select Wednesday, attend Monday and leave the third slot open.

| State | Count |
| --- | --- |
| Completed | 1 of 3 |
| Scheduled and still to do | 1 |
| Flexible and still to place | 1 |

The five options add zero sessions. The Monday class and log fulfil one slot together. If the athlete attends a different qualifying class on Saturday, let them link that log to the flexible slot. A fourth attendance adds training time without increasing the original target. Moving one booking changes placement only. Skipping one leaves its intended activity visible. Proposed scoring for a different replacement activity is to credit the actual activity and show the original target separately.

### Calendar warnings

For a possible duplicate booking, overlapping exact sessions, equipment mismatch, unavailable day, recovery concern or workload preference, show the comparison before saving. Allow **Keep original**, **Edit** or **Save anyway**. A warning informs the athlete and does not block scheduling. Retrying the same save cannot create another record. Deliberately choosing two similar sessions is different from replaying a save. Account ownership, valid payloads, protected history and one active primary plan remain data rules. A scheduling override never authorizes the AI to change those rules.

## Scope of athlete edits

| What the athlete says | Where it belongs |
| --- | --- |
| “I have dumbbells at home.” | Equipment on the saved profile, once approved. |
| “Strength is the priority for this camp.” | Current plan objective. Preserve the athlete's long-term priorities. |
| “My club moved this Thursday to Friday.” | One occurrence or dated class choice, with overlap checks. |
| “The club has permanently moved Thursday practice.” | Future recurrence from an explicit effective date. Show affected bookings first. |
| “I actually trained 45 minutes yesterday.” | Athlete correction to the selected log. Refresh totals and preserve the original prescription. |

The athlete can edit each category at any time. AI drafts never edit past training. When duration or scope is unclear, leave the suggestion pending for clarification. Save no permanent default merely because it applied this week.

## Plan content

Store a plan's handbook, optional phases and weekly focus separately from actual training. A scheduled occurrence points to a specific prescription. Reuse a workout across dates and apply a dated variation for progression or a one-off exception. A change to one occurrence cannot silently rewrite the template, other occurrences or a completed log. A weekly check-in belongs to the athlete and the relevant week. It is optional, including at the end of a plan.

## Plan lifecycle

| Event | Athlete-visible effect |
| --- | --- |
| Prepare or revise a draft | Existing Today and weekly totals stay as they were. |
| Approve an immediate start | Activate the new plan and archive any replaced plan in one operation. Show the outgoing future entries before confirmation. |
| Schedule a future start | Reserve a non-overlapping range. Keep the current plan active through its own end or the agreed cutover. Any intervening days still show independent bookings. |
| Reach the start date | Only a previously approved upcoming plan can start. Recheck the calendar. If a conflict changes what was approved, pause the transition for review. Never open two active plans. |
| Skip a workout | Keep its original prescription for review. Do not compress the rest of the week automatically. |
| Miss a week | Offer to revise the remaining dates. Keep a competition date fixed unless the athlete explicitly changes it. |
| Finish or stop a plan | Keep logs and historical comparisons. End future plan-only work according to the reviewed change. Leave independent commitments available. |
| Start another block | Reuse saved profile and chosen progress summaries. Create a new dated plan. |

A plan running through May 31 can be followed by a plan starting June 1. Starting the second plan on May 31 would overlap. Require an explicit replacement preview or new dates. Keep the original end date and distinguish a replaced or stopped plan from a completed one in the archive. Repeat and continue create fresh drafts without copying logs or completion marks.

## Proposed rules for unresolved cases

- **Priority.** Start with required and optional. Extra work adds time. Completing the required work meets the target. Keep a third recommended tier open for discussion.
- **Missed sessions.** Treat unlogged work as awaiting review after its day or flexible week ends. Offer to log retrospectively, leave missed, record a reason, reschedule or request a shorter alternative. A club cancellation can use the same quick skip or replacement action. No reason is required. Preserve the original date when moving a session.
- **Pause.** Suspend upcoming plan-only work. Keep independent bookings visible. On return offer to follow the original calendar, shift eligible remaining dates after preview, revise with AI or stop early. Check collisions with upcoming plans. Never silently shift an event or its countdown.
- **Completion.** Show the report after the last local day regardless of adherence. Present elapsed time separately from sessions completed. If no required sessions were due, show the counts without a percentage. Recompute when the athlete corrects history.

## Counting example

Tuesday contains a 45-minute gym workout and a 75-minute class. The athlete logs 32 minutes at the gym and attends the full class. If the athlete marks both completed, show **one training day, two completed sessions, 120 minutes planned and 107 minutes actual**. Referencing the class from a camp does not create a third session. An optional extra walk can increase actual time without increasing the required target. Keep original and revised expectations available so a late edit cannot rewrite the week's history.

## Proposal and plan history

Keep the original validated program proposal separate from the athlete's editable draft. On approval, record the accepted version and preserve subsequent meaningful revisions, including their effective dates. A plan edit can change future expectations without rewriting earlier training. Actual logs remain independent and correctable. Preserve the program content needed for comparison without archiving private chats, raw correction messages or declined personal profile suggestions. Draft edits need no separate historical version for every keystroke.
