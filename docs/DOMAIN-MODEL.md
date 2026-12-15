# Athlete, schedule and plan

The central distinction is between **what usually happens**, **what the athlete intends for a period** and **what actually happened**. These concepts define behavior. The storage layout is a separate [architecture decision](ARCHITECTURE.md).

| Concept | Lifetime and responsibility |
| --- | --- |
| Athlete profile | Reusable answers about sports, experience, usual availability, preferences and locations. Editable across plans. |
| Objective | A priority and desired outcome for this planning request. Can differ from a long-term aspiration. |
| Training environment | A reusable location alias, available equipment and optional access restrictions. A home workout can be feasible when a gym visit is impossible. |
| Availability | Windows when training is possible. Does not reserve time or count toward attendance. |
| Commitment | A chosen class or other booking, independent of any plan. A club timetable may offer many more options than the athlete attends. |
| Series and occurrence | A repeat rule and one scheduled instance. Changing Thursday once keeps future Thursdays intact. |
| Plan | A dated goal and related sessions. At most one active primary plan per athlete. References independent commitments without owning their future. |
| Phase | Optional named interval within a plan, with a focus the athlete can understand. |
| Camp | A plan organized around a competition date. Reuses the same calendar, sessions and logging model. |
| Workout | Reusable ordered instructions for a session. Preserve enough detail for the athlete to follow it at the gym. |
| Session | One dated training intention with original and current details. Can belong to a plan or stand alone. |
| Log | Actual duration, effort, notes and optional link to a session. Independent of later plan changes. An extra session can have a log alone. |
| Planning request | Saved scope, allowed aliases and baseline for checking a reply. Separate from a live plan. |
| Draft | Proposed plan or changes awaiting validation and approval. Never contributes to weekly counts. |

## Proposed lifecycle

| Event | Athlete-visible effect |
| --- | --- |
| Prepare or revise a draft | Existing Today and weekly totals stay as they were. |
| Approve an immediate start | Activate the new plan and archive any replaced plan in one operation. Show the outgoing future entries before confirmation. |
| Approve a future start | Proposed default is a scheduled plan. Keep today's plan until the effective local date. Recheck conflicts at transition. |
| Skip a workout | Keep its original prescription for review. Do not compress the rest of the week automatically. |
| Miss a week | Offer to revise the remaining dates. Keep a competition date fixed unless the athlete explicitly changes it. |
| Finish or stop a plan | Keep logs and historical comparisons. End future plan-only work according to the reviewed change. Leave independent commitments available. |
| Start another block | Reuse saved profile and chosen progress summaries. Create a new dated plan. |

The future-start, interruption and stopping policies are proposals. Resolve them before implementing automatic transitions. A draft cannot silently promote itself.

## Counting example

Tuesday contains a 45-minute gym workout and a 75-minute class. The athlete logs 32 minutes at the gym and attends the full class. Show **one training day, two completed sessions, 120 minutes planned and 107 minutes actual**. Referencing the class from a camp does not create a third session. An optional extra walk can increase actual time without increasing the required target. Keep original and revised expectations available so a late edit cannot rewrite the week's history.
