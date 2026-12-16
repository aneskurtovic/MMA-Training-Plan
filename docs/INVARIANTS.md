# SYLAR invariants

These are requirements for the proposed product. They do not describe the test coverage of the current build. Flow references point to [user flows](USER-FLOWS.md).

## Product decisions

| ID | Rule | Acceptance example |
| --- | --- | --- |
| P01 | An athlete can schedule and log training with no active plan and no external AI. | F02 completes with no plan, no fight date and no combat discipline selected. |
| P02 | An athlete has at most one active primary plan. | F03 creates a camp draft while the existing plan remains active. Accepting the replacement leaves only the camp active. |
| P03 | A plan ending or being replaced preserves independent commitments. | After F01 ends, Tuesday's ongoing class still appears in week seven. |
| P04 | A draft has no authority to change the live schedule. | Dismissing the camp preview in F03 leaves all bookings and the active plan untouched. |
| P05 | Each athlete owns their profile, schedule and history. | A second account cannot review or activate another athlete's draft. |
| P06 | The primary planning exchange works with plain text alone. | An athlete can complete F01 with an assistant that cannot fetch links, attach files or submit HTTP requests. |
| P07 | SYLAR makes no paid or free model calls in the initial release. | Generating a prompt, checking JSON and reviewing a draft require no model credentials or provider requests. |
| P08 | The prompt instructs the AI to interview before generating the final plan. | Even with a filled profile, the prompt asks the assistant to verify assumptions and resolve priorities with the athlete. SYLAR cannot enforce the external conversation. |
| P09 | Personal training requires Google sign-in and one saved profile. Only current activity or starting status and self-rated experience are required answers. | F00 offers Google sign-in only. Cancelling keeps personal data private. Switching from tracking to AI planning reuses the same profile. |
| P10 | Past training, components of MMA and available club options create no implied bookings. | A former BJJ practitioner who trains MMA once a week has one class. |
| P11 | AI suggestions are individually approved and scoped. | In F09, accepting the plan alone cannot save Sunday as a permanent rest day. |
| P12 | An athlete can correct past sessions, their profile and plans directly. | F10 changes actual totals while preserving the original prescription. AI cannot make this correction. |
| P13 | Weight history is independent of plans and optional. | Correcting an older measurement updates the trend and leaves the latest reading unchanged. |
| P14 | One month of inactivity triggers a single optional profile check on return. Dismissal ends it for that absence. | F11 preserves the profile, history and existing plan. |
| P15 | A change to one week's class selection remains local to that week. | F08 leaves other clubs, future choices and logged work untouched. |
| P16 | An accepted AI plan covers the entire agreed period. | F12 opens the last week with its instructions and progression without another AI conversation. |
| P17 | Only approved non-overlapping plans can be scheduled. | F13 keeps an overlapping draft out of the calendar and starts the scheduled plan once. |
| P18 | Missed sessions never move automatically. | Opening Today after a missed Tuesday creates no additional Wednesday workout. |
| P19 | A weekly check-in is optional. | Skipping F15 never changes attendance or locks future weeks. |
| P20 | Copies and continuations start fresh. | Repeating an archived plan creates no duplicate log, completion flag or independent booking. |
| P21 | Calendar completion and adherence are separate measures. | A plan can reach its end with missed work. Its report shows the actual results. |
| P22 | Time of day is optional for all sessions. | F18 saves exact, window, day and week work without fabricating timestamps. |
| P23 | One activity earns credit only once toward its weekly target. | One fixed and two chosen classes fill three slots, even if the timetable contains five. |
| P24 | The athlete can override all scheduling warnings. | F20 shows old and new values, overlap and consequence. Saving anyway preserves the reviewed choice. |
| P25 | Planning is never gated by a weekly confirmation, planning horizon or reminder permission. | F21 allows immediate logging even with no planned weeks. |
| P26 | Skip and replace require no cancellation workflow. | F08 preserves the original session and credits the actual activity once. |
| P27 | Planned rest, active recovery, empty days, unavailability and breaks are distinct. | Following a rest day is recognized without inflating workouts or time. |
| P28 | The weekly planning nudge is opt-in and only applies to a completely empty week ahead. | Scheduling ahead suppresses the corresponding reminder. |
| P29 | Simple, guided and structured sessions all support quick completion. | F22 records a class without opening an exercise or supplying optional details. |
| P30 | A named custom exercise is valid even without a catalog match. | An unknown reference with a valid name survives import and account sync. |
| P31 | Completion never fabricates measured performance. | F23 records four set marks and exactly two measured results. |
| P32 | Substitution is optional and preserves the original prescription. | F24 assigns measured results to the selected replacement only. |
| P33 | The athlete chooses the outcome independently of check marks. | F25 records 40 of 60 minutes and preserves the selected outcome. |
| P34 | Personal templates require explicit saving. | F26 imports twelve workouts but creates no personal templates until requested. |
| P35 | Exercise history belongs to the athlete and specific exercise. | A correction changes the next history display without changing the target, another exercise or another athlete's data. |
| P36 | A done mark takes effect immediately without a measurement prompt. | F28 completes a class without a start action or follow-up form. |
| P37 | Each occurrence independently retains unfinished progress. | F27 restores Tuesday's gym session after opening Tuesday's class. |
| P38 | Elapsed app time, phone locking and timers never change results. | An overnight gap creates neither a completed log nor training minutes. |
| P39 | Undo reverses a quick completion without losing previous entries. | F28 restores the original marks and removes duplicate credit on retry. |
| P40 | Training load uses actual duration and recorded effort only. | F29 keeps attendance when effort is cleared. Coverage and load change. |
| P41 | Initial planning prompts request explicit agreement on strategy before JSON. | F30 discusses a revised weekly pattern. Only approval in SYLAR changes the live plan. |
| P42 | Changing the content language preserves the exchange contract. | Descriptions can be in another language while references and machine-readable codes remain stable. |
| P43 | An incomplete multipart response has no effect on training records. | F31 resumes with missing parts and applies the final assembled draft only once. |
| P44 | Formatting cleanup cannot change training meaning. | A code fence is safe to unwrap. A missing week requires correction. |
| P45 | Athlete edits are reviewed against current data and preserve the original proposal. | F32 keeps the Friday proposal distinct from the approved Saturday workout and actual results. |
| P46 | The athlete chooses whether a structural AI proposal revises or replaces the program. | F33 preserves previous logs and the reviewed handover in either branch. |
| P47 | Essential, recommended and optional priorities survive every transfer. | Import, copy and sync keep all three values distinct. |
| P48 | Monday 00:00 local time closes the previous week. All automatic misses for that week share one in-app notice with independent corrections. | F34 has no Wednesday miss for Tuesday. A late log clears the miss and updates the score once. |
| P49 | A pause suspends affected plan obligations without erasing history or independent bookings. | F14 prevents false misses during the pause and preserves event dates. |
| P50 | Only eligible essential obligations enter consistency. Partial and stopped early each earn half credit. | Four completions and one partial among six counted obligations yield 75%. |
| P51 | The athlete decides whether a substitute fulfils the original obligation. | F35 records one run in either case. Only the chosen credit changes. |
| P52 | Standalone programs always enter as new drafts. | F37 allows a requestless creation and rejects a requestless revision. |
| P53 | Only errors block applying an otherwise authorized proposal. | F38 keeps warnings and ordinary changes visible without extra steps after the error is fixed. |
| P54 | Editing a draft never implicitly edits live sessions. | Excluding one Tuesday affects only that proposed occurrence. Approval applies the validated selection. |
| P55 | Multiple drafts are independent and persist until deleted. | F39 preserves the original, saved workout and active schedule when deleting the copy. |
| P56 | The MVP planning experience works entirely through in-app controls and the external text exchange. | No download, upload, print feature or raw-data editing is needed. |
| P57 | Progress can be reconstructed from the athlete’s schedule and actual logs. Optional fields remain optional. | A class marked done counts once with unknown minutes. Adding its duration later changes time coverage without changing attendance. |
| P58 | A camp has a discipline and a confirmed or estimated date. Only the athlete can confirm a date. | In F03 confirming an unchanged estimate affects the countdown label and leaves sessions in place. |
| P59 | Cancelling a competition ends that camp. | F40 leaves no future camp obligations or automatic restart. History and independent bookings survive. |
| P60 | A postponed competition requires review of the remaining camp. Without a new date, hide the countdown and hold camp-only obligations pending approval. | F41 changes future work only after approval and retains the camp identity, past logs and independent classes. |
| P61 | Competition reflections are optional and belong to the camp. | In F42 skipping all fields preserves the training report. No outcome is inferred or shared automatically. |
| P62 | Trusted devices support offline training and automatic sync to the same account. | F06 restores corrected work after restart. A shared device cannot reopen another athlete's local history. |
| P63 | Plan activation requires online validation and explicit approval. | F44 retains the offline draft and checks current commitments before activation. |
| P64 | Independent edits merge automatically. Incompatible edits require a choice. | F43 keeps both a note and a duration. Conflicting durations remain recoverable until resolved. |
| P65 | Deletion requires explicit confirmation and permanently removes the SYLAR account and associated personal records. | F45 leaves no usable session. An old device cannot restore deleted training into a new account. |
| P66 | Product analytics contain only basic usage counts. | A prompt, session note, athlete identity and measurement cannot appear in the analytics records. |
| P67 | Both English and Bosnian interfaces work independently of the AI content language. | Changing the UI preserves the plan text and selected AI language. |
| P68 | Today, Week, Plan and AI remain the four primary destinations across screen sizes. | The phone uses a bottom bar. Desktop uses a sidebar and wider planning area. Profile, settings and weight remain accessible from the header. |
| P69 | Today prioritizes scheduled training in both regular and camp modes. | A two-session day keeps both bookings accessible. Plan context, weekly progress and encouragement leave room for training actions. |
| P70 | The Studio + Signal baseline stays dark and legible independent of system appearance. | Labels and focus distinguish states even when accents are viewed in grayscale. |

## Proposed safeguards to verify during design

| ID | Rule | Acceptance example |
| --- | --- | --- |
| S01 | Unknown schedule details remain unknown. | A target of two weekly classes creates zero dated bookings until the athlete chooses the days or attends. |
| S02 | A recurring occurrence can contribute to a plan exactly once. | A plan references an existing Tuesday class. Today shows one class and logging it counts once. |
| S03 | The time horizon of a change is explicit. | One Friday off leaves future Fridays untouched. A six-week preference does not silently become a permanent rule. |
| S04 | Approval covers only the changes the athlete reviewed. | A new booking on another device triggers revalidation before applying a draft. A changed result requires another review. |
| S05 | Plan changes preserve logged training and its original planned details. | A draft that omits yesterday's logged workout cannot erase or move it. |
| S06 | Applying a draft is atomic and safe to retry. | A failed replacement leaves the old plan active. Repeating a successful acceptance creates no duplicate classes. |
| S07 | Saving profile data and sharing it externally are separate actions. | A private note excluded in the preview is absent from the AI brief. |
| S08 | Advisory preferences and data integrity have distinct outcomes. | A workload warning needs no acknowledgment. A conflicting write to a protected log cannot be approved as a preference override. |
| S09 | Invalid or incomplete pasted text cannot partially apply. | F04 leaves plans, logs, recurring classes and profile unchanged. |
| S10 | A revision changes only explicitly identified targets within the request. | F05 omits Saturday. Saturday is untouched. |
| S11 | SYLAR keeps device saves and confirmed account sync distinguishable. | F06 shows a pending log until the server acknowledges the write. Switching accounts cannot transfer it. |
| S12 | Availability never implies a booking. | Seven available mornings and a four-day target produce no automatic seven-day commitment. |
| S13 | Each placement retains its chosen precision and local time zone. | A weekly 19:00 class stays at 19:00 local time across a clock change. Ambiguous times require resolution. |
