# SYLAR user flows

Working examples for [product discovery](PRODUCT.md). The interaction details below are proposals for discussion. See [invariants](INVARIANTS.md) for checks that span multiple flows.

## F00 · Sign in and start training

A visitor opens the public landing page and selects **Continue with Google**. There is no anonymous training path. A new athlete chooses AI planning, manual creation or tracking. Each route saves the athlete profile with current activity or starting status and self-rated experience. Suggested time zone and units are editable. The athlete can skip all remaining fields. An existing athlete resumes their own data. Cancelling sign-in returns to the public entry screen.

## F01 · From a rough schedule to the first training day

An athlete trains MMA twice a week and wants to train on four days in total. They also have access to a gym and can train at home.

1. **Start.** After F00, the athlete chooses the recommended option to plan with their AI. They can also create a plan manually or open Today and log a session.
2. **Describe the normal week.** The athlete chooses MMA and strength, records their experience and training locations, and selects two regular club classes. They leave the exact times open. The calendar still has no new bookings.
3. **Set a goal.** The athlete chooses consistency over six weeks, four training days per week including classes. SYLAR distinguishes days from sessions. A morning workout and evening class can share a day.
4. **Review and copy.** SYLAR shows the exact prompt with the selected profile details, existing commitments, missing answers and expected output. The athlete copies it into Google AI Studio, ChatGPT or their preferred text assistant.
5. **Fill the gaps.** The AI asks which classes they actually attend, when they start and how long they last. The athlete answers Tuesday and Thursday, 19:00 to 20:15 local time. The AI asks whether this pattern continues after the plan.
6. **Bring the draft back.** The AI asks about equipment, realistic workout length and other constraints, then summarizes two classes and two gym workouts on Monday and Saturday. After the athlete agrees, the AI returns JSON. The athlete opens **Paste AI response** in SYLAR and pastes it. SYLAR checks the draft against the current calendar.
7. **Review.** SYLAR shows four training days, including two club nights. It previews the first week, recurring commitments that continue after week six and any profile changes separately. The athlete can correct a class time and recheck the schedule before acceptance.
8. **Accept.** Save only approved changes. Reuse any matching existing class. Display each session once in the calendar. The athlete sees the next session on Today.
9. **Train.** The athlete follows a gym workout or quickly logs a coach-led class. Either contributes once to the weekly review.
10. **Finish.** After six weeks the plan ends. Ongoing classes remain on the calendar. The athlete can review progress, start another plan or continue training independently.

### Schedule and return cases

| Situation | Proposed outcome |
| --- | --- |
| Classes already exist | Confirm that the schedule is current. Ask only about missing details. |
| The club offers five classes but the athlete attends two | Treat available classes as options. Schedule the two selected by the athlete. |
| Shifts change weekly | Keep the weekly target and ask for the next known week. Leave later times open until confirmed. |
| Thursday changes for this week only | Edit that occurrence. Keep the usual Thursday time for later weeks. |
| Athlete declines to save a recurring class | Offer to use it for this plan only. Recalculate the preview if it is removed entirely. |
| Athlete returns to SYLAR the next day | Resume the saved request, check for calendar changes and review the pasted response. A copied prompt has no timer. |

## F02 · Start without a plan

A gym-only athlete saves a basic profile and skips AI setup, records a completed workout and schedules another for Friday. Later they choose a strength plan. SYLAR offers the saved location and planned Friday session as context. They do not have to enter either again. The completed workout remains in history.

## F03 · Replace an active plan with a camp

During week three of an existing plan the athlete gets an estimated MMA competition date. They start a camp draft, select history to share and customize the suggested phases with their AI. They review the proposed transition. Inspect any future sessions that would be replaced. Rejecting the draft leaves the original plan intact. Accepting an immediate switch archives the original plan and activates the camp together. The athlete keeps their logs and independent commitments. Today adopts the camp theme and shows the estimated countdown, current phase and weekly focus. Confirming the same date removes the estimate label.

For a future camp, preview the cutover and list displaced unlogged plan sessions. Preserve commitments in the gap. Leave an unapproved camp in drafts. After camp the athlete can use the archived program and actual history to prepare a new continuation.

## F04 · Fix a response without starting over

The athlete pastes an answer that ends halfway through week four. SYLAR preserves the text for editing and explains that the response is incomplete. Nothing is scheduled. **Copy correction request** gives the athlete a short message to paste into the same conversation. They paste the complete corrected result back and see the review. Repeating acceptance after a slow response shows the existing result.

## F05 · Change Friday only

The gym closes on Friday. The athlete selects Friday's workout, sets a 20-minute home window and copies an adjustment prompt. The proposed replacement uses available equipment. Show old and new instructions side by side. A proposed change to a logged Monday workout or a fixed club night blocks that draft. When only Friday changes, approval keeps its original plan for weekly comparison. Omitting Saturday has no effect on Saturday.

## F06 · Train without a signal

After signing in and loading the week on a trusted phone, the athlete reopens the installed app offline at the gym. Today shows a morning workout and an evening class. They follow the morning checklist, record 32 of 45 planned minutes and leave the class untouched. They correct the duration to 35 minutes. The updated log survives closing the app. When the same account reconnects, sync the corrected log automatically and exactly once. If the account cannot be identified, offer recovery instead of silently saving to a different profile.

## F07 · Review the week

On Sunday, show planned work, completed sessions, skips, extra sessions and actual time. A shortened workout displays the athlete’s chosen outcome and recorded duration. Credit planned rest separately from training sessions. Empty days are neutral. Open any session to compare what was prescribed and what happened. Offer to build a new brief using a selected summary. Never send it automatically.

For example, the athlete completes a 45-minute gym workout and a club class on Tuesday. They tap Done for the class without entering time. On Thursday they report 30 minutes of a planned run and select Partial. Week shows three sessions, two done and one partial, with 75 minutes recorded across two sessions. Entering 60 minutes for the class later updates the total to 135 minutes across all three. Attendance and consistency stay the same.

## F08 · A club changes its timetable midweek

An athlete has a fixed Monday class at one club and chooses two MMA classes from five at another. They pick Tuesday and Thursday this week. Only the three selected classes appear as commitments. The club cancels Thursday after Tuesday has been logged.

1. Tap **Skip** or **Replace** on Thursday. A reason is optional.
2. If replacing, choose another class or any activity, including something already done. Show the original and replacement together and ask whether it counts toward the original obligation.
3. For a Friday overlap, explain which booking conflicts and for how long. Allow the athlete to save anyway, edit or cancel without moving unrelated work.
4. Keep Tuesday's log, the other club and next week's choices intact. Report the actual activity once and retain the original for comparison.

## F09 · Approve only part of what the AI learned

The assistant learns about new home dumbbells, a preferred Sunday rest day and a one-week trip. The athlete approves the equipment, declines the permanent rest preference and confirms the trip's actual dates. Show the effect of these decisions on the proposed workouts. If the plan requires rejected equipment, show the affected sessions and let the athlete adjust them or accept the warning. On the next request the approved equipment is available, the rejected preference is absent and expired travel is excluded.

## F10 · Correct a past session or weight entry

An athlete changes yesterday's actual workout duration and corrects an older measurement. Recalculate weekly totals and the weight trend. The planned duration, current plan dates and most recent measurement remain intact. These are direct athlete actions. A later AI draft cannot overwrite them.

## F11 · Return after a month

At the first visit after a month of inactivity, the athlete sees a summary and can confirm, update or dismiss it. They dismiss it and go straight to logging. A week later there is no follow-up, including on a second device. A changed profile informs future prompts. Replacing or revising an existing plan remains a separate decision.

## F12 · Follow an entire program without another chat

The athlete accepts eight weeks at once. They open the handbook, see the training rationale and choose week three. Its focus and priorities explain why the same workout has different instructions this week. Today displays the resulting prescription directly. Editing Friday changes only that occurrence unless the athlete selects a broader scope. Week eight is already available, even if they never request an adjustment.

## F13 · Build manually and queue the next plan

An athlete creates a draft with a name, goal and dates. They select recurring classes, add one gym session, save it as a reusable workout and copy a week. SYLAR identifies commitments already present at the destination. Before the current plan ends on May 31 they schedule the new plan for June 1. A second overlapping proposal remains a draft. On June 1 the approved program starts once if its reviewed schedule is still valid.

## F14 · Pause and resume a plan

An athlete chooses **Pause plan** for a week away. SYLAR previews the plan sessions that will be suspended. Their regular club schedule remains visible. On return they can continue on the original dates, ask their AI for a revision or preview shifting the remaining work. They choose to preview a shift. The proposed shift overlaps a future camp. Show the affected dates and allow the athlete to override a session conflict, retain the original schedule or request a revision. A change to which primary plan is active requires an explicit cutover decision. The event date stays fixed unless the athlete changes it.

## F15 · Optional weekly check-in

At weekly review the athlete can record perceived difficulty, recovery, realism and a comment. Skipping has no effect on next week. Choosing **Adjust upcoming weeks** prepares a brief limited to the remaining period and selected feedback. Only approved future changes take effect.

## F16 · Complete, review and continue

After eight weeks, SYLAR shows completed versus planned sessions, actual hours, missed work and activity breakdown. The athlete may revisit individual entries, repeat the plan, prepare a continuation, start a different plan or keep tracking independently. When planning again they see a proposed summary, choose what to include and copy the resulting prompt. No previous chat access is assumed.

## F17 · Revise a goal during a plan

In week three the athlete changes the objective and updates the remaining structure. Show changes to the handbook, priorities and future sessions alongside any conflicts. Keep historical plan details, logged results and independent classes intact. A goal edit alone does not regenerate workouts. A fresh AI draft is optional.

## F18 · Plan as far ahead as needed

From Week, jump several months ahead. Pick a fixed class, browse a second club's timetable and leave two strength sessions flexible. Save without choosing exact times. Later give one workout a morning window and leave the other open. No weekly unlock, recurring planning wizard or end-of-week approval is required.

## F19 · Train spontaneously

Tap **Add training**. Choose **Start now**, **Schedule later** or **Log past training**. The athlete can fulfil a remaining weekly target, repeat a recent workout, open a saved one, move an upcoming workout, add a new activity or copy a prompt for a new workout. Finishing a flexible workout removes the open slot and creates one dated log. Extra activity stays visible even when no target applies.

## F20 · Override a warning

The athlete moves Thursday gym from 08:00–08:45 to 19:00–19:45. Class begins at 19:30. SYLAR displays both gym times and “Overlaps your class by 15 minutes.” **Keep original** leaves both bookings untouched. **Save anyway** keeps both at the athlete's chosen times. Retrying after a connection error cannot create a third booking.

## F21 · Return to an unscheduled week

The athlete opted into planning reminders. If the coming week is completely empty, offer a shortcut to that week. A single flexible target, intentional rest or a pause suppresses the reminder. Dismissal changes nothing. If the athlete already planned ahead, suppress the nudge. The athlete can schedule further ahead, log now or ignore planning entirely.

## F22 · Log a coach-led class

After evening MMA the athlete opens the class and marks it done. They can confirm the duration, then leave or add optional details such as grappling focus, three rounds, perceived effort and a note for next time. The class counts once with or without detail. No exercise list is required.

## F23 · Mix quick and detailed gym tracking

The athlete sees a bench press target of four sets of six and their latest recorded results. They check off two sets without numbers, record six reps at 80 kg on set three and five at 75 kg on set four. They mark the next exercise done in one tap. The next visit shows two measured sets and the other two as done without measurements.

## F24 · Substitute an exercise

The bench is occupied. The athlete uses another movement and can simply mark the planned item done. If they choose **Change exercise**, they select an existing movement or type a custom name. Only the recorded replacement receives any new measured results. The original workout remains available next time.

## F25 · Finish when time runs out

After 40 of 60 planned minutes the athlete has finished four of six exercises. They mark two skipped and choose **Partially completed**. The report shows 40 actual minutes, four done, two skipped and their chosen outcome. The athlete could also choose **Completed** if they met their goal. SYLAR leaves the remaining program intact. No regeneration, automatic shortening or make-up workout.

## F26 · Save a favorite

An imported plan contains twelve workouts. **My workouts** is still empty. The athlete saves one, duplicates it, edits the copy for home and schedules it for Friday. The original plan, its past workouts and the other saved version retain their instructions. Only Friday's actual training contributes to the new log.

## F27 · Pick up where you left off

On Tuesday the athlete checks two sets, enters a result and leaves the third exercise expanded. They lock the phone, switch apps and later reopen the morning session. The saved state and position return directly. Starting evening MMA does not close the morning session. On Wednesday, Tuesday's remaining work still opens from Tuesday. No time is added for the gap.

## F28 · Mark done in one tap

After training, the athlete taps **Done** on a 90-minute class. Attendance updates immediately. The planned 90 minutes stay visible as planned. No effort or actual minutes are inferred. An accidental tap can be undone, including when previous checklist marks exist. Later the athlete can add 80 actual minutes and effort 7 to the same log.

## F29 · Review effort without interrupting training

After saving F28 with both measurements, Progress includes 560 units of session load. Correcting the duration to 75 minutes changes that contribution to 525. Removing effort leaves attendance and the 75 minutes intact, removes that contribution and updates coverage. No prompt opens, and tomorrow's plan stays unchanged.

## F30 · Agree on strategy before generating a program

An athlete asks for a sustainable routine with two club nights. They leave duration open. The assistant verifies recent workload and time constraints, suggests eight weeks and explains how the gym work fits. The athlete asks for shorter mornings. The assistant revises its proposal and waits for agreement. After agreement the athlete copies the JSON back into SYLAR. No external agreement writes to the live calendar.

## F31 · Recover a long response

A twelve-week camp is truncated. SYLAR offers a correction message requesting numbered parts. The athlete pastes two parts, leaves the app and returns to see which part is missing. Pasting a duplicate causes no changes. Only when all parts pass validation does SYLAR show a single editable preview. Discarding it leaves the existing plan active.

## F32 · Edit a draft and retain its origin

The assistant proposes gym on Friday. The athlete moves it to Saturday in review. SYLAR recomputes totals and warnings. The athlete separately declines a proposed profile change and approves the plan. Later, they can compare the original Friday suggestion, the approved Saturday session and the actual workout. The declined profile value stays out of saved profile data and future prompts.

## F33 · Choose the identity of a changed program

Three weeks into an eight-week strength program the athlete imports a twelve-week conditioning proposal. Compare old and new goals, phases, dates, remaining sessions and independent commitments. **Revise current plan** keeps the plan identity and three weeks of results, creating a new version for future work. **Start a new plan** asks for a handover date, archives the previous program at that date and starts a distinct history. The preview makes clear how much time remains in either case. Cancelling changes nothing.

## F34 · Correct an automatic miss

Tuesday's class remains unchecked on Wednesday. At Monday 00:00 local time the athlete receives one grouped notice identifying Tuesday's class and any unfilled eligible flexible slots. They select **Log training**, enter what actually happened and return to the updated week. Six essential sessions originally showed 75% with one miss. Correcting that miss to completed raises consistency to 91.7%. Only the original slot changes.

## F35 · Choose what a replacement counts toward

The athlete substitutes a 45-minute run for 90 minutes of MMA. SYLAR asks “Count this run toward Tuesday’s MMA session?” Choosing yes links the run to the original obligation. Choosing no keeps the run as extra work and lets the athlete train later or skip the original. Both choices show one actual run, 45 minutes and no MMA attendance. The athlete can change the choice later.

## F36 · Convert an existing program

The athlete already has an agreed eight-week program in ChatGPT. They open **AI Planning → Convert an existing plan**, copy the instructions into that conversation and paste the result back. SYLAR previews all eight weeks. The athlete maps “Home” to their equipment and corrects one class time before applying. No original conversation or download is needed.

## F37 · Paste a standalone program

A signed-in athlete pastes a compatible new program with no earlier SYLAR request. SYLAR creates a new draft, shows unmapped references and lets the athlete choose local matches. The existing plan stays active. A requestless attempt to revise Friday is rejected with an explanation and a shortcut to start an authorized revision.

## F38 · Apply a selected proposal

A draft has a missing workout, a Friday overlap and a weekly time increase. The missing workout blocks application. After fixing it, the other two messages remain visible and **Apply changes** is available. The athlete excludes one proposed run, declines a profile suggestion and saves one workout. The preview updates before they approve. Only the reviewed changes take effect.

## F39 · Explore alternatives privately

The athlete renames a draft, duplicates it and edits the copy. The original is intact. They explicitly save a workout from the copy, then delete the copy. The saved workout, original draft and live calendar remain. No export or comparison screen is involved.

## F40 · Competition cancelled

On Wednesday the athlete selects **Cancel camp**. The preview shows that Friday's camp workout will be withdrawn and Thursday's independent club booking will stay. They confirm. Monday's log remains visible, Friday creates no reminder or miss, and the camp is archived as cancelled. SYLAR offers **Create a new plan** with AI or manually. The athlete can log Thursday's session before deciding.

## F41 · Competition postponed

The event moves from May 23 to June 13. The athlete selects **Postponed**, enters the new date and reviews the remaining camp manually or with their AI. A plan due to start June 1 now conflicts. SYLAR shows both dates, changed phases and affected sessions. The athlete resolves the overlap and approves a new version of the same camp. Completed work and regular classes stay intact. If the organizer has no new date yet, apply the [postponement hold](DOMAIN-MODEL.md#fight-camp-lifecycle). Hide the countdown and keep independent training available until the athlete approves the revision.

## F42 · Reflect after competition

From the camp summary the athlete records a result and a lesson, leaves the reflection empty and finishes. They can return to the archived camp to edit the note. Skipping every field also works. The next plan starts with no result attached. Only notes the athlete selects can enter its AI prompt.

## F43 · Reconcile two devices

The athlete changes a session note on their laptop. Their offline phone records the duration. On reconnect the same session shows both changes without a prompt. Next, both devices change that duration from 35 minutes, one to 40 and the other to 45. Show the two values in **Needs review**. The athlete selects 45 minutes. Keep the note, update the total once and show the same result on both devices. If they defer the choice, retain both edits.

## F44 · Activate after reconnecting

The athlete opens a saved draft offline. Explain that activation needs a connection and retain the draft. On reconnect, sync pending training first. A new club booking now overlaps Thursday. Refresh the preview and show the conflict as a warning. The athlete can approve it or edit the proposal. Reconnection alone never activates the plan.

## F45 · Delete a SYLAR account

In **Profile → Account**, the athlete reviews what permanent deletion removes. Cancelling returns to the unchanged account. To proceed, confirm the account online and explicitly choose **Permanently delete**. After success, return to the public landing page. Other devices lose server access and clear the deleted account's local records when they learn of deletion. A later signup using the same Google identity starts empty. The Google account and conversations with external AI providers remain outside SYLAR.
