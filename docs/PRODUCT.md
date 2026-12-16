# SYLAR

**What am I training today, and how does it fit my plan?**

SYLAR helps individual athletes follow a training program in everyday life. Open Today, see the next session, follow it and record what happened. Tomorrow's schedule is useful even if the athlete has never created a plan.

This is the working specification for the next version. [PLAN.MD](../PLAN.MD) describes the original planner. [User flows](USER-FLOWS.md) and [invariants](INVARIANTS.md) distinguish proposed behavior from agreed product decisions.

## Batch 01 · Product decisions

| Decision | Consequence |
| --- | --- |
| Name and audience | Use **SYLAR**. Start with the founder and friends. Design around recreational combat sports and amateur competition. A gym-only athlete should be able to finish setup without selecting a combat sport. |
| Everyday experience | Lead with today's sessions and make it easy to see how they fit the full program. Keep scheduling and logging available without a plan. |
| AI first | Recommend creating a plan with the athlete's preferred external AI. Keep manual creation and independent tracking accessible. |
| Athlete profile | Save reusable questionnaire answers in an editable profile. Use relevant answers to prepare the initial AI brief. Let the AI clarify missing details like exact club times. |
| Plan model | Allow zero or one active primary plan. Give each plan a date range. Independent recurring commitments can continue indefinitely. |
| Fight camp | Prepare a new plan using the current plan and relevant history. Keep the current plan active while reviewing the camp. Archive the previous plan when the athlete accepts the replacement. |
| Planning guidance | Give the AI guidelines and athlete preferences up front. Surface unresolved concerns on review. Separate flexible preferences from rules that protect the athlete's data. |
| Ownership | Work within one athlete's account. Cross-user collaboration is outside the initial scope. |

## Batch 02 · Athlete profile and onboarding

| Decision | Meaning for the first release |
| --- | --- |
| Account | Google sign-in for personal use. Batch 11 supersedes the earlier demo proposal. |
| Saved profile | Every personal route uses one editable athlete profile, including manual planning and tracking only. Offer **Plan with your AI**, **Build manually** and **Just track** after sign-in. |
| Questionnaire | Aim for 1–2 minutes with optional detail. Gather a broad picture in SYLAR. Let the external AI explore scheduling and constraints conversationally. |
| Background | Let athletes describe their level, select multiple activities and a primary focus, and give experience per activity. Separate past experience from active club or independent training. |
| Goals | Rank multiple priorities and allow a free-text ambition. |
| Regular training | Support fixed commitments and multiple memberships. Account for clubs where athletes choose from the timetable each week and classes can change midweek. |
| Equipment and lifestyle | Use equipment presets with optional item selection and free text. Locations are secondary. Combine a few structured lifestyle questions with a guided free-text answer. |
| Measurements | Optional personal measurements. Weight tracking has its own logging and trend experience, independent of a fight camp. |
| Control | The AI can suggest profile updates alongside a plan. Review each lasting change separately. Athletes can edit their profile, plans and past training at any time. |
| Returning athlete | Offer one profile check on return after a month of inactivity. Dismissal ends the invitation for that absence. |

The [required profile](UX-SPECIFICATION.md#first-visit-and-required-profile) needs only current activity or starting status and self-rated experience. Detailed personal information, an AI conversation and an active plan remain optional.

## Batch 03 · Training plans

| Decision | Meaning for the first release |
| --- | --- |
| Complete program | Support custom dates, including partial weeks. Generate a followable plan for the entire period in one exchange using reusable workouts, progression and exceptions. Subsequent AI conversations are optional. |
| Plan handbook | Include the purpose, strategy, rationale, expected outcomes, equipment, individual considerations, recovery and progression guidance. Allow benchmarks and sources. Detailed nutrition is a later discussion. |
| Weeks and phases | Each AI-generated week explains its focus and priorities alongside the schedule. Phases are optional. SYLAR computes counts and minutes from actual calendar entries. |
| Athlete control | Allow changing goals, structure, future weeks, sessions, exercises, duration and location. Preserve original prescriptions and logs. Show the impact before applying changes. Never automatically move missed work. |
| Scheduling plans | Keep multiple drafts, one active primary plan at most, non-overlapping upcoming plans and an archive. Show the proposed transition before replacing a current plan. Preserve the previous program for a possible continuation. |
| Reflection | Encourage an optional weekly check-in. Completing the period produces a report and a selectable summary for the next prompt. Repeating a program, preparing the next one and continuing independently are equally valid exits. |
| Manual builder | Start from title, objective and dates. Add optional event and phases, reference regular commitments, copy a week, repeat or duplicate a session, save workout templates or duplicate a previous plan. A manually created plan can grow over time. |

The [lifecycle](DOMAIN-MODEL.md) covers plan pauses, weekly close and consistency. See [flows F12–F17](USER-FLOWS.md) for examples.

## Batch 04 · Calendar and weekly scheduling

| Decision | First release |
| --- | --- |
| Navigation | Today for doing the work, Week for planning. Jump directly to any future week. Defer Month. |
| Time precision | Support an exact time, a customizable window, any time on a chosen day, or a flexible session within a week. An exact start is always optional. |
| Club attendance | Save fixed attendance, a full timetable to choose from, or both across clubs. Timetable entries remain options until selected. |
| Flexible targets | A plan can require three MMA sessions in a week while leaving their dates open. Show the target, what is placed and what is completed separately. |
| Life changes | Skip a session or replace it with another activity in a few taps. Keep the original for review. No cancellation form or explanation required. |
| Add training | Start now, schedule for later or log something already done. Reuse saved and recent workouts, fulfil a flexible target, move a session or prepare an AI prompt. |
| Athlete discretion | All scheduling warnings can be overridden. Show the old value, proposed value, reason and consequence. Preserve the choice to keep the old value. |
| Calendar actions | Prioritize mobile move, copy and swap actions, including moving a day and copying a week. Drag-and-drop is a desirable enhancement. |
| Rest | Recognize planned rest as following the plan. Distinguish active recovery, empty days, unavailability and a break. |
| Reminders | Offer configurable opt-in reminders. Only suggest planning next week when it is completely empty. Flexible targets count as plans. Planning is available at any time, as far ahead as needed. Never require weekly confirmation. |
| External calendars | No calendar integration, export, subscription or sync in the initial release. |

## Batch 05 · Sessions, workouts and exercises

**The athlete decides how much to record.** A single session model supports a coach-led class with a name and duration, a guided sequence of steps or a structured gym workout. All three can be completed quickly.

| Decision | Launch behavior |
| --- | --- |
| Classification | Standard reporting categories with custom activities and session names. |
| Gym tracking | Sets, reps, weights and previous performance. Keep advanced details out of the default view. |
| Exercise names | Reuse a catalog exercise when available. Accept named custom exercises from the athlete or their AI without requiring a catalog match, image or video. |
| Logging | Mark the whole session, individual exercises or individual sets. Recording actual numbers is optional. |
| Substitutions | The athlete can record a replacement or simply mark the intended work done. No required explanation or app edit. |
| Time pressure | Keep the agreed workout visible. Let the athlete mark what they did and what they skipped. No automatic shortening or requirement to request a new plan. |
| Club training | Quick completion first. Offer optional discipline, training focus, sparring participation, rounds and duration, intensity, perceived effort, notes and skills to revisit. |
| Outcome | The athlete chooses completed, partially completed or stopped early. Show planned and actual values separately wherever known. |
| My workouts | Save a workout explicitly to a personal library. Let athletes start, schedule, duplicate, edit or reuse saved copies. Original plan workouts stay accessible. |

## Batch 06 · Training on the day

| Decision | Launch behavior |
| --- | --- |
| Workout view | Open the full checklist and expand any exercise for set details, prior results and instructions. No forced order. |
| Starting | Read instructions, start working through them or mark the session done straight from Today. Starting is optional and never starts an elapsed clock. |
| Completion | Trust a tap on **Done**. No second confirmation or compulsory set entry. Keep actual measurements separate from prescribed values. |
| Resume | Save progress against each occurrence. Tap the same session on its day to pick up where it was left, including after a lock, app switch or restart. Several sessions can remain unfinished. |
| Timer | A basic, manually operated countdown is optional. No automatic timer, session counter, timer suite or screen wake lock. |
| Finish | Choose the outcome and record actual duration, optional effort and notes. One-tap completion also offers undo and a path to edit later. |
| Progress | Calculate training load from actual minutes and perceived effort when both are recorded. Keep this in progress reporting. |
| AI | Defer a dedicated post-workout AI review. Existing planning and weekly review remain on demand. |

## Batch 07 · External AI planning

| Decision | Launch behavior |
| --- | --- |
| Planning tasks | Create a program, prepare for competition, revise remaining training, plan next week, continue a previous program or replace one workout. |
| Setup | Ask for the task, optional duration or event date, and optional instructions. Select relevant context automatically and let the athlete review and remove it. |
| Interview | The prompt asks the assistant to adapt its coaching style and question depth to the athlete. Ask related questions in small batches. Avoid repeating confirmed facts. |
| Strategy | For a new program, present the objectives, workload, weekly pattern, progression and trade-offs. Wait for agreement before generating JSON. Activation is a separate decision inside SYLAR. |
| Quality | Maintain reusable planning principles and sport-specific guidance. Research is optional, especially useful for complex programs and camps. Browsing is never required. |
| Language | Default to the athlete's language. Permit other languages for the interview and plan text. Preserve stable English schema keys, codes and references. |
| Transfer | Prefer one compact JSON response. Support numbered parts for longer programs. Collect and check the entire proposal before applying any of it. |
| Recovery | Remove harmless formatting only. Offer correction text and manual editing when data needs fixing. |
| Approval | Review and edit the proposed program in SYLAR. Keep the original structured proposal, approved version, meaningful revisions and actual results separately. Keep private chat transcripts outside SYLAR. |

See [AI planning](AI-INTEGRATION.md) for the workflow and [exchange design](AI-EXCHANGE-SCHEMA.md) for proposed field names. For a structural change, the athlete decides at import whether it revises the existing plan or replaces it.

## Batch 08 · Import, review and drafts

| Decision | Launch behavior |
| --- | --- |
| Entry points | **AI Planning** is a permanent destination. Plan, session, weekly review and completion screens open the same workflow with the relevant context selected. |
| Input | Accept replies to a SYLAR prompt and compatible standalone programs pasted as new drafts. Offer **Convert an existing plan** for athletes who already have a program in an external conversation. |
| Review | Only errors block applying a proposal. Warnings highlight concerns. Informational changes explain differences. Both use the normal approval action without a separate acknowledgment. |
| Selective approval | Edit the full proposal, exclude individual sessions, approve profile suggestions separately and explicitly save individual workouts. Recalculate after edits. Arbitrary partial imports wait. |
| Drafts | Keep multiple named drafts until the athlete deletes them. Support rename, duplicate, edit and delete. Each stays separate from active training. |
| Interface | Lead with plain-language actions and corrections. Keep the original technical payload behind an advanced view. |
| In-app scope | No user-facing plan downloads, account backup downloads, print view, PDF, Excel or Markdown exports in the MVP. Copying AI instructions and pasting replies remain part of the approved workflow. |

## Batch 09 · Progress essentials

**Decision.** Keep the training history needed for later analysis from the first session. Keep launch reporting small and use the information athletes already provide. One tap still finishes a session.

**Proposed minimum.** Answer two questions in Week. How much did I train? How much of my plan did I follow? Show actual sessions and recorded minutes, then planned outcomes where applicable. Open a session for details or corrections. Reuse the same summary at plan end. Keep previous exercise results in workouts and weight history in Weight.

Save detailed charts, period comparisons, records, streaks, awards and automated coaching insights for later. No additional questionnaire or usage tracking is needed for progress.

## Batch 10 · Fight camp

A camp is a dated training plan for a competition. It shares Today, Week, Plan and workout logging with regular training.

| Decision | Launch behavior |
| --- | --- |
| Setup | Require discipline and a confirmed or estimated competition date. Let the athlete add the competition name, weight category, weigh-in date, format, rounds, personal objectives and context. Leave deeper questions to the external AI. |
| During camp | Give the active camp a distinct visual theme. Surface the countdown, current phase and weekly focus alongside today's training. Label estimates clearly. |
| Phases | SYLAR suggests a starting structure. The athlete or their AI can customize the names, dates and number of phases. The athlete approves the plan. |
| Cancelled competition | End the camp as cancelled. Offer a new plan. Keep independent training available and leave the prior plan archived. |
| Postponed competition | Revisit the remaining camp for the new date. Review and approve the revised schedule before applying it. |
| After competition | Offer an optional result, personal reflection and lessons learned on the camp summary. Skipping them never blocks finishing the plan. |
| Out of scope | No fight-week logistics checklist or separate competition record in the MVP. |

## Batch 11 · Accounts, offline training and privacy

| Decision | Launch behavior |
| --- | --- |
| Public entry | A landing page with **Continue with Google**. Google is the only sign-in method. No interactive demo or guest mode in the new application. |
| Returning athletes | Remember sign-in across visits on trusted personal devices. Keep signed-out and shared-device access separate. |
| Offline training | View, follow, complete and edit training already available on the device. Save changes locally and synchronize automatically on reconnect. Require an online account and revision check to activate a plan. |
| Concurrent edits | Merge independent changes automatically. Ask the athlete to resolve only incompatible edits. Preserve both values until resolved. |
| Account deletion | Provide permanent deletion with clear confirmation. Include the account, profile, training history, measurements, plans, drafts and other associated personal data. |
| Product analytics | Keep basic aggregate usage counts inexpensive and separate from athlete progress. Exclude personal and training data. |
| Languages | Support English and Bosnian throughout the interface. The athlete can choose a different language for AI conversations and plan content. |

## Batch 12 · Visual identity and navigation

| Decision | Launch behavior |
| --- | --- |
| Identity | Premium, minimalist athletic design. Dark only. Use mostly monochrome surfaces and restrained accents. Keep the camp theme recognizable through the countdown, phase and focus as well as color. |
| Mobile | Persistent bottom destinations in order **Today**, **Week**, **Plan**, **AI**. The header gives access to weight tracking and the profile menu, including settings. |
| Today | Lead with today's sessions. Keep the current plan and weekly progress brief. |
| Desktop | Use a sidebar and give planning more room. Show a wider weekly calendar. Keep the same actions and training state across devices. |
| Voice | Professional and direct. Offer occasional encouragement tied to actual progress. |

**Selected direction — Studio (A) with touches of Signal (B).** Studio has the strongest influence. Keep the workout first, with bold type and a mostly monochrome palette. The [updated study](visual-concepts.html) borrows Signal's compact weekly ring and rounded secondary card. Use this combination as the implementation baseline. Use one design for regular training and camp. The comparison controls belong only to the prototype.

## Batch 13 · Final product decisions

**Delivery scope.** Build the working MVP before investing in tests. The user flows and invariants describe product behavior. Defer test infrastructure and test implementation until the MVP is in place.

| Topic | Agreed behavior |
| --- | --- |
| Minimum profile | Require only current training activity or starting status and self-rated experience. Suggest local time zone and units automatically. Everything else can be completed later. |
| Consistency | Score only eligible essential sessions. Completed earns one point, partial or stopped early earns half, and skipped or missed earns zero. Show recommended work separately and optional work as extras. |
| Weekly close | At Monday 00:00 in the athlete’s time zone, mark unresolved obligations from the previous week missed. Group all automatic misses for that week in one in-app notice with individual corrections. |
| Postponement without a date | Hide the countdown and suspend outstanding camp-only obligations until the athlete approves a revision. Preserve independent training. |
| Return after inactivity | Offer a single optional profile check after one month away. Dismissing it ends the check for that absence. Never schedule a seven-day reminder. |
| Visual design | Adopt [Studio with Signal details](UX-SPECIFICATION.md#studio-with-signal-details) as the implementation baseline. |

## Decisions across batches 01–07

| Situation | Athlete experience |
| --- | --- |
| New strategy during an active plan | Review the effects of changing goals, phases or duration. Choose **Revise current plan** or **Start a new plan**. Only the athlete selects the outcome. |
| Session priority | **Essential** is core work, **Recommended** is valuable when circumstances allow and **Optional** is extra. Use the same labels in manual planning, AI drafts and reports. |
| Missed session | Mark unresolved due work missed at the end of the week. Always notify the athlete when this happens, keep the original scheduling details and allow corrections later. |
| Interruption | Provide an explicit **Pause plan** action with a date range. On return, continue the original calendar, preview shifting the remainder or request an AI revision. |
| Consistency | A completed essential obligation earns one point. Partial and stopped early each earn half. Four completed, one partial and one missed out of six yield 75%. |
| Substitute activity | Ask whether the replacement fulfils the original obligation. Preserve both the prescription and actual activity regardless of the answer. |
| Planning nudge | Only an entirely empty week qualifies for the optional reminder. Any planned work, including undated weekly work, suppresses it. Never block the athlete. |

## Starting points for a plan

Use these as examples during onboarding and in the AI brief. Allow the athlete to describe a different goal.

| Starting point | Example of success |
| --- | --- |
| Consistency | Keep a realistic weekly routine for the next month. |
| Development | Improve conditioning over eight weeks alongside club training. |
| Strength | Complete a twelve-week strength program with access to a gym. |
| Competition | Prepare for a specific event with a dated camp. |
| Return to training | Rebuild a routine after time away. |
| Maintenance | Keep up a sustainable routine. An athlete who wants an indefinite schedule can use recurring sessions alone. |

## Confirmed AI and mobile decisions

1. **Answer once in SYLAR.** An initial questionnaire gives the athlete a reusable starting profile.
2. **Copy a complete prompt.** The athlete reviews what they will share and pastes the prompt into Google AI Studio, ChatGPT or another assistant of their choice.
3. **Have a detailed conversation.** The prompt directs the assistant to ask follow-up questions, resolve constraints and agree on the plan with the athlete before generating JSON.
4. **Paste JSON back into SYLAR.** SYLAR validates the draft, previews its effect and lets the athlete accept it. The exchange works with text alone. See [AI planning](AI-INTEGRATION.md).

SYLAR incurs **zero AI inference cost**. The athlete uses their own provider under that provider's pricing, limits and privacy terms. Hosting and database costs are separate. No AI integration setup, callback, API key or hosted model is required for this flow.

Make SYLAR an installable progressive web app (PWA). Keep normal browser access. Athletes should be able to open an already loaded day at the gym, follow it and record actual training with poor connectivity. See [architecture](ARCHITECTURE.md) for proposed offline behavior.

## Future backlog

- Revisit side-by-side draft comparisons and importing selected fragments such as one week of a longer plan after testing the basic draft workflow.

- Standalone AI analysis of past performance, single-session debriefs, nutrition planning and importing a club timetable through AI can follow later. Manual timetable entry and selecting classes remain launch features.

- Consider optional home versions, specialized circuit and interval controls, advanced gym analytics and richer illustrations after validating the basic experience. Existing illustrations can remain available. Do not require alternate versions, automatic substitutions, videos or a complete exercise encyclopedia for launch.

- Share a reusable plan with another athlete and import a copy into their own schedule. Keep the original owner's identity, logs, notes and private location details out of the copy. This is separate from importing your own AI draft.
- Reconsider a temporary read-only context link, downloadable AI files or a mobile share target only if transfer friction warrants them. The original 15-minute magic link and direct chatbot submission proposal is superseded. Neither is a launch dependency.

## Discovery sequence

Batches 01–13 cover training, external AI planning, draft review, progress essentials, fight camp, account access and visual direction. The [implementation handoff](IMPLEMENTATION-PLAN.md) records proposed defaults, outstanding questions, milestones and acceptance scenarios. A proposal in these documents is not evidence that the feature exists.
