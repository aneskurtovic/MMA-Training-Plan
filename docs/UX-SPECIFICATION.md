# Mobile and desktop experience

See the [approved refined hybrid direction and implementation sequence](refined-hybrid/README.md) for the eight signed-in screens and their [acceptance checks](refined-hybrid/ACCEPTANCE.md).

Design for an athlete holding a phone between activities. Put the next action first. Keep JSON within the exchange screen. All names below are working labels. Preserve English and Bosnian UI support and the language of user-entered content.

## First visit and required profile

The public landing page briefly explains SYLAR and offers **Continue with Google**. A failed or cancelled sign-in leaves the visitor on this page with a retry action. After sign-in, offer **Plan with your AI** first, then **Build manually** and **Just track**. Create or recover the same profile on every path. Remember the choice through setup. Resume interrupted setup with existing answers intact.

**Required minimum** — Ask only “What do you train now?” and “How would you rate your experience?” Allow “Getting started” or “Returning” without inventing an active sport. Automatically suggest local time zone and units with an edit control. Accept the defaults without an extra confirmation. The tracking path can proceed directly to the first log. The other paths invite the athlete to complete the fuller questionnaire. Save changes progressively. No medical or body data is needed to finish.

## The 1–2 minute questionnaire

Keep follow-ups conditional. Use short choices with optional detail. A person who only lifts weights should never have to select a club, stance or competition.

| Step | Ask in SYLAR | Further detail |
| --- | --- | --- |
| Athlete | How would you describe your training? | Self-rate from getting started through recreational, amateur or professional. Allow preparing for a first competition or returning after a break. |
| Activities | What do you train now, and what have you done before? | Multiple choices, custom activities, primary focus and experience per activity. Offer club, independent or both for current activities. |
| Priorities | Which goals matter most? | Rank selected goals. Ask “What would a good result look like for you?” in the athlete's own words. |
| Typical week | How many days including classes, and roughly how long per session? | Usual windows, doubles and rest preferences. No mandatory availability grid. Let the AI clarify constraints in plain language. |
| Club commitments | Fixed classes, choose each week, a mix, or none? | Allow multiple clubs. Known days and times are useful, but can be filled in later. |
| Equipment | What can you use? | Presets for full gym, club, home, outdoors and no equipment. Optional individual items and a description. A named location is optional. |
| Lifestyle | What affects your training week? | Optional work activity, shifts and typical sleep. Ask “What makes it easier or harder to train, and what do you enjoy or avoid?” |
| Review | Is this still accurate? | Edit any answer. Preview what will be shared before copying a prompt. |

MMA can stand on its own. Offer optional context such as striking and grappling within MMA. Ask about separate classes only when the athlete actually attends them. Someone who used to train BJJ can record that background without booking BJJ or implying a separate current workload.

## Optional physical profile and weight

Offer age, sex, height, current and target weight, physical limitations, and relevant competition weight class or stance. Support measurement units. Leave body-fat percentage out initially. Keep sensitive data out of prompts unless selected.

**Log weight** works without a plan. Show dated entries, latest measurement, a trend over a chosen range and an optional target. Allow backdating and correction. An athlete who never records weight can still use the full training experience. Entering current weight during setup creates the first dated entry. Use the latest by measurement time on the profile.

## Return after inactivity

On the first intentional visit after one month away, show a short summary of sports, priorities and commitments. Offer **Still accurate**, **Update profile** and **Dismiss**. Keep training accessible. Dismissal ends the invitation across devices for this absence. No follow-up is scheduled. The athlete may edit the profile manually at any time. Only a new month of inactivity can trigger another invitation. Background sync does not count as a visit. Opening SYLAR without logging a workout does.

## Layout and visual direction

Start with the next actionable session. Today must also make a second booking easy to spot and allow quick logging on an empty day. Keep weekly progress and plan context secondary. After a meaningful milestone, a simple “You completed all three planned sessions this week” is enough. Use neutral language for skips, misses and corrections.

- **Phone.** Keep Today, Week, Plan and AI reachable from the bottom bar. Label the active destination visually and for screen readers. Weight lives in the header, settings inside the profile menu. Preserve the selected day, session and unsaved edits when changing views.
- **Desktop.** Move the four destinations into a sidebar. Use adjacent space for the week alongside Today and a full-width seven-day calendar in Week. Keep the same session details, priority labels and controls. Narrow layouts should reflow without hiding actions.
- **Both.** Honor the dark palette even under a light system preference. Use readable contrast, visible focus, comfortable touch targets and text for states. Leave room for longer Bosnian labels. Camp changes the accent and adds event context while keeping navigation stable.

### Studio with Signal details

Use the [Studio + Signal study](visual-concepts.html) as the approved visual baseline. Studio (A) sets the hierarchy and typography. Signal (B) contributes the weekly ring and softer session cards.

| Element | Baseline treatment |
| --- | --- |
| Next session | Use Studio's large, high-contrast title and one prominent action. Keep time, duration and session details legible without imagery. Scale long titles and allow wrapping in either language. |
| Other sessions | Use Signal's softer, rounded rows with the activity, time and status. After completing the morning workout, feature the evening class and keep the earlier log accessible. |
| Weekly context | Place the segmented ring and a text count below the sessions on a phone and above the schedule in the desktop sidebar. Report sessions done out of scheduled sessions. Keep weighted consistency separate. Omit the ratio when there is no scheduled work. |
| Regular training | Charcoal surfaces, white action button, restrained mint for progress and completion. |
| Fight camp | Keep the layout and use a warm accent. Add a labelled countdown, phase and weekly focus. Follow the estimated date and postponement rules. |

The sample uses Anybody for display text, DM Sans for everyday reading and JetBrains Mono for brief labels. Keep the equipment artwork decorative and use the abstract Signal wave when the class is next. Use the study as the reference for accents, artwork, fonts and logo. Adapt spacing for readability, localization and touch targets.

**Try the study.** On a large screen, **Mobile** shows the same day in regular and camp modes side by side. **Desktop** opens the wider layout. On a phone, switch between **Regular** and **Fight camp**. Open the morning workout, check an exercise, return and resume, then mark it done. The MMA class becomes the next session. **Reset** clears sample progress. **Originals** revisits A, B and C for comparison.

The fictional Thursday, April 15, 2027, includes an 08:00 gym session and a 19:00 club class. Actions stay in memory and update both views for comparison. The study illustrates navigation and visual hierarchy in English. It has no authentication, storage, AI integration or real athlete data. The final screens must follow the full behavior below, including one-tap completion and bilingual support.

## Surfaces and actions

| Surface | Primary action | Important alternative or empty state |
| --- | --- | --- |
| Landing page | Continue with Google | Choose English or Bosnian. After sign-in choose AI, manual or tracking. |
| Today | Follow the next workout or log a class | Show later sessions, rest days and quick logging for extra activity. Without a plan, offer scheduling and a low-pressure invitation to create one. |
| Week | See bookings and completion by day | Add, move or skip once. Label Essential, Recommended and Optional separately from booking and completion status. Use text as well as color. |
| Plan | See the current week, phase, goal and remaining duration | Start a new draft, review upcoming changes or view past plans. Camp adds event countdown and phase emphasis. |
| AI planning | Review and copy the prompt | Resume a pending request, paste the response or return to the app later. Keep text fields usable without clipboard permissions. |
| Draft review | Accept after inspecting the full date range | Edit, reject or copy a correction request. Show additions, replacements, future cancellations, repeated commitments and conflicts. Offer overrides for scheduling warnings. Explain any invalid draft fields separately. |
| Guided session | Check off ordered instructions with sets, rounds, timings or notes | Resume directly after interruption or quick-log a shortened workout. Checking every block is optional. |
| Quick log | Mark done or choose a different outcome | Adjust actual duration. Effort, notes, club details and set data are optional. |
| My workouts | Start or schedule a saved workout | Save explicitly from a plan, duplicate, edit or reuse. |
| Progress in Week | Review actual training and planned outcomes | Open individual sessions, browse history or choose a summary for a new prompt. |
| Weight | Record a measurement | Review trends, change units or correct an entry. |
| Profile | Edit saved answers, places and regular schedule | Time zone, language, installation guidance, account sync status and recovery of pending changes. |

## Fight camp in Today and Plan

- **Create camp.** Ask for discipline, date and **Estimated** or **Confirmed**. Collapse optional event details under **Add details**. Suggest editable phases such as Foundation, Preparation and Fight week. Allow custom phases with any suitable duration.
- **Today.** Use a camp accent and a text label. For example, “Fight camp · 21 days to estimated date” followed by “Preparation · Weekly focus · Consistent attendance”. Keep the next workout and its usual actions directly below. Omit absent guidance. Regular training keeps its usual theme until activation.
- **Plan.** Show phase dates, event details and **Change date** or **Cancel camp**. For postponement show old and proposed dates and open the review of remaining training. Explain exactly which work ends before cancellation. Restore the usual theme after cancellation or completion.
- **Camp summary.** Offer optional **Result**, **Reflection** and **What would you change next time?** alongside the existing summary. No separate competition history screen.

## Account and device controls

- **Personal device.** Offer **Remember this device** for returning access and offline training. Explain that anyone with access to an unlocked trusted device could see local training. Keep a shared-device option without persistent offline access.
- **Offline.** Show where work is saved. Keep logging and edits available. For actions requiring a connection, explain why and retain the draft. Never present pending changes as synced.
- **Needs review.** Identify the session and field. For example, show “Duration on this device · 40 min” and “Duration in account · 45 min”. Let the athlete choose either value or defer. Keep unrelated edits.
- **Profile → Account.** Separate sign-out from permanent deletion. Explain pending device changes, deletion scope and limits on immediate removal from disconnected devices. Provide a clear cancel action. Show success only after the server confirms deletion.
- **Language.** Localize landing, training, planning, sync, errors and deletion in English and Bosnian. Changing the interface language preserves existing plan text, notes and the independent AI language selection.

## Interaction safeguards

- Give every primary action a visible label and accessible focus state. Keep error explanations next to the affected input. Never rely on color alone.
- Preserve the athlete's position through app switching. On return, lead with paste or resume. Avoid logging pasted content to analytics or error reports.
- Clearly distinguish **Saved on this device**, **Synced**, **Offline** and **Needs review**. Provide recovery when storage fails or another device changed the plan.
- Offer installation after the athlete experiences value. Keep the same core flow available in a normal browser. Browser-specific install or share support must never gate planning.

## Plan screens and decisions

- **Plan library** groups active, upcoming, draft and archived plans. Show dates and disposition, including completed, replaced or ended early. A draft can overlap another plan without crowding the calendar.
- **Plan detail** opens at the current week. Show date range, elapsed weeks, phase if present, weekly focus, completion by priority, scheduled minutes and actual minutes. Use separate labels for elapsed time and attendance. Make the full handbook and future weeks easy to browse.
- **Manual builder** starts with three questions about name, objective and dates. Show optional event and phases on demand. Let the athlete select regular bookings, save a workout, repeat it, copy a week or start from a previous program.
- **Edit preview** shows what changes, from when, and what remains untouched. Keep a single-session edit local by default. Surface overlaps and equipment issues beside the affected dates.
- **Weekly review** invites a quick check-in with optional notes. Keep the next week accessible without a response.
- **Completion report** separates training results from calendar progress. Offer a fresh plan with AI, repeat, continue from history or return to independent tracking. An early replacement opens an archive summary without claiming the athlete finished the program.

## Calendar interactions

- **Today** shows exact bookings in order, windows by label and anytime sessions in a separate group. Offer this week's flexible work without implying it is due today.
- **Week** shows seven days, weekly goals, flexible sessions and a way to choose from each club timetable. Let the athlete jump to any week and plan immediately. No Month screen or external calendar integration at launch.
- **Add training** starts with **Start now**, **Schedule later** or **Log past training**. Reuse recent sessions, templates, club options and open targets. Keep the manual path fast and the AI prompt path optional.
- **Move, copy or swap** uses tap-accessible actions. Show affected dates, current and proposed values and a warning for any conflicts. Support moving a day or copying a week with one preview. For repeated sessions, choose this occurrence, this and future occurrences, or the series. Preserve existing logs and one-off exceptions. Drag-and-drop is an enhancement.
- **Skip or replace** works directly on one session. A reason is optional. Replacement can be a different activity already done. Show both activities, ask **Count toward the original session?** and explain the effect of either choice. The athlete may save the activity before deciding. Give no inferred credit. Retain the original and count actual work once.

| Day state | Meaning |
| --- | --- |
| Planned rest | Recognize following the program without adding a workout or minutes. |
| Active recovery | An actual session that can be followed and logged. |
| Empty | Nothing scheduled. Neutral. |
| Unavailable | A personal constraint the athlete can override. |
| Training break | A deliberate interruption with its own date range. |

## Reminders

Offer separate opt-ins for a morning briefing, upcoming sessions, unresolved logs, planning the coming week, weekly review, phase transitions, plan ending and weight logging. Let the athlete choose timing or turn each off. No exact-time alert for a flexible session unless the athlete chooses a reminder time.

For weekly planning, send at most one opt-in reminder when the coming week is completely empty. A single confirmed class, dated session, flexible workout, weekly target, planned rest or deliberate break suppresses it. Timetable options alone do not schedule the week. Suppress stale reminders if the athlete has since planned the week. Dismissing a reminder, denying permission or leaving every day flexible never blocks use.

### Weekly close notices

At Monday 00:00 local time, show one grouped in-app notice if the previous week has any automatic misses. An example is “Two sessions marked missed last week · Review”. Include each session's name and original scheduled time, window, day or week. Offer retrospective logging or correction for each entry. Keep the remaining entries actionable as others are resolved. System push requires permission. Denying push leaves notices available inside SYLAR. No forced dismissal or weekly review.

### Plan controls

- **Pause plan** offers a date range and preview of sessions on hold. Returning athletes can continue on original dates, preview shifted remaining work or ask AI for a revision.
- **Import a changed program** shows **Revise current plan** and **Start a new plan** side by side with the old and proposed dates, goals, phases, sessions and effect on history. Recalculate before approval. A simple single-workout patch needs no plan identity decision.
- **Consistency** shows the essential breakdown. For example, “75% · 4 complete, 1 partial, 1 missed · 6 essential”. Partial and stopped early each earn half a point. Show recommended work separately and optional work as extras. Keep actual duration and attendance separate.

## Workout detail at launch

Use the same session screen for classes and workouts. Let the content determine which controls appear.

- **Coach-led class.** Show title, duration and quick completion. Place optional discipline, focus, rounds, intensity and notes behind **Add details**.
- **Guided activity.** Show ordered steps with done and skip actions. A single written step is sufficient for an unfamiliar activity.
- **Gym workout.** Lead with the movement and target, for example “Bench press · 4 × 6 · 80 kg”. Keep previous performance accessible beside it. Expand for individual set marks, actual weight and reps, and optional instructions. Make a simple completion mark as easy as detailed logging.
- **Change exercise.** Allow selection or free entry. Never force a substitution dialog when the athlete just wants to mark the item done. Keep catalog material secondary.
- **Finish.** Let the athlete select completed, partially completed or stopped early. Present only known comparisons. Four checked sets with two recorded loads must not display four measured loads. Unchecked items can remain unrecorded. Keep the original target available.

## Live training interaction

**Today → session.** Opening the card shows the full checklist with the session title and compact progress. Expand an exercise in place to see targets, previous results, notes and optional measurement fields. Keep plan context secondary. Open any exercise in any order. **Start workout** is a shortcut to this view. Athletes may read or begin checking items without pressing it.

**During training.** A single tap marks a set or exercise done. Allow edits, skips and reversing marks. Never prompt for proof, force athletes through unchecked items or ask them to confirm suggested numbers after every set. If a basic countdown is available, it runs only on a manual action and never drives workout state. Allow normal phone locking.

**Returning.** Tap the same session in Today or Week to return to the last exercise with previous input intact. No abandonment dialog, resume wizard or requirement to finish another session first. The next day, yesterday's work remains under yesterday.

**Finishing.** One short sheet shows status, editable actual minutes, optional effort and notes. Only show exercise and set comparisons when useful. Keep **Save workout** immediately accessible. On the session card, **Done** bypasses the sheet. Show a brief “Workout saved” message with **Undo** and **Edit details**. Keep editing available after the message disappears.

**Progress in Week.** Use a compact summary above the existing days. For example, “3 sessions · 75 min recorded across 2 of 3 sessions”. If work was scheduled, add a line such as “2 done · 1 partial · 1 pending”. Show skips and misses separately when present. Use the existing consistency rule for closed weeks with eligible work. Leave out percentages when there is nothing to score.

Tap a day to review or correct the underlying sessions. Keep training load with coverage and the activity breakdown in the weekly details. Reuse the summary for a finished plan. No separate analytics screen or extra finish questions are required.

## Planning with AI

Use **AI** as the navigation label for **AI Planning**. Contextual actions such as **Replace with AI**, **Adjust next week** and **Continue this program** open the same feature with a visible scope. Show **Paste AI response**, **Convert an existing plan** and the athlete's drafts alongside the planning tasks.

Default action labels are **Copy instructions for AI**, **Paste AI response**, **Review training plan** and **Apply changes**. Show the original structured response under **Advanced** only. The athlete should be able to fix a plan without knowing JSON syntax.

- **Start.** Choose one of the [six planning tasks](AI-INTEGRATION.md). Show optional dates or duration and one field for additional instructions. Keep language, research and context controls accessible without a configuration wizard.
- **Copy.** Offer a preview of the personalized prompt with editable sharing choices. Explain that the assistant should discuss strategy first and return JSON after agreement. Keep the paste action accessible when the athlete returns.
- **Import.** Accept a complete response, standalone program or numbered parts. Show progress such as “3 of 4 parts received · missing part 2”. Keep partial work separate from the active program. For invalid data offer **Copy correction request** and, when the structure permits, **Edit plan**.
- **Review.** Summarize the objective, dates, phases, weekly workload, distribution by activity, flexible work and existing plan impact. Open any week or workout to edit it. Show changes to commitments, profile suggestions and warnings separately. Recheck changed values before the athlete approves.
- **History.** Let the athlete distinguish the AI proposal, the version they accepted, later changes and actual results. Avoid saving the surrounding chat.

### One review screen, three presentation levels

| Level | Example | Interaction |
| --- | --- | --- |
| Error | “Week 4 is missing. Ask your AI to include it.” | Identify the item, offer a correction action and disable applying until fixed. |
| Warning | “Friday’s gym session overlaps your class by 15 minutes.” | Use a prominent icon and label. Show old and new values and an edit action. Keep approval enabled. |
| Information | “Training time changes from 300 to 360 minutes per week.” | Show a neutral comparison. Keep approval enabled. |

A warning does not add a checkbox, confirmation modal or second approval step. When findings coexist, errors alone prevent application. Recheck totals and findings immediately after an edit or exclusion. Excluding a proposed session from this draft leaves existing live records intact.

### Draft list

Show name, date, planning period and review state. Offer **Open**, **Rename**, **Duplicate** and **Delete**. Saving a single workout is an explicit action inside its detail screen and never activates the draft. No file manager, export menu or side-by-side comparison is needed at launch.
