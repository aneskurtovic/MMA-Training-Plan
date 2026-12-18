# SYLAR refined hybrid implementation plan

Approved visual direction · 18 December 2026 · planning baseline `d9d6017` on main. Implementation and runtime verification are still pending.

The goal is a phone that works between sets and a desktop that makes a whole week legible. Keep the same athlete records, actions and destinations at every width. The four boards define hierarchy, tone and composition. The [acceptance checklist](ACCEPTANCE.md) resolves differences in their illustrative content.

| Screens in reading order | Phone, left to right | Desktop, two by two |
| --- | --- | --- |
| Today, Workout, Week, Plan | [Training mobile](training-mobile.png) | [Training desktop](training-desktop.png) |
| AI planning, Weight, Profile, Weekly review | [Management mobile](management-mobile.png) | [Management desktop](management-desktop.png) |

## Preview the approved mockups

Each phone board reads left to right. Each desktop board follows the same order across the top row, then the bottom row.

<details>
<summary>Today, Workout, Week and Plan</summary>

![Mobile views of Today, bench press logging, the weekly agenda and fight camp](training-mobile.png)

![Desktop views of Today, bench press logging, the weekly calendar and fight camp](training-desktop.png)

</details>

<details>
<summary>AI planning, Weight, Profile and Weekly review</summary>

![Mobile views of AI planning, weight history, athlete settings and weekly review](management-mobile.png)

![Desktop views of AI planning, weight history, athlete settings and weekly review](management-desktop.png)

</details>

## Boundaries

Use [product invariants](../INVARIANTS.md), [user flows](../USER-FLOWS.md) and current working behavior to review every change. Record discrepancies before replacing controls. Preserve [storage and synchronization](../PLANNER-STORAGE.md), auth, routes, IDs, permissions, validation, locale keys, backup formats and AI exchange schemas. No migration, new service, external model calls or new analytics. Keep the signed-out experience, guest planner and legacy tools working. Redesign only the signed-in surfaces listed here.

The desktop search icon, avatar, example notifications, names and sample metrics are illustrative. Omit unsupported actions. Use existing account imagery only when already available, otherwise initials. Keep reminder settings accessible. Weekly review stays part of Week and Today. A workout stays attached to its occurrence. The eight designs do not require eight new routes.

## Shared foundation

- **Shell.** Work in [the Svelte page](../../src/routes/+page.svelte), [destination mapping](../../src/lib/shell.ts) and [shell CSS](../../src/lib/shell.css). Keep Today, Week, Plan and AI in that order. Retain direct Weight and Profile actions, language switch, install, connection status and account controls. Preserve back navigation, reload and legacy aliases. Keep offline, sync conflict and camp hold notices visible before relevant actions.
- **Layout.** Start with the existing phone breakpoint through 740 px. Use 16 px gutters, safe-area padding and the existing 64 px bottom navigation. Put the workout action bar in its place during execution with an explicit back path. At 741–1149 px use top navigation and stack content when columns cannot fit. From 1150 px use a centered workspace up to 1440 px with 24–32 px gutters, 24 px gaps and roughly 60/40 main and supporting columns. Let Week span the full width. Reflow on zoom. Share one form and one set of handlers across widths so rotating a device preserves edits.
- **Type and color.** Keep locally hosted Anybody for the slanted SYLAR wordmark and DM Sans upright elsewhere. Use tabular numerals for times, set results and trends. Start at 30/38 px phone/desktop headings, 16 px controls, 14 px supporting text and 48–64 px active measurements. Test Bosnian diacritics. Use near-black #0B0B0B, charcoal #191919, graphite #303030, warm white #FAFAFA and muted #ADADAD. Use #FF5036 with black text for the main action, dark rust and a labeled marker for selection. Check actual contrast including controls and focus. Graphite dividers alone cannot identify an input.
- **Components.** Consolidate existing primary, secondary, destructive and busy button states, numeric fields, section headings, status rows, empty states, confirmations and error summaries. Use 8 px spacing increments, 12 px panels, 44 px minimum hit areas and 56 px workout targets. Provide visible focus, keyboard operation, text equivalents for charts and status announcements after saves. Keep press feedback short and support reduced motion. Respect the software keyboard and sticky bars.
- **CSS scope.** Audit feature-scoped styles and [legacy planner CSS](../../planner/style.css) before changing shared variables. Map existing studio tokens to semantic roles inside the signed-in shell first. Migrate one feature at a time. Check overlays and legacy dialogs against both surfaces before removing overrides.
- **Photography.** Use licensed or owned monochrome strength, conditioning and MMA imagery matched to the actual session or camp. Reserve photo space on Today and Plan, use a dark scrim and keep all text in HTML. Provide a neutral charcoal fallback for unknown activities, recovery, offline and failed downloads. Use responsive local crops, empty alt text for decorative images and fixed aspect ratios. Never ship the board screenshots as UI assets.

## Delivery sequence

| Batch | Deliverable | Exit condition before moving on |
| --- | --- | --- |
| 0 | Record baseline routes, action inventory, screenshots and sample records in a disposable account | Each existing control has a destination in the redesign or a documented unchanged path |
| 1 | Shared shell, tokens, controls and responsive navigation | Signed-in, signed-out, offline and legacy navigation work at phone and desktop widths |
| 2 | Today then Workout | One occurrence can be opened, resumed, logged, corrected and undone without duplication |
| 3 | Week then Weekly review | Schedule changes and corrections agree across Today, calendar and summary |
| 4 | Plan then AI planning | Manual and external-chat paths preserve independent classes, logged history and draft isolation |
| 5 | Profile then Weight | Initial setup, returning athletes and mixed-unit history all work |
| 6 | Cross-screen review, localization, offline and installed-app checks | Complete the [release checks](ACCEPTANCE.md) and record residual issues |

Use a separately reviewable commit per screen after the shared foundation. Keep each batch usable with the remaining older screens. Revert a failing presentation commit before proceeding if it changes saved data or removes a path. Never roll back an athlete's records to undo a styling change.

## 1. Today

**Owner** [Today.svelte](../../src/lib/training/Today.svelte), [TrainingReminders.svelte](../../src/lib/review/TrainingReminders.svelte) · `#today`.

**Phone.** Show the date, next eligible session photo, title, placement, location and duration. Put Open or Resume within the first viewport. Below it show later bookings, unfinished work and a compact review entry. Make Add training and Templates reachable from the header. Keep flexible work, recent history, week totals and upcoming items in clearly named sections.

**Desktop.** Place the next session left and agenda right. Below, pair history with week status. Use one instance of each occurrence per agenda group. Preserve plan warnings, notes, quick completion, details and undo.

**Behavior.** Bind to the existing next-session and in-progress selectors. Use Start only when that action really starts the workflow. A missed run without progress offers the appropriate logging action. Empty, rest, all-done and no-plan days still offer independent logging. Never move missed work automatically.

## 2. Active workout

**Owner** [Today.svelte](../../src/lib/training/Today.svelte), [SetRow.svelte](../../src/lib/training/SetRow.svelte), [StepEditor.svelte](../../src/lib/training/StepEditor.svelte) and [workout validation](../../src/lib/training/workout.ts) · `#today:<occurrenceId>`.

**Phone.** Show exercise name, set position and tappable progress markers. Stack load and reps with large minus/plus controls and direct decimal or integer entry. Keep the unit, prescribed target and actual value distinct. Put rest, Complete set and Skip set within thumb reach. Expose step list, previous results, substitutions/reset and session finish separately.

**Desktop.** Select a row in the left set table to edit it on the right. Show prior measurements, pending targets and rest controls without scrolling away from the active set. For long lists scroll the selection into view.

**Behavior.** Use the existing parser, units and update paths. Increment reps by one and allow exact load input. Keep untouched targets as hints. A status-only completion must not manufacture measured results. Save edited measurements once, advance only after success and preserve drafts on error. Keep clearing measurements separate from clearing status. Preserve read-only logged records, skipped steps, class details, untimed checklists, template editing and finish with actual duration, effort, outcome and notes. Never finish the session on the last set automatically.

**Timer dependency.** The existing timer is in [planner/app.js](../../planner/app.js). Check its lifecycle before exposing controls in Svelte. Share its behavior with an explicit start and stop, prevent overlapping timers and verify background/resume. Keep the legacy entry intact. The illustrated 90 seconds is an example, never an automatic prescription.

## 3. Week

**Owner** [Week.svelte](../../src/lib/calendar/Week.svelte) and [week.css](../../src/lib/calendar/week.css) · `#week`, `#week:YYYY-MM-DD`, `#calendar`.

**Phone.** Use seven compact agenda rows with a date column, readable time and discipline, current-day marker and distinct targets for multiple sessions. Expand individual bookings for actions. Keep previous/next, date jump, Schedule, weekly review, flexible work and club timetable accessible without scanning every row.

**Desktop.** Lay exact-time entries on a seven-column local-time grid. Fit bounds to the real bookings including early and late work. Place overlaps side by side with an accessible list fallback. Give time windows labeled ranges and day-only work its own lane. Keep week-flexible entries above the grid. At narrower widths use the agenda.

**Behavior.** Reuse existing scheduling forms, conflict previews, warning confirmations and recurrence scopes. Preserve club options versus booked classes, single-occurrence moves, skips, substitutions, priorities, rest and plan restrictions. Maintain selected week and return focus to the edited booking. No action depends on dragging.

## 4. Plan and fight camp

**Owner** [PlanLibrary.svelte](../../src/lib/plans/PlanLibrary.svelte), [PlanEditor.svelte](../../src/lib/plans/PlanEditor.svelte) and [CalendarChanges.svelte](../../src/lib/plans/CalendarChanges.svelte) · `#plan` and plan detail hashes.

**Phone.** Show active plan title, dates, current week and vertical phase list. Lead with competition photography and countdown only for an applicable dated camp. Link View week to the selected week. Keep handbook, class references, weeks, workout details and plan actions discoverable below. Expose draft, upcoming and archived groups even with no active plan.

**Desktop.** Use a wide banner, horizontal phase timeline and selected-week details beside library actions. Wrap long phases into a list. Derive names, length and progress from the plan. Ordinary programs show their own dates. Estimated, postponed, cancelled and ended camps use explicit status instead of a misleading countdown.

**Behavior.** Preserve create, copy, edit, continue, schedule, activate, pause, revise, competition changes, end and report paths where allowed. Keep transition preview separate from confirmation. Show affected workouts, preserved history and independent bookings. Respect holds, overlap checks, online requirements and the single active plan rule.

## 5. AI planning

**Owner** [AiDestination.svelte](../../src/lib/ai/AiDestination.svelte), [AiDraftWorkspace.svelte](../../src/lib/ai/AiDraftWorkspace.svelte), [AiDraftReview.svelte](../../src/lib/ai/AiDraftReview.svelte) and [AiPlanning.svelte](../../src/lib/ai/AiPlanning.svelte) · `#ai`, intent hashes and `#ai:two-week`.

**Phone.** Keep Draft workspace and Two-week planner as distinct choices. The board's Plan next week example belongs in Draft workspace. Guide users through Prepare, Copy and Review. Show task, applicable program, dates, context choices and exact prompt before copying. Explain where to use the external chat. Keep a visible return path to paste its reply, review errors and compare each proposed change.

**Desktop.** Pair request and prompt on the left with reply intake on the right. Give review the full width for Current and Proposed columns, inclusion choices, class and place mapping, schedule conflicts, workout editing and final confirmation. Stack pairs with explicit labels on phones. Keep saved drafts reachable throughout.

**Behavior.** Retain all intents including creation, competition, continuation, conversion, revision and replacement. Preserve manual copy fallback, multipart assembly, part conflicts, original reply, working JSON, correction requests, draft rename/duplicate/delete and save-to-workouts. Apply profile suggestions only with individual approval. Keep draft saves separate from schedule changes. Use the existing [exchange rules](../AI-EXCHANGE-SCHEMA.md). No silent submission of personal context or automatic application of a reply.

## 6. Weight

**Owner** [WeightFeature.svelte](../../src/lib/profile/WeightFeature.svelte) and [profile model](../../src/lib/profile/model.ts) · `#weight`.

**Phone.** Lead with latest reading, date, preferred unit and signed change for 30 days, 90 days or all history. Place a compact trend line above a date, decimal value and kg/lb selector. Keep Log weight and recent editable rows visible. With no readings lead with the form. With one reading display its value without a fabricated change.

**Desktop.** Give the trend two thirds of the space. Keep the form and history together on the right. Editing an entry focuses the selected date and changes the submit label. Cancel restores new-entry mode.

**Behavior.** Use the profile time zone, existing range cutoff, same-day ordering, unit conversion and saved entry ID. Plot real dates and converted samples only. Preserve original entry units. Offer the numeric history independently of the chart. Distinguish a new unsaved value from latest saved weight. Handle empty ranges, future dates, nonpositive values and failed saves. Never infer a target or change plan data.

## 7. Profile

**Owner** [ProfileFeature.svelte](../../src/lib/profile/ProfileFeature.svelte), [ProfileBasics.svelte](../../src/lib/profile/ProfileBasics.svelte), [ProfileQuestionnaire.svelte](../../src/lib/profile/ProfileQuestionnaire.svelte) and [ProfileClubs.svelte](../../src/lib/profile/ProfileClubs.svelte) · `#profile`.

**Phone.** Put account identity above activities, experience, time zone and units. Preserve free-form activities. Label the save action for the basics it actually saves. Follow with questionnaire, clubs and classes, weight, locations/equipment, reminder and account settings. Show useful summaries and return to the invoking row after editing.

**Desktop.** Use a basics column and a section index with contextual editing. Give long questionnaires and class forms room to expand. Keep account recovery and deletion separate from routine saves.

**Behavior.** Preserve first-run manual and AI paths, progress, optional answers, returning-athlete confirmation and dismissal. Only current activity or starting status and experience are required profile answers. Preserve class options versus recurring commitments. Changing units or time zone must leave historical records intact. Retain device trust, backup, sign-out, local data handling and account deletion confirmations through the shell.

## 8. Weekly review

**Owner** [WeeklyReview.svelte](../../src/lib/review/WeeklyReview.svelte) and [summary.ts](../../src/lib/review/summary.ts) · Today summary and Week's selected week, including `#review`.

**Phone.** Provide an obvious Review week entry showing the date range. Show sessions, measured minutes and load with coverage, then a seven-day minutes chart, outcomes and expandable session detail. Place optional difficulty, recovery, schedule realism and notes fields below. Retain free text even if quick choices are offered. Keep Save check-in and Copy summary distinct.

**Desktop.** Group metrics, day totals and correction history left, check-in and next-week actions right. Use Week's date controls for navigation. Change all displayed values and the check-in together when switching week. Never render a second editable instance for the same week.

**Behavior.** Use existing summary calculations for trained outcomes, extras, replacement credit, priorities, rest, paused periods, closed-week adherence and pending work. Plot actual minutes by log date. Label missing durations and effort coverage. Preserve corrections and logging from review, adjust-plan links, clipboard fallback and reminder settings/dismissal. An empty week can stay empty. No check-in is required to proceed.
