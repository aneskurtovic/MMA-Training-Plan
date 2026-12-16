# SYLAR · Start here for the implementation session

**Scope of this handoff** — Product decisions, proposed designs and acceptance criteria. The planning session changed documentation only. Start from the development checkout containing these files. The baseline before documentation was `dev/sylar-accounts` at `d1941a2`. The original [first-release plan](../PLAN.MD) and [file exchange v1](../PLAN-EXCHANGE.md) describe legacy behavior.

## What the first end-to-end experience must prove

An athlete signs in with Google, saves a reusable profile, answers a short questionnaire in SYLAR, reviews and copies a self-contained prompt into Google AI Studio or ChatGPT, answers detailed questions there, then pastes the resulting JSON into SYLAR. After review, the athlete sees the next workout, can follow it and log actual training on their phone. An existing club class stays on the calendar exactly once. Manual planning and tracking use the same profile. Signed-out visitors see a landing page with Google sign-in.

**Cost and integration boundary** — Zero SYLAR inference spend. No model SDKs, provider keys, MCP, generated magic links, automatic chatbot submission or dependency on external tool access. Use the existing accounts and planner infrastructure. Deliver an installable PWA with ordinary browser access. Limit launch scope to individual athletes. Cross-user sharing is backlog.

## Reading order

| Document | Use it for |
| --- | --- |
| [Product](PRODUCT.md) | Confirmed priorities, audience and boundaries |
| [User flows](USER-FLOWS.md) | First plan, independent tracking, camp, corrections, changes, offline training and review |
| [Invariants](INVARIANTS.md) | Product requirements and proposed safeguards |
| [Domain model](DOMAIN-MODEL.md) | Lifetimes, relationships, counting and transition examples |
| [UX specification](UX-SPECIFICATION.md) | Mobile and desktop layouts, questionnaire, empty states and recovery |
| [AI integration](AI-INTEGRATION.md) | Prompt specimen, athlete interview, privacy and correction loop |
| [AI exchange schema](AI-EXCHANGE-SCHEMA.md) | Proposed v2 contract, sample responses and profile suggestions |
| [Architecture](ARCHITECTURE.md) | Existing files, migration risks, offline data ownership and sync |
| [Test scenarios](TEST-SCENARIOS.md) | Acceptance cases and verification layers |

## Suggested implementation order

| Milestone | Deliverable and exit condition | Tests |
| --- | --- | --- |
| 0 · Protect existing data | Run the existing checks and build on Node 24. Add a test harness and synthetic v1 fixtures. Reproduce period-only scope, linked-log changes and overlap failures before changing semantics. | T06, T07, T15 |
| 1 · Establish the model | Version planner state and backup migration. Update both client and server validation, ownership and sync projections. Distinguish active plans, independent commitments, occurrences and actual logs. Add Google-only access, the public landing page, required profiles, weight history and permanent account deletion. Design trusted-device storage and automatic reconciliation before relying on offline writes. Preserve historical prescriptions and optional actuals as described in [training history](DOMAIN-MODEL.md#history-behind-the-weekly-summary). | T01, T07, T12, T14, T15, T18, T19, T22, T75, T82–T87 |
| 2 · Prove one complete plan | Start with a two-week example and the existing planner calendar. Expand reusable workouts, dated variations, handbook and weekly priorities across the whole plan. Build questionnaire, prompt preview, copy, resume, paste, validation, correction, review and one-time approval. Use recorded replies first. Make one guided session usable on Today before adding broader variants. Include per-item approval of AI suggestions and a profile review after one inactive month. Assemble task-specific prompts and support editable review, multipart recovery and meaningful plan versions. Add the AI Planning destination, contextual links, conversion prompt, standalone creation, draft management and three review levels. | T02–T06, T08, T09, T21, T23, T24, T31, T33, T40, T46, T53–T58, T66–T72 |
| 3 · Make weekly training usable | Complete Today, manual scheduling, quick logging, optional work, recurring exceptions, class references, rest days and weekly review. Retain both supported languages. Cover multiple clubs, weekly class choices, midweek changes, athlete corrections, manual templates and check-ins. Support flexible weekly targets, all four time choices, timetable selection, skip and replace, warning overrides and unrestricted advance planning. Include three priorities, weekly close with correction notices, half-credit scoring and athlete-controlled substitution credit. Show a compact weekly summary from the logs, including how many durations were reported. | T01, T03, T11, T12, T20, T22, T26, T28, T30–T36, T38, T60, T61, T63–T65, T73, T74 |
| 3a · Workout tracking | Deliver quick completion, guided steps and structured gym work with optional sets, reps, loads, previous results and substitutions. Support custom exercises, athlete-selected outcomes, optional class details and explicit personal templates. Restore each checklist independently. Add one-tap completion, undo, a short finish sheet and training load with coverage. | T39–T52 |
| 4 · Add adaptation and camp | Implement scoped session replacements, flexible weekly planning, phases, event countdown and a reviewed replacement transition. Preserve history and independent commitments. Queue future plans, resolve cutovers, report results and support repeat or continuation. Add explicit pause and resume, and let athletes choose revision or replacement for major changes. | T07–T10, T16, T17, T25, T27, T29, T59, T62, T76–T81 |
| 5 · Verify the mobile release | Verify installation, reminders, offline recovery, account switching, deletion, basic aggregate analytics and both UI languages. Test old cached clients, run all scenarios and manually check both target chat products. Document browser limits and deployment prerequisites. | T01–T93 |

Plan for offline state and migration from milestone 1. Treat a passing build as one check alongside behavioral tests. Existing commands are `npm run check` and `npm run build`. The baseline has no dedicated test script. Keep deployment, production credentials and any public site change separate from this handoff.

## Confirmed follow-up decisions

Use the [seven cross-batch decisions](PRODUCT.md) and [weekly rules](DOMAIN-MODEL.md) in the implementation. Replace earlier two-tier priority examples, daily miss handling and reminders for partially planned weeks. Use the [exchange contract](AI-EXCHANGE-SCHEMA.md) for both standalone and request-based drafts. Only errors block approval. Keep exports, printing and side-by-side draft comparison outside the new MVP.

For [fight camp](PRODUCT.md#batch-10--fight-camp), reuse Today, Week and Plan. Support estimated dates, the camp theme, editable phase suggestions and optional reflections. Exercise cancellation and postponement separately against scheduled transitions and late imports. Exclude logistics checklists and a competition record.

Use the [account safeguards](ARCHITECTURE.md#proposed-account-safeguards) as a starting design. Preserve offline training edits, merge independent changes automatically and require an online check before activating a plan. Keep the legacy guest site separate. Support English and Bosnian across all new screens.

Use the [design study](visual-concepts.html) to choose a layout before building the app shell. Keep the dark-only palette, four primary destinations and session-first Today across the chosen direction. Prototype controls, sample data and unfinished secondary screens are outside the production implementation.

## Open product decisions

Batches 01–12 include fight camp, accounts, privacy and visual direction. See [product decisions](PRODUCT.md). Month view, drag-and-drop and external calendars are outside the launch requirements. These remaining defaults are proposals.

| Topic | Proposed default | Resolve before |
| --- | --- | --- |
| Visual direction | Compare Studio, Signal and Agenda. Choose the base layout, type and accents. | App shell |
| Minimum profile | Require current activity or starting status and a self-assessment. Suggest local time zone and units. Allow optional detail later. | Questionnaire UI |
| Return trigger | Count one calendar month since intentional use. Confirm end-of-month handling and reminders after deferral. | Return flow |
| Score denominator | Proposed headline uses essential sessions, with recommended shown separately and optional extras excluded. Proposed stopped-early credit is half. | Progress calculations |
| Miss timing | Proposed Monday 00:00 local close with one grouped in-app notice covering every automatic miss. Device push requires opt-in. | Scheduling notifications |
| Postponement without a date | Hold outstanding camp obligations until a revised camp is approved. Hide the old countdown while waiting for a new date. | Camp transitions |
| Account safeguards | Set the offline trust lifetime, deletion verification and backup expiry. Verify how disconnected devices learn of deletion without losing pending edits after ordinary sign-out. | Shipping offline account access |
| Exchange limits | Test weekly additions, standalone and multipart programs, unresolved aliases and correction loops. Set limits using representative long plans. | Publishing the format |

Keep the initial gym experience focused on practical tracking and previous results. Allow the existing independent countdown. Exclude elapsed workout counters, automatic rest timers, a standalone timer suite and dedicated post-workout AI review. Specialist interval formats, additional media, automatic short variants, home variants and advanced analytics are outside the launch requirements.

## Handoff instruction

Begin with the existing development code, preserve the athlete's data and prove the copy–interview–paste workflow with a synthetic athlete. Record implementation decisions and actual test results as they land. Avoid presenting proposed defaults as previously approved requirements.
