# SYLAR · Start here for the implementation session

**Current handoff.** Phase 3 delivers the two-week copy/paste AI workflow on `dev/sylar-accounts`. Athletes can use their saved profile and class context, review an AI draft, approve it against the account revision and log a guided workout on Today. The [coordinator board](SESSION-PLAN.md#coordinator-board) records the development verification and the Phase 4 starting point. The [planner storage handoff](PLANNER-STORAGE.md) describes the saved request, draft, plan and occurrence records.

The original [first-release plan](../PLAN.MD) and [file exchange v1](../PLAN-EXCHANGE.md) describe legacy behavior.

**Build the MVP first.** Defer test implementation until the MVP is working. Skip test setup, fixtures, automated suites and new CI test jobs. No milestone requires running a scenario matrix. Keep runtime validation, account isolation and data protection in the product.

**Working across sessions?** Start with the [coordinator board and build queue](SESSION-PLAN.md). The milestones below describe the scope. The queue breaks it into smaller assignments and identifies which ones can run together.

## First end-to-end experience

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

## MVP implementation order

| Milestone | Deliverable |
| --- | --- |
| 0 · Protect existing data | Start from the development checkout on Node 24. Identify which planner fields, saved logs and recurring bookings need to survive migration. |
| 1 · Establish the model | Version planner state and backup migration. Update both client and server validation, ownership and sync projections. Distinguish active plans, independent commitments, occurrences and actual logs. Add Google-only access, the public landing page, required profiles, weight history and permanent account deletion. Design trusted-device storage and automatic reconciliation before relying on offline writes. Preserve historical prescriptions and optional actuals as described in [training history](DOMAIN-MODEL.md#history-behind-the-weekly-summary). |
| 2 · Build one complete plan | Start with a two-week example and the existing planner calendar. Expand reusable workouts, dated variations, handbook and weekly priorities across the whole plan. Build questionnaire, prompt preview, copy, resume, paste, validation, correction, review and one-time approval. Make one guided session usable on Today before adding broader variants. Include per-item approval of AI suggestions and a profile review after one inactive month. Assemble task-specific prompts and support editable review, multipart recovery and meaningful plan versions. Add the AI Planning destination, contextual links, conversion prompt, standalone creation, draft management and three review levels. |
| 3 · Make weekly training usable | Complete Today, manual scheduling, quick logging, optional work, recurring exceptions, class references, rest days and weekly review. Retain both supported languages. Cover multiple clubs, weekly class choices, midweek changes, athlete corrections, manual templates and check-ins. Support flexible weekly targets, all four time choices, timetable selection, skip and replace, warning overrides and unrestricted advance planning. Include three priorities, weekly close with correction notices, half-credit scoring and athlete-controlled substitution credit. Show a compact weekly summary from the logs, including how many durations were reported. |
| 3a · Workout tracking | Deliver quick completion, guided steps and structured gym work with optional sets, reps, loads, previous results and substitutions. Support custom exercises, athlete-selected outcomes, optional class details and explicit personal templates. Restore each checklist independently. Add one-tap completion, undo, a short finish sheet and training load with coverage. |
| 4 · Add adaptation and camp | Implement scoped session replacements, flexible weekly planning, phases, event countdown and a reviewed replacement transition. Preserve history and independent commitments. Queue future plans, resolve cutovers, report results and support repeat or continuation. Add explicit pause and resume, and let athletes choose revision or replacement for major changes. |
| 5 · Finish the mobile MVP | Complete installation, reminders, offline recovery, account switching, deletion, basic aggregate analytics and both UI languages. Handle old cached clients and document browser limits and deployment prerequisites. |

Plan for offline state and migration from milestone 1. The existing project commands are `npm run check` and `npm run build`. Keep deployment, production credentials and public site changes separate from this handoff.

## Confirmed follow-up decisions

Use the [seven cross-batch decisions](PRODUCT.md) and [weekly rules](DOMAIN-MODEL.md) in the implementation. Replace earlier two-tier priority examples, daily miss handling and reminders for partially planned weeks. Use the [exchange contract](AI-EXCHANGE-SCHEMA.md) for both standalone and request-based drafts. Only errors block approval. Keep exports, printing and side-by-side draft comparison outside the new MVP.

For [fight camp](PRODUCT.md#batch-10--fight-camp), reuse Today, Week and Plan. Support estimated dates, the camp theme, editable phase suggestions and optional reflections. Handle cancellation and postponement separately when resolving scheduled transitions and late imports. Exclude logistics checklists and a competition record.

Use the [account safeguards](ARCHITECTURE.md#proposed-account-safeguards) as a starting design. Preserve offline training edits, merge independent changes automatically and require an online check before activating a plan. Keep the legacy guest site separate. Support English and Bosnian across all new screens.

Build from the [Studio-led design study](visual-concepts.html). Use A as the base with selected details from B. Follow the [layout notes](UX-SPECIFICATION.md#studio-with-signal-details) for the mobile and desktop hierarchy. Keep the dark-only palette, four primary destinations and session-first Today. Prototype controls, sample data and unfinished secondary screens are outside the production implementation.

## Batch 13 handoff

Use the [final product decisions](PRODUCT.md#batch-13--final-product-decisions) alongside the detailed flows. The Studio + Signal design is the approved baseline.

| Area | Required behavior |
| --- | --- |
| Onboarding and return | Require two answers. Suggest time zone and units. Invite profile review after one month away. Dismissal ends the invitation with no follow-up. |
| Weekly processing | Close at local Monday 00:00. Group automatic misses into one correctable notice per week. Score essential work only, with half credit for partial and stopped early. |
| Postponed camp | Hide an obsolete countdown. Hold camp obligations until the athlete approves the revised plan. Leave independent training available. |
| Interface | Keep Studio’s workout hierarchy and Signal’s ring and rounded secondary cards in both modes. |

## Engineering decisions for implementation

Month view, drag-and-drop and external calendars remain outside the launch requirements. Record these technical choices as implementation proceeds.

| Topic | Decision to make | Resolve before |
| --- | --- | --- |
| Calendar boundaries | Define the one-month threshold for short months and time zone changes. | Return flow |
| Account safeguards | Set the offline trust lifetime, deletion verification and backup expiry. Verify how disconnected devices learn of deletion without losing pending edits after ordinary sign-out. | Shipping offline account access |
| Exchange limits | Choose input and expansion limits that accommodate long plans and multipart imports. | Publishing the format |

Keep the initial gym experience focused on practical tracking and previous results. Allow the existing independent countdown. Exclude elapsed workout counters, automatic rest timers, a standalone timer suite and dedicated post-workout AI review. Specialist interval formats, additional media, automatic short variants, home variants and advanced analytics are outside the launch requirements.

## Handoff instruction

Begin with the existing development code. Preserve the athlete’s data and make the copy–interview–paste workflow usable from sign-in to the first logged session. Record implementation decisions and any remaining product gaps. Revisit the [archived scenarios](post-mvp/TEST-SCENARIOS.md) only after the MVP is working, when the team can decide which behavior is stable enough to cover.
