# SYLAR · Session plan

One coordinator owns integration and this file. Give each build session one row from the queue. The first goal is an athlete going from Google sign-in to a saved workout with their own AI in **phase 3**. The remaining phases expand that same experience to the agreed MVP.

## Start a coordinator

Paste this into a fresh coordinating session. If the checkout lacks this file, attach it and save it at `docs/SESSION-PLAN.md` first.

> Coordinate SYLAR on dev/sylar-accounts. Read docs/SESSION-PLAN.md and docs/IMPLEMENTATION-PLAN.md. Resume from the board and the actual Git history. Pick the earliest unblocked work. Prepare one self-contained brief per implementation session using the template below, with its exact base commit, files and handoff. When authorized to run workers, use at most two at once in independent checkouts with disjoint ownership. Otherwise give me the next brief to paste into a fresh session. Integrate returned changes, update the board and commit the checkpoint. Report what the athlete can do now, what remains unverified and the next assignment. Keep tests deferred until the MVP works. Keep main and production untouched.

## Coordinator board

Update this section in place at each handoff. Only record changes that exist in the relevant checkout. This file travels with the branch so the next coordinator can resume without chat history.

| Field | Current checkpoint |
| --- | --- |
| Integration branch | `dev/sylar-accounts` |
| Starting point | Phase 3 resumed from fetched `origin/dev/sylar-accounts` at `aab3f260d4c08e340485b2cacd1671696c783506`. Sessions 05 and 06 started in separate worktrees from the common exchange contract commit `7af4e76a12eee888f1bb7c0e3b5ab631571fd33e`. |
| Integrated session IDs | 01 `d274f38`, 02 `1c98f6b`, 03 `f49eca0`, 04 `1cdcce8`, 05 `88db456`, 06 `c1f9f0c` and 07 `378e651`. Phase 3 worker merges are `2fc664c` and `adcfd4f`. |
| Phase 1 checkpoint | `73d23b723dabdab6f7ec065f3f707c3ed5441142` includes the integrated foundations and verification record. |
| Phase 2 checkpoint | `e33b34fd760f146cedc6b059ecb6d2629db83621` integrates the profile, Today, Week links and shared storage validation. The board and code are available locally on `dev/sylar-accounts`. |
| Phase 3 checkpoint | `376199d6bc4bbd792d91dd88e24b407e36a7ba6a` includes the signed-in two-week workflow, saved review, online approval and Today handoff. This board and the code are committed locally on `dev/sylar-accounts`. |
| In progress | None. Phase 3 is integrated. Live Google sign-in remains pending development OAuth configuration. |
| Next | Start [Phase 4](#phase-4--make-daily-training-and-scheduling-complete) from the `dev/sylar-accounts` commit containing this board. Agree on the shared occurrence and step fields, then assign 08 (Week and calendar) and 09 (Guided training) in separate worktrees. Start 10 (Weekly review) after both are integrated. |
| Shared decisions | Existing stack, Studio + Signal, English and Bosnian, copy/paste AI exchange, no test implementation before MVP. |
| External dependencies | The development `GOOGLE_CLIENT_ID` and `GOOGLE_CLIENT_SECRET` were absent. For the verified local origin, authorize `http://localhost:5173/api/auth/callback/google` on the development web client and allow the test Google account in the consent screen. The isolated development run supplied `ORIGIN`, `DATABASE_URL` and `BETTER_AUTH_SECRET`. See [development accounts](DEVELOPMENT-ACCOUNTS.md). |
| Next handoff | 08 owns calendar placement and recurring class rules. Use existing commitment and occurrence IDs, including approved plans' class references and priorities. 09 owns structured results and guided training, building from stable step IDs, instructions and saved checklist progress. Keep Today deep links working through `#today:<occurrenceId>`. Keep test implementation deferred until MVP. |

## Phase 3 verification

- **Build.** Node 24.19.0 ran `npm run check` with zero errors and warnings, followed by `npm run build`.
- **Athlete flow.** Chromium used seeded Better Auth sessions on the local Node build with PostgreSQL 17.9. It loaded the saved profile, questionnaire and an independent class, copied the exact reviewed prompt, and pasted a sample reply for December 16–29, 2026. The prompt used the saved request UUID and aliases. It omitted the private class name and older history. A mismatched request was blocked, discarding that paste kept training intact, and a valid draft survived reload. The review showed both new workouts. The independent class appeared once in the review and once in Week. Mobile review at 390 × 844 and the saved guide at 1440 × 900 were inspected. English and Bosnian navigation, approval labels and the Bosnian prompt example were exercised.
- **Activation and sync.** Offline approval was disabled. A concurrent calendar write caused a stale approval to return HTTP 409. The refreshed review showed the overlap as a warning, and an explicit approval added one plan. Replaying approval returned the same plan with no extra revision or bookings. The API rejected an account-header mismatch. The class retained its original record and an older measured log kept its actual values. Today displayed the approved steps, saved a checklist mark and logged completion once with unknown actual minutes and effort. A fresh browser retrieved the completion from PostgreSQL.
- **External services.** The signed-out account endpoint returned `googleReady: false`. Google redirect, consent and callback remain unverified. The reply came from the generated example with sample workout details. No live external AI conversation was exercised.

## Phase 2 verification

- **Build.** Node 24.19.0 passed `npm run check` with zero errors and warnings, followed by `npm run build`.
- **Athlete flow.** Chromium verified interrupted onboarding, questionnaire saves, a single linked club class in Week, dated weight correction, scheduled and backdated training, and English and Bosnian navigation. A workout retained its checklist marks and selected step after reload. One-tap completion created one linked log with unknown actual minutes and effort, kept the planned duration, and promoted the next class. Today was inspected at 390 × 844 and 1440 × 900.
- **Storage and sync.** The existing migrations ran on isolated PostgreSQL 17.9. Two browser contexts used seeded Better Auth sessions against the built app and its authenticated API. A version-1 IndexedDB store upgraded in place with recurring IDs and existing actuals intact. The fresh browser pulled the saved profile and completion from PostgreSQL, undid the completion and synced it back. The first browser reopened the workout with its checklist intact. The second browser also received the dismissed one-month invitation state. The API rejected a mismatched account header and a v1 client read of the upgraded snapshot.
- **Google OAuth.** The signed-out account endpoint reported `googleReady: false`. The live Google redirect, consent and callback remain unverified until a development OAuth client and allowed test account are configured. The seeded development sessions verified the signed-in path after session creation.

## Phase 1 handoff

- **Storage.** [Planner storage](PLANNER-STORAGE.md) documents account state v2, stable IDs and record ownership, the legacy v1 read and restore path, and the browser and API revision contracts. Build against the shell's shared model instance. Use `load()`, `readOccurrences(snapshot)` and `commit(next, snapshot.revision)`. Publish `sylar:local-change` after an accepted local write and refresh reads on `sylar:cloud-change`.
- **Shell.** [The SvelteKit page](../src/routes/+page.svelte) mounts the account-scoped planner once after account access is resolved. Wire feature components directly into the matching `data-sylar-feature` branch and pass the loaded model when needed. [Shell labels and routes](../src/lib/shell.ts) provide the English and Bosnian navigation. `#week` and `#plan` use the legacy calendar and periods through the same mount. Profile links to the remaining legacy tools. The standalone guest entry stays at [index.html](../index.html).
- **Verification.** Node 24.19.0 passed `npm run check` and `npm run build` on the integrated branch. A storage round trip retained legacy recurring IDs and actuals alongside a v2 profile and a quick log with unknown measurements. The local production build served the expected signed-out routes and assets, and the built shell landing was inspected at 390 × 844 and 1440 × 900. Google sign-in, signed-in navigation, an existing browser IndexedDB upgrade and live PostgreSQL sync remain unverified.
- **Phase 2 ownership.** 03 owns onboarding, Profile, Weight and account configuration. 04 owns Today and the workout and log controls. Assign feature files separately and keep shared page wiring and changes to the storage validator under the coordinator. Retain the existing tab-only offline resume until 14 implements trusted devices and reconciliation.

## How to schedule work

- Use the [implementation handoff](IMPLEMENTATION-PLAN.md) for scope. The rows below split those milestones by dependency. Read only the relevant sections of [user flows](USER-FLOWS.md) and [invariants](INVARIANTS.md) for each assignment. Flow IDs describe behavior. They are not a test queue.
- Start each session from an integrated commit containing its prerequisites. Use the ID order when working sequentially. For parallel work, the coordinator assigns each session a separate branch such as `work/sylar-01` and an isolated checkout. Never run two writers in one working directory. Parallelism is optional.
- The coordinator owns shared integration files, migrations and the board by default. Delegate a shared file to **one named session at a time**. Other sessions return a module and the exact connection needed. If two sessions need the same interface changed, settle its shape first or run them sequentially.
- A row is complete when its behavior is integrated and usable in the working app. A worker report or standalone component alone is insufficient. If a row grows too large, finish one usable part, record the remainder under the same ID and resume there. Keep dependent work waiting only on the missing interface.
- A local commit is available only in that checkout. For a different machine, use an authorized development-branch push or transfer a patch. Record which commit is actually available to the next session. Keep credentials, deployment and pushes to main outside these assignments.

## Build queue

### Phase 1 · Establish the shared foundations

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 01 | — | **Planner storage.** Own [model](../planner/model.js), [planner API](../src/routes/api/planner/+server.ts) and shared validation. Read [migration risks](ARCHITECTURE.md#migration-risks-before-adding-fields) and [domain model](DOMAIN-MODEL.md). | Existing records survive a versioned read and save. Define the smallest shared shapes needed for profile, commitment, plan, occurrence, draft and log. Publish field ownership, identifiers, projections, revision handling and the upgrade path. |
| 02 | — | **App shell.** Own [SvelteKit page](../src/routes/+page.svelte), navigation, layout, shared styles and localized labels. Follow the [approved study](visual-concepts.html) and [UX](UX-SPECIFICATION.md). | Signed-out landing with Google only. Signed-in phone navigation, desktop sidebar and feature slots. Retain existing planner access while screens move over. Keep the standalone guest site separate. No sample content or design controls in the app. |

**Why these go first.** The browser’s `backupData` and the API’s explicit list of persisted fields must evolve together. The current page also loads standalone planner scripts. Agree which layer owns each screen and how it reads the shared planner. Avoid two live copies of state. The coordinator connects 01 and 02 before handing out integrated UI work.

### Phase 2 · Give the athlete an identity and a first training day

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 03 | 01, 02 | **Account and profile.** Account entry, onboarding and profile screens. F00, F10, F11. | Reuse Google auth. Save the two required answers, optional questionnaire, units, zone, memberships, weight history and one-month check with no follow-up after dismissal. Capture one existing class through the shared commitment interface. |
| 04 | 01, 02 | **Today and quick logging.** Today and session modules. F02, F19, F22, F27, F28. | Display real occurrences, add an independent workout, resume saved steps, mark done and undo. A completion survives reload and promotes the next session. Keep missing measurements unknown. |

03 and 04 can overlap with a stable storage interface. Start Google configuration in 03 if missing. Flag exactly which host or credentials are needed, continue independent work and leave real sign-in explicitly unverified until available.

### Phase 3 · Deliver one complete AI-generated plan

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 05 | 03 | **Prompt builder.** AI request and copy screen. Read [AI integration](AI-INTEGRATION.md), F01 and F30. | Select profile and class context, review private data, save request scope and copy a prompt that asks for an interview, agreed strategy and a complete plan. |
| 06 | 01 | **Draft reader.** A pure parser, validator and preview model from the [exchange contract](AI-EXCHANGE-SCHEMA.md). F04, F12, F20. | A complete create response expands into a proposed schedule, with existing commitments counted once. Distinguish blocking errors, warnings and information. Return actionable corrections. Parsing never writes live training. |
| 07 | 03–06 | **Review and activation.** Own integration of the AI screen, review, activation API and Today. F01, F12, F44. | Paste a complete reply, review dates and workouts, check the current online revision, approve once, open today’s guided session and save a log. Rejection leaves the calendar intact. |

**First usable handoff.** Have 05 and 06 use the same request reference, date range, aliases and JSON example. Agree on these before parallel work. Session 06 may start as soon as 01 lands. At 07, show the actual path from sign-in through a two-week plan to the first log. Use a sample reply for development if needed and say whether a real external conversation was tried. No model SDK, provider credentials, magic links or automated submission.

### Phase 4 · Make daily training and scheduling complete

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 08 | 07 | **Week and calendar.** Scheduling engine and Week UI. F08, F18–F21, F35. | Recurring club options, chosen classes, flexible targets, four timing choices, rest, moves, skips and substitutions share one calendar without duplicates. |
| 09 | 07 | **Guided training.** Workout and exercise modules. F22–F29. | Support structured sets, optional results, substitutions, previous performance, templates, short finish flow and independent resumption per occurrence. Preserve one-tap completion. |
| 10 | 08, 09 | **Weekly review.** Reporting and notification logic. F07, F10, F15, F21, F29, F34, F35. | Correct past logs, calculate load with coverage and essential-only consistency. Close at local Monday midnight with one grouped notice. Keep empty-week reminders optional. |

### Phase 5 · Adapt plans and support fight camp

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 11 | 08, 09 | **Manual planning and lifecycle.** Plan editor and transition logic. F12–F17, F33. | Build and edit a full plan manually. Handle phases, queueing, pauses, archive, completion and continuation. Publish one transition interface for AI and camp. |
| 12 | 07, 08 | **AI draft workspace.** Isolated request and draft modules. F04, F05, F09, F30–F32, F36–F39. | Support all six intents, conversion, standalone drafts, multipart recovery, editable previews, exclusions, saved workouts and explicit profile suggestions. Hand revision proposals to 13. |
| 13 | 10–12 | **Adaptation and camp.** Connect the plan lifecycle and approved revisions to calendar and Today. F03, F05, F14, F17, F33, F40–F42. | Apply scoped revisions or reviewed replacement. Camp has editable phases, confirmed or estimated countdown, postponement hold, cancellation and optional reflections. Preserve logs and independent classes. |

### Phase 6 · Finish the account and mobile experience

| ID | Needs | Scope and likely owner | Handoff |
| --- | --- | --- | --- |
| 14 | 01, 04, 07 | **Offline and reconciliation.** Own [account sync](../planner/account-sync.js), [service worker](../src/service-worker.js) and recovery UI. F06, F43, F44. | On trusted devices, reopen loaded workouts offline, save changes and reconcile automatically. Merge independent edits and surface incompatible values. Recheck online before activation. |
| 15 | 10, 13, 14 | **Account controls and mobile finish.** Account API, settings and app integration. F45. | Complete permanent deletion, protect against stale writes, finish installability, reminders, both languages, responsive layouts and minimal aggregate analytics. Document unresolved environment requirements. |

Start 14 earlier if the coordinator has a free slot and the storage interfaces are stable. A practical order for two workers is **01 + 02 → 03 + 04 → 05 + 06 → 07 → 08 + 09 → 10 + 11 → 12 + 14 → 13 → 15**. Integrate each pair before sharing the next base. If 12 and 14 both need the same persistence change, serialize that change first.

## Phase 1 implementation briefs

Sessions 01 and 02 are complete. Their original briefs are retained here for reference.

### Session 01 · Save the athlete’s data safely

> Start from the assigned dev/sylar-accounts checkpoint and record the base SHA. Implement session 01 on your own branch. Read docs/ARCHITECTURE.md (migration and storage) and docs/DOMAIN-MODEL.md (record lifetimes). Trace planner/model.js from load through commit, backupData, validateBackup and acceptRemote. The authenticated PUT in src/routes/api/planner/+server.ts currently persists a fixed field list. Update both sides together, including any necessary sync projection. Keep existing logs and repeated sessions readable, reject incompatible writes safely and retain revision and retry handling. Publish the smallest usable versioned state, identifiers and shared API that sessions 03–06 can consume. Leave page layout, styling, full conflict resolution and external AI exchange to their owners. Do not add tests, push or deploy. Commit the scoped changes locally and return the base, commit, changed files, exact interfaces, build status and any migration caveats.

### Session 02 · Build the Studio shell

> Start from the assigned dev/sylar-accounts checkpoint and record the base SHA. Implement session 02 on your own branch. Read docs/UX-SPECIFICATION.md, docs/visual-concepts.html and F00 in docs/USER-FLOWS.md. Own src/routes/+page.svelte, shell components, scoped styles and their English and Bosnian labels. Preserve the existing Better Auth Google entry and mount integration. Build the dark landing screen, four mobile destinations, desktop sidebar and header access to weight and profile. Reuse the approved Studio hierarchy with Signal details. Keep existing training reachable while screens migrate. Do not copy sample data, comparison controls or a second planner store into the app. Leave planner/model.js, the API, migrations and shared persistence untouched. Do not add tests, push or deploy. Commit locally and return the base, commit, changed files, navigation entry points, build status and anything that needs wiring after 01.

## Phase 2 implementation briefs

The coordinator records one full base SHA for both worktrees and owns the integration in `src/routes/+page.svelte`, shared storage validation and the board. Each worker returns the component interface, any required storage contract changes and a local commit.

### Session 03 · Account and profile

> Build session 03 on `work/sylar-03` from the assigned base. Read [planner storage](PLANNER-STORAGE.md), [first visit, questionnaire, weight and return UX](UX-SPECIFICATION.md#first-visit-and-required-profile), and F00, F10 and F11 in [user flows](USER-FLOWS.md). Own `src/lib/profile/` and the development account setup handoff. Reuse Better Auth Google sign-in. Create or resume one profile across the AI, manual and tracking paths. Save current training or starting status and self-rated experience as the two required answers. Suggest editable time zone and units. Offer the optional questionnaire, club memberships, one chosen class through the shared commitment and occurrence interfaces, and dated weight history with corrections. Evaluate the one-month return invitation against the last intentional visit. Persist dismissal across devices for that absence. Continue profile work while any Google or PostgreSQL setup is pending. Record the exact development environment requirements and what was verified.

### Session 04 · Today and quick logging

> Build session 04 on `work/sylar-04` from the assigned base. Read [planner storage](PLANNER-STORAGE.md), [Studio with Signal details](UX-SPECIFICATION.md#studio-with-signal-details) and F02, F19, F22, F27 and F28 in [user flows](USER-FLOWS.md). Own `src/lib/training/`. Use the shell's account-scoped planner model and project real legacy and native occurrences through `readOccurrences`. Put the next actionable session first and keep later bookings visible. Support independent training, including starting now, scheduling later and logging past training. Save checklist progress by occurrence and let the athlete reopen it. A one-tap completion must survive reload, create one log and promote the next session. Undo restores the previous progress. Leave unreported duration and effort unknown. Reuse the same ID on retries and recheck the current snapshot when a write is stale.

Both sessions preserve existing records and support English and Bosnian. Use Node 24 and the existing `npm run check` followed by `npm run build`. Defer test implementation until MVP. The coordinator integrates both assignments, verifies the account-to-first-log flow where configured, records open environment blockers, and prepares Phase 3 from the resulting checkpoint.

## Assignment template

The coordinator fills in the bracketed fields. Keep a brief small enough to paste directly into a new session.

```text
Build SYLAR session [ID and title] from [branch and full base SHA].
Deliver [one observable athlete outcome]. Read [specific docs and flow IDs].
Own [paths]. Use [shared interfaces and decisions]. Leave [other work] to its owner.
Preserve existing data, account boundaries and both interface languages.
Implement this slice now. Do not add test infrastructure or tests before MVP.
Use existing build/type checks where useful. Do not deploy or change main.
Commit the scoped work locally and return the handoff below. Leave the board to the coordinator.
```

## Return to the coordinator

```text
Session / branch / base / resulting commit or patch
What the athlete can do now
Files changed and interfaces other sessions should consume
Build status, known gaps and external configuration still needed
Next dependency unlocked or exact remaining work
```

Before marking a row integrated, inspect the diff and connect it to the real app. Use Node 24 and the existing `npm run check` and `npm run build` where useful. Both restage `.sylar-static`, so run them sequentially in a given checkout. Record the feature commit in the board, then commit the board update. If an assignment is interrupted, record its branch and last completed operation so the next session can resume without repeating work.
