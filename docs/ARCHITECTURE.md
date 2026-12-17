# Architecture and migration notes

## Starting point

The development baseline is commit `d1941a2` on `dev/sylar-accounts`. Confirm the actual checkout before implementation. The repository contains a working guest planner and a server-backed app shell. Production configuration is separate.

| Existing area | Reuse and changes to investigate |
| --- | --- |
| [SvelteKit page](../src/routes/+page.svelte) and [planner UI](../planner/app.js) | The TypeScript shell mounts the JavaScript planner. Introduce new screens incrementally with one owner for each route and one shared planner state. |
| [Planner model](../planner/model.js) | Reuse IndexedDB, date helpers, backup, revision checks and original session data. Extend the domain with profiles, active plan selection, phases, commitment references and workout blocks. |
| [Account sync](../planner/account-sync.js) and [planner route](../src/routes/api/planner/+server.ts) | Preserve account isolation, revision checks, retry IDs and conflict recovery. Verify both client and server projections retain new fields. |
| [Database schema](../src/lib/server/schema.ts) | Better Auth with Google and Drizzle on PostgreSQL. Start by assessing a versioned extension to the existing per-user planner document. No separate AI service is needed. |
| [Account service worker](../src/service-worker.js), [guest worker](../sw.js) and [asset staging](../scripts/stage-assets.js) | Different entry points and path scopes. Confirm which experiences receive each asset. Never edit generated build output as source. |
| [Deployment guide](../deploy/README.md) | Existing Node, Compose, Caddy and Woodpecker direction for Hetzner. Verify hostname, Google OAuth, database and pipeline in a deployment session. The public GitHub Pages site is a separate guest app. |

## Account boundary for the new app

Google is the only authentication method. Create or recover one profile idempotently for the authenticated account on every entry path. Do not create a second profile when onboarding is interrupted, a new device signs in or the athlete switches from tracking to planning. Retain the legacy guest planner separately and offer explicit migration of genuine training data. An empty required profile alone must not make an otherwise empty account ineligible for migration.

Serve a public landing page with Google sign-in. Cancelled or failed sign-in exposes no personal content. Do not mount a sample planner or guest store here. The separate legacy site and explicit migration path are outside this public entry flow.

Extend backup, restore and sync validation to include ranked goals, activity history, memberships, weight entries and approved preferences. Keep temporary constraints time-bounded. Do not use a sync timestamp for the one-month inactivity check. Reconcile the last intentional visit across devices. Evaluate inactivity before advancing that timestamp. Deduplicate the invitation by account and absence. Persist dismissal across sync retries and device changes without scheduling a follow-up.

## Proposed data path

Questionnaire answers and selected calendar data feed a deterministic prompt builder. The browser copies plain text. The athlete conducts the external conversation. A bounded parser and shared validator turn pasted text into a proposed calendar difference. Review never mutates the live planner. Commit the approved transition and receipt together with a revision check. Keep account data behind authenticated endpoints. The request reference must never function as a credential.

Support offline session viewing, guided steps, completion and edits on trusted devices. Require a current online revision check and a server-validated transition for plan activation. If offline, hold a proposal for later confirmation. For a previously approved scheduled start, show the last known state until the server validates the transition. Reuse the existing approval if nothing material changed. Resolve any device-only logs before replacing a plan. Keep legacy guest writes local. Decide how to enforce transition rules on every write path, including the existing full-document PUT. Browser preview checks alone cannot guarantee server invariants.

## Migration risks before adding fields

1. The existing state projection in `backupData` and the API's field whitelist can drop unrecognized fields. Version storage explicitly, migrate old input, preserve backups, and prevent older writers from silently discarding newer data. Keep draft, planner-state and backup format versions independent.
2. Current periods can overlap. Preserve legacy periods and history. If more than one qualifies, ask which is active. Avoid guessing or deleting records.
3. Current weekly repeats have an end date and materialize up to 364 days from the start. Ongoing commitments need a bounded expansion strategy, stable occurrence keys and preserved move/skip exceptions.
4. Current v1 export filters by period and its revision logic compares individual rows. It can miss independent bookings and linked logs. Check the whole relevant date range, including cross-midnight overlaps. New approval checks must protect legacy import paths too.
5. Current planned exercises are catalog IDs and notes. Preserve structured instructions when copying, syncing, logging, backing up and restoring. Keep the original [camp reference](../camp.html) available while introducing the new camp experience.
6. Do not infer that the existing guest planner, production Google sign-in or a live deployment has been upgraded from the presence of these docs.

## PWA and privacy

Provide a web app manifest, appropriate icons, theme, display mode and scope for the deployed path. Cache the versioned public shell and static exercise assets. Exclude auth, API responses, private prompts and backups from service-worker caches. Keep local planner records scoped to the correct account. The signed-in shell uses an account-scoped IndexedDB store. Athletes can opt into cold offline access on a personal device for 14 days since its last verified sync. Expired sessions lock the app and keep local edits available to the same account on the next sign-in. Shared devices require an online session check on reopen.

Notify the athlete of pending changes before an update or sign-out. Verify recovery after storage errors, interrupted sync and stale assets. Do not promise offline access before a successful initial load or after the browser removes local data. External AI availability depends on the athlete's chosen provider.

## Proposed account safeguards

**Trusted devices.** After verified online sign-in, allow the athlete to remember a personal device. Persist a bounded offline authorization tied to that account and the initial successful sync. Shared sessions do not reopen private data offline. On expiry or explicit sign-out lock private views, disable offline access and keep unsynced edits isolated for the same returning account. A transient network failure is distinct from server rejection. Revalidate the account on reconnect before uploading pending writes.

**Automatic reconciliation.** The current [account sync](../planner/account-sync.js) sends a planner snapshot with a base revision and write ID. A revision number alone cannot identify which fields changed. Retain the last acknowledged snapshot or equivalent per-field history for that account.

1. Compare local and server changes with the same base using stable record identities. Merge independent changes and collapse identical edits. Validate the resulting schedule, ownership and linked records.
2. For incompatible edits, including a deletion against an edit of the same session, retain both alternatives for review. If the base is missing, recover it or request review instead of guessing. Never overwrite the entire planner to settle one field.
3. Retry against the latest revision. Recheck on another concurrent write. Repeated delivery of an acknowledged change leaves totals unchanged. Keep activation subject to its separate approval and online checks.

**Permanent deletion.** A return through Google creates a new session for the same account and gives the browser up to ten minutes from the start of verification to confirm deletion. The delete transaction removes the user, sessions, provider records, planner snapshots and write receipts. Other browsers use an opaque account-status key to learn that an account was deleted and purge its local store. Ordinary session expiry preserves pending edits. A disconnected browser can retain its copy until it reconnects or its trust period expires. A later Google signup receives a fresh internal account ID. The [deployment guide](../deploy/README.md#backup-and-restore-after-account-deletion) covers restored snapshots.

**In-app reminders.** Profile offers separate opt-ins and local delivery times. Reminder settings are scoped to the account on this device. Next-week planning opt-in and dismissal use shared planner state. The app evaluates reminders when open. Upcoming notices use exact scheduled times. The next-week reminder checks for fixed work, flexible work, rest and pauses before displaying.

**Minimal usage counts.** The app submits landing and planning opens without credentials or a referrer. PostgreSQL increments a counter for the UTC date and action. These are interaction counts. Sync and account operations are independent of analytics.

## Plan transitions and reporting

Store the originally approved plan, the current prescription, occurrences and logs with stable relationships. Snapshot reusable workouts so a later template change leaves earlier prescriptions intact. Version handbook, weekly guidance, optional phase and date-specific instructions alongside calendar data. Include these fields and check-ins in migrations and round trips.

Enforce at most one active plan and non-overlapping approved ranges across the account, including concurrent approvals from two devices. Proposed implementation checks the athlete's local date on open, reconnect and the date boundary. Reconcile missed transitions in order. Repeating the check must never duplicate occurrences, archive the same plan twice or start a draft. If a scheduled cutover needs a materially different decision, request review. Do not delay independent logging while it is pending.

Compute progress and summaries deterministically from stored dates, dispositions and actual logs. A late correction updates derived reports without rewriting a previously shared prompt. Keep weekly feedback optional and separate from actual attendance.

Persist the competition details, date status, optional camp reflection and lifecycle changes with the account plan. Recheck the current camp version on cancellation and postponement. Apply the approved transition and update the affected obligations, reminders and scheduled cutover together. Ignore obsolete reminder jobs and prevent stale drafts or offline retries from reactivating a cancelled camp. Retain actual logs from the athlete's device for reconciliation.

## Calendar storage and reminders

Migrate existing timed bookings as exact. Represent window, day and week placements explicitly through all reads, writes, validation, backup and sync. Keep timetable options separate from selected occurrences. Stable links between a weekly target, an occurrence and its log prevent double counting. Store recurring rules and expand the requested date range on demand so the current 364-day materialization limit does not restrict advance planning.

Evaluate the same scheduling warnings for manual changes, AI previews and bulk actions. Never use placeholder midnight values to infer conflicts. Preserve the athlete's override for the specific reviewed change. Recheck the comparison if another device changes those records. Separate replay detection from an intentional second similar booking.

Offer in-app prompts without requiring notification permission. For background delivery evaluate supported PWA push, explicit permission and account-scoped subscriptions. Recheck reminder eligibility before sending, deduplicate by athlete, reminder type and relevant period, and stop delivery after opt-out. A service worker alone cannot guarantee a wake-up at a specific time. No calendar OAuth scopes are needed.

## Workout data and compatibility

The current [model validators](../planner/model.js) accept only catalog exercise IDs, five activity values and mandatory duration and effort on logs. The v2 workout design needs a deliberate migration. Update client validation, backup handling, server validation, projections and comparison logic together.

- Preserve v1 category values and exercise IDs when reading legacy data. Carry forward clear category matches. A legacy club label alone does not prove a discipline. Preserve the label and offer explicit categorization where ambiguous.
- Resolve valid catalog references against the [existing library](../planner/catalog.js). Keep custom exercises under the athlete's account with the exact display name. Use stable identities for history across language changes. Do not join two similar movements by loose text matching or expose a personal entry globally.
- Keep original prescriptions separate from exercise completion, actual set measures and optional club metadata. Allow omitted actual minutes and effort for quick completion in the new model. Preserve existing recorded values during migration. Missing measurements stay unknown. Preserve recorded units, date and the exercise actually selected across sync, restore and corrections.
- Basic history reads from actual results. It should work offline for previously loaded data. Retrying a log update cannot double-count a set or a session. Updating a saved template does not rewrite previous prescriptions.

## Resuming a workout

Use the athlete and stable occurrence ID for progress. Two instances of a saved workout on the same date must remain independent. For unscheduled training create a local occurrence when work begins. Save each meaningful change locally, including marks, explicit set values and notes. Remember the current exercise and restore it when available. Browsing a different card never replaces another session's progress.

Commit the outcome and its log together. Preserve the pre-completion state for undo. Make finish, undo and sync retries safe to repeat. If another device edited the same log after completion, recheck its revision before undoing. Preserve pending progress through an offline restart in the correct local profile. A date change, crash or sign-out is never a completion event.

The existing [rest timer](../planner/timer.js) can remain as an independent manual countdown. No automatic workout timing, wake lock, automatic set transitions, background countdown service or standalone timer suite is needed. Prescribed rests remain readable even without a timer.

## Planning exchange implementation notes

Version reusable prompt sections alongside the draft contract. Record the prompt library version and schema version on the request so corrections use matching instructions. Generate the relevant workflow and language guidance locally. Do not require provider access to assemble, validate or repair a brief.

Stage numbered parts against the current athlete, request or standalone import identity, and generation group. Keep staging separate from activated plans. Resuming an import must restore the received-part inventory without exposing another account's data. Validate aggregate limits before expansion. Approval should commit the accepted version, original structured program reference and receipt atomically. Never archive raw chat transcripts. Distinguish incomplete staging from intentionally saved drafts. Keep named drafts until the athlete deletes them.

## Weekly processing and plan changes

- Close each week on Monday at 00:00 in the athlete's calendar zone. Derive the boundary from local dates so daylight saving changes do not shift it. Process each closed week idempotently on schedule, and catch up after downtime. Recheck actual logs, priorities, pause dates, camp holds, skips, linked substitutions and remaining flexible targets before creating misses. Preserve unfinished checklist data for later correction.
- If there are automatic misses, write one grouped in-app notice keyed by athlete and local week start. Correct each item independently. Use stable occurrence or target-slot references. Retries, reloads and multi-device sync must not duplicate notices. Reconcile a late offline completion against the original obligation and clear any stale miss. External notifications remain subject to permission and platform delivery.
- An opt-in empty-week reminder is a separate job. Check dated and flexible work, commitments and intentional rest or breaks at delivery time. A timetable of unselected options alone is not a plan.
- Save priority, pause intervals and the athlete's replacement-credit decision across backup and sync. Derive percentages from current outcomes rather than accumulating rounded percentages. Keep the actual training log separate from the planned obligation it may satisfy.
- Bind structural approvals to the reviewed plan version, chosen application mode and effective date. A stale preview must be recalculated before applying the transition. Changes to future plans must never erase earlier reports, logs or commitments.

## In-app storage and review

All entry points use the same import, review and approval logic. Resolve ownership through the active account. Keep standalone draft IDs separate from request and live plan IDs. Isolate staged parts and revalidate eligibility on approval. Warnings and informational findings have no blocking flag or required acknowledgment. Invalid structure, missing authority and broken references remain errors.

The new athlete-facing MVP has no download, backup-file, print or export workflow. Preserve the legacy planner and data migration paths. Internal state serialization, recovery and operational backups remain infrastructure concerns. Existing conflict UI offers a device backup download. Provide in-app recovery of pending local changes before replacing that path. Never require a file transfer to resolve an account conflict or to finish planning.
