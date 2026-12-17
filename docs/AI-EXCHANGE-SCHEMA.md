# AI draft contract v2

**Studio copy/paste exchange.** The existing [v1 file exchange](../PLAN-EXCHANGE.md) expects a full snapshot and treats omission as removal. Treat it as legacy behavior. The new app uses in-app paste and review. A pasted v2 reply is a proposal. It cannot replace an account backup. The examples below illustrate the proposed format.

## Phase 3 exchange

**Create a two-week plan** uses a saved UUID request reference and an inclusive 14-day range in the saved athlete time zone. Start dates default to today. The runtime prompt generates a complete Example A with that request, its actual dates and clipped calendar weeks. Existing classes and places use request-local `class-1` and `place-1` aliases, with real IDs kept in the account. The reader accepts one JSON object or one fenced JSON object, up to 256,000 characters and 100 expanded proposed bookings. It supports exact and day-only placement, the handbook, weekly guidance, phases, blocks, exercise targets and dated variations. Independent classes appear once in the review and retain their original calendar records on approval.

**Draft workspace** extends the same format. The athlete can use the original **Two-week planner** for its original request and approval workflow. The workspace accepts plans of up to 366 days and 600 expanded workouts. **Prepare request** captures a date boundary and, for revisions, the permitted workouts and class choices. Open-duration requests can choose dates within that boundary. Standalone create accepts an omitted request and can map names to saved places and classes. It rejects revision without a saved request or replies referencing an unknown request.

Ordinary new programs can publish through the online planner transition. Camp, adaptation, weekly target and planned rest approvals save a selection for calendar review. The athlete previews the affected workouts before applying the changes. A postponed camp request specifies the new competition date and status. Its reply uses `kind: "revise"` with a `plan` rather than individual `changes`.

## Common envelope

| Field | Meaning |
| --- | --- |
| `format`, `version` | Exact values `sylar-plan-draft` and integer `2`. Reject unknown versions clearly. |
| `request` | Copy the reference from the prompt when present. Required for revisions. A standalone create may omit it. It grants no access. |
| `kind` | Either `create` or `revise`. Must match any supplied request. Camp creation uses the create flow with a competition object. |

SYLAR owns the athlete, scope, current revision, permitted changes, local time zone and mapping of short aliases to real records. The AI cannot assign database IDs, change ownership, record completed work or mark its own reply approved.

## Routing a pasted response

| Input | Handling |
| --- | --- |
| Known request and compatible kind | Resolve the saved scope, aliases and baseline in the current account. |
| No request and `kind: create` | Allocate a fresh import identity under the signed-in athlete. Create a new draft only. |
| No request and `kind: revise` | Report a blocking error. Start a revision from the intended session or plan. |
| Unknown, mismatched or foreign request | Report a blocking error. Never silently reinterpret it as a standalone import. |
| Backup, legacy snapshot or unsupported version | Explain the incompatible format and offer conversion instructions where applicable. |

For a standalone draft, omit the `request` member of Example A. Resolve workout keys within the submitted program. Treat other aliases as proposed labels until the athlete maps them to their own records or edits them out. Never use imported identifiers to look up arbitrary records. Show an unresolved required reference as an error. Named custom exercises are still valid. Standalone input cannot bind to an existing plan for edits. The athlete can later choose to activate the new plan using the regular handover preview.

## Example A · Create a two-week plan

For this example the saved request allows April 5–18, 2027 inclusive in Europe/Sarajevo. The athlete already attends Tuesday and Thursday classes. Only Monday gym sessions are new. A longer plan uses the same structure.

```json
{
  "format": "sylar-plan-draft",
  "version": 2,
  "request": "R7",
  "kind": "create",
  "plan": {
    "title": "Build consistency",
    "goal": "Keep two classes and one gym session each week",
    "start": "2027-04-05",
    "end": "2027-04-18",
    "handbook": {
      "description": "Two weeks of club training and strength work.",
      "strategy": "Keep club nights steady and repeat one short gym workout.",
      "rationale": "A consistent time makes it easier to fit around work.",
      "outcome": "Establish a three-day routine.",
      "equipment": ["Dumbbells"],
      "considerations": "Leave both coach-led sessions intact.",
      "progression": "Repeat the session and compare how it feels.",
      "recovery": "Keep Wednesday free of planned training."
    },
    "weeks": [
      {"start":"2027-04-05","end":"2027-04-11","focus":"Set a rhythm","priorities":["Attend both classes","Try Monday at the gym"]},
      {"start":"2027-04-12","end":"2027-04-18","focus":"Repeat and review","priorities":["Keep all three days","Compare Monday effort"]}
    ],
    "variations": [
      {"workout":"gym-a","date":"2027-04-12","instruction":"Use the same loads and record how the session felt."}
    ],
    "phases": [{"name": "Set a rhythm", "start": "2027-04-05", "end": "2027-04-18"}],
    "commitments": ["class-tue", "class-thu"],
    "workouts": [
      {
        "key": "gym-a",
        "title": "Strength",
        "category": "strength",
        "activity": "Gym",
        "minutes": 30,
        "blocks": [
          {"title": "Warm up", "instructions": "5 minutes of easy movement"},
          {
            "title": "Main lifts",
            "exercises": [
              {"name":"Goblet squat","catalogId":"goblet-squat","sets":3,"reps":8,"restSeconds":90},
              {"name":"Supported one-arm row","sets":3,"reps":{"min":8,"max":10},"restSeconds":90,"notes":"Each side"}
            ]
          }
        ]
      }
    ],
    "schedule": [
      {"workout": "gym-a", "dates": ["2027-04-05", "2027-04-12"], "time": "08:00", "place": "gym", "priority": "essential"}
    ]
  }
}
```

- Require title, goal, inclusive bounds and arrays for commitment references, workouts and schedule. Arrays may be empty for a plan built entirely from weekly targets. Allow optional phases and a competition object for a camp. Use explicit local dates so a partial first week is unambiguous. If present, phases are ordered, named, in range and non-overlapping.
- For full AI programs, request a handbook and weekly guidance across the whole date range. Manual plans can begin with only a name, goal and dates. The proposed handbook uses plain text and an equipment list. Benchmarks and sources are optional. Never require nutrition content.
- Proposed weekly boundaries are Monday–Sunday clipped to the plan dates. Weekly entries have a focus and priorities. Ensure coverage with no gaps or overlaps. Compute totals from expanded bookings, including confirmed commitments once. Ask for correction if output stops early. Do not require an activity every day.
- Optional dated variations append a plain-text instruction to exactly one workout occurrence. If the reference is missing or ambiguous, request a distinct workout key. Use a separate workout for materially different sessions. Repeated occurrences cannot depend on live AI calculations or executable formulas.
- A commitment reference points to an existing series or occurrence. Reuse actual dates with their exceptions. For unconfirmed bookings, supply pending aliases in the prompt. The proposed optional `plan.classSuggestions` array lets the AI return a time learned during the interview. An example entry is `{"alias":"class-tue","weekday":"tuesday","time":"19:00","minutes":75}`. Each entry must match exactly one pending alias in `commitments`. The athlete confirms the selection and whether it continues beyond the plan. Time is optional. Location is optional. For a one-off selection use a specific local date instead of a weekday. If the suggestion is missing, resolve the alias manually before approval. Check the expanded schedule again. Never guess a continuing recurrence.
- Each workout key is unique inside the draft. Resolve every schedule entry to one workout and one permitted place when specified. Allow a null place when no location is needed. Expand each listed date once. Use the proposed categories below. Coach-led sessions can use quick logging.
- A program may consist entirely of weekly targets. An individually empty week can be intentional rest. A summary without any workouts, commitments, weekly targets or planned rest needs clarification.

## Camp details

Proposed fragment inside `plan`. Omit `competition` for ordinary training.

```json
{
  "competition": {
    "discipline": "MMA",
    "date": "2027-04-18",
    "dateStatus": "estimated"
  }
}
```

Require a nonblank discipline, a local date within the plan and a status of `estimated` or `confirmed` for a camp. Optional text fields are `name`, `weightCategory`, `format`, `objectives` and `notes`. Allow an optional local `weighInDate` and positive integer `rounds`. Keep private details omitted from the prompt intact in SYLAR. Phase suggestions use the existing `phases` array.

Use a scoped structural revision for postponement (`kind: revise`, saved request and proposed `plan`). Keep the same camp identity. Match the new date and its status to the athlete's request. Limit edits to the authorized remainder and explicitly review displaced work. A single-session edit cannot change the event. Reject attempts to confirm an estimate without authorization, cancel a camp or write a competition result. A revision for a cancelled camp cannot be applied.

## Session content for both draft kinds

- The proposed v2 `category` values are `combat`, `strength`, `conditioning`, `endurance`, `mobility`, `recovery`, `sport` and `other`. The athlete can freely name the `activity` within a category and the session `title`. Persist club membership separately. Keep the legacy v1 parser distinct.
- A simple session can omit `blocks`. A guided session can contain ordered blocks with a title and instructions. A structured block may also have an ordered list of exercises. No special circuit or superset syntax is needed for launch.
- An exercise needs a nonblank `name`. An optional `catalogId` can refer to the provided catalog. If it is absent or unknown, keep the named exercise as custom. Do not require an image, link or description. For an ambiguous match, retain the supplied name and let the athlete resolve it later.
- Optional targets include positive integer `sets`, `reps` as a positive integer or an inclusive minimum and maximum, `load` such as `{"value":80,"unit":"kg"}`, nonnegative `restSeconds`, positive `durationSeconds` or `distanceMeters`, and plain-text `notes`. Preserve units. Rest and duration targets are instructions only. Neither starts a timer nor records actual time. Use notes for extra cues or alternatives and omit irrelevant fields. Never coerce missing data to zero.
- These fields prescribe work. Reject attempts to set actual results, prior performance, completion states or personal library ownership in an AI response. The internal workout key is for reuse inside this plan. Only the athlete can save a copy to My workouts.

## Priority

Use `priority` with exactly one of `essential`, `recommended` or `optional` on every proposed schedule row and weekly target. A single-session replacement inherits the existing priority unless the request explicitly permits changing it. For recurring commitment references reuse the athlete's chosen priority. If missing, offer a visible choice before acceptance. Do not add a second target for the same occurrence. Keep the three-level field through import, review, storage and sync. The earlier draft's boolean optional flag cannot express all three values.

## Flexible scheduling in create and revise drafts

Proposed field conventions for a schedule row or an explicit replacement. Keep existing dated examples valid. For a revision, keep the target identity and respect the approved date range.

| Placement | Representation |
| --- | --- |
| Exact | Supply dates and a local `time` such as `19:00`. |
| Window | Supply dates and a `window` with local `start` and `end`. Do not assign a start time inside it. |
| Day | Supply dates and omit both time and window. |
| Week | A `weekStart` from the plan's weekly guidance replaces the date fields. Omit time and window. Each such workout row represents one flexible session. |

For a single replacement use `date` in place of the create row's `dates` array when dated. Reject mutually inconsistent precision fields. A saved club timetable is a source of allowed options. The optional `weeklyTargets` list records quantities and eligibility. The following fragment illustrates a single week, with two independent workouts and a target for three classes.

```json
{
  "commitments": ["fixed-mon"],
  "weeklyTargets": [
    {"weekStart":"2027-04-12","category":"combat","activity":"MMA","count":3,"priority":"essential","included":["fixed-mon"],"options":["wed-mma","fri-mma","sat-mma"]}
  ],
  "schedule": [
    {"workout":"gym-a","dates":["2027-04-13"],"window":{"start":"07:00","end":"10:00"},"priority":"recommended"},
    {"workout":"gym-b","weekStart":"2027-04-12","priority":"optional"}
  ],
  "restDates": ["2027-04-18"]
}
```

Resolve the commitment and timetable aliases within the request and both workout keys against the full draft. A quantity is the total desired for the week. Count confirmed occurrences in that week once. This example leaves two class choices open. Never generate a booking for every option. Keep flexible session counts separate from distinct days until dates are known. Rest dates do not create workout records.

## Example B · Revise one session

Request R8 permits replacing Friday's session only and provides the alias `fri`. An omitted session always stays unchanged.

```json
{
  "format": "sylar-plan-draft",
  "version": 2,
  "request": "R8",
  "kind": "revise",
  "changes": [
    {
      "op": "replace",
      "target": "fri",
      "date": "2027-04-16",
      "time": "17:30",
      "place": "home",
      "title": "Home mobility",
      "category": "mobility",
      "activity": "Home mobility",
      "minutes": 20,
      "blocks": [{"title": "Mobility", "instructions": "Two easy 10-minute blocks"}]
    }
  ]
}
```

Require a nonempty changes list with unique permitted targets. Preserve the original schedule, session identity, plan membership and priority. Begin with explicit replacements. A replacement cannot change the athlete profile or a recurring series. Keep additions, removals and recurring changes outside the replacement operation.

## Proposed weekly operations

Within a request for a specific week, extend the existing `changes` array with explicit additions. The example assumes that the request permits both listed actions for April 12–18 and exposes the alias `wed-mma`.

```json
{
  "format": "sylar-plan-draft",
  "version": 2,
  "request": "R9",
  "kind": "revise",
  "changes": [
    {"op":"add","key":"walk-1","date":"2027-04-13","title":"Easy walk","category":"recovery","activity":"Walking","minutes":25,"priority":"optional"},
    {"op":"selectClass","option":"wed-mma","date":"2027-04-14","priority":"essential"}
  ]
}
```

An addition uses a unique draft-local key and the same placement rules as a session. A class selection resolves one offered occurrence by alias and date. Reuse an existing confirmed booking where applicable. Neither operation can change a series, remove sessions, record attendance or act outside the selected week. An empty week supports additions without requiring a pre-existing session. Excluding a proposed change removes only that operation from the working copy.

## Structural proposal versus single-session edit

For a broad change, the proposed v2 design reuses a complete program payload with an existing-plan reference in the saved request. The assistant describes the new goal, dates, phases and future work. The request records the original plan, version and authorized future boundary. The athlete chooses the effect in SYLAR after seeing the comparison. An explicit postponement already selects revision of the same camp. Starting a different plan is a separate action.

- **Revise current plan** retains the existing identity. Preserve previous versions, elapsed weeks and logs. Apply only reviewed future changes. Explicitly show any sessions that would end or move.
- **Start a new plan** previews a distinct identity and handover date. Archive the outgoing plan at cutover. Preserve independent commitments and all prior history.
- Recalculate the date range, workload and collisions after the choice. Never silently stretch a proposal to fit. Require review of any displaced entries. AI JSON never chooses the branch, grants substitution credit, pauses training or records an outcome. Repeated approval applies once.

## Optional suggestions alongside the plan

Support selective profile enrichment from the first release. The proposed envelope accepts an optional top-level `suggestions` array alongside either draft kind when the request permits it. This example illustrates the field within a response.

```json
{
  "suggestions": [
    {"scope":"profile","field":"equipment.add","value":"Adjustable dumbbells"},
    {"scope":"profile","field":"preferredRestDay","value":"sunday"},
    {"scope":"temporary","field":"travel","value":"Home workouts only","start":"2027-04-12","end":"2027-04-16"}
  ]
}
```

- Use an explicit allowlist of field names and value types. The suggested first fields above are an example. Never interpret arbitrary paths or allow the assistant to write identities, permissions, logs, weight measurements or approval flags.
- Use the plan goal for plan-specific priorities and class suggestions for pending bookings. Require inclusive bounds for temporary constraints. If scope is unclear, ask the athlete before persisting anything.
- Review every proposal individually. Selecting the plan alone never selects profile edits. Recalculate feasibility when a detail is rejected or corrected. Compare against current values at save time. A separate profile-only save must refresh the plan preview. Repeated approval cannot duplicate equipment or classes.

## Validation order

1. Bound input size before parsing. Accept one JSON object, optionally inside a single fenced JSON block. Reject partial objects, surrounding prose, duplicate keys, unsupported fields and ambiguous types. Render strings as text.
2. Validate the envelope and kind-specific fields, real dates, local 24-hour times when present, integer minutes, nonblank labels and bounded collections. Choose numerical limits that accommodate complete long plans. Limit expanded occurrences too.
3. Resolve aliases in the correct account and request. Enforce range and scope. Expand the proposed schedule and compare known intervals against each other and the entire current calendar, including independent sessions, exceptions and linked logs. Use half-open intervals so adjacent sessions can meet at a boundary.
4. Reject protected edits, invalid references and repeated identifiers. For distinct sessions that look duplicated, overlap, or conflict with preferences, show a warning with old and proposed values and the reason. Ordinary approval is sufficient to proceed. Show unknown times as flexible. The AI cannot grant its own override. Summarize dated days, flexible work, sessions, phases and changed commitments.
5. Compare current state again on approval. A material difference requires a new preview. Apply the complete accepted change once, preserving original values and logs. Rejecting a draft leaves all training records unchanged.

## Review findings

Use one list of findings. Only errors block application. Missing required fields, broken references, incomplete multipart replies and attempts outside the authorized scope are errors. Warnings and informational changes are equally nonblocking. Visually emphasize warnings and show ordinary differences neutrally. Never require a separate warning acknowledgment. Revalidate the entire working copy after edits, session exclusions and independent profile decisions. Never accept an incomplete upload under the guise of excluding a week.

## Numbered fallback for large replies

Support one compact reply by default. A large program can instead arrive as independently valid numbered JSON objects belonging to a single draft. Add `"part":{"group":"draft-a","number":1,"total":3}` at the top level of each object. Use two to 24 parts and up to 240,000 characters across their staged JSON. Each object obeys the 256,000-character paste limit. For edits to remaining training, `{"op":"remove","target":"session-2"}` explicitly withdraws that one scoped session. Omission keeps it scheduled.

- Each part repeats the format, version, draft kind, group reference, part number and total. Use the same request reference throughout when supplied. For standalone creation keep it absent throughout and stage under one local import identity. Use one group per generation attempt. No account or auth credentials belong in the reply.
- Divide content at logical boundaries such as the plan overview, workouts and weekly schedule. Keep each entry intact. Avoid splitting raw JSON text mid-object. Include plan metadata once. Combine ordered collections by part number and reject conflicting definitions.
- Check the envelope and size of each part before staging. Reject mismatched scope, group, version or total. Re-pasting an identical part is harmless. If the same number contains different content, show the difference and require a replacement decision. Revalidate previously reviewed data.
- Show received and missing parts. Allow out-of-order paste, resume and explicit discard. Do not apply suggestions, create sessions or activate any fraction of the draft.
- Check cumulative size, reference resolution, date coverage and expanded session counts against the complete assembled proposal. Run the ordinary review and atomic approval path exactly once.

## Corrections and scope

Trimming whitespace or unwrapping a single Markdown code fence is safe. Never guess missing sessions, dates, weights, units or IDs. Link errors to the affected part and field where possible. Offer a correction request or manual fix. Preserve the valid original proposal before athlete edits and validate the edited copy again.

The sample replacement operation is only one revision case. Week planning can use the proposed explicit additions and class selections above. A structural proposal may change duration, goals or phases when the athlete requested broader planning. SYLAR asks how to apply it. Omission remains a no-op for existing records.
