# Sylar MMA plan exchange v1

Use **Plan exchange & backup → Export a plan for ChatGPT**. Select an inclusive date range, a period or **Outside a period**, and any optional feedback. The exported locations provide context for scheduling and equipment substitutions. Workout logs are included only if selected. The plan file is distinct from the full backup.

## Revising a plan

Ask ChatGPT to return a complete JSON document with the original `format`, `version`, `scope`, and `base`. Edit only the `sessions` array. Keep its unchanged rows. Retain an existing session's ID when changing its details or moving it. Omit a row to remove it from the calendar. For new rows, assign a unique ID, such as a UUID. Changes must stay within the selected date range and period, so include both dates when planning to move a session between weeks.

| Field | Value |
| --- | --- |
| `format` and `version` | `"sylar-mma-plan"` and `1` |
| `scope` | `{ "periodId": null, "start": "2026-06-01", "end": "2026-06-07" }`. Use the exported period ID or leave it null. |
| `base` | Exported array of records shaped like `{ "id": "...", "planned": { ... } }`. Preserve it for conflict detection. |
| `sessions` | Complete proposed array with the same record shape. |
| `locations`, `period`, `feedback` | Optional context from the export. Changes to these fields are ignored when applying a revision. |

`planned` contains the following fields.

```json
{
  "title": "Strength session",
  "date": "2026-06-03",
  "time": "18:00",
  "timezone": "Europe/Sarajevo",
  "activity": "strength",
  "duration": 40,
  "locationId": null,
  "periodId": null,
  "exercises": ["goblet-squat", "dead-bug"],
  "notes": ""
}
```

Dates and times are local wall-clock values with an IANA timezone. Activity is one of `club`, `strength`, `conditioning`, `recovery`, or `other`. Duration is an integer from 1 to 1440 minutes. Use saved location IDs or null. Exercise IDs come from [the exercise catalog](planner/catalog.js). Use an empty array or string when there are no exercises or notes.

Select the revised file in Sylar MMA to inspect additions, changes, moves, and removals. Conflicting sessions retain their current values. With a mixed revision, you can apply all changes without conflicts at once. Past logs and the original schedule remain in weekly review. Repeated imports of the same revision do not create duplicates.

## Full backup

**Download backup** exports all training periods, locations, recurring schedules, sessions, logs, and applied revision identifiers in a `sylar-mma-backup` version 1 file. The same backup exports training history for use outside the app. **Restore backup** checks the file and replaces training data in one transaction after confirmation. The language preference remains specific to the browser.
