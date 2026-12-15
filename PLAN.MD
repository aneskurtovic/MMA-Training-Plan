# Sylar MMA product and implementation plan

## Goal

Help individual MMA athletes plan and log training across the club, gym, home, and other locations throughout the year. The everyday workflow is to plan the week, adjust it when life changes, log what happened, and review it before planning the next week. Athletes can start with a single session or organize several weeks into a training period. A competition date is optional.

## First release

| Area | What the athlete can do |
| --- | --- |
| Training periods | Create and edit a period with a name, dates, and goal. Start from scratch or copy an editable starter template, beginning with general preparation. Optionally add a competition date. Plan and log sessions outside any period. |
| Weekly calendar | Add several sessions on the same day, repeat a club class, copy a session, and reschedule or skip a single occurrence. Keep the rest of a recurring series intact when moving one occurrence. |
| Locations and equipment | Save named locations and available equipment. Manually switch a session's location or swap individual exercises when equipment or plans change. |
| Quick logging | Log a scheduled or unplanned session from a phone. Capture duration, perceived effort, and optional notes. Keep planned details available when the actual session differs. |
| Weekly review | See what was planned, completed, skipped, or added on the fly. Compare planned and actual time by activity and open the underlying sessions. |
| Exercise library | Reuse the existing library, illustrations, and rest timer. Link exercises to templates and sessions. Convert suitable general-preparation material into editable examples. |
| Offline and data ownership | Open the app offline after an initial online load, save and edit logs locally, and export training history. Support a backup and restore round trip so athletes can move or recover their data. |
| Languages | Ship the core screens, messages, and bundled starter content in English and Bosnian. Preserve athlete-entered text when switching languages. |
| Plan revisions through ChatGPT | Export a selected plan and the feedback needed to revise it. Work on a revised plan together in chat, then import it into Sylar MMA, inspect the changes, and apply them. |

## Programming and research through chat

The athlete can bring a chosen training period, recent logs, equipment, schedule changes, or feedback into ChatGPT. We can use those inputs to draft an upcoming week, revise a block, or discuss research before turning it into a proposed change. The app provides export, import, and a review screen. Programming happens in the chat with the athlete involved.

Use a documented, versioned JSON format for exchanging plan drafts. Keep this export separate from the full backup and let athletes choose which dates and feedback to share. An imported revision should show the sessions it adds, changes, moves, or removes and flag conflicts with edits made since export. Applying a revision updates the planned sessions and preserves completed logs. Importing the same revision again should avoid duplicate sessions.

Keep the shared exercise library and starter templates in version-controlled data with stable IDs and separate English and Bosnian text. Allow templates to reference exercises, equipment requirements, and source notes. When research leads to a library or template change, record the source, date, and rationale so it can be reviewed later. An updated starter template should be available to copy into future plans while existing athlete copies remain editable on their own.

## Technical direction

- Keep the repository and reuse the content and interface pieces that still fit. Build the planner and logger around structured data. The current Markdown and camp site serve as reference material during the rebuild.
- Model training periods, recurring schedules, scheduled sessions, completed logs, locations, exercises, and templates as separate records with stable IDs. Keep the original schedule and the actual log available for weekly comparisons. Store times with enough local date and timezone information to place a session in the athlete's intended week.
- Evaluate TypeScript, a lightweight web framework, IndexedDB, and a service worker as a starting point. Choose the stack after a small technical trial verifies phone usability, offline startup and write recovery, and export and import across browser reloads. Static hosting remains an option if the application can meet those requirements.
- Validate imports before writing them and apply valid changes together. Keep the format readable and versioned so the app and ChatGPT can use it as the project evolves.

## Build order

1. **Prove the weekly workflow.** Build the weekly view, saved locations, scheduling and rescheduling, and local session logging. Verify recurrence exceptions, multiple sessions in a day, and offline persistence on a phone-sized screen.
2. **Make periods and review work.** Add custom periods, editable starter templates, the exercise library and timer, session swaps, and the planned-versus-completed review. Check the core flow in both languages.
3. **Complete the chat revision and backup workflow.** Implement selected-plan export, revision preview and import, and full backup and restore. Try a complete round trip using a real scheduling change and athlete feedback.

Account sync comes after the first release. Nutrition is a follow-on feature. Coach and club accounts are outside the first release. Wearable integrations are out of scope.

## First-release acceptance

- An athlete creates a four-week period with a goal and no competition date. They add a recurring club class, two gym sessions, and a home session, then move one class without shifting future classes.
- They switch one gym session to home, swap an exercise to match their equipment, and log a shorter session from their phone while offline. After reopening the app, they can see the saved log and add a separate unplanned weekend session.
- On Sunday, the weekly review includes the original plan, the shortened session, and the extra session. The same flow works in English and Bosnian.
- They export an upcoming week and selected feedback, revise the week with ChatGPT, and review and apply the imported draft. Past logs remain available, applying the draft a second time creates no duplicates, and a full backup restores the resulting calendar and logs in a fresh browser profile.
