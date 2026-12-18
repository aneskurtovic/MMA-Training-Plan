# Refined hybrid acceptance checklist

Use alongside the [implementation plan and four visual boards](README.md). This is a future verification procedure. No runtime result is asserted here. Work with disposable records and redact personal information from evidence.

## Reference scenario

Use the same synthetic athlete in both layouts. Alex Morgan trains MMA, BJJ and strength, intermediate, metric, Europe/Sarajevo. For date-sensitive comparisons use 18 December 2026 in a controlled preview or shift the whole scenario by complete weeks. Preserve relative dates and phase boundaries.

| Screen | Reproducible data and expected display |
| --- | --- |
| Today | Friday 18 Dec, Upper Body Strength at the gym 18:00 for 60 min, MMA technique 20:00 for 90 min, unfinished Wednesday run. Capture before starting and after resuming. |
| Workout | Bench press five sets of five at 80 kg. First two completed with actuals, third selected, last two pending. A manually started 90 s rest is independent of set completion. |
| Week | 14–20 Dec. Mon wrestling 18:00, Tue strength 18:00, Wed easy run 07:00, Thu BJJ 18:00, both Friday bookings, Sat sparring 11:00, Sun rest. Seven bookings across six training days. |
| Plan | Nine weeks starting 30 Nov 2026. Foundation weeks 1–2, Build 3–6, Peak 7–8, Taper 9. Friday 18 Dec is in week 3, 42 days before 29 Jan 2027. |
| AI | Draft workspace, Plan next week, 21–27 Dec. Retain club classes and request two strength sessions. Exercise the separate two-week route independently. |
| Weight | First in-range reading 19 Nov 79.2 kg. Dec 15, 16 and 17 readings 78.5, 78.6 and 78.4 kg. Change −0.8 kg. Dec 18 draft 78.3 kg affects nothing until saved. |
| Profile | Use the synthetic profile above. Repeat from a blank account without weight, competition, questionnaire or club data. |
| Review | 7–13 Dec. Mon through Sun minutes 60, 90, 0, 60, 60, 90, 0. Five completed sessions with effort 6, two rest days, 360 minutes and 2,160 load. |

Use these numbers in place of inconsistent generated chart points. Do not hard-code example content. Prepare reference states independently when an action changes the next screen.

## Screen checks

Run each row on phone and desktop. Compare the resulting records against baseline actions on identical starting copies. Include IDs, linked occurrences, history, approved changes and unchanged records. Ignore incidental timestamps.

| Screen | Exercise | Pass condition |
| --- | --- | --- |
| Today | Open both bookings, quick-log a class, edit then undo. Add unscheduled training, reuse and duplicate a template. Try a rest day, all done and no plan. | Correct next action, no duplicate class, undo restores prior state, no missed work silently moved. |
| Workout | Edit set 3 to 77.5 kg × 4, save, reload and resume. Skip then clear set 4. Try status-only, lb, invalid input, double tap, substitution/reset, non-strength step and partial finish. | Only one change per save. Original targets and prior results survive. Set and step state remain distinct. A failed save keeps input and selection. Timer stop or expiry creates no log. |
| Week | Jump dates, open review, move one class, inspect recurrence scope, schedule conflicting, window, day and week work. Cancel a warning then confirm a permitted edit. | Agenda and grid show identical bookings. Future repeats, past logs and class options stay unchanged. Flexible items have no invented time. |
| Plan | Create manually, inspect a replacement, cancel, then approve a valid change. Try overlap, pause, estimated date, postponement, cancellation, archive, copy and report. | Drafts have no live effect. Only eligible transitions apply. Independent classes and logs survive. Held camps have no stale countdown. |
| AI | Open from a plan intent and directly. Try clipboard denial, invalid JSON, missing/conflicting parts, correction, reload and review. Decline a suggestion and cancel application before testing acceptance. | Original reply recoverable, no provider request, no plan mutation before approval. Applied changes match preview exactly. Both planning modes reachable. |
| Weight | Change range, correct an older entry, add a mixed-unit value, test same-day ordering, cancel an edit and reject a future date. | Latest, history, chart and delta agree. Correction updates the original ID. No history rewrite or plan change. |
| Profile | Complete minimum setup both ways. Edit timezone and units, dismiss return check, add an optional class, book one occurrence and revisit settings. | Only explicit bookings appear. Optional questions remain optional. Other accounts cannot see these details. |
| Review | Change Monday from 60 to 45 min at effort 6. Then remove effort only. Change weeks, return, save notes and copy summary. Try a replacement, a paused week and an empty week. | First correction gives 345 min and 2,070 load. Removing effort gives 1,800 load with 4/5 coverage. Chart, copied summary and detail agree. No double credit or cross-week notes. |

## Cross-screen release checks

- [ ] Capture all eight screens at 390 × 844 and 1440 × 900. Compare against the four boards at equivalent scale. Record actual viewport, browser, locale, revision and differences. Inspect the user's available desktop size too.
- [ ] Check 320 and 360 px phones, 740/741 px navigation change, 768 and 1024 px tablets, 1149/1150 px grid change and 200% zoom. Test both English and Bosnian, long names, keyboard open, orientation change and safe areas. No clipped actions, page-wide horizontal scrolling or hidden focus. On the reference phone the workout's current set and primary action fit together.
- [ ] Verify keyboard-only navigation, focus return, screen-reader labels and live feedback. Check 4.5:1 normal text contrast, 3:1 large text and essential control boundaries. Confirm reduced motion, non-color status cues and readable data without charts or photographs.
- [ ] Reopen saved hashes and use browser back/forward. Check #calendar, #review, #periods, #library, #locations and #data. Exercise legacy timer, backup and restore in an isolated account. No navigation loop, blank view or lost edit on resize.
- [ ] Check sign-in interruption, trusted and untrusted offline startup, pending writes, reconnect and two-device conflict resolution. Keep recovery choices and backups accessible. Verify account isolation after switching users. Exercise destructive flows only in disposable environments.
- [ ] Verify installed PWA launch and update, cached screens with missing images, reminder opt-in and dismissal, no duplicate alerts, and no private screen flash after sign-out. Record device-specific checks as unverified when unavailable.
- [ ] During implementation run the repository's npm run check and npm run build with the supported Node version. Review generated diffs and browser errors. Record pre-existing failures separately. Confirm no unexpected schema, exchange, deployment or storage changes.

For each batch record commit, environment, steps, expected and observed behavior, evidence and pass/fail/unverified. Block rollout on lost actions, data discrepancies, inaccessible primary controls or broken account isolation. Keep local, CI, deployed and installed-device evidence separate.
