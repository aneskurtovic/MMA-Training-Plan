# Proposed mobile experience

Design for an athlete holding a phone between activities. Put the next action first. Keep JSON within the exchange screen. All names below are working labels. Preserve English and Bosnian UI support and the language of user-entered content.

## Questionnaire

Aim for a short first pass with optional detail. The athlete can skip to tracking, come back later and revise answers before copying a prompt. The precise fields and time target are pending product review.

| Screen | Suggested first question | Detail to defer or clarify in chat |
| --- | --- | --- |
| Sports | What do you train? | Pick multiple sports, the main one and experience per activity. Allow gym only or a custom activity. |
| Goal | What would you like to achieve next? | Priority if goals conflict, target date or preferred length, event details if relevant. |
| Places | Where can you train? | Gym, club, outdoors, home or custom. Start with presets. Confirm exact equipment when a workout needs it. |
| Normal week | How many days do you want to train, including classes? | Availability windows, preferred length, rest days, double sessions and changing shifts. |
| Commitments | Do you already attend classes? | Fixed, flexible, variable or none. Enter times now or ask the AI to clarify. |
| Review | What should your AI know? | Confirm reusable answers, one-off constraints and what will leave SYLAR when copied. |

### Example of a useful follow-up

An athlete says “I can train every morning, but I want four days including two club classes.” The profile should keep all seven mornings as options. The AI should ask which two nights are fixed and whether the athlete prefers pairing workouts with those nights. The review should count distinct days and sessions separately.

Avoid requesting weight class, injury history or body measurements from everyone. Optional sensitive fields, if introduced, need explicit sharing choices. A temporary restriction should have an end date or apply only to the current request. A returning athlete should be able to confirm what changed without redoing the whole questionnaire.

## Surfaces and actions

| Surface | Primary action | Important alternative or empty state |
| --- | --- | --- |
| Welcome | Plan with your AI | Build manually or just track training. Google sign-in enables account sync when configured. |
| Today | Follow the next workout or log a class | Show later sessions, rest days and quick logging for extra activity. Without a plan, offer scheduling and a low-pressure invitation to create one. |
| Week | See bookings and completion by day | Add, move or skip once. Distinguish optional, fixed, completed and missed using text as well as color. |
| Plan | See the current week, phase, goal and remaining duration | Start a new draft, review upcoming changes or view past plans. Camp adds event countdown and phase emphasis. |
| AI planning | Review and copy the prompt | Resume a pending request, paste the response or return to the app later. Keep text fields usable without clipboard permissions. |
| Draft review | Accept after inspecting the full date range | Edit, reject or copy a correction request. Show additions, replacements, future cancellations, repeated commitments and conflicts. Explain why acceptance is blocked. |
| Guided session | Check off ordered instructions with sets, rounds, timings or notes | Resume after interruption, open existing timers or quick-log a shortened workout. Checking every block is optional. |
| Quick log | Confirm actual duration and effort | Notes, unplanned session or edit previous log. No requirement to enter individual sets for a coach-led class. |
| Progress | Compare the week with the plan | Open individual sessions, browse history or choose a summary for a new prompt. |
| Profile | Edit saved answers, places and regular schedule | Time zone, language, installation guidance, account sync status, backup and restore. |

## Interaction safeguards

- Give every primary action a visible label and accessible focus state. Keep error explanations next to the affected input. Never rely on color alone.
- Preserve the athlete's position through app switching. On return, lead with paste or resume. Avoid logging pasted content to analytics or error reports.
- Clearly distinguish **Saved on this device**, **Synced**, **Offline** and **Needs review**. Provide recovery when storage fails or another device changed the plan.
- Offer installation after the athlete experiences value. Keep the same core flow available in a normal browser. Browser-specific install or share support must never gate planning.
