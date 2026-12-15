# Proposed mobile experience

Design for an athlete holding a phone between activities. Put the next action first. Keep JSON within the exchange screen. All names below are working labels. Preserve English and Bosnian UI support and the language of user-entered content.

## First visit and required profile

Visitors can try a public demo using synthetic training data. Personal use requires Google sign-in. After sign-in, offer **Plan with your AI** first, then **Build manually** and **Just track**. Create or recover the same profile on every path. Remember the choice through setup. Resume interrupted setup with existing answers intact.

**Proposed minimum** — Ask “What do you train now?” and “How would you describe yourself?” Allow “Getting started” or “Returning” without inventing an active sport. Suggest local time zone and units with an edit control. The tracking path can proceed directly to the first log. The other paths invite the athlete to complete the fuller questionnaire. Save changes progressively. No medical or body data is needed to finish.

## The 1–2 minute questionnaire

Keep follow-ups conditional. Use short choices with optional detail. A person who only lifts weights should never have to select a club, stance or competition.

| Step | Ask in SYLAR | Further detail |
| --- | --- | --- |
| Athlete | How would you describe your training? | Self-rate from getting started through recreational, amateur or professional. Allow preparing for a first competition or returning after a break. |
| Activities | What do you train now, and what have you done before? | Multiple choices, custom activities, primary focus and experience per activity. Offer club, independent or both for current activities. |
| Priorities | Which goals matter most? | Rank selected goals. Ask “What would a good result look like for you?” in the athlete's own words. |
| Typical week | How many days including classes, and roughly how long per session? | Usual windows, doubles and rest preferences. No mandatory availability grid. Let the AI clarify constraints in plain language. |
| Club commitments | Fixed classes, choose each week, a mix, or none? | Allow multiple clubs. Known days and times are useful, but can be filled in later. |
| Equipment | What can you use? | Presets for full gym, club, home, outdoors and no equipment. Optional individual items and a description. A named location is optional. |
| Lifestyle | What affects your training week? | Optional work activity, shifts and typical sleep. Ask “What makes it easier or harder to train, and what do you enjoy or avoid?” |
| Review | Is this still accurate? | Edit any answer. Preview what will be shared before copying a prompt. |

MMA can stand on its own. Offer optional context such as striking and grappling within MMA. Ask about separate classes only when the athlete actually attends them. Someone who used to train BJJ can record that background without booking BJJ or implying a separate current workload.

## Optional physical profile and weight

Offer age, sex, height, current and target weight, physical limitations, and relevant competition weight class or stance. Support measurement units. Leave body-fat percentage out initially. Keep sensitive data out of prompts unless selected.

**Log weight** works without a plan. Show dated entries, latest measurement, a trend over a chosen range and an optional target. Allow backdating and correction. An athlete who never records weight can still use the full training experience. Entering current weight during setup creates the first dated entry. Use the latest by measurement time on the profile.

## Return after inactivity

After one month, show a short summary of current sports, priorities and commitments. Offer **Still accurate**, **Update profile** and **Review later**. Preserve all previous training. Proposed trigger is one calendar month since the last intentional app use, counted in the athlete's local time. Background sync does not count. A visit without a recorded workout is still a visit.

## Surfaces and actions

| Surface | Primary action | Important alternative or empty state |
| --- | --- | --- |
| Welcome | Sign in with Google | Try the public interactive demo. After sign-in choose AI, manual or tracking. |
| Today | Follow the next workout or log a class | Show later sessions, rest days and quick logging for extra activity. Without a plan, offer scheduling and a low-pressure invitation to create one. |
| Week | See bookings and completion by day | Add, move or skip once. Distinguish optional, fixed, completed and missed using text as well as color. |
| Plan | See the current week, phase, goal and remaining duration | Start a new draft, review upcoming changes or view past plans. Camp adds event countdown and phase emphasis. |
| AI planning | Review and copy the prompt | Resume a pending request, paste the response or return to the app later. Keep text fields usable without clipboard permissions. |
| Draft review | Accept after inspecting the full date range | Edit, reject or copy a correction request. Show additions, replacements, future cancellations, repeated commitments and conflicts. Explain why acceptance is blocked. |
| Guided session | Check off ordered instructions with sets, rounds, timings or notes | Resume after interruption, open existing timers or quick-log a shortened workout. Checking every block is optional. |
| Quick log | Confirm actual duration and effort | Notes, unplanned session or edit previous log. No requirement to enter individual sets for a coach-led class. |
| Progress | Compare the week with the plan | Open individual sessions, browse history or choose a summary for a new prompt. |
| Weight | Record a measurement | Review trends, change units or correct an entry. |
| Profile | Edit saved answers, places and regular schedule | Time zone, language, installation guidance, account sync status, backup and restore. |

## Interaction safeguards

- Give every primary action a visible label and accessible focus state. Keep error explanations next to the affected input. Never rely on color alone.
- Preserve the athlete's position through app switching. On return, lead with paste or resume. Avoid logging pasted content to analytics or error reports.
- Clearly distinguish **Saved on this device**, **Synced**, **Offline** and **Needs review**. Provide recovery when storage fails or another device changed the plan.
- Offer installation after the athlete experiences value. Keep the same core flow available in a normal browser. Browser-specific install or share support must never gate planning.

## Plan screens and decisions

- **Plan library** groups active, upcoming, draft and archived plans. Show dates and disposition, including completed, replaced or ended early. A draft can overlap another plan without crowding the calendar.
- **Plan detail** opens at the current week. Show date range, elapsed weeks, phase if present, weekly focus, required work completed, scheduled minutes and actual minutes. Use separate labels for elapsed time and attendance. Make the full handbook and future weeks easy to browse.
- **Manual builder** starts with three questions about name, objective and dates. Show optional event and phases on demand. Let the athlete select regular bookings, save a workout, repeat it, copy a week or start from a previous program.
- **Edit preview** shows what changes, from when, and what remains untouched. Keep a single-session edit local by default. Surface overlaps and equipment issues beside the affected dates.
- **Weekly review** invites a quick check-in with optional notes. Keep the next week accessible without a response.
- **Completion report** separates training results from calendar progress. Offer a fresh plan with AI, repeat, continue from history or return to independent tracking. An early replacement opens an archive summary without claiming the athlete finished the program.
