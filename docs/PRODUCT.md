# SYLAR

**What am I training today, and how does it fit my plan?**

SYLAR helps individual athletes follow a training program in everyday life. Open Today, see the next session, follow it and record what happened. Tomorrow's schedule is useful even if the athlete has never created a plan.

This is the working specification for the next version. [PLAN.MD](../PLAN.MD) describes the original planner. [User flows](USER-FLOWS.md) and [invariants](INVARIANTS.md) distinguish proposed behavior from agreed product decisions.

## Batch 01 · Product decisions

| Decision | Consequence |
| --- | --- |
| Name and audience | Use **SYLAR**. Start with the founder and friends. Design around recreational combat sports and amateur competition. A gym-only athlete should be able to finish setup without selecting a combat sport. |
| Everyday experience | Lead with today's sessions and make it easy to see how they fit the full program. Keep scheduling and logging available without a plan. |
| AI first | Recommend creating a plan with the athlete's preferred external AI. Keep manual creation and independent tracking accessible. |
| Athlete profile | Save reusable questionnaire answers in an editable profile. Use relevant answers to prepare the initial AI brief. Let the AI clarify missing details like exact club times. |
| Plan model | Allow zero or one active primary plan. Give each plan a date range. Independent recurring commitments can continue indefinitely. |
| Fight camp | Prepare a new plan using the current plan and relevant history. Keep the current plan active while reviewing the camp. Archive the previous plan when the athlete accepts the replacement. |
| Planning guidance | Give the AI guidelines and athlete preferences up front. Surface unresolved concerns on review. Separate flexible preferences from rules that protect the athlete's data. |
| Ownership | Work within one athlete's account. Cross-user collaboration is outside the initial scope. |

## Starting points for a plan

Use these as examples during onboarding and in the AI brief. Allow the athlete to describe a different goal.

| Starting point | Example of success |
| --- | --- |
| Consistency | Keep a realistic weekly routine for the next month. |
| Development | Improve conditioning over eight weeks alongside club training. |
| Strength | Complete a twelve-week strength program with access to a gym. |
| Competition | Prepare for a specific event with a dated camp. |
| Return to training | Rebuild a routine after time away. |
| Maintenance | Keep up a sustainable routine. An athlete who wants an indefinite schedule can use recurring sessions alone. |

## Confirmed AI and mobile decisions

1. **Answer once in SYLAR.** An initial questionnaire gives the athlete a reusable starting profile.
2. **Copy a complete prompt.** The athlete reviews what they will share and pastes the prompt into Google AI Studio, ChatGPT or another assistant of their choice.
3. **Have a detailed conversation.** The prompt directs the assistant to ask follow-up questions, resolve constraints and agree on the plan with the athlete before generating JSON.
4. **Paste JSON back into SYLAR.** SYLAR validates the draft, previews its effect and lets the athlete accept it. The exchange works with text alone. See [AI planning](AI-INTEGRATION.md).

SYLAR incurs **zero AI inference cost**. The athlete uses their own provider under that provider's pricing, limits and privacy terms. Hosting and database costs are separate. No AI integration setup, callback, API key or hosted model is required for this flow.

Make SYLAR an installable progressive web app (PWA). Keep normal browser access. Athletes should be able to open an already loaded day at the gym, follow it and record actual training with poor connectivity. See [architecture](ARCHITECTURE.md) for proposed offline behavior.

## Future backlog

- Share a reusable plan with another athlete and import a copy into their own schedule. Keep the original owner's identity, logs, notes and private location details out of the copy. This is separate from importing your own AI draft.
- Reconsider a temporary read-only context link, downloadable AI files or a mobile share target only if transfer friction warrants them. The original 15-minute magic link and direct chatbot submission proposal is superseded. Neither is a launch dependency.

## Discovery sequence

Product identity and the AI transfer method are settled. Questionnaire depth, lifecycle edge cases and other design choices remain open. The [implementation handoff](IMPLEMENTATION-PLAN.md) records proposed defaults, outstanding questions, milestones and acceptance scenarios. A proposal in these documents is not evidence that the feature exists.
