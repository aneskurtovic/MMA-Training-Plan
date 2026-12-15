# Sylar MMA

Sylar MMA is a mobile-first web app in development for individual MMA athletes who want to plan and log training year-round. Keep club classes, gym sessions, home workouts, and recovery in one calendar. Organize training into periods with your own dates and goals, and add a competition date when you have one.

## What we're building

- A weekly calendar for recurring classes, multiple sessions in a day, and rescheduling.
- Saveable locations and equipment lists so you can move a session and swap exercises when plans change.
- Quick phone logging for scheduled and unplanned sessions, with offline saving and a weekly view of what you planned and completed.
- An exercise library with illustrations, a rest timer, and editable starter templates.
- English and Bosnian support, local data storage, and export.

## Adjust your plan with ChatGPT

The planned workflow lets you export an upcoming period and bring it into ChatGPT with the feedback you choose to share. Work through changes together, then import the revised plan and review it before applying it to your calendar. Your completed sessions stay in your training history. The same workflow can turn new research into proposed updates to plans and templates.

See [PLAN.MD](PLAN.MD) for the first-release scope, build order, and acceptance checks.

## Repository today

The current site is the original nine-week camp viewer. It includes a searchable training library, exercise illustrations, a rest timer, completion checkboxes, and a browser-local weight log. The year-round planner and ChatGPT revision workflow described above are planned features. The original four-week general-preparation program is in [overview.md](overview.md), and the existing [Excel tracker](MMA_Training_Tracker.xlsx) is available separately. [Current site](https://aneskurtovic.github.io/MMA-Training-Plan/)

## Run the current site locally

From the repository root, use Python 3 to serve the checked-in site.

```sh
python3 -m http.server 3000
```

Open [localhost:3000](http://localhost:3000). After editing the Markdown content or the HTML template, regenerate the content bundles and page in this order.

```sh
python3 _bundle_en.py
python3 _bundle_bos.py
python3 _build.py
```

The existing GitHub Pages workflow publishes the checked-in site from `main`.
