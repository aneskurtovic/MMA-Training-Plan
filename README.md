# Sylar MMA

**SYLAR redesign** — Browse the [approved mobile and desktop mockups and implementation plan](docs/refined-hybrid/README.md) for all eight screens, or open the [acceptance checklist](docs/refined-hybrid/ACCEPTANCE.md).

**Planning the next version of SYLAR?** Start with the [implementation handoff](docs/IMPLEMENTATION-PLAN.md). The description below covers the existing planner.

Sylar MMA is a mobile-first web app for individual MMA athletes who plan and log training year-round. Schedule club classes, gym sessions, home workouts, and recovery in one calendar. Organize weeks into periods and add a competition date when you have one.

- Schedule several sessions on the same day, repeat weekly classes, and move or skip a single occurrence.
- Save locations and equipment. Swap exercises when plans change.
- Log scheduled or unplanned training and review original planned time alongside logged time.
- Copy an editable four-week general preparation template or start with a blank period.
- Browse the illustrated exercise library, use the rest timer, and switch between English and Bosnian.
- Export a plan and selected feedback for ChatGPT, then review a revised file before applying it.
- Back up your calendar and training history and restore them in another browser.

The planner uses IndexedDB for offline use. The Hetzner app adds Google sign-in and stores a versioned planner document for each account in PostgreSQL. It saves local changes immediately and syncs them when online. If two devices edit the same revision, the second device keeps its changes locally and offers to download a backup before switching to the account copy.

The GitHub Pages edition works as a guest planner. To move its data, download a backup there, sign in on the new hostname, and restore the backup into an empty account. Restore replaces the currently open planner after confirmation.

## Run locally

Use Node.js 24 and npm.

```sh
npm ci
npm run check
npm run dev
```

Open [localhost:5173](http://localhost:5173). Without database and authentication settings, the planner works in guest mode. For a production build, run `npm run build` and `npm start`. Run `npm run db:migrate` with `DATABASE_URL` set before starting a database-backed instance. The [deployment guide](deploy/README.md) lists the environment variables and Google OAuth callback.

GitHub Pages publishes the guest entry point on `main`. Woodpecker runs the Hetzner build and deployment after the repository is enabled on the platform.

## Camp reference

The [camp reference](camp.html) is the original nine-week camp viewer. The [four-week general preparation program](overview.md) and [Excel tracker](MMA_Training_Tracker.xlsx) are also available. To regenerate the camp viewer after editing its Markdown or HTML template, run these commands in order.

```sh
python3 _bundle_en.py
python3 _bundle_bos.py
python3 _build.py
```

See [PLAN.MD](PLAN.MD) for the first-release specification and acceptance checks.
