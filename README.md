# Sylar MMA

Sylar MMA is a mobile-first web app for individual MMA athletes who plan and log training year-round. Schedule club classes, gym sessions, home workouts, and recovery in one calendar. Organize weeks into periods and add a competition date when you have one.

- Schedule several sessions on the same day, repeat weekly classes, and move or skip a single occurrence.
- Save locations and equipment. Swap exercises when plans change.
- Log scheduled or unplanned training and review original planned time alongside logged time.
- Copy an editable four-week general preparation template or start with a blank period.
- Browse the illustrated exercise library, use the rest timer, and switch between English and Bosnian.
- Export a plan and selected feedback for ChatGPT, then review a revised file before applying it.
- Back up your calendar and training history and restore them in another browser.

The app stores training data in IndexedDB. After the first online visit, wait until the header says **Offline ready**. The app can then open and save logs without a connection. Browser data is local to the site and browser profile. Download a backup to move or recover it. See [plan exchange and backup](PLAN-EXCHANGE.md) for the file format.

## Run locally

From the repository root, use Python 3 to serve the site.

```sh
python3 -m http.server 3000
```

Open [localhost:3000](http://localhost:3000). The service worker requires localhost or HTTPS. The existing GitHub Pages workflow publishes the checked-in site from `main`. Increment the cache version in `sw.js` when changing cached assets.

## Camp reference

The [camp reference](camp.html) is the original nine-week camp viewer. The [four-week general preparation program](overview.md) and [Excel tracker](MMA_Training_Tracker.xlsx) are also available. To regenerate the camp viewer after editing its Markdown or HTML template, run these commands in order.

```sh
python3 _bundle_en.py
python3 _bundle_bos.py
python3 _build.py
```

See [PLAN.MD](PLAN.MD) for the first-release specification and acceptance checks.
