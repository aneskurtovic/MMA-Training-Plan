# Verify SYLAR accounts in development

Use a dedicated PostgreSQL database, a Google OAuth web client authorized for development and a Google test account. For a local check at port 5173, authorize `http://localhost:5173/api/auth/callback/google` in the OAuth client. Set the account as a test user if the consent screen is in Testing. A shared development host needs its own exact origin and corresponding callback.

Supply the following values in an ignored `.env.local` file or in the process environment. Keep the actual values outside Git and session handoffs.

| Variable | Local development value |
| --- | --- |
| `ORIGIN` | `http://localhost:5173` with no trailing slash |
| `PORT` | `5173` for the built server |
| `HOST` | `127.0.0.1` for the built server |
| `DATABASE_URL` | Connection string for the isolated development PostgreSQL database |
| `BETTER_AUTH_SECRET` | Random secret of at least 32 characters |
| `GOOGLE_CLIENT_ID` | Development web client's ID |
| `GOOGLE_CLIENT_SECRET` | Development web client's secret |

Run these in the app checkout on Node 24. The explicit environment-file flag supplies configuration to the Node process that runs migrations and the built app.

```sh
npm ci
npm run check
npm run build
node --env-file=.env.local scripts/migrate.js
node --env-file=.env.local build
```

Open the exact origin above in a browser. Sign in with Google and save the required profile answers. From Today, add a workout and mark it done. Wait for **Account synced**, then open the same development origin in a second browser profile with a fresh IndexedDB store and sign in as the same Google user. Check that the athlete profile and completed workout both appear. Undo the completion, wait for sync and reload the first browser to check that the workout is actionable again. A browser reload in the original profile verifies local persistence. The fresh browser and return sync verify the PostgreSQL round trip.

See the [coordinator board](SESSION-PLAN.md#coordinator-board) for the current verification record.
