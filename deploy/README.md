# Deploy Sylar MMA on Hetzner

The application runs as a Node.js container behind the platform Caddy proxy. Its PostgreSQL container is attached to a private Compose network. Caddy reaches the application over the external `edge` network using `sylar-mma-app:3000`. Health checks are available at `/api/health`.

## Google OAuth

1. In the `aneskurtovic.com` DNS zone, create a DNS-only `A` record named `sylar` with value `46.224.18.207`.
2. In **Google Auth Platform → Branding**, use `Sylar MMA` and an email you monitor for support and developer contact. If prompted for an authorized domain, enter `aneskurtovic.com`. Choose **External** in **Audience** for personal Google accounts. While preparing the app, add your account under **Test users** if that option is shown. Sylar uses the basic `openid`, `email` and `profile` scopes.
3. Under **Clients**, create a **Web application** client. Leave **Authorized JavaScript origins** blank and add `https://sylar.aneskurtovic.com/api/auth/callback/google` under **Authorized redirect URIs**. Use a separate OAuth client for `http://localhost:5173/api/auth/callback/google` if you also test locally.
4. Set `GOOGLE_CLIENT_ID` and `GOOGLE_CLIENT_SECRET` in `/opt/sylar-mma/.env` on Hetzner. The production `ORIGIN` is `https://sylar.aneskurtovic.com`. Recreate the app container to load the new credentials:

   ```bash
   cd /opt/sylar-mma
   release=$(basename "$(readlink -f current)")
   SYLAR_RELEASE="$release" docker compose --env-file .env -f current/compose.yaml \
     up -d --no-deps --force-recreate --wait app
   ```

## First deployment

1. Check the live Caddy container and confirm the external `edge` network exists. Create root-owned `/opt/sylar-mma/releases` and initialize `/opt/sylar-mma/source` as a Git repository with `https://github.com/aneskurtovic/MMA-Training-Plan.git` as `origin`. Install `deploy/host-deploy.sh` as `/opt/sylar-mma/host-deploy.sh` with mode `0700`.
2. Copy the values in [.env.example](../.env.example) into `/opt/sylar-mma/.env` and restrict it to the operator and deploy process. Use distinct randomly generated database passwords and generate the auth secret with `openssl rand -hex 32`. The application role password must match the password portion of `DATABASE_URL`. The example expects a URL-safe password.
3. Enable the repository in Woodpecker. Push an approved revision to `main` and confirm Woodpecker reports the push result to GitHub. The development branch runs checks on push. GitHub Pages also publishes from `main`.
4. Install `deploy/sylar-deploy.service` and `deploy/sylar-deploy.timer` under `/etc/systemd/system/`, run `systemctl daemon-reload`, then `systemctl enable --now sylar-deploy.timer` and `systemctl start sylar-deploy.service`. Hetzner checks the tip of `main` for a successful Woodpecker push status and extracts the approved revision into `/opt/sylar-mma/releases/<SHA>`. The release script prepares the database role, runs migrations, starts the app, and promotes `current` after the health check passes. Check `journalctl -u sylar-deploy.service` for the result. For an operator-approved deployment after a separately verified build, run `/opt/sylar-mma/host-deploy.sh <full-production-SHA>`.
5. Install [the Caddy site](sylar-mma.caddy.example) in the live Caddy site's directory. Validate and reload Caddy. Confirm `https://sylar.aneskurtovic.com/api/health` reports `status: ok` and the deployed revision. Register that endpoint in Uptime Kuma and use the platform’s Alloy onboarding procedure for logs.
6. Sign in with a test account, save a session, and verify a second browser can load it. For a user migrating from GitHub Pages, export a backup there and restore it into their signed-in planner on the new domain.

The database volume is shared across release directories. A failed application health check restarts the previous app image when one exists. Migrations are applied before the application switches, so future schema changes must allow the previous app to run during rollback. Back up the `sylar` database using the platform’s tenant backup process.

## Verify a production release

After Woodpecker passes on `main`, Hetzner picks up the revision on the next timer run, normally within a few minutes. Compare the revision from `https://sylar.aneskurtovic.com/api/health` with the passing commit in Woodpecker. On Hetzner, `systemctl list-timers sylar-deploy.timer` shows the next check and `journalctl -u sylar-deploy.service -n 80` shows the deployment result. In Grafana, query `{stack="sylar-mma"}` for the app and PostgreSQL logs.

### Proposed Woodpecker trigger

Keep the timer as a fallback. Subscribe a narrow Hetzner receiver to GitHub commit-status events, which Woodpecker already publishes after completing its push pipeline. Verify the GitHub webhook signature and accept only this repository, the existing `ci/woodpecker/push/pipeline` context, a successful state and the configured Woodpecker URL. An event from another branch or an older SHA can wake the receiver, but should only be accepted for dispatch if its SHA is the current `main` tip. The receiver needs only permission to start `sylar-deploy.service` via systemd. Queue the start after verification and return promptly. Log the event SHA and service result. Retain the timer for missed events, retries and branch movement.

Start the service with its existing no-argument entry point. The host must still fetch the exact `main` revision, independently recheck its Woodpecker status, and stop if `main` moved. The operator SHA argument deliberately bypasses the normal CI gate and is unsuitable for automation. The existing release script remains responsible for migrations, application health, rollback and promoting `current`. A final step inside the same Woodpecker pipeline would race the completed push status, so trigger from the published result.

### Backup and restore after account deletion

Phase 6 adds planner write receipts and opaque deletion markers. App rollback can use the previous image against the migrated database. It must preserve the live database and deletion markers.

A backup taken before a deletion can contain records that have since been removed. Before restoring an older database, preserve the newest deletion markers. Restore into isolation, restore those markers, and reconcile them against restored internal user IDs before admitting traffic. For each restored account, compute the hex HMAC-SHA-256 of `account-status:<user ID>` using the authentication secret in use when deletion was recorded. Delete restored users whose markers match and verify session, provider and planner cascades. Keep the marker set separate from backup generations that would overwrite it. Confirm the platform backup expiry and exercise the restore process before the Phase 6 deployment. Account recovery after rotating the auth secret also needs an explicit rollout plan for devices with older status keys.
