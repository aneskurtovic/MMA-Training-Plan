# Deploy Sylar MMA on Hetzner

The application runs as a Node.js container behind the platform Caddy proxy. Its PostgreSQL container is attached to a private Compose network. Caddy reaches the application over the external `edge` network using `sylar-mma-app:3000`. Health checks are available at `/api/health`.

## Google OAuth

1. Choose the production hostname and create its DNS record for Hetzner.
2. In Google Cloud Console, select or create the project and configure **Google Auth Platform → Branding** and **Audience**. For an External app in Testing, add the Google accounts that should be allowed to sign in.
3. Under **Clients**, create an OAuth client of type **Web application**. Add the exact authorized redirect URI `https://<production-host>/api/auth/callback/google`. For local testing, also add `http://localhost:5173/api/auth/callback/google`.
4. Put the OAuth client ID and secret in `GOOGLE_CLIENT_ID` and `GOOGLE_CLIENT_SECRET` in the host environment file. Set `ORIGIN` to the production scheme and hostname, with no trailing slash. Google sign-in appears when both credentials and the account backend are configured.

## First deployment

1. Check the live Caddy container and confirm the external `edge` network exists. Create `/opt/sylar-mma/releases` and grant the application’s deploy account access to this app’s directory and deployment commands.
2. Copy the values in [.env.example](../.env.example) into `/opt/sylar-mma/.env` and restrict it to the operator and deploy process. Use distinct randomly generated database passwords and generate the auth secret with `openssl rand -hex 32`. The application role password must match the password portion of `DATABASE_URL`. The example expects a URL-safe password.
3. Enable the application repository in Woodpecker. Configure push-scoped `deploy_host`, `deploy_user`, `deploy_ssh_key`, and `deploy_known_hosts` repository secrets. Obtain the host key through the existing trusted server connection. The deploy account needs Docker Compose access on the server.
4. Trigger the `main` push pipeline. Woodpecker checks the build, copies the commit to `/opt/sylar-mma/releases/<SHA>`, and runs the release script. The script prepares the app database role, applies migrations, starts the app, and promotes the `current` symlink after the health check passes.
5. Copy [the Caddy example](sylar-mma.caddy.example) into the live Caddy site's directory with the actual hostname. Validate the combined config and reload the active Caddy instance. Confirm `/api/health` returns `{"status":"ok"}` over HTTPS. Register the HTTPS endpoint in Uptime Kuma and label the app containers using the platform’s Alloy onboarding procedure.
6. Sign in with a test account, save a session, and verify a second browser can load it. For a user migrating from GitHub Pages, export a backup there and restore it into their signed-in planner on the new domain.

The database volume is shared across release directories. A failed application health check restarts the previous app image when one exists. Migrations are applied before the application switches, so future schema changes must allow the previous app to run during rollback. Back up the `sylar` database using the platform’s tenant backup process.
