#!/usr/bin/env bash
set -euo pipefail

root=/opt/sylar-mma
release=${1:?release SHA is required}
[[ "$release" =~ ^[a-f0-9]{40}$ ]]
directory="$root/releases/$release"
[[ -f "$directory/compose.yaml" ]]
exec 9>"$root/deploy.lock"
flock -x 9
previous=$(readlink -f "$root/current" || true)

compose() {
  SYLAR_RELEASE="$release" docker compose --env-file "$root/.env" -f "$directory/compose.yaml" "$@"
}

compose build app
compose up -d --wait postgres
compose exec -T postgres psql -v ON_ERROR_STOP=1 -U postgres -d sylar <<'SQL'
\getenv app_password SYLAR_DB_PASSWORD
SELECT format('CREATE ROLE sylar LOGIN PASSWORD %L', :'app_password')
WHERE NOT EXISTS (SELECT 1 FROM pg_roles WHERE rolname = 'sylar') \gexec
ALTER DATABASE sylar OWNER TO sylar;
SQL
compose run --rm --no-deps app node scripts/migrate.js
if ! compose up -d --no-deps --wait app; then
  if [[ -f "$previous/compose.yaml" && "$previous" != "$directory" ]]; then
    echo "Release failed its health check. Restarting the previous app." >&2
    SYLAR_RELEASE="${previous##*/}" docker compose --env-file "$root/.env" \
      -f "$previous/compose.yaml" up -d --no-deps --wait app
  fi
  exit 1
fi
next=$(mktemp -d "$root/.promote.XXXXXX")
ln -s "$directory" "$next/current"
mv -Tf "$next/current" "$root/current"
rmdir "$next"
