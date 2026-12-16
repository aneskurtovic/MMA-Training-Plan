#!/usr/bin/env bash
set -euo pipefail
umask 077

root=/opt/sylar-mma
branch=production/sylar
api=https://api.github.com/repos/aneskurtovic/MMA-Training-Plan

exec 9>"$root/source.lock"
flock -w 900 9
remote=$(git -C "$root/source" ls-remote --exit-code origin "refs/heads/$branch")
read -r release ref <<< "$remote"
[[ "$release" =~ ^[a-f0-9]{40}$ && "$ref" = "refs/heads/$branch" ]]
[[ "$(readlink "$root/current" || true)" != "$root/releases/$release" ]] || exit 0

if [[ $# -eq 0 ]]; then
  if curl -fsS --max-time 20 "$api/commits/$release/status" | python3 -c '
import json
import sys

statuses = [entry["state"] for entry in json.load(sys.stdin)["statuses"]
            if entry["context"].startswith("ci/woodpecker/push/")
            and (entry.get("target_url") or "").startswith("https://ci.aneskurtovic.com/")]
sys.exit(0 if statuses and all(state == "success" for state in statuses) else 3)
'; then
    echo "Woodpecker checks passed for $release."
  else
    status=$?
    if [[ "$status" -eq 3 ]]; then
      echo "Waiting for successful Woodpecker checks for $release."
      exit 0
    fi
    exit "$status"
  fi
elif [[ $# -ne 1 || "$1" != "$release" ]]; then
  echo 'Expected the full production branch SHA for an operator-approved deployment.' >&2
  exit 1
fi

git -C "$root/source" fetch --no-tags origin "$branch"
[[ "$(git -C "$root/source" rev-parse FETCH_HEAD)" = "$release" ]] || {
  echo 'The production branch advanced during the check. Retry against its new tip.' >&2
  exit 1
}

directory="$root/releases/$release"
if [[ ! -d "$directory" ]]; then
  staging=$(mktemp -d "$root/releases/.staging.XXXXXX")
  trap 'rm -rf -- "$staging"' EXIT
  git -C "$root/source" archive "$release" | tar -x -C "$staging"
  mv -T "$staging" "$directory"
  trap - EXIT
fi

exec bash "$directory/deploy/release.sh" "$release"
