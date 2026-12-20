#!/bin/sh
set -e
cd "$(dirname "$0")"
mkdir -p settings backups
docker compose run --rm --no-deps --user 0 --cap-add CHOWN tools chown 1000 /backups
docker compose run --rm --no-TTY tools bun --no-env-file --no-install /app/server/backup.js "backups/${1:-$(date -u +%Y-%m-%d-%H%M%S)}"
