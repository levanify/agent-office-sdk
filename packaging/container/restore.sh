#!/bin/sh
set -e
cd "$(dirname "$0")"
mkdir -p settings backups
ran=$(docker compose ps --status running --quiet server)
docker compose stop server
docker compose run --rm --no-deps --user 0 --cap-add CHOWN --cap-add DAC_OVERRIDE tools chown -R 1000 /backups /record
if docker compose run --rm --no-TTY tools bun --no-env-file --no-install /app/server/restore.js "$@"; then
  echo "The server is stopped. Read the lines above. If they are right, open it with ./start.sh"
else
  if [ -n "$ran" ]; then docker compose start server; fi
  exit 1
fi
