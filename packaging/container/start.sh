#!/bin/sh
set -e
cd "$(dirname "$0")"
mkdir -p settings backups
docker compose run --rm --no-deps --user 0 --cap-add CHOWN tools chown 1000 /record
docker compose up --detach --wait || started=no
docker compose logs --no-log-prefix --tail 10 server
test "$started" != no
