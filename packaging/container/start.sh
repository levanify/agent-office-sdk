#!/bin/sh
set -e
cd "$(dirname "$0")"
mkdir -p settings
docker compose up --detach --wait || started=no
docker compose logs --no-log-prefix --tail 10 server
test "$started" != no
