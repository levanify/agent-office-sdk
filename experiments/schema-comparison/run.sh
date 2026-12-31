#!/bin/bash
set -euo pipefail
here=$(cd "$(dirname "$0")" && pwd); root=$(cd "$here/../.." && pwd)
work=${WORK:-$(mktemp -d)}; mkdir -p "$work"
if [ ! -f "$work/old.bin" ]; then
  mkdir -p "$work/old"; git -C "$root" archive ba59c463a | tar -x -C "$work/old"
  (cd "$work/old" && bun install --frozen-lockfile)
  bun --no-env-file "$here/old.mjs" "$work/old" "$work/old.bin"
fi
bun --no-env-file "$here/new.mjs" "$root" "$work/old.bin" "$@"
echo "The record is in $work. Say WORK=$work to use it again."
