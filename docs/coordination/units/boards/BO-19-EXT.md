# BO-19-EXT · Schedule views completion

[board.timeline.extension](../../../coverage/specifications.json) belongs to BO-19. linked record schedules → standalone calendar objects

## User and agent contract

Store a standalone frame calendar with up to 500 labeled tasks and 1000 finish-to-start constraints. Each task occupies a named numeric lane for an inclusive interval. Show rows clipped to a requested date range. On resize, propagate the earliest permitted successor start through the dependency graph while preserving duration and keeping slack. Apply all dependent shifts as one reversible frame edit. Preserve task identity and lane after reopen. Compute the reflow in one topological pass. Protect against unsupported date overflow and self links.

## Acceptance and integration

Show a project schedule through an embedded record view. Verify the full extension. linked record schedules → standalone calendar objects Users and agents choose a visible root or nested frame in an authorized session. An editor may attach either a linked or a standalone calendar. Validate ISO civil dates, distinct task IDs and nonnegative safe lane indexes. Recheck visibility, current board and child authority and ancestor locks on every change. Reject stale versions, missing or hidden frames, denied sources, invalid dates, cycles and malformed snapshots atomically. Use core batch operations, touches, inverses and version 1 board storage. Receipt delivery and transport remain with the shared host. No live provider, browser editor or native exchange claim.
