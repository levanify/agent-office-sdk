# BO-40-EXT · Staged reveal completion

[board.reveal.extension](../../../coverage/specifications.json) belongs to BO-40. manual visibility → host-driven staged reveal

## User and agent contract

In staged mode reveal one non-hidden descendant at each host-controlled advance before the next frame. Recompute from the latest permitted snapshot. Surface frame IDs and visible item IDs only. End the show when no permitted frame can be shown.

## Acceptance and integration

Hide a frame for presentation and show it again without altering permissions. Verify the full extension. manual visibility → host-driven staged reveal Use only a host-authorized projection of one board. The host authenticates each participant, issues the facilitator or presenter controls and forwards existing session updates. Local control state never confers file access or enters board history. No parallel network protocol. Use the same read model for human and agent viewers. Never expose private presenter text, participants' individual ballots or cursor history through audience output. Reject invalid inputs before state changes. Limit time reads to constant work and traverse only supplied frame lists and selected children for presentation decisions. Office output and browser controls are separate checks.
