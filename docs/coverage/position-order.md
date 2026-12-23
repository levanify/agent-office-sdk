# CMD-DECK-SET-POSITION · Connector refusals

D08 and SL-22 clients inspecting the position edit must see deleted, not_allowed and unsupported in their published order, then invalid for a malformed connection. Moving, locking and undo have the same contract. Additional reasons may only follow those four after review. Invalid requests change neither the stored slide nor its revision. The description comes from the same deterministic edit metadata for every caller. Reading it needs no slide access, storage or network.
