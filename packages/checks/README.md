# checks

Our own lint rules, and checks that look at the real thing.

- `lint/` the map of folders and the rules, each with examples that it must refuse and accept
- `run/check.mjs` everything that has to pass
- `run/valid.mjs` asks Microsoft's validator, in a container without network
- `run/contract.mjs` refuses a change that would break someone who uses our API
- `contract/` the published contract of each version

A limit can be lowered by anyone. Only the owner raises one.
