# server

The server: access, history, live editing, HTTP and MCP.

- `store/` one file for each database table. `store/db/` is the only code that connects
- `access/` who somebody is, asked from Agent Access or a host application, and what they may open. The database checks it again
- `artifacts/` the open files, and the one path on which a change is judged and saved
- `actions/` one file for each action. `http/` and `mcp/` are two doors to the same actions
- `contract/` keeps old callers working
- `deploy/` puts the pieces together
- `promises/` is `@office/server`: the same functions as promises. `effect.ts` is `@office/server/effect`: the Effects themselves

Every row belongs to one organisation, and the database refuses to show it to another.
