# File edit permission order

P10 and ACTION-EDIT require the current file role for each registered operation. First establish file access, draft access and whether the file is in the bin. For an accessible file, check every known command in the batch against the registered role before resolving any target or reporting spreadsheet validation results. Keep the ordinary per-edit guard for the actual change. Unknown commands alone keep their existing validation behavior.

For S15 and SH-62, create a two-input sensitivity grid. An editor attempting the same grid again receives `would_cover`. A commenter receives `not_allowed`, including when a permitted comment precedes the grid operation in the same batch. Direct calls, HTTP and MCP must leave the file revision unchanged in each refusal.

## Focused verification

The isolated test at `8866c060` received `would_cover` for a commenter. At `ebd38c21`, the server checked all registered roles before resolving the first target. The direct, HTTP and MCP cases received the expected distinct refusals, confirmed an unchanged revision and then saved a permitted comment. Both focused suites passed, with four cases and 112 assertions. Strict server types, lint and formatting passed. The combined development and release checks remain outstanding.
