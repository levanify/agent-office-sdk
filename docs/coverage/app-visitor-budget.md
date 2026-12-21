# WORK-K3 browser visits under V11

The embedded workspace and the built-in app must keep working with an older server
(C07). A signed-in browser pays for each request, including its first download of
the app assets. Reopening the same file in that browser should reuse the same
immutable assets and keep ordinary controls available. Verify this through actual
resource transfers and an interactive sheet in Chrome.

Each independent browser scenario may reuse the same test organisation and
visitor without inheriting another scenario's consumed minute. Keep all calls
inside each scenario on one uninterrupted server clock, including C07's two
contexts. Keep the original visitor limit, its refusal and recovery checks, the
browser's wall clock, timeouts and all 17 existing cases intact. The final file
must also pass in its eight-file browser group. A test-only change does not
advance production readiness.

## Reproduction and isolation

The unchanged file passed on both 3491349a and the private archive of 057ed9a3
when the suite happened to cross a minute boundary. A private replay of the
original 17 cases on 057ed9a3 started the server clock at a minute boundary.
The second C07 browser received seven HTTP 429 responses for assets and another
for the file page about 31 seconds into that minute. The first browser had
already shown the comment field. The second never displayed the grid. At
30,000.88 ms Bun timed out C07, killed two processes and P02 could no longer
open a context. Browser resource events include cached reads, so their count
does not measure server requests against the visitor limit.

A second trial on 057ed9a3 opened the same sheet 17 times in one Chrome context
and server minute. The first visit transferred 34 assets (3,589,670 bytes).
Each following visit loaded those 34 from cache without transferring them.
The grid, saved status and comment field were present on each visit. Chrome
reported no errors or 429s. Production metering and cache headers were left
unchanged.

The isolated test commit 5774fa186e49d06042b75d8de393ee54c7fb368a ran
`bun run test --workers 1 packages/checks/src/beside-chat/files-in-our-app.test.ts`
with one shared server minute. The first 15 cases passed. C07 timed out on the
second grid at 30,002.19 ms. P02 and the new V11 cache case failed to open a
context. This is a fixture failure, not a new product failure receipt.

At 8321c653d8233519fca8c4fd8c0083a35317032b each independent test advances the
server to the start of the next minute. Elapsed wall time continues within
each test. All original bodies and titles match after Bun formatting. The
file is 627 lines because the formatter expanded the original tests and the
new cache case lives with its shared setup. Moving the original cases would
change their protected inventory identities.

The repository runner on 8321c653 used a single worker, Bun 1.5.0 and a private
PostgreSQL database. All 46 tests in the group passed in 158.07 seconds
(`chat-build`, `cluster-panel`, `creation-revision`, `distribution`,
`editing-in-a-chat`, `files-in-our-app`, `files-that-change` and
`fixed-selection`, all in `packages/checks/src/beside-chat`). C07 passed in
2,172.38 ms, P02 in 1,086.19 ms and V11 cache reuse in 1,859.94 ms.
The separate `rate-clock.test.ts` passed all 603 assertions, including the
429 before rollover and successful next-minute retry. Server types, changed
file formatting, repository lint, Bun lint, Oxlint and the changed WORK-K3
claim's digests, bindings and retained proofs passed. WORK-K3 stays partial.
The combined development and release checks remain separate.
