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
