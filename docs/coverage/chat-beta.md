# Chat navigation and embedded files

## U02 · ACTION-OPEN and GATE-532

Use a synthetic workbook, an authorized MCP Apps client and the local browser editor. Follow the actual link from Open in Agent Office, including a quoted sheet name and a distant cell. The selected sheet, cell address and visible value must agree. Existing links name a location in the latest authorized file. Changing its contents after the message must show the new value. The link carries no historical revision or persistent cell identity.

Opening a hidden sheet must identify it as hidden while it is selected, including after moving to the next cell. Do not unhide it or write a revision. When the sheet has been deleted, explain that the location is gone without silently pointing to the same address on another sheet. When a different reader lacks access to the file, show the refusal without the file title, values or editor. These are read-only navigation checks.

## T09 · WORK-K1 and GATE-532

Use the local MCP Apps host with no direct network access from the embedded viewer. Fit the file inside a 340 by 300 pixel frame and keep the selected cell reachable. Withhold hidden metadata. A host that keeps only the ordinary text result of open must retain the public link even without server tools. Do not reconstruct a file view or grant authority from that text.

When the first view cannot be reached, explain the interruption and allow a retry at the original requested place. Without a live subscription, use the host's fetch action and since revision to refresh a changed value. Verify a manual edit through the host, including persisted contents and attribution. Distinguish disconnected browser networking from losing the host's connection to the server. The local host cannot qualify third-party products or other browsers.

### U02 evidence

On b0078251 the new local browser suite at [108ad29c](evidence/action-open-108ad29c-1-red.json) had three passes and one failure. The menu distinguished hidden sheets but the selected tab displayed only the name. A navigation notice set before moving was cleared by the new selection. At d7db2c56 the menu and tab share a visibility label. All four cases in [chat-links.test.ts](../../packages/checks/src/beside-chat/chat-links.test.ts) passed with 28 assertions. Navigation kept the server revision unchanged, including after visiting a hidden tab and leaving it. This checks the MCP Apps link and the browser editor. ACTION-OPEN remains partial.

### T09 evidence

At [4b9065c6](evidence/work-k1-4b9065c6-1-red.json) the first fetch lost the requested cell on retry. The same isolated revision [dropped the file address](evidence/work-k1-4b9065c6-2-red.json) when the host retained only the open text. The initial location had been saved only after a successful response, and the address came exclusively from structured data. At ae927e51 the viewer remembers the location before fetching and offers a copy-only link for matching file text. The text supplies no file contents or editing rights.

At d2335f45 all four [embedding cases](../../packages/checks/src/beside-chat/chat-embedding.test.ts) passed with 23 assertions in Chrome 159.0.8154.113. The local host could reach the service even while the embedded browser was offline. The 340 by 300 frame polled the current revision, showed a change from 1,004 to 1,200, saved 1,300 and attributed the edit to the user through the agent. The four U02 cases passed again. Focused lint, formatting and the structural audit passed. All 1,492 expanded specifications remained on hold.

### T09 and U02 · WORK-K1 quoted text links

A host that retains only the ordinary open text must still give the user the link for a workbook address such as `'O''Brien & Co'!F6`. Browser normalization of apostrophes must preserve the workbook, the exact place and the visible cell contents. Keep rejecting another file, a different target and unreadable text.

At [e0125b3d](evidence/work-k1-e0125b3d-1-red.json) the viewer offered zero copyable addresses. The browser escaped the quotes in the returned URL while the expected query retained literal quotes. At 329a6a62 the viewer normalizes both addresses before comparing them. The [quoted link case](../../packages/checks/src/beside-chat/quoted-open.test.ts) opened the copyable URL in the full editor and selected F6 with the expected value.

## Combined local result

Starting from b0078251, revision 63915b671467e768c5509490ecba921307f28d09 passed all nine browser cases with 55 assertions on macOS ARM64, Chrome 159.0.8154.113 and Bun 1.5.0. Run each of the three suites linked above separately with `bun run test --workers=1` and the suite path against the isolated local test service. All six changed TypeScript files passed the repository lint rules, Bun lint and Oxlint. The formatting check passed. The expanded audit reported zero structural errors and 1,492 open specifications.

These cases check U02 and T09 with a local MCP Apps host. They do not qualify GATE-532, a third-party chat service, direct offline writes without a connected host, the SDK and HTTP variants of ACTION-OPEN, or a customer release. Full development verification belongs to the combined integration.

## U09 · Startup cost of file registration

WORK-K2 and RT-01 must let the chat name all supported file cards without loading the editor controls before the workspace opens. Preserve the current labels and make the presentation of a Board independent of whether the service has enabled contact tables. Contact tables have no registered editor card.

Measure the production chat entry and every script it preloads as separate gzip responses. Deduplicate shared URLs. Require a real entry and keep the combined size strictly below 110,000 bytes. Exercise the installed web page as well as the built files. Keep the existing delayed-network check, the 185,000-byte chat allowance, zero initial font requests, spreadsheet and deck loads, and zero layout shift. This is a delivery check. No permission or file content may change.

The combined browser trial at 29109f8e and the [standalone artifact comparison](evidence/work-k2-21016cdd-chat-size.json) both measured 111,162 compressed bytes. The card had begun importing the label map from the icon component, so the browser preloaded drawing controls just to show a file name. Moving the shared labels into their own module removed both icon chunks. At 239ab6c2 the same production measurement reached 108,963 bytes. Keep the original browser test as a separate check of the full loading sequence.
