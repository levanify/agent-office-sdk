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
