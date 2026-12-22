# Chat navigation and embedded files

## U02 · ACTION-OPEN and GATE-532

Use a synthetic workbook, an authorized MCP Apps client and the local browser editor. Follow the actual link from Open in Agent Office, including a quoted sheet name and a distant cell. The selected sheet, cell address and visible value must agree. Existing links name a location in the latest authorized file. Changing its contents after the message must show the new value. The link carries no historical revision or persistent cell identity.

Opening a hidden sheet must identify it as hidden while it is selected, including after moving to the next cell. Do not unhide it or write a revision. When the sheet has been deleted, explain that the location is gone without silently pointing to the same address on another sheet. When a different reader lacks access to the file, show the refusal without the file title, values or editor. These are read-only navigation checks.

## T09 · WORK-K1 and GATE-532

Use the local MCP Apps host with no direct network access from the embedded viewer. Fit the file inside a 340 by 300 pixel frame and keep the selected cell reachable. Withhold hidden metadata. A host that keeps only the ordinary text result of open must retain the public link even without server tools. Do not reconstruct a file view or grant authority from that text.

When the first view cannot be reached, explain the interruption and allow a retry at the original requested place. Without a live subscription, use the host's fetch action and since revision to refresh a changed value. Verify a manual edit through the host, including persisted contents and attribution. Distinguish disconnected browser networking from losing the host's connection to the server. The local host cannot qualify third-party products or other browsers.

### U02 evidence

On b0078251 the new local browser suite at [108ad29c](evidence/action-open-108ad29c-1-red.json) had three passes and one failure. The menu distinguished hidden sheets but the selected tab displayed only the name. A navigation notice set before moving was cleared by the new selection. At d7db2c56 the menu and tab share a visibility label. All four cases in [chat-links.test.ts](../../packages/checks/src/beside-chat/chat-links.test.ts) passed with 28 assertions. Navigation kept the server revision unchanged, including after visiting a hidden tab and leaving it. This checks the MCP Apps link and the browser editor. ACTION-OPEN remains partial.
