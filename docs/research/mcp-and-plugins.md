# MCP Apps, hosts, plugins and the agent tool surface

Checked 18 December 2026. "Inference" marks my reasoning; "unverified" marks claims I could not confirm. Nothing was installed, connected or run.

## Conclusions

1. Build one remote MCP server with six model-facing tools. Packaging stays thin.
2. Put a viewer and light editor inside hosts. Keep the full editor at our own URL.
3. Correctness lives in our backend: base revisions, operation ids, permissions, audit. No host supplies these.

## 1. MCP Apps

**Status.** The stable spec is dated 2026-01-26 ([spec](https://github.com/modelcontextprotocol/ext-apps/blob/main/specification/2026-01-26/apps.mdx)). The SDK is at v2.2.0, 16 December 2026; it adds saved view state, entry points and display modes on the resource ([releases](https://github.com/modelcontextprotocol/ext-apps/releases)). Those three are in the [draft](https://github.com/modelcontextprotocol/ext-apps/blob/main/specification/draft/apps.mdx), so feature-detect them. Core MCP is at 2026-07-28: stateless, no sessions, explicit handles instead ([changelog](https://modelcontextprotocol.io/specification/2026-07-28/changelog)).

**Mechanics** ([spec](https://github.com/modelcontextprotocol/ext-apps/blob/main/specification/2026-01-26/apps.mdx)):

- A tool sets `_meta.ui.resourceUri` to a `ui://` resource of type `text/html;profile=mcp-app`.
- The view runs in a sandboxed iframe on another origin and talks JSON-RPC over `postMessage`. It calls server tools through the host.
- Network access is off by default. `connectDomains` covers fetch, XHR and WebSocket; `frameDomains` covers nested iframes. Hosts may restrict further.
- Modes are `inline`, `fullscreen` and `pip`; the host decides.
- `visibility: ["app"]` hides a tool from the model.

**State.** The draft lets a view save state with the host and recommends accepting at least 64 KiB ([draft](https://github.com/modelcontextprotocol/ext-apps/blob/main/specification/draft/apps.mdx)). Use it for scroll and selection, never content.

**Can a live editor hold a WebSocket to us?** Allowed by the spec, uneven in practice:

| Host | Evidence |
|---|---|
| Claude | Docs name WebSocket and `wss://` under `connectDomains` ([design guidelines](https://claude.com/docs/connectors/building/mcp-apps/design-guidelines)). An open issue includes user reports of declared domains being ignored on iOS and desktop ([#40](https://github.com/anthropics/claude-ai-mcp/issues/40)) |
| ChatGPT | Docs say fetch/XHR only ([reference](https://developers.openai.com/plugins/reference)). WebSocket unverified |
| Antigravity | Docs advise `tools/call` over `connectDomains` ([MCP Apps](https://antigravity.google/docs/mcp-apps)) |

I found no published example of a collaborative editor doing this. The view therefore needs a fallback that syncs through an app-only tool.

**Limits for a full editor:**

- VS Code is inline only, and its support is marked experimental ([docs](https://code.visualstudio.com/api/extension-guides/ai/mcp)).
- Claude's side panel opens at about half the chat width, 320 px minimum, and is not available to every organization ([display modes](https://claude.com/docs/connectors/building/mcp-apps/display-modes)).
- Antigravity allows 10 MiB of HTML, 4 concurrent tool calls per view, 800 px inline height, no persistent browser storage, and sends no teardown notice ([docs](https://antigravity.google/docs/mcp-apps)). Edit locks must therefore be expiring leases (inference).
- Claude caps tool results at about 150,000 characters and calls at 240 seconds; Claude Code defaults to 25,000 tokens ([limits](https://claude.com/docs/connectors/building)).
- Embedding our own editor page in the view: ChatGPT allows our own domain with a written justification ([CSP](https://developers.openai.com/plugins/build/chatgpt-ui#content-security-policy-csp)). Claude allows it for Verified listings, blocks it for Community ones, and limits it for custom connectors ([embedded sites](https://claude.com/docs/connectors/building/mcp-apps/embedded-sites)).

Univer reached the same split: its WorkBuddy integration shows a read-only preview in the host panel and opens full editing in an external browser ([repo](https://github.com/dream-num/workbuddy-univer-office)).

## 2. Host support

| Host | Remote MCP | OAuth | MCP Apps UI | Package |
|---|---|---|---|---|
| Claude web, desktop | Yes [a] | Yes [b] | Yes [c] | Claude plugin [d] |
| Claude mobile | Yes [a] | Yes [b] | Yes, iOS and Android [c] | Claude plugin [d] |
| Claude Code | Yes [a] | Yes [b] | Not listed [e]; text | Claude plugin [d] |
| ChatGPT web, desktop, mobile | Yes [f] | Yes [g] | Yes [f] | Agent Plugins [h] |
| Codex in desktop app | Yes [i] | Yes [i] | Yes, inferred from widget docs [f] | Agent Plugins [h] |
| Codex CLI | Yes [i] | Yes [i] | Unconfirmed; assume text | Agent Plugins [h] |
| Codex IDE extension | Yes [i] | Yes [i] | Unconfirmed | No plugins [j] |
| Gemini app (consumer) | Yes; US, 18+, personal accounts [k] | Yes [k] | Unconfirmed | None found |
| Gemini Enterprise | Yes [l] | Yes [l] | Yes [l] | Admin connector [l] |
| Gemini CLI | Yes [m] | Yes [m] | Unconfirmed | Gemini extension [n] |
| Antigravity app | Yes [o] | Yes [o] | Yes, v2.34+ [p] | Agent Plugins [q] |
| Antigravity CLI | Yes [o] | Yes [o] | No; text [p] | Agent Plugins [q] |
| VS Code / Copilot | Yes [r] | Yes [r] | Inline, experimental [r] | Agent Plugins, Claude format [s] |
| Microsoft 365 Copilot | Yes [t] | Yes [t] | Inline and fullscreen [t] | Declarative agent [t] |
| Cursor, now Grok Build | Yes [u] | Yes [u] | Yes [u] | Agent Plugins, own format [v] |

Sources: [a](https://claude.com/docs/connectors/building) [b](https://claude.com/docs/connectors/building/authentication) [c](https://claude.com/docs/connectors/interactive) [d](https://claude.com/docs/plugins/platform-support) [e](https://modelcontextprotocol.io/extensions/client-matrix) [f](https://developers.openai.com/plugins/build/chatgpt-ui) [g](https://developers.openai.com/plugins/build/auth) [h](https://developers.openai.com/plugins/build/plugins) [i](https://learn.chatgpt.com/docs/extend/mcp) [j](https://learn.chatgpt.com/docs/plugins) [k](https://support.google.com/gemini/answer/17209137?hl=en) [l](https://cloud.google.com/blog/topics/developers-practitioners/devs-guide-to-mcp-apps-in-gemini/) [m](https://geminicli.com/docs/tools/mcp-server/) [n](https://geminicli.com/docs/extensions/reference/) [o](https://antigravity.google/docs/mcp) [p](https://antigravity.google/docs/mcp-apps) [q](https://antigravity.google/docs/plugins) [r](https://code.visualstudio.com/api/extension-guides/ai/mcp) [s](https://code.visualstudio.com/docs/agent-customization/agent-plugins) [t](https://learn.microsoft.com/plugins/plugin-mcp-apps) [u](https://cursor.com/docs/mcp) [v](https://cursor.com/docs/reference/plugins)

Two names changed. Gemini CLI now serves enterprise licences and paid keys; individuals moved to Antigravity CLI on 18 June 2026 ([README](https://github.com/google-gemini/gemini-cli)). Press reports date Cursor's rename to Grok Build to 30 November 2026 ([example](https://techstartups.com/2026/11/30/cursor-rebrands-as-grok-build-following-spacex-acquisition-unveils-3-10x-faster-ai-coding-platform-to-challenge-claude-code-and-codex/)).

## 3. Packaging

**Claude plugin.** `.claude-plugin/plugin.json` plus skills, commands, agents, hooks and `.mcp.json`. Chat ignores local servers, and ignores hooks outside the unified experience; skills and a fixed-URL remote server work on all surfaces ([support table](https://claude.com/docs/plugins/platform-support)). It ships through Anthropic's directory, a Git marketplace, an organization library or a zip.

**Agent Plugins.** This open standard uses `plugin.json`, `skills/`, `mcp.json` and, since 1.1, `hooks.json`. Its steering committee draws from Amazon, Cursor, Microsoft, OpenAI and Vercel ([site](https://agent-plugins.org/)). Claude's directory still requires `.claude-plugin/plugin.json` ([build docs](https://claude.com/docs/plugins/build)).

**Shared:** the server, tools, `ui://` views, OAuth and skill text.

**Per host:**

- Two manifests over the same files, generated by one script. Add a Gemini extension only if enterprise users ask.
- OAuth redirect allowlists and directory listings.
- The sandbox origin for CORS. Claude and ChatGPT both hash the server URL, in different formats ([Claude](https://claude.com/docs/connectors/building/mcp-apps/getting-started), [ChatGPT](https://developers.openai.com/plugins/guides/widget-origin-migration)).
- Entry-point metadata. Claude documents the `openai/ui` key ([docs](https://claude.com/docs/connectors/building/mcp-apps/entry-points)), while the draft uses `_meta.ui.entrypoints`. Declare both.

Avoid hooks and commands: OpenAI's directory rejects hooks and asks for commands to become skills ([conversion guide](https://developers.openai.com/plugins/guides/submit-claude-plugin)).

## 4. Tool design for large artifacts

| Product | Shape |
|---|---|
| Google Workspace | Few tools per product: Docs 2, Slides 4, Sheets 9 ([Docs](https://developers.google.com/workspace/docs/api/reference/mcp), [Slides](https://developers.google.com/workspace/slides/api/reference/mcp), [Sheets](https://developers.google.com/workspace/sheets/api/reference/mcp)) |
| Microsoft Work IQ | 10 generic verbs over resource paths, with schemas discovered at runtime. Older per-app servers are kept only for compatibility ([overview](https://learn.microsoft.com/microsoft-agent-365/tooling-servers-overview)) |
| Microsoft Office tools (preview) | `generate_artifact` and `edit_artifact` take a written brief; another agent does the work ([docs](https://learn.microsoft.com/microsoft-365/copilot/extensibility/work-iq/office-agent-iq)) |
| Notion | Dozens of named tools; page edits are search-and-replace ([list](https://developers.notion.com/guides/mcp/tools-faqs)) |
| Figma | Named read tools plus `use_figma`, which runs JavaScript against the Plugin API and returns up to 48,000 bytes ([docs](https://developers.figma.com/docs/figma-mcp-server/write-to-canvas)) |
| excel-mcp-server | 46 documented tools in areas that can be switched off to save context ([repo](https://github.com/haris-musa/excel-mcp-server)) |
| PowerPoint MCP | 30-plus tools; archived ([repo](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server)) |

**Measurements.** All but the paper are vendor-reported:

- 58 tools across five servers cost about 55,000 tokens. Loading tools on demand cut that by 85% and raised Opus 4.5 accuracy from 79.5% to 88.1% ([Anthropic](https://www.anthropic.com/engineering/advanced-tool-use)).
- Calling tools from code cut average tokens from 43,588 to 27,297 (same source).
- Two code tools cover Cloudflare's 2,500 endpoints in about 1,000 tokens ([Cloudflare](https://blog.cloudflare.com/code-mode-mcp/)).
- Retrieving relevant tools raised selection accuracy from 13.62% to 43.13% ([RAG-MCP](https://arxiv.org/abs/2505.03275)).
- Code execution reduces tokens and latency, but the authors found sixteen attack classes ([paper](https://arxiv.org/abs/2602.15945)).
- GRID reports 78% without a spreadsheet engine and 90.75% with one on 400 tasks ([GRID](https://grid.is/blog/an-agent-with-a-spreadsheet-engine-beats-one-without)). It sells the engine. Recalculating and returning computed values matters more than tool shape (inference).

I found no controlled test comparing typed operations with code on spreadsheets or decks.

**Directory rule.** Anthropic rejects a tool that mixes reads and writes, and requires titles and read-only or destructive hints ([criteria](https://claude.com/docs/connectors/building/review-criteria)). One `artifact(action=…)` tool is out.

**Behaviours to copy:**

- *Long edits.* Notion returns a task id and has a polling tool ([reference](https://developers.notion.com/guides/mcp/tools-pages-reference)). MCP Tasks standardises this ([Tasks](https://modelcontextprotocol.io/extensions/tasks/overview)), but Claude chat omits it for tools with a view ([docs](https://code.claude.com/docs/en/mcp#mcp-tasks-for-server-authors)). Keep rendering separate from editing.
- *Idempotency.* `idempotentHint` is only a hint ([schema](https://modelcontextprotocol.io/specification/2026-07-28/schema)), and a client must re-issue a request whose stream broke ([changelog](https://modelcontextprotocol.io/specification/2026-07-28/changelog)). Require our own `opId`.
- *Stale reads.* Notion fails an edit when none of its old text matches, but skips individual misses ([reference](https://developers.notion.com/guides/mcp/tools-pages-reference)). Formulas need all-or-nothing batches checked against a base revision (inference).
- *Approval.* Hosts prompt for writes according to hints and settings. In Claude, a view can call its own connector's tools without a prompt ([docs](https://claude.com/docs/connectors/interactive)). Notion also requires `user_confirmed` for deletes and restores; a model can set that flag, so it is not proof.

## 5. Identity and audit

**Flow.** Our server is an OAuth 2.1 resource server. It must validate that tokens were issued for it and must not pass them on ([authorization](https://modelcontextprotocol.io/specification/2026-07-28/basic/authorization)). Support both Client ID Metadata Documents, now preferred, and Dynamic Client Registration, now deprecated ([changelog](https://modelcontextprotocol.io/specification/2026-07-28/changelog)); Gemini's consumer app documents only the latter or manual credentials ([help](https://support.google.com/gemini/answer/17209137?hl=en)). Enterprise single sign-on can come later through [Enterprise-Managed Authorization](https://modelcontextprotocol.io/extensions/auth/enterprise-managed-authorization).

**Permissions.** Use coarse scopes such as `read` and `write`. Check per-artifact access in our database on every call; an artifact id is a name, not a capability ([handle guidance](https://modelcontextprotocol.io/specification/2026-07-28/server/tools)).

**Person versus agent.** A token identifies the user and the client, not who decided. `clientInfo` is self-reported and must not drive security decisions ([basics](https://modelcontextprotocol.io/specification/2026-07-28/basic)). Record what we can know:

| `origin` | Set when |
|---|---|
| `web` | The edit came through our own signed-in editor |
| `host_view` | It used a short-lived ticket issued to a view |
| `agent` | It came from a model-facing tool call |

Store `userId`, `origin`, OAuth `clientId`, self-reported client name, `opId`, base revision and new revision. `host_view` is not proof of a human, because models can drive views through app tools ([Claude](https://claude.com/docs/connectors/building/mcp-apps/app-tools)). For our own server-side agents, use the `act` claim from [RFC 8693](https://datatracker.ietf.org/doc/html/rfc8693#section-4.1). Notion's history already separates people, AI and MCP clients ([docs](https://developers.notion.com/guides/mcp/tools-comments)).

## 6. Recommendation

| Tool | Purpose | Hint |
|---|---|---|
| `search(query)` | One index across all artifacts | read-only |
| `fetch(id)` | Outline, range, slide, image, history or operation schema; the id carries selector and revision | read-only |
| `create(type, title, content, opId)` | New artifact | write |
| `edit(id, baseRevision, opId, ops[])` | Atomic typed batch; returns new revision, changed values, conflicts | destructive |
| `restore(id, revision, opId)` | Writes an old version as a new revision | destructive |
| `open(id)` | Renders the view; text hosts get a link | read-only |

One app-only tool, `sync`, issues the view's ticket and carries updates when WebSocket is blocked. `search` and `fetch` use the names and simple inputs ChatGPT's company knowledge expects ([docs](https://developers.openai.com/plugins/build/mcp-server#company-knowledge-compatibility)); confirm that our encoded ids are accepted. Each artifact type adds operations and a schema, not tools. One skill teaches the workflow.

**Main tradeoff.** Few generic tools stay small and extensible, but the model must learn the operation schemas, which risks malformed edits. Counter this with examples in the skill and precise errors. Code execution is more expressive, but adds a sandbox to secure and weakens per-operation review.

**What would change my mind:**

- Typed batches trail code execution clearly on our own finance tasks: add a sandboxed `run` tool against the same SDK.
- Models often choose wrong operations: split `edit` by artifact type.
- WebSocket and fullscreen work in Claude, ChatGPT and Antigravity: move full editing into hosts.

**Test first:** a throwaway view with one `wss://` connection and a canvas grid, in Claude web and iOS, ChatGPT web and mobile, and Antigravity. It settles the largest unknown here.
