# Univer: what it does, where it stops

Checked 18 December 2026. Code read at `dream-num/univer` commit `4f0d36c` and `dream-num/univer-workspace` commit `a4e6419`, both cloned under `reference/`. Docs are version 1.6.3.

## Summary

Univer now sells most of the editing half of this idea: sheets, docs and slides, live co-editing, history, agent drafts with human review, Office import and export, and a self-hosted workspace app with an MCP server. It does not do content search, lineage between artifacts, or sites with their own database. Its commercial licence forbids reselling it as an SDK.

## Open source versus commercial

| Capability | Open source (Apache 2.0) | Commercial |
| --- | --- | --- |
| Sheets editing, formulas, filters, validation, comments | Yes | Yes |
| Docs editing | Yes, basic | Yes, full |
| Slides | No. There is no `slides` package in the repo | Yes |
| Charts, pivot tables | No | Yes |
| xlsx, docx, pptx import and export | No | Yes |
| Live collaboration, history, worktrees | No | Yes |

Sources: package list in the clone; [README](https://github.com/dream-num/univer#open-source-and-commercial-extensions); [pricing](https://univer.ai/pricing); [slides guide](https://docs.univer.ai/guides/slides.md), which says slides ship under `@univerjs-pro`.

## How it is built

- **Command, mutation, operation.** A command holds the business logic and emits mutations. A mutation changes the saved snapshot. An operation changes unsaved state such as selection. See `packages/core/src/services/command/command.service.ts:37`. This split gives one path for the UI, undo and collaboration, and is worth copying.
- **Headless.** The same model and formula engine run in Node, so agents and people go through the same code.
- **Facade API.** A smaller application-facing API over commands. Agents write code against it.
- **Collaboration.** Operational transformation with a server as the authority. The server stores snapshots, changesets and a revision number, and commits a changeset only if the revision matches. [Overview](https://docs.univer.ai/server/collaboration/overview.md), [adapters](https://docs.univer.ai/server/collaboration/database-adapters.md).
- **What is missing from the open source code.** Docs has transform functions (`packages/core/src/docs/data-model/json-x/json-x.ts:71`). I found no equivalent collaboration transform for sheets mutations. Building sheets multiplayer on the free core means writing that part.

## Agents

- A worktree is an isolated draft. The agent edits, checks, marks it ready, and a person merges it. [Worktree](https://docs.univer.ai/ai/worktree.md).
- A merge across several files is not atomic. [Extensions](https://docs.univer.ai/server/collaboration/extensions.md).
- The Workspace MCP server leans on two generic content tools, `execute` (code) and `inspect`, rather than one tool per action. See `reference/univer-workspace/docs/design/workspace-mcp/tools.zh-CN.md:107`.

## Gaps that matter here

- **Search.** Workspace's own design notes say the server has no content search or index (`reference/univer-workspace/docs/design/sheet-outline/feasibility.zh-CN.md:155`).
- **PPTX export** loses speaker notes, transitions and animations. Custom masters and themes can be imported and exported but not designed. [Slides comparison](https://docs.univer.ai/overview/features/slides.md).
- **Charts.** 43 chart types are listed, including waterfall, but that page compares chart types only and says styling and axes are out of scope. [Charts comparison](https://docs.univer.ai/overview/features/charts.md). How faithfully they export to PPTX is untested.
- **Sites.** Workspace has HTML mini-apps bound to spreadsheet cells. I found no per-site database.
- **Permissions and users** are left to the application.

## Price and licence

- Business is from $99 a month or $1,000 a year, with 25 editing connections and 5,000 exports a month, and one server instance for each service. Enterprise is quoted. [Pricing](https://univer.ai/pricing).
- The licence is tied to one main domain (section 1.4).
- Section 2.4 says the customer must not sell, rent or sublicense the SDK "as a standalone SDK product or development toolkit", including a rebranded version. Shipping an application that contains it is allowed, including through MCP. [Agreement](https://univer.ai/legal/license-agreement/).

So an application can include Univer commercial. An SDK that other developers install cannot simply bundle it: each developer would need their own licence, or we would need a written agreement with Univer. This is my reading, not legal advice.

## Addendum: using Univer as a reference only

Checked 18 December 2026, at commit `4f0d36c`.

- **Reading the open source code is allowed.** `core`, `engine-formula`, `engine-render` and `sheets` are Apache 2.0. Reused parts need the licence and notices kept.
- **The paid edition is off limits as a source.** Sections 2.4 and 5.2 ban reverse engineering, decompiling and unpacking, and downloading it counts as accepting the agreement. [Agreement](https://univer.ai/legal/license-agreement/)
- **Size.** Eleven main packages hold about 495,000 lines, without tests and translations. `engine-formula` alone has about 121,000.
- **Cells are addressed by position.** Inserting a row shifts the cell matrix (`packages/sheets/src/commands/mutations/insert-row-col.mutation.ts`). Rows in an ordinary sheet have no permanent ID. Paragraphs do (`packages/core/src/types/interfaces/i-document-data.ts:984`).
- **Formula tracing exists in the open code.** See `getCellDependencyTree` and `getRangeDependents` (`packages/engine-formula/src/facade/f-formula.ts:491` and `:554`).
- **No slides package** is in the open repository.
