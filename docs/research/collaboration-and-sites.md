# Collaboration, history and sites

Checked 18 December 2026. Claims link to their source. "Judgement" marks my reasoning; "unverified" marks what I could not confirm.

## Summary

1. **One ordered operation log per artifact.** A single writer assigns revision numbers, clients apply edits optimistically and rebase. Not a CRDT.
2. **Agents work on a branch and merge.** People co-edit live, with short leases as soft locks.
3. **An LLM may propose a merge but never silently commit one.** Numbers always go to a person.
4. **Host on Cloudflare:** a Durable Object per artifact, Workers for Platforms for site code, one D1 database per site, Artifacts (Git) for site source.
5. **Decide build or buy first.** Univer already sells a server with the log, history and agent worktrees.

## 1. Concurrency model

### What products say they do

- **Google Docs:** a document is a [revision log of changes, reconciled by operational transformation (OT)](https://drive.googleblog.com/2010/09/whats-different-about-new-google-docs_22.html). The server [keeps the complete log, and a client sends one pending change at a time](https://drive.googleblog.com/2010/09/whats-different-about-new-google-docs.html). (2010 posts.)
- **Google Sheets:** no engineering post found. Google's patent describes [edits as mutations reconciled by OT](https://patents.google.com/patent/US9720897B2/en). That production works this way is unverified.
- **Figma:** [rejected OT as too complex and does not use true CRDTs](https://www.figma.com/blog/how-figmas-multiplayer-technology-works/). The server orders events, and the last value per object property wins. It later added a [journal of sequence-numbered changes between checkpoints](https://www.figma.com/blog/making-multiplayer-more-reliable/).
- **Notion:** moved block text from last-write-wins to a [CRDT, because shipping offline mode raised the risk of lost edits](https://www.notion.com/blog/how-notion-handles-concurrent-editing-with-crdts).
- **Univer:** OT with server-assigned revisions. It [avoided CRDTs because a server simplifies permissions and unique revision history, and it doubted CRDTs for spreadsheet intent and memory](https://docs.univer.ai/blog/ot).

Only Notion, the one that cites offline editing as the driver, chose a full CRDT.

### Comparison (judgement)

| | CRDT (Yjs, Loro, Automerge) | Classic OT | Ordered log with rebase |
|---|---|---|---|
| Rich text | Excellent, best offline | Excellent, hard to write | Good; ProseMirror supports it |
| Sheets | Needs stable cell IDs | Proven; many transform pairs | Good with stable row and column IDs |
| Slides | Good | More than needed | Very good: last write per property |
| Source code | Merges text, can break code | Same | Git commits and three-way merge |
| Version history | Must retain deleted data | Natural | Natural: revision number |
| Revert one change | Undo by origin | Inverse, transformed forward | Inverse, rebased as a new operation |
| Branches | Strong in Loro and Automerge | Extra work | Fork at revision N, replay |
| Who did what | Add metadata | On each operation | On each operation |
| Permission checks | Awkward: updates are opaque | Easy | Easy: validate before commit |

Evidence:

- ProseMirror already uses a [central authority that orders changes; rejected clients rebase and resubmit](https://prosemirror.net/docs/guide/).
- In Yjs you must [turn garbage collection off to restore old content](https://docs.yjs.dev/api/y.doc). Its undo can be [scoped by origin](https://docs.yjs.dev/api/undo-manager).
- Loro offers [time travel and version control](https://github.com/loro-dev/loro).
- Spreadsheet CRDTs are possible. One vendor stores [formula references as cell UUIDs on Yrs, at 1.5 to 2 times plain file size](https://mog-website.pages.dev/en/blog/crdt-design-decisions) (vendor claim).

Stable IDs matter more than the algorithm. If rows, columns, shapes and blocks have permanent IDs and formulas refer to IDs, most structural conflicts disappear.

## 2. Locking and conflicts

### What products do

- **Word** [locks the paragraph you are working in](https://support.microsoft.com/en-us/office/document-collaboration-and-co-authoring-ee1509b4-1f6e-401e-b04a-782d26f564a4).
- **Google** argued [against paragraph locks](https://drive.googleblog.com/2010/09/whats-different-about-new-google-docs_21.html): they hamper editing, and two people can still start at once, so one side's work needs merging or discarding anyway.
- **Excel:** [generally the last saved change wins; Microsoft suggests assigning areas to people](https://support.microsoft.com/en-us/office/collaborate-on-excel-workbooks-at-the-same-time-with-co-authoring-7152aa8b-b791-414c-a3bb-3024e46fb104).
- **Google Sheets** has [protected ranges, which Google says are not for security](https://support.google.com/docs/answer/1218656?hl=en).
- **Suggestion mode** exists in [Google Docs](https://support.google.com/docs/answer/6033474?hl=en) and [Notion](https://www.notion.com/help/suggested-edits).
- **Univer** gives agents a [Worktree: an isolated draft, frozen for human review, then merged](https://docs.univer.ai/ai/worktree.md). A merge across several files is [not atomic](https://docs.univer.ai/server/collaboration/extensions.md).

### Recommended rule (judgement)

- Presence always shows who is where.
- Focusing a cell, block or shape takes a lease that expires in seconds and renews while typing. The server enforces it, so a late write is rejected rather than merged.
- Agents never hold long leases. They edit a branch, or send a small operation with the revision they read. If the target changed since, the write fails and they re-read.

### When meaning still conflicts

Convergence is not correctness. The Peritext authors note that [no algorithm can always merge asynchronous edits perfectly, and people are often needed](https://www.inkandswitch.com/peritext/). Cases to detect:

- Both sides changed the same cell, sentence or property.
- One side changed an input while the other rewrote text quoting the result.
- One side deleted what the other edited.
- A formula range grew or shrank. A study found [standard reference behaviour error-prone even for one user](https://arxiv.org/abs/2608.26345).

### LLM merging, as measured

I found measurements for code, and none for prose, spreadsheet or financial merges.

- Merge-Bench, 7,938 real conflicts: [the best models resolve under 60% correctly](https://arxiv.org/abs/2605.25890).
- Java conflicts: [about 55% match the developer, as a conservative floor. The LLM judge accepted 4 of 5 structurally invalid results](https://arxiv.org/abs/2607.27674).
- Long delegated editing: [frontier models corrupted about 25% of content on average, with sparse, severe, silent errors](https://arxiv.org/abs/2604.15597). The authors call it a [diagnostic, not a measure of production systems; verification helps](https://www.microsoft.com/en-us/research/blog/further-notes-on-our-recent-research-on-ai-delegation-and-long-horizon-reliability/).

Likely financial failures (judgement): averaging two values, changing sign, units or currency, replacing a formula with its value, keeping a total that no longer sums, or pairing one side's number with the other's narrative.

Merge order should therefore be:

1. Deterministic rebase.
2. Type rules, such as different properties both apply.
3. An LLM proposal for prose only, emitted as operations, never a rewritten file.
4. Checks: schema valid, formulas recalculate, totals tie, no number changed outside the conflict.
5. A person decides anything numeric. Both versions stay in history.

This narrows the request for automatic resolution: most merges are automatic, numeric ones are not.

## 3. Managed services for realtime and history

| Service | Status and fit | History | Agent writes | Self-host | Price |
|---|---|---|---|---|---|
| **Cloudflare Durable Objects** | Operating. One addressable writer with SQLite each, which is the model above | Build the log; [30-day point-in-time recovery](https://developers.cloudflare.com/durable-objects/api/sqlite-storage-api/) as backup | Native: your code | Partial, see lock-in | [$0.15/M requests, $12.50/M GB-s, $0.20/GB-month; idle objects incur no duration charge](https://developers.cloudflare.com/durable-objects/platform/pricing/) |
| **Liveblocks** | Operating. Presence, comments, Yjs and its own storage | [24 hours, 30 or 90 days by plan](https://liveblocks.io/pricing) | [REST JSON Patch, Yjs updates, agent presence](https://liveblocks.io/docs/api-reference/rest-api-endpoints) | [Paid enterprise add-on](https://liveblocks.io/pricing); [engine open-sourced](https://liveblocks.io/blog/whats-new-in-liveblocks-february-2026) | [$25 or $500/month billed annually, plus $0.002 per collaboration minute; 10 or 50 connections a room](https://liveblocks.io/pricing) |
| **Tiptap Cloud / Hocuspocus** | Operating. Rich text only | [Named versions, autosave, revert](https://tiptap.dev/docs/collaboration/documents/history) | [REST API](https://tiptap.dev/docs/collaboration/documents/rest-api) | [Hocuspocus is MIT](https://github.com/ueberdosis/hocuspocus); platform on-prem for Enterprise | [$49, $149 or $999 a month, billed monthly](https://tiptap.dev/pricing) |
| **Convex** | Operating. General backend | Build it | Functions | [Source available (FSL)](https://github.com/get-convex/convex-backend) | [$25 per developer/month plus usage](https://www.convex.dev/pricing) |
| **Univer Server SDK** | Operating. OT for sheets, docs, slides | [History, worktrees](https://docs.univer.ai/server/collaboration/extensions.md) | [AI SDK](https://docs.univer.ai/ai.md) | Self-hosted only | [From $99/month for 25 editing connections; the free tier is not for commercial production](https://univer.ai/pricing) |

Not a fit as the core:

- **Y-PartyServer:** [Yjs on Durable Objects](https://github.com/cloudflare/partykit/tree/main/packages/y-partyserver). A useful shortcut if we choose Yjs.
- **Jamsocket / Y-Sweet:** [joined Modal in July 2025, with functionality migrating](https://jamsocket.com). [Y-Sweet's main branch last changed in December 2025](https://github.com/jamsocket/y-sweet). Avoid.
- **Electric:** [now part of Databricks' Neon team](https://neon.com/blog/electric-joins-neon). It and **Zero** ([version 1.x, cloud from $30/month](https://zero.rocicorp.dev/)) sync Postgres rows, not document edits.
- **Supabase Realtime:** [priced on messages and connections](https://supabase.com/docs/guides/realtime/pricing). It is transport, so ordering and history remain ours.

**Data residency.** Durable Objects can be pinned to [the EU, US or FedRAMP only; Asia-Pacific is a location hint, not a guarantee](https://developers.cloudflare.com/durable-objects/reference/data-location/). [D1](https://developers.cloudflare.com/d1/configuration/data-location/) matches. A strict Singapore requirement would rule this stack out. Tiptap lists [US and EU hosting](https://tiptap.dev/pricing); Convex has a [selectable region](https://www.convex.dev/pricing).

**Lock-in.** The Workers runtime is [open source, but not a hardened sandbox by itself](https://github.com/cloudflare/workerd). In October 2026 the Deno team joined Cloudflare to [make Workers and Durable Objects easier to self-host](https://blog.cloudflare.com/deno-joins-cloudflare/). That is intent, not a shipped product.

## 4. Sites

### Options

| Stack | Isolation | Database per site | Branch or restore | Idle cost |
|---|---|---|---|---|
| **Workers for Platforms + D1** | [Untrusted mode by default](https://developers.cloudflare.com/cloudflare-for-platforms/workers-for-platforms/reference/worker-isolation/) | [10 GB each, 100,000 included, up to 1M](https://developers.cloudflare.com/d1/platform/limits/) | [Any minute in 30 days; in place; no branching yet](https://developers.cloudflare.com/d1/reference/time-travel/) | [$25/month with 1,000 scripts, then $0.02 each](https://developers.cloudflare.com/cloudflare-for-platforms/workers-for-platforms/reference/pricing/), plus storage |
| **Dynamic Workers + Facets** | [Sandbox; network can be blocked](https://developers.cloudflare.com/dynamic-workers/) | [Own SQLite, hidden from the supervisor's](https://developers.cloudflare.com/dynamic-workers/usage/durable-object-facets/) | Per-facet restore undocumented | [$0.002 per worker per day used](https://developers.cloudflare.com/dynamic-workers/pricing/), plus storage |
| **Supabase for Platforms** | Project per site | Full Postgres | [Restore points by request](https://supabase.com/docs/guides/integrations/supabase-for-platforms); branches [start without data](https://supabase.com/docs/guides/deployment/branching) | [About $10/month compute](https://supabase.com/pricing); [scale to zero for select customers](https://supabase.com/docs/guides/integrations/supabase-for-platforms) |
| **Neon** | [Project per user advised](https://neon.com/docs/guides/embedded-postgres) | Full Postgres | [Best: copy-on-write branches; restore window 7 or 30 days](https://neon.com/pricing) | [Scales to zero after 5 minutes; $0.35/GB-month; 100 or 1,000 projects listed](https://neon.com/pricing) |
| **Turso** | Database only | SQLite, [unlimited on paid plans](https://turso.tech/pricing) | [Branches](https://docs.turso.tech/features/branching); [restore 10 to 90 days into a new database](https://docs.turso.tech/features/point-in-time-recovery) | [Storage only](https://turso.tech/pricing) |
| **Vercel** | [Project per tenant](https://vercel.com/docs/platforms/multi-project-platforms/concepts) | Bring your own | Code only | Per-site cost unverified |
| **Fly** | Virtual machines | [Postgres from $4/month](https://fly.io/docs/mpg/) | Not checked | [Stopped machines pay $0.15/GB-month](https://fly.io/docs/about/pricing/) |
| **Deno Deploy** | | | | **Ruled out:** [sunset in April 2027](https://docs.deno.com/subhosting/manual/) |

At 10,000 sites, Cloudflare's script charge is about $205 a month ($25 + 9,000 × $0.02). Supabase at $10 each would be about $100,000. Both exclude usage.

### Versioning code and data

- **Code:** Cloudflare Artifacts is [Git-compatible storage designed for a repository per project or session](https://developers.cloudflare.com/artifacts/). It is in [open beta](https://developers.cloudflare.com/changelog/post/2026-10-01-artifacts-open-beta/), limited to [1 GB per repository](https://developers.cloudflare.com/artifacts/platform/limits/), at [$0.15 per 1,000 operations and $0.50/GB-month beyond the allowance](https://developers.cloudflare.com/artifacts/platform/pricing/). It can [deploy to Workers for Platforms](https://developers.cloudflare.com/artifacts/guides/build-and-deploy-on-push/). Git remains the exit route.
- **Data:** Worker versions [do not track database state](https://developers.cloudflare.com/workers/versions-and-deployments/). Each release should record a Git commit, migration number and D1 bookmark.
- **Preview:** deploy a second script against a second D1 database, loaded by [export and import, which blocks the source during export](https://developers.cloudflare.com/d1/best-practices/import-export-data/). This is the stack's weakest point; Neon does it natively.
- **Rollback:** code rolls back by redeploying a commit. Restoring data is a separate, confirmed action, because it discards viewers' writes since then. User Workers have [no gradual rollout; a change goes to 100% at once](https://developers.cloudflare.com/cloudflare-for-platforms/workers-for-platforms/reference/limits/).

### Viewer sign-in

Enforce access in platform code, before site code runs. Cloudflare documents this pattern for [Dynamic Workers](https://developers.cloudflare.com/dynamic-workers/usage/authentication/): authenticate and check a declared route policy in the loader, then check data access in platform-owned operations. Our dispatch Worker can do the same.

- Reuse the artifact's access list: private, named people, organisation, public.
- Pass the site a short-lived signed identity, never the platform's session cookie.
- Serve sites from a separate domain, one subdomain each.
- Restrict outbound calls with an [outbound Worker, which does not control all traffic alone; bindings must be limited too](https://developers.cloudflare.com/cloudflare-for-platforms/workers-for-platforms/configuration/outbound-workers/).

Agent edits should go through a platform Worker bound to the data. The public API is [limited to 1,200 requests per five minutes](https://developers.cloudflare.com/cloudflare-for-platforms/workers-for-platforms/reference/limits/).

## 5. Recommendation

**Model:** one Durable Object per artifact holds the log, snapshots, leases and presence.

```
Operation { artifactId, revision, baseRevision, actor, branch, type, payload, inverse }
```

- **Version** = a named revision. **Revert** = the inverse, rebased and appended. **Branch** = a fork at a revision. History is never rewritten.
- The log is the product's history. Cloudflare's 30-day recovery is only disaster backup. Archive old log segments to object storage.

**Hosting:** Workers for Platforms and D1 now. Dynamic Workers with Facets would be smaller, since code and data sit under one supervising object, but Facets launched in [open beta in April 2026](https://blog.cloudflare.com/durable-object-facets-dynamic-workers/). Current status and per-facet restore are unverified.

| Shared by every type | Supplied by each type |
|---|---|
| Log, revisions, snapshots, branches | Schema and stable IDs |
| Actor attribution and audit | Operations: `apply`, `invert`, `rebase` |
| Access checks, leases, presence | Lease unit: cell range, block, shape, file |
| Named versions and revert | Conflict rules and validators |
| Agent API and merge review | Editor, renderer, search text extraction |

Types: documents use ProseMirror steps, sheets use ID-addressed cell operations, slides use property writes. Sites put Git commits and releases in the log, while rows stay in D1, outside it. Site data edits therefore need their own audit table to meet "every change is recorded and revertible".

**Main tradeoff:** we write and test rebase rules per type, and long offline editing is weak. In return we get exact history, attribution and permission checks in one small design. The hosting choice adds dependence on Cloudflare.

**Buy before build:** if Univer is the editor, its Server SDK already implements OT, revisions, history and worktrees on [Node with SQLite or PostgreSQL](https://docs.univer.ai/server/collaboration/database-adapters.md). Then use it for office types and keep our layer to identity, access, search and sites. Whether it runs inside a Durable Object is unverified.

**What would change my mind**

- Offline editing becomes a requirement: use Loro or Yjs for documents.
- Strict Asia-Pacific residency or customer-hosted deployment: Postgres for the log, Node for realtime, Neon or self-run databases for sites.
- Sites need Postgres or data-carrying previews: Neon.
- Only rich text matters: Tiptap or Liveblocks would be faster.

**Prototype first:** concurrent row insert, formula edit and revert on one sheet; then an agent branch merging into a live document.

## Not verified

- Google Sheets' production algorithm.
- Dynamic Workers and Facets general availability; restore for a single facet.
- LLM merge accuracy on prose, spreadsheets or financial documents.
- Liveblocks data regions; Vercel and Fly per-site costs.
- Durable Object throughput under our load. Nothing was run or benchmarked.
