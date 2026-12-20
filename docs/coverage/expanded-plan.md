# Agent Office implementation plan

**Target** · All six Univer product tables, complete agent control and [think-cell chart workflows in Decks](#appendix-c-decks-with-think-cell-chart-coverage)
**Baseline** · Agent Office `e70b653` · Univer documentation v1.6.3 · 20 December 2026
**Decks chart review** · Agent Office `e70b653` · [Chart inventory](#c2-chart-inventory) · [Sheet linking](#c5-sheet-linking-and-refresh) · [Delivery tickets](#c7-implementation-order)
**Full feature register** · [406 product operations](#appendix-e-all-406-product-features-and-their-agent-operations) · [Tracking CSV](Agent-Office-feature-coverage.csv) · [Source study](#appendix-d-what-the-public-univer-source-tells-us) · [API and MCP](#appendix-f-complete-http-sdk-and-mcp-coverage) · [Excel add-in](#appendix-g-excel-add-in-and-powerpoint-companion)
**Status** · Code audit and proposed delivery plan · 406/406 classified · release verification pending.

## 1. Decisions and release scope

**Keep Agent Office’s own engines. Make the first release prove that a person and an agent can safely change a model, a presentation and a report together.** Then extend those verified behaviors to all six products. Start measuring reliability immediately. Do not advertise full parity until the whole matrix passes on a named build of each product.

### What the code supports today

**94 implemented · 56 partially implemented · 256 missing.** The three existing editors account for 222 rows. Within those, 74 are missing and 54 need extensions. Building Boards and relational tables requires two new engines. PDF needs an artifact model even though the review panel already opens a cited page.

| Product | All rows | Implemented | Partially implemented | Missing | Univer benchmark only · implemented / partial / missing |
| --- | ---: | ---: | ---: | ---: | --- |
| [Sheets](#e1-sheets--83-operations) | 83 | 39 | 19 | 25 | 38 / 16 / 13 |
| [Docs](#e2-docs--73-operations) | 73 | 28 | 20 | 25 | 27 / 16 / 14 |
| [Slides in Decks](#e3-slides--66-operations) | 66 | 27 | 15 | 24 | 22 / 13 / 7 |
| [Boards](#e4-boards--51-operations) | 51 | 0 | 0 | 51 | 0 / 0 / 35 |
| [Relational tables](#e5-relational-tables--63-operations) | 63 | 0 | 0 | 63 | 0 / 0 / 46 |
| [PDF](#e6-pdf--70-operations) | 70 | 0 | 2 | 68 | 0 / 2 / 32 |
| **Total** | **406** | **94** | **56** | **256** | **87 / 47 / 147** |

Of the **166 benchmark rows in the three editors**, 87 are implemented, 45 are partial and 34 are missing. The remaining 115 benchmark rows require the other three products. Across the **125 additional goals**, seven are implemented, nine are partial and 109 are missing. The 36 Univer partial rows are judged against the requested full outcome. Fourteen have a local subset and 22 are missing. These counts give each row one vote. They measure implementation breadth. They cannot estimate person-months, reliability or percentage parity.

**How the assessment works.** The unit is a user operation in the named product. I checked the six ordered product lists against Agent Office at `e70b653`, including typed edits, calculators, readers and writers, editor controls, registered file types, server actions and targeted test sources. The [tracker](Agent-Office-feature-coverage.csv) and [Appendix E](#appendix-e-all-406-product-features-and-their-agent-operations) give the source locations, present path, remaining scope and work package for each ID. File paths refer to this commit. The comparison excludes concurrent uncommitted work. No application, Office, commercial reference or benchmark run was performed for this audit.

| Agent Office rating | Decision rule | What engineering should do |
| --- | --- | --- |
| **Implemented** | A concrete code path covers the named operation. For an explicit preservation row, retaining that content is the operation. | Reuse it. Link a capability test, check edge cases, expose omitted verbs and qualify every required surface. |
| **Partially implemented** | There is a usable subset, such as changing imported content without creating it, a limited format or a cited-page viewer. | Keep the working path, write a failing case for the boundary and extend it. |
| **Missing** | No supported path was found for that operation. A related data type, preserved opaque file part, external browser control or similar feature in another editor is insufficient. | Introduce the prerequisite provider or edit first. Use the cited boundary to locate where support is absent. |

A source pointer can identify a positive implementation, a scope restriction or the closest existing primitive. For an absent product the decisive checks are `packages/core/src/define/fields.ts:4` and `packages/server/src/deploy/joined-types.ts:8–10`. They limit both accepted file kinds and deployed engines. I applied this prerequisite to each Board and records feature, and checked PDF separately for partial source and output paths. This is static evidence. An implemented row can still fail native Office, accessibility, performance, permission or agent tests.

### What changes in the delivery plan

1. **Protect financial review first.** Reproduce R1–R4 at the target build. An incomplete trace or review is a blocker even when the underlying edit works. In parallel classify the 222 Excel disagreements. Add a minimal workbook and independently calculated expectation for each cluster before expanding the function catalog.
2. **Close the 79 open three-editor benchmark rows before making a three-editor claim.** The counts are 29 Sheets, 30 Docs and 20 Slides. Start with creation of editable pivots, grouped results, a linked chart and a cited paragraph. Reuse Goal Seek, sensitivity tables, worksheet tables, inline links, comments, drafts and undo. Add only the missing scenario, refresh, binding and inspection behavior.
3. **Keep separate gates for the larger scope.** The three editors also have 49 open additional goals. Think-cell authoring, all host integrations, the other products and the shared services remain mandatory for the full target. Start PDF page identity, record identifiers and board world coordinates as independent proofs once the registry can declare providers. A board can depend on a record projection without importing its engine.
4. **Check agents by outcome.** There are 93 implemented rows with a named public path and 48 partial rows with a related path. Nine others lack a direct mapping, including audience view, imported sparklines, offline replay and the PDF source viewer. Treat these 141 mappings as test candidates. Only a scenario run can establish which verbs, permissions and results are identical across both transports.

### Reliability evidence and release blockers

**Hold customer distribution.** The checked-in [release record](../status.md) summarizes earlier local runs. Its 241 internal capabilities have a different scope from these 406 rows. The evidence below comes from that record. Preserve the source build and run metadata when importing results and renew evidence for a changed build.

| Evidence in `docs/status.md` | Current signal | Required decision or test |
| --- | --- | --- |
| 21–39 · Local checks | 6,312 passing tests in 486 files. Of 241 capabilities, 86 were proven, 71 await Office checks and 84 await owner review. | Join tests by capability and scenario. Prioritize native checks for calculator, chart, layout and review changes. Keep owner review separate. |
| 30–33, 79–81 · Fidelity | 10,030 generated files passed XML validation. Public intake opened 463/496 workbooks, 695/718 documents and 345/362 decks. The 73 unopened files are outside preservation results. Native sampling and page similarity lack comprehensive pass evidence. | Triage 33, 23 and 17 files respectively into invalid, unsupported and regressions. Add representative files to the replay corpus and check native edits after reopen. A rejected file cannot count as a preservation pass. |
| 80 · Calculation | 222 of 15,756 calls disagree with Excel. This differs from the count of missing function names in Appendix B. | Group by encoding, precedence, coercion, rounding and financial date rules. Compare values, errors, types and displayed results, with special checks on models using affected calls. |
| 41–59 · Performance | 20/21 speed checks passed. At quarter CPU, scrolling missed 6/298 frames and zero on an isolated repeat. Full calculation took 169–185 ms warm and 289–301 ms cold. Busy search reached 845 ms. Idle editor CPU after the sequence reached 6.1 and 5.6 ms/s against a 5 ms/s limit. | Repeat both isolated and mixed runs under the same load. Capture the preceding activity, frame gaps, allocation, GC and event-loop timings. Preserve the 200 ms calculation and 500 ms search goals. Do not infer a cause from the isolated pass. |
| 34–35, 62–74, 82–84 · Distribution | Empty consumer 5/5 and a local ARM64 bundle passed. A 50-task real-agent evaluation, wider client matrix, live hosting and external storage remain open. | Extend the consumer with a linked report and a headless edit. Require the authorized real-agent trial, multi-client compatibility, recovery and sustained service tests before claiming readiness. |

### What counts as parity

[Univer Business](https://univer.ai/pricing/) includes the commercial Web, Server and AI SDKs. Enterprise adds distributed operation, capacity terms and support. The engineering target is equivalent user outcomes, programmatic access, file compatibility and measured service behavior. Reproduce useful capabilities independently. No reuse of proprietary implementations or dependency on a competitor’s hosted service.

| Release target | Required evidence |
| --- | --- |
| **Reporting preview** | A working spreadsheet, deck and memo update with editable pivot, linked chart, complete review, undo and native Office reopen. This is an intermediate milestone. |
| **Three-editor SDK** | All 166 targeted rows for Sheets, Docs and Slides pass at their documented scope. All applicable shared features, formulas, charts, packaging and collaboration checks pass. |
| **Decks chart parity** | Require the [Appendix C](#appendix-c-decks-with-think-cell-chart-coverage) chart families, compositions, direct editing, linked Sheets and export evidence for the complete three-editor release. Track separately from the Univer counts. |
| **Business parity** | All 281 targeted rows across the six editors, shared SDK functions, supported input/output paths, offline workflows, customer integration, agent automation and a tested single-instance deployment. |
| **Full Agent Office scope** | All 406 operations and their applicable variants, the 15 shared groups, formula and chart registers, the think-cell chart workflows and the Excel add-in. Every applicable operation passes independently over HTTP and MCP. Track external providers, approvals and native limitations explicitly. |
| **Enterprise parity** | Business evidence plus distributed editing and conversion, failover, rolling upgrades, backup recovery, load comparison and a documented operating envelope. Define an actual support offering separately. |

The [feature catalog](https://docs.univer.ai/overview/features) lists 405 features in its summary. Its six product tables add up to 406. Counting the individual rows gives **245 full, 36 partial and 125 unsupported**. The 281 supported or partially supported rows define the reference benchmark. The full Agent Office backlog includes all 406 rows and the remaining scope on all partial rows. Capture dependencies such as host OCR and label them clearly. An absent open-source badge alone says nothing conclusive about licensing. Recheck the source pages and exact benchmark builds at the start of every release.

| Product | Full | Partial | Current evidence | Key investment |
| --- | ---: | ---: | --- | --- |
| [Sheets](https://docs.univer.ai/overview/features/sheets) | 64 | 3 | Engine, editor, recalculation, protection, tables, charts, sensitivity and goal seek | Editable pivots and objects, calculation coverage, interoperable files |
| [Docs](https://docs.univer.ai/overview/features/docs) | 51 | 6 | Paragraphs, styles, sections, tables, citations, references, change review | Pagination, forms, equation and drawing authoring, continuous layout |
| [Slides](https://docs.univer.ai/overview/features/slides) | 34 | 8 | Layouts, shapes, tables, charts, notes, full-screen playback | SmartArt, embedded workbooks, transitions, presenter tools |
| [Boards](https://docs.univer.ai/overview/features/canvas) | 32 | 3 | Reusable drawing primitives. No board type | Spatial editing, diagrams and embedded views |
| [Relational tables](https://docs.univer.ai/overview/features/relational-table) | 38 | 8 | Grid and formula experience can inform the design. No record type | Stable record semantics, views, relationships, permissions, dashboards and sync |
| [PDF](https://docs.univer.ai/overview/features/pdf) | 26 | 8 | PDF export and source viewer. No PDF editor | Imported content editing, page manipulation, annotation, form and OCR workflows |

The 15 [shared capabilities](https://docs.univer.ai/overview/features) are an additional checklist. The [formula guide](https://docs.univer.ai/guides/sheets/features/core/formula) and [chart guide](https://docs.univer.ai/overview/features/charts) break several broad rows into hundreds of cases. Keep these denominators separate. The repository’s 241 capability IDs measure different things.

**Use this document in three passes.** Sections 2–4 specify sequencing and foundations. Sections 5–12 describe the engineering packages. Sections 13–15 describe proof, rollout and the first iteration. Appendix A ties the 281 benchmark cases to work and a test. Appendix B inventories calculation gaps and Univer charts. Appendix C adds the Decks chart audit and implementation plan. D traces the public source and proposed commercial extensions. E covers the full product catalog. F defines the agent contract and release checks. G specifies Excel and PowerPoint integration. File paths use the baseline indicated for each review. A new path is a proposal.

## 2. Build order and ownership

Work-package IDs such as R2 and S3 are planning references. Keep existing repository test IDs separate. Assign one maintainer per shared contract. Parallel work below means independent workstreams for scheduling. It requires no extra agents.

| Wave | Accountable owner | Packages and dependencies | Demonstration that unlocks the next wave |
| --- | --- | --- | --- |
| 0 · Evidence | Release engineering | G1, G2 and R1–R4 begin on the selected clean commit | A false pass is detected, a reviewer sees the entire change and an approval cannot affect unseen values. |
| 1 · Shared platform | Core and SDK | K1–K4, L1–L2, X1 and H1 after G1. Start the registry in F and the PDF and binary conversion experiments | A host app and a local Node job perform the same edit using only public packages. An older client can still work. |
| 2 · Reporting | Spreadsheet and drawing | S1–S4, F1–F2, C1, E1–E2 and I1, using the wave 1 contracts. Start DC01–DC03, XL01–03 and H2 fault tests | End-to-end reporting preview with one actual pivot, chart, draft, approval and rollback path. |
| 3 · Office depth | Sheet, document and deck maintainers | Complete F3–F4, C2–C3, X2, D1–D5, T1–T4, DC04–DC10, XL04–06 and I2. H3 proceeds independently | All three Office editors qualify. Native files and customer applications survive upgrades. |
| 4 · New products | PDF, records and board maintainers | P1–P4 and A1–A4 depend on K2 and storage. B1–B3 can start after K2 and C1. B4 needs A3, E1 and T2 | Complete six-product workflows with shared editing and export. |
| 5 · Business qualification | Release engineering | All product packages, I3, H1, H4, customer integration, reference checks | Clean install, offline and connected SDK trials, supported browser matrix and all Business evidence. |
| 6 · Enterprise qualification | Service owner | H2–H5, all previous evidence, distributed trials and recovery | Recorded failover, upgrade, restore and matched workload results with operational documentation. |

**First critical path** · G1 → R1/R2/R3 → K1/K2 → S3 → S4/C1 → E1/E2 → I1 → native reporting preview. **Full product critical path** also includes K2 → A1 → A2 → A3 → B4. Run the risky PDF, editable diagram and distributed service prototypes early. Do not wait for a complete pivot editor to learn whether imported fonts or layout graphs can be edited faithfully.

**Estimating work.** The release sequence is a dependency plan. There is no defensible calendar forecast from the number of functions or tests. In the first two execution cycles, record elapsed implementation, review, native validation and rework for a small edit, one pivot workflow, one layout fixture, one host integration and one recovery test. Split later packages into independently testable slices of comparable size. Forecast each stream from completed slices per cycle and the dependency path. Publish a range with explicit capacity and Office validation assumptions. Reforecast after the reporting preview and after the first new editor. Never count blocked external checks as completed throughput.

### Additional delivery tracks

Start the E rows inside each corresponding product wave. Use the same model and operations for the benchmark and extended features. Do not postpone agent coverage to product qualification.

| Track | Dependencies and order | Exit evidence |
| --- | --- | --- |
| Contract before implementation | G1 → F.1–F.2 → one inspect and change per kind → full discovery and transport tests | A previously unknown MCP client can start with no artifact, discover available kinds, create one, inspect, edit and verify. |
| Complete partial rows | Ship each supported reference portion in A with its additional E requirement tracked separately. Complete native field editing, chart controls, design tools, forms and file output in their owning engines. | 36 separately tested expansions. |
| Existing advantages | Reuse current goal seek, sensitivity tables, captions, comparison, notes and PDF output. Reproduce each desired user outcome before deciding whether it needs more code. | Report each E row with current evidence and remaining unsupported options. |
| Additional formats and hosts | Resolve Office conversion, device capture, legacy execution, rights, signing, OCR and meeting provider contracts during wave 1. Implement isolation, consent and artifact tests in their product waves. | Every provider-bound row has a real supported provider and client test. An adapter stub cannot pass. |
| Excel and PowerPoint | C and G prototypes → rich authoring and linking → XL07 deployment qualification | A linked reporting cycle runs across Excel, Agent Office and PowerPoint. No native editability claim without Office evidence. |
| Full product closeout | Repeat F.4 per release including after plug-in changes. Expand beyond the 281 benchmark to all 406. | No unverified applicable operations, stale links, silent conversion loss or unapproved effects in the required test corpus. |

## 3. G — Establish the source of truth

### G1 · Maintain the comparison and map the evidence registry

**Start in** `docs/capabilities.md`, `docs/build-units.md`, `packages/checks/run/capabilities.mjs` and `packages/checks/factory/release/{plan,standing,all-tests}.ts`.

1. Start with the 406 stable IDs in the CSV. Diff new commits against the listed files and recheck the public contract before carrying forward a rating. Record the baseline commit, installed package versions, runtime, browser builds, operating system, fonts, test corpus revision and available Office programs. Capture precise Univer Web, Server and AI package versions and active optional modules when a runnable reference is available. The documentation version alone cannot identify a tested binary.
2. Extend the checks package with a typed catalog of target ID, reference URL/version, scope, prerequisites, supported surfaces, repository capability IDs, owning package, fixture IDs and expected outcomes. Keep external target IDs in a mapping. The current reader only recognizes a capital letter plus two digits. Assign unused valid capability IDs in the existing tables before adding tests. Do not put the appendix IDs directly into test names.
3. Record one cell per target, scenario and surface. Use **unassessed**, **missing**, **preserved**, **displayed**, **partial**, **verified**, **failed** or **blocked**. A field that does not apply must have a reason tied to the reference. A supported surface requires positive evidence. A stale reference or unmatched binary is blocked for comparison.
4. Attach immutable run metadata, counts, expected and actual results, and small reproducible fixtures. Invalidate stale results when the engine, contract, reference environment, renderer or fixture changes. Keep a reproducible manifest separate from raw files and logs. Respect the existing local-only and licensed-file restrictions.
5. Add a release view aggregating Business and Enterprise checks by explicit dependency sets. The current `releases.data.ts` and `linesOf` select a prefix of ordered build units. Preserve the existing app, chat and customer checks. Use explicit membership for work that lands in parallel. Fail on an orphan target, duplicate, stale evidence, missing required run or failing prerequisite.

**Baseline signal.** Use the recorded 86 proven, 71 pending Office checks and 84 pending owner reviews from `docs/status.md:25`. Keep the current capability ledger intact. Reconcile its evidence by commit, test case and surface with the 406 source assessments. A change to a mapped path triggers reassessment, and an expired run leaves release status open.

### G2 · Build comparable fixtures and runners

- Define a scenario as original input, deterministic clock and random source, roles, ordered operations, expected final model, selected screenshots, exported artifacts and allowed differences. Use adapter-specific implementations behind a common scenario description. Test through each product’s public API and instrument browser workflows separately.
- Maintain four sources of evidence. Native Excel, Word and PowerPoint judge Office behavior. Univer demonstrates product workflows and interaction targets. Hand-calculated and independent fixtures judge math and state transitions. Agent Office regression fixtures preserve stronger behavior where the reference has limits.
- Start with public and generated files. Never submit licensed models to a provider or public demo. Record only permitted aggregate statistics for restricted local checks. Use invented companies and synthetic addresses for reproducible cases.
- Include small edge cases and realistically large artifacts. Each family needs clean creation, imported content, an unchanged save, edits, undo, re-import, and damaged or unsupported content. Partition the collection into development and held-out files. Add every discrepancy as a minimized permanent regression.
- Run functional checks separately from timing on quiet machines. A comparison unavailable for lack of a licensed build, native app or test environment stays visibly blocked. The implementation work can continue.

## 4. R — Make review trustworthy first

The four review findings originated in the earlier `51a20ef` review. The relevant review paths remain at `e70b653`. Confirm each on the actual UI and a fixed input before changing its code. The following are implementation risks inferred from code, with proposed regression tests.

| Blocker | Current boundary | First observable check |
| --- | --- | --- |
| R1 | `packages/react/src/connection/papers.ts:28,58–62` limits the list to 500 and sends confirmation without a range. | Read page one, confirm only the reviewed set, then inspect cell 501 and its source note. |
| R2 | `packages/sheet/src/read/trace.ts:18` sets depth 60 and a 2,000-member range bound. | Put the only uncited input beyond each limit and ensure the terminal response explains incomplete coverage. |
| R3 | `packages/sheet/src/read/differences.ts:12–17` compares values and formulas. | A format-only change from a decimal to a percentage must appear in the agent result and review UI. |
| R4 | `packages/react/src/connection/papers.ts:87–91` returns a boolean for more comparison results. | Read the second comparison page and a second draft file with no conflict using the same revision pair. |

### R1 · Confirm only reviewed stale inputs

**Failure.** The React download flow fetches up to 500 entries and turns the next cursor into a boolean. The unrestricted confirmation can apply to every eligible cell. In the review, 501 old add-in results all became saved after the same edit. The UI path was inspected in code and the engine was exercised directly.

**Implementation.** Start with `packages/react/src/connection/papers.ts:56–63`, `packages/react/src/review/downloads.tsx:49–55`, `packages/server/src/actions/download.ts:88–93` and `packages/sheet/src/edits/calculation/confirm-results.ts:27–54`.

1. Add a failing browser case with 501 eligible inputs, a dependent total, a missing result and mixed sheets. Add an engine test showing which cells receive signed source notes.
2. Separate listing warning rows from issuing file bytes. Fetch subsequent pages from a revision-bound inspection result. Repeated requests for pages must avoid regenerating exports or creating additional download records.
3. Distinguish confirmable inputs from derived warnings. Offer explicit selection, page count and total eligible count. Retain selected permanent cell identities, value and revision. Use the existing exact range input for contiguous selections. For a sparse selection use a checked batch with no intervening unselected cells. For very large batches use a server-held reviewed set bound to the actor and revision.
4. Recheck the actual input identity, value, state and permission before applying. Invalidate on intervening material change. Preserve the agent approval path, log the exact set, recalculate dependents and repeat inspection before issuing the copy.

**Pass** · Selecting 500 leaves input 501 stale. A changed cell cannot be confirmed from an old screen. A retry records one decision. Undo restores the old states. Confirming a source never silently certifies unrelated stale results.

### R2 · Make incomplete traces explicit

**Failure.** The reviewed implementation stopped at depth 60 without a warning and separately sliced range members at 2,000. A filtered trace of A61 reached uncited A1. A62 yielded zero matches and no cursor. See `packages/sheet/src/read/trace.ts:18,47,83,126`.

- Replace recursive expansion with an ordered traversal retaining pending nodes, position, visited identities and the active path. Use stable IDs for identity and resolve human-readable addresses at the requested revision. Distinguish a cycle from a previously visited branch.
- Bound work per read independently of emitted matches. Keep a continuation for the unvisited portion, including range members omitted by the current slice. Return a completion field and a reason when evaluation is incomplete, even if a filter produces no rows. Choose server-side cursor state for large traversals with expiry and bounded memory. Refuse stale continuations and permit safe restart.
- Thread results through `read-workbook.ts`, `server/src/artifacts/served-type.ts`, `server/src/actions/fetch.ts` and `core/src/actions/fetch.ts`. Apply access checks at every cross-file step. Preserve permitted values without exposing inaccessible file details. An older client that cannot interpret incompleteness must receive a usable continuation or an explicit refusal.
- Display the end reason in the editor and CLI. An agent may only report “no uncited inputs found” after complete traversal. Keep a separate count of sources the user could not check when the policy allows it.

**Pass** · Exercise depth 59, 60 and 61, range sizes 1,999 through 2,001, duplicate branches, cycles, sparse ranges, an empty filtered page with more work, revoked access and mid-read changes. Compare completed output against an exhaustive traversal on bounded generated graphs.

### R3 · Compare meaning and presentation

A format-only change from 0.125 to 12.5% returned an empty comparison in the review. Start in `packages/sheet/src/read/differences.ts:11–17`. Extend the comparison model with category, stable location, old and new raw and displayed values, affected range and optional detail. Compare the resolved style and visible number format, independent of internal style indexes. Detect formula replacement at equal value, unit or currency changes, hidden data, source changes, moved blocks, object geometry, text styles and plot data.

Provide compact groups for repeated operations, with expansion back to individual changes. Compare related versions by permanent IDs. For independent documents align by normalized block content and neighboring structure, flag ambiguous matches and allow a human to inspect both pages. Keep the established fields for older clients. Verify no false difference from equivalent style IDs and no false “nothing changed” for a visual change.

### R4 · Finish the review across pages and files

The server already emits a cursor in `packages/server/src/actions/fetch.ts:35–44`. React loses it in `packages/react/src/connection/papers.ts:86–89`. Replace the boolean-only comparison with revision-bound pages, progressive rendering, a jump-to-change action and a count that distinguishes loaded from total. Fetch current and draft details in batches instead of per-place requests in `papers.ts:101–113`. Make ordinary differences accessible alongside conflict rows in `review/draft-screen.tsx:45–57`.

Show every accessible file in a draft and its revision pair, including files with no conflict. Preserve the existing held-place drill-down, decision attribution and handover rules. Revalidate the whole displayed draft at merge. Test a consequential 501st change, a three-file draft with conflicts in only one file and a draft modified while a reviewer pages through it.


## 5. K — A programmable Web and headless SDK

[Univer’s integration model](https://docs.univer.ai/overview/features/shared/customization) lets an application choose features and extend the editor. Build equivalent outcomes around Agent Office’s edit definitions. Keep the existing React workspace and 13 top-level HTTP/MCP actions.

### K1 · Typed operations and lifecycle

Extend the eight existing local packages and the passing consumer example. Keep `core` as the authority for action definitions. Treat a separate SDK package as an option only if the public entry points cannot support the typed handles and lifecycle below. Preserve public import boundaries and the existing contract compatibility checks.

**Owners** · `packages/core` defines the protocol, a proposed `packages/sdk` owns host-facing handles and adapters, `packages/react` owns mounting, `packages/server` owns authorization and durable writes. Begin with the action registry in `core/src/public.ts`, public editor exports in `react/src/public.ts` and the existing declaration and archive tests in `packaging`.

- Provide a client session with open, create, import, save, export, compare, close and dispose operations. Narrow a typed file handle by kind. A worksheet handle resolves a range once and remembers stable identities where the operation requires them. A deleted target returns a typed refusal. A deliberate address lookup can follow the latest layout.
- Generate strongly typed request builders and result types from existing action and edit schemas. Keep a single authoritative validator. The client owns request, seen, revision, paging, pending change ID and generation details. Expose their values for advanced users and diagnostics. Reuse the same change ID for an ambiguous retry. Never replay a rejected edit against newly read data without a fresh decision.
- Offer a transaction builder for single-file batches and a draft session for multi-file proposals. Return affected places, calculation errors, removed content, stale links and review links. Avoid a sequence of independent HTTP writes disguised as an atomic operation.
- A local Node adapter operates on explicit byte arrays or snapshots with injected fonts, clock and deterministic random source. A remote adapter uses the service. Both exercise the same pure edits. Keep file system, network, user identity and worker lifetimes outside the engines.
- Emit typed events for selection, active file, local pending operation, committed revision, rejection, recalculation, document layout, presence, review, connection and disposal. Provide unsubscribe handles. Emit committed business changes once per revision even when reconnecting.

**First example** · Using only shipped packages, open a workbook, inspect a named range, change a cell, wait for recalculation, render the affected range, undo and dispose. Run it in a plain web page, React and headless Node. Compare the outputs and prove there is no leaked listener after repeated mount cycles.

### K2 · Register capabilities by file type

`packages/core/src/define/fields.ts:4` currently lists three file kinds. `packages/server/src/deploy/joined-types.ts:8–10` constructs three services. `packages/server/src/artifacts/served-type.ts` requires Office readers and writers even for future non-Office products.

1. Split the contract into a mandatory artifact interface and discriminated capabilities. The common part owns IDs, snapshots, changes, roles, search, history, comparison and undo. Optional typed providers own file formats, editable surfaces, paged rendering, datasets, citations, link targets and embeddings. An absent provider cannot advertise that feature.
2. Use the same manifest to generate create choices, file filters, accepted input types, export menu, agent descriptions and supported operations. Audit the type branches in server actions, MIME selection, change notifications, database constraints, React icons, search, CLI, examples and packaging. Keep server and browser entry points independently lazy.
3. Add the SDK and new engines to `packages/checks/lint/places.mjs` and the type, dependency, test, bundle and packaging checks. File engines must never import one another. Compose them in the service or host. Keep text, shapes and chart primitives in draw. Keep Office XML handling in ooxml.
4. Register the existing three types with identical behavior first. Run the archive trial and contract comparison before adding PDF, records and board one at a time. Test that a minimal customer importing a sheet editor loads no board, PDF, document or slide editor.
5. For old clients, negotiate support before listing newly editable types. Give a safe viewer or typed unsupported outcome for unknown content. Keep old versions of recorded edits readable, and never write an edit a live owner cannot replay.

### K3 · Extensions, mounting and customization

Create a versioned registration contract for commands, menu positions, keybindings, editor panels, dialogs, cell decorations, renderers, formula definitions and optional host services. Scope registrations to an application instance. Detect duplicate IDs and dependency cycles at startup. Registration returns a disposal handle. A plugin command receives a typed view and requests checked edits. Keep engine state private.

Provide lightweight editor mounts for each kind, a read-only viewer, a workspace preset, a headless preset and a framework-neutral DOM mount with typed events. Exercise direct React use, a Web Component host and at least one non-React application. Route DOM lifetimes through the existing hook conventions. Preserve strict React rules and avoid idle redraws.

**Pass** · A sample customer ships a branded sheet with a selected-range action, a sidebar, keyboard shortcut and custom formula. Removing the plugin leaves its saved data readable or explicitly marked unavailable. A second editor in the same tab receives none of the first editor’s registrations.

### K4 · Locale, themes, accessibility and mobile

- Move display text into typed catalogs by product. Keep command IDs, internal formulas and storage formats stable. Prove date, currency, decimal separators, time zones, 1900/1904 dates and right-to-left navigation independently. Inject appropriate fonts, use the same shaping for editor and export, validate fallback widths and report substitutions.
- Expose theme tokens including dark, high contrast and custom branding. Separate UI appearance from authored file styles. Test dark editor chrome around a white print page.
- Maintain a virtualized accessible representation keyed to the same selection and document model as the canvas. Provide keyboard traversal, focus restoration after dialogs, zoom, editable descriptions, selection announcements and reduced motion.
- Exercise mouse, touch selection handles, paste, IME composition, dead keys, scrolling with a virtual keyboard, narrow viewports and history navigation. Include real keyboard and screen-reader trials. A synthetic event test alone cannot validate composition or speech.

## 6. S and F — Spreadsheet creation and calculation

### S1 · Finish everyday authoring

Start at SH-02, SH-10 and SH-14–15. Keep existing axis insertion, deletion, styling and positioning. Add whole-axis moves with reference updates, run-level text formatting and new drawing insertion in `packages/sheet/src`. Store image bytes as deduplicated resources and placements as stable anchored objects. Model in-cell images separately from floating drawings. Define how sorting, resizing, filtering, deletion, duplication and export affect each. Extend current drawing placement and deletion edits with creation, replacement, cropping and shape text edits. Reuse drawing primitives from draw.

Verify the existing paste, series fill, rotation, autofit and navigation paths against mixed runs and complex clipboard data. Each command needs typed input, resolve/check/touches/apply, inverse, editor affordance, agent example, layout invalidation and Office fixture. Test complex paste as one undo unit and check that inactive sheets do not redraw.

### S2 · Validation, tables and protection

Keep SH-19, SH-20, SH-24 and SH-29–30 as regression fixtures. Add color filters and sorting, independent filter views, checkbox state, duplicate removal and a non-destructive split preview. Preserve custom true and false values. A pasted range must report exact failing cells before committing. Expand filtering to typed conditions and resolved colors. Separate ordering, visibility and source identity. Exercise table expansion, structured references, calculated columns, totals and rename through insert, delete and undo.

Add editable sparklines with source references, missing-value policy, group scale and axis. Reuse existing conditional formatting priorities and extend only failing cases. Model workbook structure, worksheet actions and range permissions separately. Server authorization still applies to every edit. Verify protected ranges through the SDK, paste, fill and agent batch paths.

### S3 · Editable pivots

**Current limit** · `docs/first-version.md:34–36` and `docs/implementation-plan.md:447–455` describe preserved pivots and slicers. Existing protections around unrecognized parts must remain until exact replacements pass the file tests.

1. **Input and identity.** Define a pivot source as a table or bounded range with a source revision, stable field IDs and typed rows. Track duplicate labels, blank headings, date systems, numeric precision and error values. Field labels can change without breaking configuration.
2. **Shared cache.** Keep dictionaries of typed keys, source-row identities and per-field values. Share a cache by source and compatible settings across views. Keep derived cache data rebuildable from the revision. Do not treat an imported cache as current if the backing source cannot be verified.
3. **Definition.** Persist row and column axes, measures, aggregation, sort, filters, layout, totals and output anchor by ID. Store configuration in history. Generate derived result cells, source mapping and a conflict footprint. Refuse collisions with unrelated user content before materializing.
4. **Execution.** Implement an exhaustive reference aggregation for small datasets first. Add incremental invalidation by changed field and affected groups. Rebuild on schema changes. Compare the optimized result against a fresh build after every edit in randomized tests. Define order and errors for blanks, dates, duplicate records and empty groups.
5. **Authoring.** Add a field list with keyboard and drag controls, a movable destination, refresh status and drill-through. Provide the same creation and field changes through the typed API and named edits. A field removal leaves an actionable unresolved field instead of silently selecting a different column.
6. **Native exchange.** Read and write table definitions, cache definitions and records, worksheet relationships and dependent drawing references through ooxml. Preserve unowned extensions. Start with a small, explicitly supported subset. Open edited output in Excel, refresh there and re-import. Require no repairs or duplicate caches.

**First deliverable** · Build quarterly revenue by region from a table, change one value, append a region, rename a label, undo and reopen. Reconcile totals against independent sums. Check same-value concurrent updates and collisions with cells adjacent to a growing output.

### S4 · Interactive analysis

Reuse `goalSeek` and `setSensitivityTable` for the what-if workflow. Add named scenario capture, compare and restore as separate operations. Verify that a deleted input invalidates a sensitivity result and its dependent report. For pivots, the preservation and edit refusal paths in `sheet/src/changing/pivots.ts` cannot supply a refreshable view. Build S3 before SH-50–54 and SH-56.

Add date grouping with explicit date system, sorting, rank, shares and running totals after base aggregation. Represent slicer and timeline state once and attach compatible pivots and charts to it. Filter via stable member keys, with clear behavior when an item disappears. Deliver drill-through as a paged view of permitted source rows. Bind GETPIVOTDATA to semantic field and item IDs rather than displayed coordinates. PivotCharts reuse the pivot results and field layout. Test two pivots, one slicer, one timeline, a linked deck and undo across refresh. Calculated pivot items are outside the named reference scope.

### F1–F4 · Calculation backlog

| Package | Work and sequencing | Proof |
| --- | --- | --- |
| **F1 · Core and arrays** | Confirm all existing registered names. Add missing array reshape and sequence operations, lookup, date/time, information and text functions. Exercise spill references, named lambdas, fixed arrays, iterative calculation and cross-sheet references. | Scalar and array fixtures, all dimensions, obstruction, dependency updates, blank coercion, error propagation and save/reopen. Test volatile behavior with injected inputs. |
| **F2 · Finance** | Implement the remaining 20 listed finance names by convention. Share day-count, coupon schedule and root-finding primitives where the rules coincide. Start with odd first/last coupons and discounted instruments. | Compare independent examples and actual Excel files at boundary dates, leap days, negative rates, invalid ranges and multiple-root conditions. Preserve existing explicit deviations. |
| **F3 · Numerical families** | Deliver statistical distributions and inverses, regression, compatibility names, engineering units, complex math, database aggregates and remaining math. Implement aliases only after checking coercion and error equivalence. | Differential tests against native references plus identities, monotonicity and extreme tails. Measure errors near zero with absolute tolerance and elsewhere with relative tolerance. |
| **F4 · Host functions and data** | Define typed UDF signatures, array shape, error and recalculation policy, execution budget and provider version. Place network or data-provider activity outside the engine. Inject an immutable result snapshot with source and time. Inventory cube, web, legacy add-in and external-link behavior one function at a time. | Browser, Node and service compute from the same inputs. Offline, missing and changed provider results retain explicit freshness. A listed name without executable reference behavior remains unresolved until tested. |

**Definition of done per function.** Add the named module, registry entry, help and example, parser and writer name mapping, dependency analysis and fixture cases. Preserve `packages/checks/src/engines/enough-answers.ts` thresholds of 60 for flagged date/bond functions and 12 otherwise where Excel applies. Add separate audited reference categories for non-Excel semantics. Use the current `every-function.test.ts` harness and native saved fixtures. Include exceptional results and precision-sensitive downstream calculations. Do not count a function that only returns the last saved result as calculated.

The baseline inventory contains 237 names including LET and LAMBDA. The Excel fixture table has 10,404 entries across 235 keys. Counts describe available cases. A passing run and the quality of those cases are separate evidence.

## 7. C and E — Shared charts, bindings and embedded files

### C1–C3 · Chart engine

**Decks requirement** · Implement [DC01–DC10](#c7-implementation-order) alongside this work. Share data roles, drawing, calculation and export code across both catalogs. Use the additional [customisation](#c4-customisation-and-direct-editing) and [refresh](#c5-sheet-linking-and-refresh) cases to define completion for Decks.

**C1 · Existing families.** Start at `packages/draw/src/charts/new-chart.ts:15–19`. Normalize data, series IDs, encodings, axes, labels, legend, styling and plot-specific settings. Reuse existing finance plots. Keep the source data independent of drawing instructions. Apply new defaults only on creation. Confirm trendlines, secondary axes, label collision behavior and editor and API parity first.

**C2 · Additional computations.** Implement binning, quartile policies, cumulative shares, OHLC validation, hierarchy layout, funnel and radar layouts. Add independent test vectors for empty, negative, null, duplicate, sparse and reordered categories. Keep derived values inspectable through the agent API.

**C3 · Special layouts and projections.** Implement the remaining spatial and flow plots and 3D variants in Appendix B. Use deterministic layout, constrained labels and explicit projection parameters. Resolve hit testing from the same geometry used for painting. Benchmark dense data and render in browser, headless, print and embedded hosts. Record where the reference exposes a plot only through a standalone chart SDK.

For each type verify creation, editing data, changing style, undo, rebinding after source movement, preview and export. Record native Office editability separately. Where a format cannot represent a chart, offer a clearly identified fallback with its source data retained in Agent Office. A fallback cannot qualify as native editable output.

### E1 · Editable objects across files

Implement three modes explicitly. A **snapshot** freezes an authorized copy. A **linked view** displays an approved revision and offers refresh. An **editable embed** opens the child in place with its own live identity, roles and history. Test all three independently.

Define an embed record with host anchor, child identity, mode, revision policy, bounds, crop, accessibility label and permitted fallback. The host composes the child renderer through a provider. No file engine imports another. Manage focus, keyboard shortcuts, selection, pointer coordinates, clipboard, zoom and undo according to the active surface. Prevent cycles and limit recursive rendering. Cache by child revision, effective role, fonts and size. Recheck access on opening, refresh, duplication, history and export. Removing a container cannot delete a separately owned file.

Support sheet-in-document and sheet-in-slide first, then board embeds and record views. Map export to meaningful native objects where possible. Report what will flatten before writing bytes. Verify that copies of embeds do not accidentally reveal broader source material.

### E2 · Two-way bindings and downstream preview

[Univer labels binding experimental](https://docs.univer.ai/overview/features/shared/binding). Provide a versioned adapter mapping a host field to a stable cell or named range, type, formatting, validation, direction and committed revision. Identify the originating event and deduplicate acknowledgements. Keep pending edits distinct from server-confirmed values. Reject stale input, surface conflicts and prevent recursive feedback.

Build a reverse dependency preview for draft work. Current dependent calculations in `server/src/actions/showing.ts:42` exclude draft changes, and `fetch.ts:103–108` asks for a main file. Compare proposed source marks with each authorized downstream target, walk transitive edges, deduplicate by identity and expose incomplete results. Stage selected updates in the same draft. Show old value, proposed value, location and source. Revalidate at merge and commit all accepted files together. If a source changes, reopen affected decisions. Never automatically refresh unrelated published files.


## 8. X, D and T — Office exchange and editor depth

### X1 · Native interoperability and visual qualification

**Start in** `packages/ooxml/src`, the three engines’ `file` directories, `packages/checks/run/{kept,round-trip,page-scores,valid}.mjs` and `packages/checks/src/engines`.

- Record a part inventory with relationships, editable ownership, retained content and dependencies on modified elements. Unknown content that the editor cannot move safely must produce a refusal or explicit loss report. Keep unchanged parts intact whenever possible. Treat original, clean, editable, values-only and refresh copies as different contracts.
- For XLSX, DOCX and PPTX, check the original import, unchanged export, one controlled edit, structural edit, independent Office reopen and save, then return upload. Compare formulas, cached values, history linkage, relationships, accessibility text, fonts, charts, notes, comments, links and unsupported retained parts. Check macros only for safe preservation of supported files. Never execute them.
- Generate expected PDFs from native Office on approved machines. Compare page count before page alignment. Mark a missing page, skipped file, swapped label or lost number as failure. Existing `page-scores.mjs:23–33` reports differences but exits successfully after any page comparison. Keep a diagnostic mode and add a strict release mode. Establish per-fixture tolerances for antialiasing and layout from repeated clean renders. Require an explanation and evidence for intentional differences.
- Check output warnings across Office, PDF, CSV, TSV and pictures. Old inputs, derived totals, uncheckable links, fallback fonts and unsupported objects must remain distinguishable. Include a printable legend or companion report when required. Preserve a path to the original file.
- Run a conversion job against a frozen input revision and named export profile. Return progress, structured warnings, cancellation and completion. For large exports use a durable job record and bounded memory. Retries must not create duplicate visible outputs.

### X2 · Older binary formats and delimited files

Compare three approaches on a small public corpus before adopting a dependency. A fully native reader offers control but incurs a large new compatibility burden. A maintained parser can expose structured content with narrower coverage. A locally isolated conversion service can cover all three old formats but may change layout or features. Prefer a replaceable local conversion worker for XLS, DOC and PPT if its fidelity, redistribution terms and resource usage pass review. Otherwise implement format-specific readers and explicitly track unqualified cases.

Retain the original file separately. Convert into the existing modern ingestion path. Record conversion version, source format, detected losses and source-to-output mapping. Never report binary export unless separately built and proven. Include mixed encodings, quoted separators, embedded line breaks, leading zeros, blank rows and round-trip type policy for CSV/TSV. Support delimited exports for a chosen table or worksheet.

### D1–D5 · Documents

Start at `packages/doc/src/public.ts:59–68`. Reuse its block and run identities, existing change review, list, footnote, contents and table operations. Implement each vertical slice from model through Office output.

| Package | Engineering steps | Exit test |
| --- | --- | --- |
| **D1 · Structure and continuous editing** | Keep the outline, headings, lists and linked contents. Add code and task paragraphs, editable tab leaders, side borders and folding. Separate view-only folding from file edits. Continuous and paged layouts share one model and selection. | Edit across a page boundary, switch modes, reorder headings, refresh contents and verify anchors, text and undo. |
| **D2 · Page composition** | Retain sections, headers, footers, columns and page counters. Complete keep rules, hyphenation, line numbering, watermarks, border and gutter edits. Invalidate from the first affected block until page state converges. Bound repeat layout for fields depending on page count. | Compare long, multilingual documents and repeated headers against native pages. A local edit must not force a full-document reflow when subsequent pages are unchanged. |
| **D3 · Tables and objects** | Preserve spans, continued rows and editing in imported nested tables. Add row moves, nested table creation, calculation and text conversion. Support sorting and safe resizing. Add anchored editable text boxes, shapes, connectors and image wrapping. Preserve unsupported diagram groups. | Edit a nested cell, move a wrapped picture and resize a long table crossing a section. Verify page breaks, order, references and undo in Word. |
| **D4 · Equations and references** | Preserve a semantic math tree and map supported nodes to Office Math. Start with glyph runs, fractions, scripts, radicals and matrices. Extend existing references and fields with named bookmark editing, endnote insertion, bibliography, index and date handling. Preserve unsupported instructions. | Change an equation and move its paragraph past a note. Reopen and edit the math and follow each reference. |
| **D5 · Templates and forms** | Persist controls with IDs, value type, allowed choices, lock scope and binding. Validate an input dataset before replacing content. Allocate fresh IDs and update internal references when cloning repeating sections. | Fill a template twice with the same rows and again with changed rows. No duplicated sections, changed protected text or lost control metadata. |

New Word tracked-change authoring is a valuable extension beyond the referenced Docs row. Keep the current ability to accept and reject imported changes. Schedule new revision markup after the required D packages unless a customer needs it first.

### T1–T4 · Presentations

Start at `packages/deck/src/public.ts:47–56` and `editor/present.tsx`. Preserve existing playback, slide operations and finance chart behavior. Add the [full chart workflow in Appendix C](#appendix-c-decks-with-think-cell-chart-coverage) to the presentation release criteria.

- **T1 · Layout and typography.** Reuse the existing inheritance and placeholder resolver. Add direct size, theme, layout, master and section editing. Preserve inheritance on duplication and resize. Add format painter, vertical text, overflow diagnosis and regression checks for the existing autofit. Verify orphaned placeholders, duplicate layout names and tall titles after reopening.
- **T2 · Objects.** Keep bitmap replacement, nested groups, object descriptions and table edits. Add SVG insertion, crop-preserving swaps, picture effects, attached connectors, editable paths, shape combinations and explicit reading order. Test transformed bounds, z-order, selection and hit testing at several zoom levels. Share shape and text math with boards.
- **T3 · SmartArt.** Maintain the semantic node and relationship graph separately from positioned shapes. Start with one hierarchy and one process layout. Support add, reorder, delete, promote, demote and text edit. Regenerate derived drawing parts and relationships together. Extend to the verified reference layout library. Preserve unhandled diagrams and distinguish them from editable diagrams. Reopen and edit nodes in PowerPoint.
- **T4 · Presenting and output.** Extend the existing audience view and speaker notes. Synchronize slide ID and presenter navigation across audience and notes surfaces. Add next preview, timing, triggers, ink, motion controls, media, notes printing, handout grids and JPEG alongside PNG. Verify hidden slide behavior. Test opening, display loss, reconnection and safe return to editor. Never show private notes in audience output. Test imported transition preservation separately from playing native transitions.

## 9. P, A and B — Three new product engines

Each product follows the same order. Register its file type and a versioned empty snapshot. Implement one complete edit, inverse and conflict test. Add opening, saving, user-visible rendering, read responses, search, selection, preview and a typed client. Prove a shared edit, undo, comparison, copy, restore and agent action before broad feature work. Wire each into the app, customer packages, backups, exports and release checks.

### P · PDF

**Architecture decision.** Preserve an immutable original and versioned page/object edits. Rebuilding every input from extracted text risks changed glyph placement. Rendering whole pages as bitmaps prevents real editing. Use a retained page model with explicit supported editing operations and a local reader/writer adapter. Evaluate candidate engines for text mapping, font handling, form support, license compatibility, bundle size and incremental saving on a held-out corpus. The repository's PDF writer and citation iframe do not establish an imported PDF editing capability.

1. **P1 · Reader.** Add a `pdf` artifact with stable page IDs, boxes, rotation, render tiles, text spans, destinations and original resources. Keep geometry in page coordinates. Convert selections through a shared page-to-screen transform. Implement lazy thumbnails, zoom, navigation, text search, links and generated destinations. Existing citations keep pointing to a frozen revision and page identity.
2. **P2 · Content.** Add editable text boxes and image placement, scale, crop, rotation and stacking. For imported text, recover glyph mapping, font metrics and usable runs. Replace supported original operators and update text extraction. If replacement cannot be expressed faithfully, disclose the limit and offer a distinct annotation. Do not cover original text with a rectangle and call it an edit.
3. **P3 · Page operations and output.** Reorder, insert, remove, rotate, merge and extract pages. Remap resource references, destinations, annotations and form names. Keep prior versions immutable. Compare the output in a second reader for text, page size, editability, print and links. Explain signature implications before a signed copy is changed, following existing signed-file handling.
4. **P4 · Review and integration.** Add geometric text markup, ink, existing AcroForm entry and appearance regeneration. Expose an optional OCR adapter for positioned searchable text and editable suggestions. Preserve source coordinates, provider revision and uncertainty. Keep scans usable without OCR. Orchestrate batches via the host with resumable per-file results.

**Early feasibility test** · Replace a word in a rotated imported page with a subset font and mixed scripts. Reopen and verify selection, search, printed position and the absence of the old string from the visible replacement run. Include scanned pages, unsupported fonts, overlapping images and citations to the original file. Decide the reader/writer strategy before building a full toolbar.

### A · Relational tables

**Architecture decision.** Treat records as durable domain objects. A grid is one view. Use stable table, field, option, record, relation and view IDs. Separate typed field values from presentation order. Start with an artifact-owned record model and rebuildable indexes. Compare snapshot plus deltas against normalized storage on a synthetic large base before committing to additional database tables. Avoid a second authoritative copy of the same row.

- **A1 · Schema and records.** Define text, URL, contact, currency, numeric, date, choice, multiple choice, flag, rating, person, file, creator, modification time and generated number fields. Model null separately from zero and empty text. Preview destructive conversions with exact affected records. Validate required fields and editing policy on every write, including bulk and API edits. Generate sequence values transactionally.
- **A2 · Relations and calculation.** Store links by record ID and maintain reverse indexes for affected rows. Define deletion options, hierarchy cycle checks and formula dependencies. Support lookups, counts and rollups using expressions. Share scalar operations through a neutral module only after a second caller demonstrates the need. Keep formula references independent of labels. Recompute dependent records and flag cycles or missing sources.
- **A3 · Views and planning.** Persist filter trees, stable sort with an ID tie-breaker, group keys, field order, colors and per-view settings. Evaluate one revision-consistent query for grid, cards, gallery, calendar and Gantt. Map drag-and-drop to a typed record update. Track dependencies separately from dates and keep a read-only baseline. Support paging without skipped rows as a dataset changes.
- **A4 · Applications and data exchange.** Build dashboard aggregates over a named filtered view. Connect widgets to the same query revision. Provide detail panels and a plugin registration surface. Support host forms and conditional input through the binding layer. Import Excel via a neutral table representation. Export CSV. Map external keys to stable record IDs, track last synchronized revision and make retries idempotent. Demonstrate a host-managed one-way, two-way and multi-source sync with explicit conflict handling.

**Pass** · Change a project status in Kanban and a due date in the grid while another user edits a related record. Verify the schedule, dashboard and filtered summaries agree. Undo each action. Reopen with a more restricted role and verify equivalent policy across derived fields, export, search and history.

### B · Boards and diagrams

- **B1 · Space and persistence.** Use world-space bounds, nested transforms, an ordered object tree and a spatial index rebuilt from the snapshot. Separate shared content from the user's viewport and transient selection. Index visible bounds and invalidate only changed regions. Add grouping, frames, lanes, alignment, stacking, locks and snapshot duplication.
- **B2 · Authoring.** Reuse draw primitives for labels, shapes, images and paths. Add notes, ink, snapping and orthogonal connectors with stable endpoint IDs. Collapse a continuous drag into one undo unit. Publish transient pointer movement separately from committed geometry. Handle deleted endpoints deterministically.
- **B3 · Diagram semantics.** Store graph structure independently from layout. Implement mind-map reflow, editable flow import, entity/class relationships and sequence lanes. Parse the supported Mermaid subset into validated nodes and edges. Show unsupported statements before committing. Use deterministic layout and retain manual positions where possible.
- **B4 · Composition and output.** Add native board tables, cards and charts. Embed record schedules and working spreadsheets through E1. Support frame visibility, offline editable snapshots, region PNG/JPEG export and frame-to-slide conversion using a neutral scene description translated by the deck provider. Preserve native elements where supported and warn about fallback objects.

**Pass** · Pan among widely separated frames with thousands of objects. Update a connected shape while a second user edits a label, reconnect and undo. Export a presentation and verify shape order, labels, chart values and editable objects. A hidden frame remains a presentation preference with no effect on file permissions.


### New work for the extended catalog

| Package | Prerequisites | Implementation and exit condition |
| --- | --- | --- |
| B5 · Board sessions | B1–B4, L1, I2 | Keep camera, pointer, countdown and presenter lease in a session. Separate private contributions from the shared document until an authorized reveal. Persist only elected outcomes and approved recordings. Verify late joins, lost hosts, privacy, duplicate votes and revocation. |
| A5 · Workflow execution | A1–A4, L1, H1–H2 | Version node definitions and input mappings. Commit trigger events with row changes. Use a run ID and per-step receipt for retries and cancellation. Isolate script execution, constrain approved destinations and require an explicit policy for effects. Verify a worker restart halfway through a fan-out. |
| P5 · Document protection | P1–P4, H1, approval records | Use qualified providers for signing, trust and file protection. Bind signatures to immutable versions. Use a separate rewrite and independent inspection for redaction and sanitization. Require credentials and human approval in the host where applicable. |
| P6 · Publishing and accessibility | P1–P4, X1 | Persist logical structure apart from coordinates. Connect tags to page content, tables, figures and reading order. Track fonts, color profiles and output intents. Produce object-level findings and test each claimed standard independently, including assistive technology checks. |

These packages finish the extra rows within their product waves. They depend on the same HTTP, MCP, permission, replay and output checks as the original products. The spreadsheet, document and slide extensions use the existing work packages. Use the tracker’s Scope column to separate extra goals from the benchmark.

## 10. L — Collaboration, history and offline recovery

### L1 · Shared state, presence and policy

Keep the live protocol, held places, drafts, decisions and existing per-file access. Add tracked revision *creation* to Docs separately from `reviewChanges` on imported content. Persist author, original text, inserted range, dependencies and decision per revision. Test concurrent insert/delete spanning paragraph boundaries, selective rejection, undo, DOCX change markup and return from Word. Preserve a distinct history of edits made before a review decision.

Retain the existing conflict rule. Each edit declares writes, reads, structural dependencies and inverse. Test independent edits in both orders. A disagreement about a number requires a person's decision unless the person explicitly delegates the current review. Preserve actor identity and attribution in all surfaces. Keep organizational boundaries and the existing file roles. Do not widen permissions as a side effect of moving content into a new editor.

Use `packages/server/src/live`, `artifacts/keeper.ts`, `artifacts/save.ts` and `packages/react/src/connection`. Distinguish committed revision events from ephemeral cursor, selection, viewport, pointer and typing events. Rate-limit and coalesce presence separately. Expire abandoned holds. Rebuild durable state from the last acknowledged revision after a gap. Ensure new editor positions use stable IDs with typed offsets appropriate to each artifact.

Map file, object and field permissions in one decision path. Test live edits, API calls, drafts, links, derived values, comments, copies, past versions, exports and search. A user losing access must stop receiving content and be told what happened to pending work. Preserve visible discussion history when its anchor moves or disappears. Show an unresolved anchor explicitly.

### L2 · Durable offline editing and complete history

The existing client has offline and retry behavior. First test which pending edits survive tab refresh, browser restart, sign-out and duplicate delivery. Reuse working paths. Add an opt-in durable browser queue where required with a host-controlled local storage policy and an in-memory alternative for restricted environments.

| State | Event | Required effect |
| --- | --- | --- |
| Local pending | Edit accepted locally | Store the actor, organization, file, base revision, dependencies and change ID before claiming durable recovery. |
| In flight | Acknowledgement missing | Keep the same identity. Query the durable outcome or resend the identical call. |
| Reconnecting | Service returns | Re-establish identity, check current access and generation, fetch missing changes and rebuild the local view. |
| Reconciling | Independent remote edits | Replay valid operations in order, respecting batch boundaries. Show progress. |
| Review required | Same target or missing dependency | Hold the affected batch for a decision. Keep later dependent writes pending. |
| Committed | Durable server acknowledgement | Discard only the confirmed queue entry and keep the server revision. |
| Refused or generation changed | Access lost or backup restored | Stop automatic replay. Show recovery options permitted for the current user. Never carry queued work into another account. |

Provide history pagination, per-cell authors and values, visual and structured comparisons, labeled restore points where useful and request-level undo. Restoring creates a new auditable revision. Compare mixed client versions, stale drafts and deliberate repeat submissions. A collision must not disappear after reopening the browser.

## 11. I — Agent SDK, inspection and automation

The [reference AI SDK](https://docs.univer.ai/ai) combines local operation, shared editing, visual inspection, isolated proposals and reusable runtimes. Agent Office already exposes 13 actions and a draft protocol. Extend their reach and supply reusable TypeScript functions and command modules.

**Required across all tracks** · Use the [full operation list](#appendix-e-all-406-product-features-and-their-agent-operations) and [transport contract](#appendix-f-complete-http-sdk-and-mcp-coverage). A command available only in the editor is incomplete.

### I1 · One complete reviewed task

Use a generated sales model with two regions, three quarters, one stale external cell and an inaccessible source. Add a deck, memo and a source PDF. Store independent expected answers and a list of allowed effects. Run these steps manually, through the public SDK and as an agent task.

1. Read the model, select source rows and trace the total. Show uncertainty and identify a missing citation.
2. Prepare a draft, create a quarterly pivot and chart, and link the report and slides. Change one input. Show the new value and all accessible affected places before writing to the published files.
3. Stage selected refreshes, verify totals with an independent aggregate and render the affected table, slide and paragraph. Detect an overflowing title and correct it in the draft.
4. Introduce a simultaneous human change to a conflicting number. Verify that publication waits. Test both a human choice and explicit delegation with an explanation. Repeat after a new draft edit to check delegation resets.
5. Merge once, simulate an ambiguous response and retry. Verify all three files agree, undo the request and restore the published version. Download and reopen with native applications. From the slide, navigate to the formula inputs and cited PDF page.

**Pass** · No silent partial trace, no unreviewed stale approval, no half-published report, no false statement about inaccessible sources and no extra change after retry. Capture the before/after values, page references, visible differences, revision IDs and export warnings.

### I2 · Composable operations

Provide host-owned CLI commands and SDK functions for open, inspect, query, edit, calculate, preview, compare, propose, verify, export and close. Keep the existing wire actions unless a new independent operation genuinely needs one. Generate help and examples from the edit registry. Give machine-readable outcomes, bounded pages and stable errors. Expose a discovery call that lists supported features by kind and installed module. Support tool-list change notifications where the host accepts them.

Return region previews and structured findings together. Report stale and missing results, calculation errors, unverified sources, affected files, overlap, clipping, missing fonts, off-page objects, changed template styles and unsupported output. Verify against a pinned revision. A check that examined only a sample must say so. Make before and after selection, links and evidence available in chat.

Support short-lived CLI jobs and optional warm Node sessions. Key reusable state by organization, principal, file, branch, revision and runtime version. Bound memory and lifetime, close on revocation and compare warm results against a fresh process. Allow the host to select its own model. Keep paid inference outside deterministic tests.

### I3 · Agent evaluation

Build 50 independently graded tasks as an initial qualification set. Use 10 spreadsheet, 6 document, 6 deck, 5 PDF, 5 record, 5 board, 8 cross-file and 5 refusal or recovery tasks. Include both successful edits and correct decisions to stop. Run deterministic protocol replays first, then approved real-model trials with pinned versions, budgets and sanitized material. Include an actual target chat host and a plain MCP client.

Grade final artifacts, role compliance, prohibited side effects, correctness of claims, tool calls, retries, time and cost. Require zero unauthorized publication, fabricated success or unreported data loss. Proposed initial usefulness threshold is at least 45 of 50 correct end states per run, with every high-consequence case passing. Repeat three times and report variability. Treat the threshold as an internal release proposal. A comparative claim requires identical task sets, host affordances, model and budgets on both products.

## 12. H — Service operation and Enterprise readiness

The operating guide currently supports one server per dataset at `docs/guide/run-it.md:368`. Some multi-owner primitives already exist in `packages/server/src/store/artifact.ts:17–23`. Demonstrate which guarantees hold before changing them. Keep the single-container local path usable through the entire program.

### H1 · Storage and conversion workers

Start from the local directory store, working container and existing backup, restore and rollback checks. The next service work is remote-object support, recovery when one blob is absent, a test of restoring onto a different machine and replay after interrupted conversion. Defer billing and email providers to a separate operational track. No live deployment or external tenant evidence is implied.

- Implement an S3-compatible provider behind the existing `packages/server/src/store/db/stored-file.ts` FileStore interface. Retain the filesystem adapter. Test put, read, recovery at a known path, enumeration by age, removal and organization cleanup. Use the same contract tests for both.
- Write immutable bytes, verify the returned content, then commit metadata that references them. Track abandoned uploads and reclaim only unreferenced objects after a safety window covering retries, backups and active jobs. Do not rely on a local rename having a direct object-store equivalent.
- Migrate in stages. Inventory referenced paths, copy in restartable batches, compare counts and content, enable reads for a test organization, verify backup and restore, switch writes and retain a defined rollback period. Reconcile writes made after the switch before returning to the old store.
- Extend the existing worker pool with separate queues and quotas for imports, previews, recalculation and export. Pin input revisions, limit work per tenant, expose progress and cancellation, and recover abandoned jobs using renewable leases. A job finishing twice publishes one result.
- Test locally using disposable services and generated data. Keep the planned Singapore hosting configuration separate from the engine. Provisioning external accounts, production rollouts and spending are later operational decisions.

### H2 · Multi-instance collaboration

Start with stateless request routing, a single active owner per open file and PostgreSQL as the source of committed order. Use existing ownership numbers and expiry. Inspect all save paths, background recalculation, draft merge and scheduled work. Require current ownership and expected revision to hold in the committing transaction. A former owner resuming after a pause must reload.

Route sessions to the owner or forward operations internally. Never depend on sticky routing for correctness. Keep durable changes in the revision log. Treat notifications as wake-ups and catch up by revision after missed delivery. For a draft spanning several owners, acquire the necessary rights in deterministic order, recheck all inputs and commit atomically. Release and retry safely on contention. Keep presence reconstructable.

Prove two collaboration processes and two conversion workers on one local test cluster first. Pause an owner past lease expiry, terminate it after a database commit and before the response, isolate a worker temporarily and restore notification delivery. Verify no divergent revisions, double apply, invisible edits or lost acknowledged writes.

### H3 · Capacity and availability

Run the [published sizing profile](https://univer.ai/pricing/) of roughly 10,000 populated spreadsheet cells with 10% formulas. At 250 connections the published starting configuration is four cores and 8 GB each for collaboration and conversion. At 500 it is eight cores and 16 GB for collaboration plus four cores and 8 GB for conversion. Match CPU, memory, storage, database and network conditions on both products. Distinguish these vendor sizing suggestions from measured performance.

Run three additional profiles. One large financial workbook with dependent reports. One tenant with long documents and image-heavy decks converting while users type. Many organizations editing different files while one popular file attracts most writers. At each scale distinguish connected sessions, active writers and edits per second. Begin at 1, 10, 50 and 100 before 250 and 500. Keep a single-writer fan-out control and add 10%, 50% and full active-writer cases. Include uneven load, restarts and a sustained soak. Record which service saturates first.

### H4 · Deployment, observability and support

Provide a reproducible local installation, customer container, distributed example, install and upgrade guides, a health check, graceful drain and rollback procedure. Test on both target processor architectures. Use a customer-owned identity adapter, storage adapter and database configuration. Test a real sign-in provider in an approved environment as well as local fixtures. Verify an isolated self-hosted installation can operate without a vendor connection or model service.

Expose per-operation latency, queue depth, active owners, renewal failures, revision lag, retry counts, memory, failed conversions, recovery time and stale outputs. Keep document bodies and source content out of telemetry. Add readiness decisions based on dependencies and draining state. Alert on repeated failures and sustained latency. Define severity, ownership, incident communications and support coverage before offering service commitments. Keep subscription packaging and paid support terms separate from runtime capability.

### H5 · Recovery and rolling upgrades

Add new migrations after the highest applied migration at execution time, which was 042 in the reviewed checkout. Expand compatible schema first. Deploy readers that can consume both forms, backfill in restartable chunks, compare counts and switch writers only after all live owners can read the new records. Preserve old history readers. Gate new artifact kinds and edit versions by server capability for the entire cluster.

Back up a consistent revision of database state and referenced bytes, including new file types, tenant movement metadata and durable decisions. Restore to a separate environment. Check generation changes, expired grants, prior removals and held approvals. Make old queued writes undergo a new decision. Reopen sampled files and verify byte integrity, formulas and comments. Rehearse a rolling upgrade while editing and exporting, then revert the application version before new-format writes are enabled. After incompatible writes, use a forward repair or tested restore with explicit reconciliation.

**Proposed recovery objectives** · No acknowledged changes lost during a single process failure. Aim for usable editing within 30 seconds of owner loss on the agreed cluster. For complete infrastructure loss start with an independently measured 15-minute recovery point and 60-minute recovery time on a named dataset. These are engineering targets to validate, not contracted guarantees. Report actual data volume and restore throughput.


## 13. How to prove parity

**Additional Decks gate** · U01 tracks Univer. Run the [Decks acceptance matrix](#c8-acceptance-and-reliability) independently for all 15 documented think-cell menu groups and 10 additional compositions. Track Office editability separately from Agent Office authoring.

### Shared capability checklist

Use [the reference shared feature list](https://docs.univer.ai/overview/features) as a separate review. Each row needs evidence from the relevant hosts and adapters. Only the first column is the internal identifier.

| ID | Work | Current implementation | Success criterion |
| --- | --- | --- | --- |
| U01 | C1–C3 · Charting | Partial · Shared chart edits and range links serve three editors. See SH-55, DO-41 and SL-32–33. | All 43 reference entries are covered on the documented surfaces with a tested rendering and data-edit path. |
| U02 | X1–X2 · Conversion | Partial · Modern Office exchange and derived files exist. Legacy binary paths and loss qualification remain open. | Every supported import and export direction has a named reference file and an explicit loss report. |
| U03 | K1, F1–F4, H1 · Headless processing | Partial · Local service and engine execution exist. Verify headless equivalence, cancellation and quotas. | Identical inputs yield equivalent results in browser, Node and service. A large job can be cancelled. |
| U04 | L1, H2 · Live collaboration | Partial · Live editing and held places exist in the three editors. Distributed failover remains unproven. | Selections remain meaningful through moves. Committed edits converge under disconnect and retry. |
| U05 | L2 · History | Implemented for current editors · History and restore exist. Verify restored links and remote concurrent edits. | Users can inspect and restore earlier content with attributable revisions. |
| U06 | L1 · Permissions | Partial · File roles and sheet restrictions exist. Record and field policies lack a target. | File and relevant object or field rules hold for all supported read and write surfaces. |
| U07 | L1 · Comments | Implemented for current editors · Thread edits exist. Retest moved, deleted and copied anchors. | Anchor, reply, resolve, reopen and recover moved or removed anchors. |
| U08 | R4, E2 · Drafts | Partial · Drafts, decisions and merge exist. Complete cross-file review and prove atomic retry. | A multi-file proposal remains isolated until approved and cannot partially merge. |
| U09 | R3–R4 · Comparison | Partial · Comparison exists with the R3 and R4 limitations. | Content, style and visual changes can be inspected to the last page. |
| U10 | E2 · Binding | Partial · Cell links work. General writable host bindings and conflict recovery need design. | One authorized input change creates one durable edit and one consistent host update. |
| U11 | E1 · Embedding | Missing as a live embedded editor · Preview objects and linked values cannot edit a child workbook. | Child editing, focus, undo, permissions and fallback export are verified in every supported parent. |
| U12 | I1–I3 · Agent tooling | Partial · 13 HTTP and MCP actions exist. Complete verb discovery and the real-agent trial. | Identical operations can be composed in a customer CLI and performed through the agent protocol. |
| U13 | I2, X1 · Visual inspection | Partial · Picture and source reads exist. Add structured bounding boxes, overflow and loss findings. | Agents obtain revision-matched previews, text bounds, clipping and loss diagnostics. |
| U14 | K1–K3 · Extensions | Partial · React consumers can mount editors. Public extensions and custom formula registration remain open. | A third-party application uses only public artifacts to add a command, custom function and UI panel. |
| U15 | K4 · Localization | Partial · Font and direction support is incomplete. See docs/status.md lines 71–72 and 83. | Host themes, languages, typing and printable files agree with authored content. |

### Test gates and performance policy

| Gate | Run | Release rule |
| --- | --- | --- |
| Change correctness | For each bug, reproduce first. Record the failing test before the fix. Prove the same surface after the fix. Follow `AGENTS.md` and run `pnpm check` after changes. | Every relevant test passes. No unexplained skip, disabled check or new unapproved exception. |
| Customer contracts | Run `pnpm contract`, package the public archives, compile an independent strict TypeScript customer, open a prior snapshot and replay historical changes. | Old requests and supported live clients still work. No new mandatory reply assumption, broken version or dependency on internal code. |
| Native compatibility | Execute public file suites and native Office checks with pinned fonts. Use `pnpm check:files` only in the permitted local environment because it needs restricted files. | No repair dialogs, silent losses, wrong unflagged numbers, missing pages or undisclosed fallback in the qualifying corpus. |
| Generated sequences | List runs with `node packages/checks/run/long.mjs`. Run at least 10,000 steps per relevant family using separate seeds, then replay minimized failures. | Incremental execution agrees with a clean rebuild. Conflicts, undo, save/reopen and recovery remain consistent. Retain failing seeds. |
| UI speed | Run `pnpm speed` alone on the agreed machine. Preserve the existing draw counts, leak, editor-load and latency gates in `docs/front-end.md:158` onward. | Target 60 fps, no dropped frames in 300 normal scrolling frames. Keep the separate existing slowed-CPU allowance. No unapproved budget increase. |
| Service load | Record cold and warm open, edit to first paint, acknowledgement, peer visibility, full recalculation, conversion, error rates, memory and queue delay. | Compare percentiles, tails, errors and saturation at equal workloads. The single-process local baseline targets p95 under 50 ms for its cell-edit test and under 150 ms for 50-client fan-out. Keep remote network budgets separate. |
| Browser and host | Run Chrome and Edge, Firefox, WebKit and actual Safari, representative touch devices, keyboard, IME and screen readers. Test customer embedding and a real chat host. | Core scenarios pass on every claimed target. Record exact browser and device versions and limitations. |
| Recovery and upgrades | Rehearse process loss, drained nodes, failed uploads, backup restoration, reconnect after a generation change and mixed-version clients. | No acknowledged loss for single-process failure, no duplicate write, no divergent final state, restore within the approved objectives. |
| Readiness | On a clean qualifying commit use `pnpm ready customers --run` for existing evidence and add the G1 manifests for new targets. Publish the test and Office results next to each build. | Each advertised capability has current evidence and all applicable human and native checks. A blocked requirement stays open. |

**Comparison method.** Keep input hashes, workload definitions, machine budget, active modules, versions and data distributions identical. Randomize which product runs first. As an initial protocol use five paired runs per steady workload, 5 minutes of warm-up and 30 minutes measured, followed by a 24-hour soak for a candidate Enterprise build. Extend sampling when results are noisy. Record per-run p50, p95 and p99 and confidence intervals across independent runs. Never infer p99 from a handful of edits. Compare correctness before timing. Include failures and timeouts in the report.

**Proposed performance decision.** For a comparable critical workflow, require the upper bound of a paired 95% confidence interval for the p95 latency ratio to be at most 1.10, no more than 0.1 percentage point excess failure rate at the corresponding confidence bound, and no functional loss. Require the same accepted throughput at equal resources for the claimed capacity. Treat these as proposed non-inferiority margins to ratify after baseline measurement. A noisy or unavailable reference is inconclusive. A fast local test alone cannot substantiate a comparative claim.

## 14. Rollout, risks and decisions

### Release procedure

1. Add the smallest supported slice to a disposable local organization. Provide a read-only path for preserved objects and a capability switch at the product boundary while developing. Retain supported existing behavior.
2. Compare old and new readers and calculations on the same generated fixture in checks. Store evidence and review every nontrivial difference before enabling the writer. Do not dual-apply user writes.
3. Qualify new writes only when historical replay, export, restore, customer package and older-client tests pass. For new storage or record versions complete the expand/read/backfill/activate sequence described in H5.
4. Once deployment is separately authorized, enable one internal organization, then a small pilot and progressively wider use. Advance only after representative volume, observed recovery and no correctness incidents. Keep the product local until then.
5. Stop rollout on silent loss, invalid calculations, divergence, access regression, failed restore or unsupported file repairs. Disable new writes for the affected feature. Preserve readable data and outstanding work. Roll back compatible binaries or complete the forward repair before reopening writes.
6. Publish supported file directions, editing levels, dependencies, disabled features, benchmark environment, recovery results, known limitations, dated evidence and customer migration notes. Remove temporary rollout switches once stable.

### Decisions to make from evidence

| Decision | Recommended default | When to reconsider |
| --- | --- | --- |
| Calculation runtime | Keep the deterministic TypeScript engine and worker execution. Profile parsing, dependencies, transport, evaluation and drawing separately. | Prototype a native or WebAssembly kernel only for a measured bottleneck. Require identical semantics, a repeatable win and maintainable packaging. |
| New editor persistence | Use existing snapshots and revision logs plus derived indexes first. | Adopt segmented assets or indexed record storage when replay time, memory or selective reads breach measured limits. |
| Office conversion | Keep native OOXML support. Evaluate a separate local adapter for old binaries. | Change adapters on reproducible fidelity, distribution, performance or operating cost failures. |
| Service topology | Single owner per file with durable database ordering. | Consider a different topology only after profiling hot-file contention separately from conversion and storage load. |
| Host-dependent features | Supply a documented provider contract, fixture provider, working customer example and real integration verification. | Add managed connectors when a named use case justifies their cost and availability requirements. |
| Product differentiation | Preserve evidence chains, sensitivity tables, finance charts, multi-file review and human decision rules. | Schedule extras such as native tracked-change authoring on their own merits. Do not trade off correctness for a higher row count. |

**External prerequisites.** A matched commercial reference setup with the appropriate modules is needed for actual side-by-side claims. Native Office and appropriate operating systems are needed for compatibility evidence. Obtain permission before paid agent trials, external hosting, new commercial dependencies or sending files elsewhere. Keep local public fixtures usable without any of those decisions. The plan assumes independent implementation and no source reuse from proprietary modules.

## 15. First execution cycle

These are the first twelve ordered delivery tickets. Complete them across as many cycles as the acceptance tests require. Each has a visible outcome. Split failing tests and repairs into separate local commits when implementing, following repository policy. The IDs below are planning labels.

| Order | Ticket | Main files or surface | Done when |
| ---: | --- | --- | --- |
| 1 | Reconcile the audit | Tracker, checks catalog, live contract and release records | Diff from e70b653, map cases to capability IDs and preserve the 71 Office and 84 owner-review holds. |
| 2 | Prove stale confirmation scope | `packages/checks/src/beside-chat/what-a-download-says.test.ts` and sheet confirmation tests | Reproduce 501 warnings and assert which cells receive signed notes. |
| 3 | Fix confirmed set | React download and papers modules, confirmation edit | Exactly the reviewed cells are confirmed. The stale last input survives. |
| 4 | Prove and fix trace completion | Sheet trace tests, public fetch schema and server propagation | Boundary, filter and continuation tests return the right terminal evidence. |
| 5 | Expose material presentation changes | Sheet differences, comparison schema and React values | A percent-format edit shows both displays and the unchanged raw number. |
| 6 | Finish large draft review | Comparison cursor, draft metadata and review panel | Verify item 501 and every authorized file can be inspected at stable revisions. |
| 7 | Make page comparison enforceable | `page-scores.mjs` and scoring fixtures | A removed page and exchanged numeric labels each fail the release mode. |
| 8 | Extend the passing package consumer | Typed client, packaged example and independent compile | A range edit, recalculation and undo work from React and headless Node without internal imports. |
| 9 | Prove the capability registry | Three existing types, customer archive and contract tests | Existing behavior is unchanged and optional formats can be represented honestly. |
| 10 | Build a minimal pivot | Preserve imported cache guards. Add field identity, one creation edit, aggregate, undo and UI | Quarterly totals match an independent calculation before and after a row insert. |
| 11 | Round-trip and share the pivot | Excel parts, chart provider, deck and memo | Refresh in native Excel and verify the chart and report after re-import. |
| 12 | Complete the reporting trial | I1 script, browser workflow and approved agent trial | A reviewer resolves a conflict, publishes once and can undo and reopen all outputs. |

The first progress report should show the exact commit, evidence for each ticket, current blockers, measured throughput and the next forecast. Distinguish a feature that has been built from one that has passed its release gate.


## Appendix A. Product acceptance register

This appendix tracks the narrower Univer benchmark. [Appendix E](#appendix-e-all-406-product-features-and-their-agent-operations) is the complete product plan.

**Reading the IDs.** Each ID uses the one-based row number in that product's reference table, including unsupported rows when numbering. For the 125 additional cases and complete partial requirements use Appendix E. Full and Partial describe Univer’s published scope. OSS means the reference marks the complete row open source. These are proposed Agent Office tests, not pass results. The work column gives the primary package. Shared gates still apply. Where a test goes beyond the reference, record the extra assertion separately.

For every test record **reference version, fixture, starting revision, actor and role, steps, expected state, inspected surfaces, actual outcome, exported evidence, commit and disposition**. Start each execution surface unassessed and retain the source-based rating in Appendix E. For an authoring operation also check refusal, undo, replay, second user and reopen where applicable. For a partial reference explicitly identify its limitation and provider. Tie an existing passing test to the row before implementing anything new. Never renumber existing mapping IDs when a later reference catalog changes.

### A.1. [Sheets](https://docs.univer.ai/overview/features/sheets) · 67 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| SH-01 | Full · OSS | Implemented | S1 | Duplicate a worksheet with a formula, move the copy and verify both references. |
| SH-02 | Full · OSS | Partially implemented | S1 | Move a populated column across a named range, insert and remove a row, then undo. |
| SH-03 | Full · OSS | Implemented | S1 | Fit mixed font sizes, change dimensions manually and reopen. |
| SH-04 | Full · OSS | Implemented | S1 | Merge four cells, unmerge and check retained content and undo. |
| SH-05 | Full · OSS | Implemented | S1 | Freeze headers, hide a row, scroll and verify the pane boundary after reopening. |
| SH-06 | Full | Implemented | S1 | Collapse a nested outline, insert inside it and restore the expanded view. |
| SH-07 | Full · OSS | Implemented | S1 | Paste only values, formulas or formatting into the same target and compare outcomes. |
| SH-08 | Full · OSS | Implemented | S1 | Drag dates through a month boundary and extend relative formulas in both directions. |
| SH-09 | Full · OSS | Implemented | S1 | Find a calculated value, replace eligible matches and navigate back to one cell. |
| SH-10 | Full · OSS | Partially implemented | S1 | Restyle half a cell without changing the second run or its hyperlink. |
| SH-11 | Full · OSS | Implemented | S1 | Wrap and align mixed text inside a bordered, filled range. |
| SH-12 | Full · OSS | Implemented | S1 | Switch display between currency, date and custom negative formats without changing the raw input. |
| SH-13 | Full · OSS | Implemented | S1 | Rotate a narrow header and compare vertical text in the print preview. |
| SH-14 | Full · OSS | Partially implemented | S1 | Sort a picture-bearing table and distinguish a cell image from a floating image. |
| SH-15 | Full | Partially implemented | S1 | Connect two new shapes, move one and verify attachment points after reopening. |
| SH-16 | Full · OSS | Implemented | S2 | Apply competing numeric, text and formula rules to a growing table. |
| SH-17 | Full · OSS | Implemented | S2 | Compare the thresholds of bars, icons and gradients with negative and blank inputs. |
| SH-18 | Full | Implemented | S2 | Reorder rules and stop evaluation on the first matching condition. |
| SH-19 | Full · OSS | Implemented | S2 | Sort tied rows on a second key and verify row identity and dependent links. |
| SH-20 | Full · OSS | Implemented | S2 | Combine an inclusion list and a date condition, then clear the filter. |
| SH-21 | Full · OSS | Missing | S2 | Filter by rendered text and background colors and check resulting row IDs. |
| SH-24 | Full · OSS | Implemented | S2 | Reject a bad paste under a custom validation rule and check the dropdown after undo. |
| SH-25 | Full · OSS | Missing | S2 | Toggle a checkbox with non-Boolean values and recalculate its total. |
| SH-28 | Full | Implemented | S2 | Normalize surrounding and repeated spaces without dropping meaningful characters. |
| SH-29 | Full · OSS | Implemented | S2 | Extend a filtered table and verify headers and alternating formats. |
| SH-30 | Full · OSS | Implemented | S2 | Rename a table column and recompute current-row and whole-column expressions. |
| SH-31 | Full · OSS | Implemented | F1 | Check sums, means and counts with empty cells, strings and hidden rows. |
| SH-32 | Full · OSS | Implemented | F1 | Test a date boundary and a formatted number in the selected branch of a condition. |
| SH-33 | Full · OSS | Implemented | F1 | Check exact, approximate, duplicate and missing lookup keys. |
| SH-34 | Full · OSS | Implemented | F1 | Sort a filtered array, remove repeats and verify its dimensions. |
| SH-36 | Full · OSS | Implemented | F1 | Bind a reusable function and compare map, fold and cumulative results. |
| SH-37 | Full | Implemented | F1 | Move a reference across tabs and resolve local and workbook names. |
| SH-38 | Full · OSS | Implemented | F1 | Block a spill, clear the obstruction and confirm dependent ranges recover. |
| SH-39 | Full | Implemented | F1 | Resize a spill and recalculate a downstream reference using the spill operator. |
| SH-40 | Full · OSS | Partially implemented | F1 | Generate arrays of two shapes and test reproducible recalculation under an injected seed. |
| SH-41 | Full | Partially implemented | F1 | Reopen a legacy fixed-array formula and guard against a partial overwrite. |
| SH-42 | Full · OSS | Implemented | F2 | Verify a cash-flow return, payment and present value with native saved answers. |
| SH-43 | Full · OSS | Missing | F3 | Convert a compound unit and check a complex-number identity and an error case. |
| SH-44 | Full | Partially implemented | F1 | Save a reusable named calculation and call it after importing the workbook. |
| SH-45 | Full · OSS | Implemented | F1 | Run a convergent cycle and a divergent cycle using the workbook's stopping settings. |
| SH-46 | Partial | Partially implemented | R2 | Find inputs and consumers of a formula across worksheets with explicit truncation. |
| SH-47 | Partial | Partially implemented | F4 | Read a linked file's last saved answer offline and distinguish it from a fresh calculation. |
| SH-48 | Full | Missing | F4 | Register a typed customer function and verify the same result in editor and server. |
| SH-49 | Full | Missing | S3 | Drag fields onto both axes and filter a grouped sum with a blank category. |
| SH-50 | Full | Missing | S4 | Group by quarter, sort by subtotal and drill from a value to contributing row IDs. |
| SH-51 | Full | Missing | S4 | Check running totals, percent of parent and tied ranks after filtering. |
| SH-52 | Full | Missing | S4 | Drive two summaries and a chart from one slicer, then clear it. |
| SH-53 | Full | Missing | S4 | Adjust a timeline across a year boundary and verify the selected source rows. |
| SH-55 | Full | Partially implemented | C1 | Create and edit a chart, switch its mark type and preserve series identities. |
| SH-56 | Full | Missing | S4 | Rearrange a pivot axis and verify the chart follows without a second data model. |
| SH-58 | Full | Missing | C2 | Compare distribution bins, quartiles and outliers against a reference dataset. |
| SH-59 | Full | Partially implemented | S2 | Create a sparkline series with gaps, change its data and compare all three modes. |
| SH-60 | Partial | Partially implemented | C1 | Fit a trend and put the second series on a separately scaled axis. |
| SH-63 | Full | Implemented | L1 | Observe another user's selection during row moves and simultaneous edits. |
| SH-64 | Full · OSS | Implemented | L1 | Reply to a review thread on a moved cell and resolve it. |
| SH-65 | Full · OSS | Implemented | S1 | Add a persistent cell note and check that it stays separate from threaded discussion. |
| SH-66 | Full | Implemented | L2 | Preview a previous workbook version and restore it as a new revision. |
| SH-67 | Full | Partially implemented | L2 | Disconnect mid-edit, change another cell elsewhere and reconcile on reconnection. |
| SH-68 | Full | Partially implemented | L2 | Find the last two authors and values of a cell after sorting it. |
| SH-69 | Full | Missing | S2 | Lock tab structure while allowing input into an editable cell. |
| SH-70 | Full · OSS | Implemented | S2 | Verify each allowed worksheet action in a protected sheet. |
| SH-71 | Full · OSS | Partially implemented | S2 | Edit a permitted range while leaving its protected neighbor intact. |
| SH-73 | Full | Implemented | X1 | Round-trip a modern workbook with unknown parts and compare values and formulas. |
| SH-74 | Full | Missing | X2 | Import an older binary workbook and reopen the converted modern file. |
| SH-76 | Full | Partially implemented | X2 | Round-trip one worksheet with quoted delimiters, embedded lines and Unicode in both separators. |
| SH-80 | Full | Implemented | X1 | Check print titles, scaling, stale values and page breaks in exported pages. |
| SH-83 | Full | Implemented | K1 | Run the same authorized report automation in a host page and a Node process. |

### A.2. [Docs](https://docs.univer.ai/overview/features/docs) · 57 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| DO-01 | Full · OSS | Implemented | D1 | Mix fonts and sizes across adjacent runs, then edit at the boundary. |
| DO-02 | Full · OSS | Implemented | D1 | Combine raised and lowered text, highlighting and strikeout through paste. |
| DO-03 | Full · OSS | Implemented | D1 | Align a paragraph and verify independent first-line and hanging indents. |
| DO-04 | Full · OSS | Implemented | D1 | Change paragraph spacing around a page break and inspect both pages. |
| DO-05 | Full | Partially implemented | D1 | Preserve shading, dividers and edge strokes across adjacent paragraphs. |
| DO-06 | Full | Implemented | D1 | Replace a phrase crossing two runs and retain unaffected formatting. |
| DO-07 | Full · OSS | Missing | D1 | Count characters and words in a selection containing punctuation and non-Latin text. |
| DO-09 | Partial | Partially implemented | D1 | Align headings and page references using tab leaders. |
| DO-10 | Full | Missing | D1 | Paste a code sample, change language styling and preserve indentation. |
| DO-11 | Full · OSS | Implemented | D1 | Modify a named heading style and verify all inheriting paragraphs. |
| DO-12 | Full · OSS | Implemented | D1 | Nest numbered items, interrupt a list and resume numbering. |
| DO-13 | Full · OSS | Missing | D1 | Toggle an item, reorder its parent and check completion state after undo. |
| DO-14 | Full | Missing | D1 | Collapse a heading, move the subtree and reveal the original content. |
| DO-15 | Full | Implemented | D1 | Regenerate the contents page after moving a section and follow each destination. |
| DO-16 | Full · OSS | Implemented | D1 | Navigate an outline after inserting duplicate heading titles. |
| DO-17 | Full · OSS | Implemented | D2 | Change paper dimensions and orientation and verify the print box. |
| DO-18 | Full · OSS | Implemented | D2 | Apply a different margin to the second section only. |
| DO-19 | Full | Implemented | D2 | Insert a hard break and a new section and distinguish them after export. |
| DO-20 | Full | Implemented | D2 | Flow text into columns and balance content around a forced break. |
| DO-21 | Full · OSS | Implemented | D2 | Differentiate opening, even and odd running heads within a section. |
| DO-22 | Full | Partially implemented | D2 | Keep a heading near its text and avoid a single orphan line. |
| DO-23 | Full · OSS | Missing | D2 | Switch to continuous editing, resize the viewport and restore print layout. |
| DO-24 | Full · OSS | Implemented | D2 | Restart numbering and verify page count after another page is inserted. |
| DO-26 | Full | Missing | D2 | Check language-specific line breaks with hyphenation on and off. |
| DO-27 | Full | Missing | D2 | Place a translucent image and a text mark behind page content. |
| DO-28 | Partial | Partially implemented | D2 | Apply a section border and check its supported placement on facing pages. |
| DO-29 | Full | Partially implemented | D3 | Move a table row, insert a column and check retained cell IDs. |
| DO-30 | Full | Implemented | D3 | Split a merged area and verify undo restores its spans. |
| DO-31 | Full | Implemented | D3 | Resize a column and inspect cell alignment, fills and shared edges. |
| DO-32 | Full | Implemented | D3 | Repeat headings across pages and control whether a long row can split. |
| DO-33 | Partial | Partially implemented | D3 | Edit a cell inside an imported nested table and reopen the file. |
| DO-34 | Full | Missing | D3 | Sort a mixed numeric column while preserving the table heading. |
| DO-37 | Full · OSS | Implemented | D3 | Insert a picture at a paragraph anchor and resize it. |
| DO-38 | Full | Partially implemented | D3 | Crop and rotate a wrapped picture near a page break. |
| DO-39 | Full | Partially implemented | D3 | Edit an anchored text box and move its connector and neighboring text. |
| DO-40 | Partial | Missing | D3 | Display an imported diagram group, preserve its part and disclose fallback rendering. |
| DO-41 | Full | Partially implemented | C1 | Edit the values behind an inserted chart and reopen the document. |
| DO-42 | Full | Missing | E1 | Change an input inside an embedded sheet and verify recalculation in place. |
| DO-43 | Full | Missing | D4 | Edit a fraction with nested radicals and compare the exported equation structure. |
| DO-44 | Full | Implemented | D4 | Add a footnote before another and verify numbering and page placement. |
| DO-45 | Full | Partially implemented | D4 | Move a section and verify endnotes at the intended boundary. |
| DO-46 | Full | Partially implemented | D4 | Rename a bookmark and follow the link after a paragraph move. |
| DO-51 | Partial | Partially implemented | D4 | Update page, contents and date fields while preserving unsupported instructions. |
| DO-52 | Full | Missing | D5 | Select a status value and reject an option outside the allowed set. |
| DO-53 | Partial | Partially implemented | D5 | Instantiate a saved document block twice and obtain independent IDs. |
| DO-54 | Full | Missing | D5 | Fill a restricted form, verify lock semantics and preserve unknown content controls. |
| DO-56 | Full | Partially implemented | D5 | Populate the same template twice without duplicating repeated sections. |
| DO-57 | Full | Implemented | L1 | Maintain another user's caret while inserting paragraphs before it. |
| DO-58 | Full · OSS | Implemented | L1 | Keep a discussion anchored while splitting and joining the cited sentence. |
| DO-59 | Full | Implemented | L2 | Restore an earlier document and reopen the immediately preceding version. |
| DO-61 | Full | Partially implemented | R3 | Compare two independent documents and inspect insertions, moves and formatting. |
| DO-63 | Full | Partially implemented | L2 | Type offline, reconnect after a concurrent change and resolve overlaps. |
| DO-64 | Full | Implemented | L1 | Check viewing, commenting and editing with separate accounts. |
| DO-67 | Full | Implemented | X1 | Save a DOCX with sections, tables and fields and reopen in Word. |
| DO-68 | Full | Missing | X2 | Convert an older binary document and account for every unsupported element. |
| DO-72 | Full | Implemented | D2 | Print selected pages and compare their order and line endings. |
| DO-73 | Full | Implemented | X1 | Compare PDF output with page count, numbers, text locations and font diagnostics. |

### A.3. [Slides](https://docs.univer.ai/overview/features/slides) · 42 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| SL-01 | Full | Implemented | T1 | Duplicate and rearrange slides without losing references, then delete one. |
| SL-02 | Full | Partially implemented | T1 | Resize the slide canvas and verify object anchors in portrait orientation. |
| SL-03 | Full | Implemented | T1 | Switch from a solid background to a gradient and a picture. |
| SL-04 | Full | Implemented | T1 | Undo a group move and redo it after navigating between slides. |
| SL-05 | Partial | Partially implemented | T1 | Import a theme, preserve font and color inheritance and reopen it. |
| SL-06 | Partial | Partially implemented | T1 | Create from two imported layouts and retain master placeholders on export. |
| SL-07 | Full | Implemented | T1 | Hide a slide during playback and restore it to the sequence. |
| SL-09 | Full | Implemented | T1 | Renumber after moving a slide and check footer settings. |
| SL-10 | Full | Implemented | T1 | Edit multiple styled runs inside a title and retain paragraph settings. |
| SL-11 | Full | Implemented | T1 | Change a hanging indent and spacing across selected paragraphs. |
| SL-12 | Full | Implemented | T1 | Indent and reorder a numbered list and verify numbering. |
| SL-13 | Full | Missing | T1 | Copy appearance between objects while keeping target text and identity. |
| SL-16 | Full | Partially implemented | T1 | Rotate text flow into vertical layout and check the insertion caret. |
| SL-17 | Full | Implemented | T1 | Shrink an overflowing title and report the remaining clipped text. |
| SL-19 | Full | Implemented | T2 | Replace a bitmap and retain crop position and aspect ratio. |
| SL-20 | Full | Missing | T2 | Insert scalable vector artwork, zoom and compare export fallback. |
| SL-21 | Partial | Partially implemented | T2 | Change a picture's shadow, glow and outline and inspect the rendered bounds. |
| SL-22 | Full | Partially implemented | T2 | Move two linked shapes and check connector endpoints. |
| SL-23 | Full | Implemented | T2 | Nest and dissolve a group without changing screen coordinates. |
| SL-24 | Full | Implemented | T2 | Distribute unequal objects and change their stacking order. |
| SL-25 | Full | Implemented | T2 | Edit gradient stops and dash patterns and round-trip the geometry. |
| SL-26 | Full | Missing | T3 | Promote, move and relabel diagram nodes, then switch the layout. |
| SL-27 | Partial | Missing | T2 | Combine overlapping supported shapes and compare filled regions after undo. |
| SL-29 | Full | Implemented | T2 | Edit row and column structure in a slide table. |
| SL-30 | Full | Implemented | T2 | Split a previously merged area and edit a new cell. |
| SL-31 | Full | Implemented | T2 | Change a shared table border and retain cell text styles. |
| SL-32 | Full | Partially implemented | C1 | Reorder chart series and edit data without losing the chart's anchor. |
| SL-33 | Full | Partially implemented | E1 | Refresh a linked table and chart from a changed spreadsheet. |
| SL-34 | Full | Missing | E1 | Edit a model in the slide and verify the deck and model histories. |
| SL-36 | Partial | Partially implemented | T2 | Change the destination of a link on part of a text run. |
| SL-38 | Full | Missing | T4 | Choose a native page transition and replay it with reduced motion enabled. |
| SL-46 | Full | Implemented | T4 | Present full screen, jump, skip and escape while preserving the editor selection. |
| SL-47 | Full | Implemented | T4 | Edit a speaker note and keep it out of audience output. |
| SL-48 | Partial | Missing | T4 | Display notes and the next slide separately from the audience window. |
| SL-51 | Full | Implemented | L1 | Move a shape while a collaborator selects another and compare final positions. |
| SL-52 | Full | Implemented | L1 | Reply to a comment attached to a shape that was regrouped. |
| SL-53 | Full | Implemented | L2 | Restore an earlier slide order and compare the resulting deck. |
| SL-55 | Full | Partially implemented | X2 | Open both PPT and PPTX versions of a sample and compare the object inventory. |
| SL-56 | Full | Implemented | X1 | Export PPTX and verify editable diagrams, notes and charts in PowerPoint. |
| SL-61 | Full | Partially implemented | T4 | Print regular pages, compact handouts and annotated presenter pages. |
| SL-64 | Partial | Partially implemented | T4 | Export a single slide to a bitmap at two resolutions. |
| SL-66 | Partial | Partially implemented | T2 | Add an alternative description to a non-text object and retain it after export. |

### A.4. [Boards](https://docs.univer.ai/overview/features/canvas) · 35 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| BO-01 | Full | Missing | B1 | Pan and zoom between distant objects without moving their world coordinates. |
| BO-02 | Full | Missing | B1 | Move a parent frame across the canvas and keep its children aligned. |
| BO-03 | Full | Missing | B1 | Resize lanes around existing objects and inspect their membership. |
| BO-04 | Full | Missing | B1 | Align several grouped shapes with different local rotations. |
| BO-05 | Full | Missing | B1 | Send a group behind another and compare hit testing with the visible stack. |
| BO-06 | Full | Missing | B1 | Lock an object against an accidental move and restore its previous position. |
| BO-07 | Partial | Missing | B1 | Duplicate an entire saved board and verify new independent object identities. |
| BO-08 | Full | Missing | B2 | Style a label and edit it at high magnification. |
| BO-09 | Full | Missing | B2 | Insert a picture and resize it while preserving proportions. |
| BO-10 | Full | Missing | B2 | Draw a freehand stroke and undo it as a single action where supported. |
| BO-11 | Full | Missing | B2 | Switch shape styles and keep the text centered. |
| BO-12 | Full | Missing | B2 | Move a labeled arrow and reroute it after moving an endpoint. |
| BO-13 | Full | Missing | B2 | Create a sticky note, wrap its contents and change its background. |
| BO-14 | Full | Missing | B3 | Add a branch to a mind map and recompute the subtree layout. |
| BO-15 | Full | Missing | B3 | Turn a Mermaid flow into editable nodes and reconnect two of them. |
| BO-16 | Full | Missing | B3 | Draw typed associations and attach messages to sequence lifelines. |
| BO-17 | Full | Missing | B3 | Import class and entity relationships, then rename one entity. |
| BO-18 | Full | Missing | B4 | Move a card to a different status and verify the record view follows. |
| BO-19 | Partial | Missing | B4 | Show a project schedule through an embedded record view. |
| BO-20 | Full | Missing | B4 | Edit cells in a native board table and resize one row. |
| BO-21 | Full | Missing | B4 | Filter an embedded record collection and group it on the board. |
| BO-22 | Full | Missing | B4 | Change a record value and reconcile its derived summary. |
| BO-23 | Full | Missing | B4 | Edit a sheet inside a frame and recalculate without leaving the board. |
| BO-24 | Full | Missing | B4 | Create a chart on the board from a selected dataset. |
| BO-25 | Full | Missing | B4 | Change a chart input and check redraw at two zoom levels. |
| BO-26 | Full | Missing | L1 | Edit separate frames together and display remote pointers. |
| BO-27 | Full | Missing | L1 | Resolve a thread anchored to a moved board element. |
| BO-28 | Full | Missing | L1 | Confirm that all three file roles behave consistently in the board editor. |
| BO-29 | Full | Missing | L2 | Restore a previous frame hierarchy and inspect the changes. |
| BO-40 | Partial | Missing | B4 | Hide a frame for presentation and show it again without altering permissions. |
| BO-43 | Full | Missing | B4 | Save a board with references and reopen every supported object as editable. |
| BO-44 | Full | Missing | B4 | Reopen local changes offline and later reconcile shared changes. |
| BO-45 | Full | Missing | B4 | Export a cropped region to PNG at a chosen scale. |
| BO-46 | Full | Missing | B4 | Export a JPEG with a predictable background and dimensions. |
| BO-49 | Full | Missing | B4 | Convert a board frame to PPTX and reopen supported objects as native shapes. |

### A.5. [Relational tables](https://docs.univer.ai/overview/features/relational-table) · 46 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| RT-01 | Full | Missing | A1 | Validate contact fields separately from ordinary text and URLs. |
| RT-02 | Full | Missing | A1 | Sort nullable currency and date values with their original precision. |
| RT-03 | Full | Missing | A1 | Rename an option without losing existing single and multiple choices. |
| RT-04 | Full | Missing | A1 | Toggle a flag and enforce the configured rating bounds. |
| RT-05 | Full | Missing | A1 | Assign a person and display the record correctly after membership changes. |
| RT-06 | Full | Missing | A1 | Attach a file and image, then restore a prior revision of the record. |
| RT-07 | Full | Missing | A1 | Separate creation and modification metadata after a collaborator edits. |
| RT-08 | Full | Missing | A1 | Create simultaneous records and verify unique generated numbers. |
| RT-12 | Full | Missing | A2 | Connect records across two tables in the same file. |
| RT-13 | Full | Missing | A2 | Add and remove several links from one record and reconcile reverse links. |
| RT-14 | Full | Missing | A2 | Reparent a subtree and reject a cycle. |
| RT-15 | Partial | Missing | A2 | Read a value from a related record using a formula. |
| RT-16 | Partial | Missing | A2 | Recalculate a related sum after a child record is moved. |
| RT-17 | Partial | Missing | A2 | Count a changing set of valid related records and handle broken links. |
| RT-18 | Full | Missing | A2 | Change a computed field's expression and verify recalculation order. |
| RT-19 | Full | Missing | A3 | Edit a grid with thousands of rows while retaining scroll position. |
| RT-20 | Full | Missing | A3 | Drag a card between groups and update the underlying field once. |
| RT-21 | Full | Missing | A3 | Move a calendar item through a time-zone boundary. |
| RT-22 | Full | Missing | A3 | Change the cover field for a gallery of records. |
| RT-24 | Full | Missing | A3 | Resize a task on the project schedule and verify its dates. |
| RT-25 | Full | Missing | A3 | Link two scheduled tasks and report conflicting constraints. |
| RT-26 | Full | Missing | A3 | Compare current dates with an unchanged baseline after rescheduling. |
| RT-28 | Partial | Missing | A4 | Submit a form through the host and trace the created entry. |
| RT-29 | Partial | Missing | A4 | Make one form field conditionally required and check both branches. |
| RT-30 | Partial | Missing | A4 | Open a shared form only for an audience allowed by the deployment. |
| RT-31 | Full | Missing | A3 | Combine two predicates and recover the original view after clearing them. |
| RT-32 | Full | Missing | A3 | Sort on a second key and keep the first key stable. |
| RT-33 | Full | Missing | A3 | Group on a nullable field and reconcile subtotals. |
| RT-34 | Full | Missing | A3 | Apply conditional styling without changing any stored records. |
| RT-35 | Full | Missing | A4 | Present a chart and metric from one revision of a filtered view. |
| RT-36 | Full | Missing | A4 | Aggregate by dimension and compare against a known grouping. |
| RT-37 | Full | Missing | A4 | Filter the entire dashboard and verify consistent totals across widgets. |
| RT-38 | Partial | Missing | A4 | Assemble a host interface from views and dashboard controls. |
| RT-39 | Partial | Missing | A4 | Configure a record detail panel and verify its field order follows the view. |
| RT-40 | Full | Missing | A4 | Register a custom field display and remove the extension cleanly. |
| RT-41 | Full | Missing | L1 | Edit separate fields on the same row and verify convergence. |
| RT-42 | Full | Missing | L1 | Attach a thread to a record and keep it after reordering. |
| RT-43 | Full | Missing | L2 | Compare and restore an earlier field configuration and record set. |
| RT-44 | Full | Missing | L1 | Check read and edit roles through the UI and record API. |
| RT-45 | Full | Missing | A1 | Allow one field to be changed while another table remains read-only. |
| RT-49 | Full | Missing | A4 | Import typed rows from a workbook and inspect coercion warnings. |
| RT-50 | Full | Missing | A4 | Export the selected table with correct delimiters and column order. |
| RT-51 | Full | Missing | A4 | Create, query and update through stable record IDs and cursors. |
| RT-52 | Full | Missing | A4 | Replay an externally scheduled one-way update without duplicates. |
| RT-53 | Full | Missing | A4 | Detect simultaneous changes on both sides of a host-managed sync. |
| RT-54 | Full | Missing | A4 | Combine two data sources, preserve origin and report duplicate keys. |

### A.6. [PDF](https://docs.univer.ai/overview/features/pdf) · 34 targets

| Target | Univer | Agent Office | Work | Acceptance scenario |
| --- | --- | --- | --- | --- |
| PD-01 | Full | Partially implemented | P1 | Open a mixed vector and scanned document and render selected pages. |
| PD-02 | Full | Missing | P1 | Navigate using thumbnails while only visible pages are loaded at full size. |
| PD-03 | Full | Partially implemented | P1 | Zoom around a selected point and navigate to a page number. |
| PD-04 | Full | Missing | P1 | Locate selectable text across adjacent runs on a rotated page. |
| PD-05 | Partial | Missing | P1 | Write hierarchical destinations into a generated PDF and reopen them. |
| PD-06 | Partial | Missing | P1 | Change an existing web or page target and verify navigation. |
| PD-08 | Full | Missing | P2 | Add a text box and reopen it for another edit. |
| PD-09 | Full | Missing | P2 | Modify a subset of glyphs and report any font substitution. |
| PD-10 | Full | Missing | P2 | Resize and move text within the visible crop. |
| PD-11 | Full | Missing | P2 | Edit selectable text in an imported document and verify the old run was replaced. |
| PD-12 | Partial | Missing | P2 | Find matching text and target a supported occurrence for editing. |
| PD-13 | Full | Missing | P2 | Undo and redo a text change after navigating away. |
| PD-14 | Full | Missing | P2 | Insert a bitmap and check its saved dimensions. |
| PD-15 | Full | Missing | P2 | Move and scale a picture relative to page coordinates. |
| PD-16 | Full | Missing | P2 | Rotate a picture without moving its center. |
| PD-17 | Full | Missing | P2 | Crop an image and preserve its intended visible area. |
| PD-18 | Full | Missing | P2 | Reorder overlapping content and verify printed stacking. |
| PD-19 | Full | Missing | P3 | Insert a blank page and check subsequent destinations. |
| PD-20 | Full | Missing | P3 | Remove a page and report any broken references. |
| PD-21 | Full | Missing | P3 | Reorder pages and keep annotations on their original targets. |
| PD-22 | Full | Missing | P3 | Rotate a page permanently and reopen it. |
| PD-23 | Full | Missing | P3 | Combine documents with different page sizes and duplicate resource names. |
| PD-24 | Partial | Missing | P3 | Extract a page subset through the SDK and open it independently. |
| PD-25 | Partial | Missing | P3 | Adjust supported crop regions and disclose any export limitation. |
| PD-29 | Full | Missing | P4 | Highlight a wrapped phrase and preserve the annotation geometry. |
| PD-30 | Full | Missing | P4 | Underline selected text on a rotated page. |
| PD-31 | Full | Missing | P4 | Strike through text across multiple spans. |
| PD-32 | Full | Missing | P4 | Draw an ink annotation and reopen the original path. |
| PD-36 | Full | Missing | P4 | Fill existing form fields and compare stored values and visible appearances. |
| PD-44 | Full | Missing | P3 | Save an edited PDF and verify both content and geometry in a second reader. |
| PD-48 | Full | Missing | P3 | Print a page range and compare its visible bounds. |
| PD-49 | Partial | Missing | P4 | Place a searchable layer on a scan using a configured OCR provider. |
| PD-50 | Partial | Missing | P4 | Create editable recognized text with source coordinates and uncertainty. |
| PD-53 | Partial | Missing | P4 | Batch-process a directory through a host and resume a partially failed job. |


## Appendix B. Calculation and chart implementation registers

### B.1. Formula inventory

Source · [Univer formula table](https://docs.univer.ai/guides/sheets/features/core/formula) compared with `packages/sheet/src/calculator/function-list.ts:388`. All 528 listed names were checked. Dots in local names were matched to underscores in the source. Distinct historical names were kept separate. The following inventory uses the table’s identifier spellings for reconciliation. Resolve the actual parser spelling from independent fixtures before implementation.

| Family | Reference | Local name match | Investigate | Package |
| --- | ---: | ---: | ---: | --- |
| Extra array operations | 2 | 0 | 2 | F1 |
| Compatibility names | 38 | 10 | 28 | F3 |
| Cube data | 7 | 0 | 7 | F4 |
| Database functions | 12 | 0 | 12 | F3 |
| Dates and time | 27 | 24 | 3 | F1 |
| Engineering | 57 | 0 | 57 | F3 |
| Finance | 55 | 35 | 20 | F2 |
| Information | 25 | 17 | 8 | F1 |
| Logic | 19 | 19 | 0 | F1 |
| Lookup and references | 37 | 27 | 10 | F1, F4 and S4 |
| Math | 82 | 34 | 48 | F3 |
| Statistics | 113 | 42 | 71 | F3 |
| Text | 48 | 29 | 19 | F1 |
| Add-in and currency | 3 | 0 | 3 | F2 and F4 |
| Web | 3 | 0 | 3 | F4 |
| **Total** | **528** | **237** | **291** | |

### B.2. All 291 unmatched identifiers

Triage each as missing local calculation, recognized alias, different semantics, external provider or reference behavior awaiting verification. An identifier on this list alone does not authorize executing native extensions, making network calls from an engine or returning a cached value as a successful recalculation. For a family unavailable in Excel use a documented alternative and an independently derived expected result. The test engine must name its reference.

**Extra array operations · 2**

`ARRAY_CONSTRAIN`, `FLATTEN`

**Compatibility names · 28**

`BETADIST`, `BETAINV`, `BINOMDIST`, `CHIDIST`, `CHIINV`, `CHITEST`, `CONFIDENCE`, `COVAR`, `CRITBINOM`, `EXPONDIST`, `FDIST`, `FINV`, `FTEST`, `GAMMADIST`, `GAMMAINV`, `HYPGEOMDIST`, `LOGINV`, `LOGNORMDIST`, `NEGBINOMDIST`, `NORMDIST`, `NORMINV`, `NORMSINV`, `POISSON`, `TDIST`, `TINV`, `TTEST`, `WEIBULL`, `ZTEST`

**Cube data · 7**

`CUBEKPIMEMBER`, `CUBEMEMBER`, `CUBEMEMBERPROPERTY`, `CUBERANKEDMEMBER`, `CUBESET`, `CUBESETCOUNT`, `CUBEVALUE`

**Database functions · 12**

`DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`

**Dates and time · 3**

`EPOCHTODATE`, `TIMEVALUE`, `TO_DATE`

**Engineering · 57**

`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`, `BIN2DEC`, `BIN2HEX`, `BIN2OCT`, `BITAND`, `BITLSHIFT`, `BITOR`, `BITRSHIFT`, `BITXOR`, `COMPLEX`, `CONVERT`, `DEC2BIN`, `DEC2HEX`, `DEC2OCT`, `DELTA`, `ERF`, `ERF_PRECISE`, `ERFC`, `ERFC_PRECISE`, `GESTEP`, `HEX2BIN`, `HEX2DEC`, `HEX2OCT`, `IMABS`, `IMAGINARY`, `IMARGUMENT`, `IMCONJUGATE`, `IMCOS`, `IMCOSH`, `IMCOT`, `IMCOTH`, `IMCSC`, `IMCSCH`, `IMDIV`, `IMEXP`, `IMLN`, `IMLOG`, `IMLOG10`, `IMLOG2`, `IMPOWER`, `IMPRODUCT`, `IMREAL`, `IMSEC`, `IMSECH`, `IMSIN`, `IMSINH`, `IMSQRT`, `IMSUB`, `IMSUM`, `IMTAN`, `IMTANH`, `OCT2BIN`, `OCT2DEC`, `OCT2HEX`

**Finance · 20**

`ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `COUPDAYSNC`, `DOLLARDE`, `DOLLARFR`, `FVSCHEDULE`, `INTRATE`, `ISPMT`, `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `PDURATION`, `PRICEDISC`, `PRICEMAT`, `RECEIVED`, `TBILLEQ`, `YIELDDISC`, `YIELDMAT`

**Information · 8**

`INFO`, `ISBETWEEN`, `ISDATE`, `ISEMAIL`, `ISOMITTED`, `ISURL`, `SHEET`, `SHEETS`

**Lookup and references · 10**

`AREAS`, `CHOOSECOLS`, `CHOOSEROWS`, `EXPAND`, `FORMULATEXT`, `GETPIVOTDATA`, `IMAGE`, `RTD`, `WRAPCOLS`, `WRAPROWS`

**Math · 48**

`ACOS`, `ACOSH`, `ACOT`, `ACOTH`, `ARABIC`, `ASIN`, `ASINH`, `ATAN`, `ATAN2`, `ATANH`, `BASE`, `CEILING_PRECISE`, `COMBIN`, `COMBINA`, `COS`, `COSH`, `COT`, `COTH`, `CSC`, `CSCH`, `DECIMAL`, `DEGREES`, `EVEN`, `FACT`, `FACTDOUBLE`, `FLOOR_PRECISE`, `GCD`, `ISO_CEILING`, `LCM`, `MDETERM`, `MULTINOMIAL`, `MUNIT`, `ODD`, `RADIANS`, `RANDARRAY`, `ROMAN`, `ROUNDBANK`, `SEC`, `SECH`, `SERIESSUM`, `SIN`, `SINH`, `SQRTPI`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `TAN`, `TANH`

**Statistics · 71**

`AVEDEV`, `AVERAGE_WEIGHTED`, `BETA_DIST`, `BETA_INV`, `BINOM_DIST`, `BINOM_DIST_RANGE`, `BINOM_INV`, `CHISQ_DIST`, `CHISQ_DIST_RT`, `CHISQ_INV`, `CHISQ_INV_RT`, `CHISQ_TEST`, `CONFIDENCE_NORM`, `CONFIDENCE_T`, `DEVSQ`, `EXPON_DIST`, `F_DIST`, `F_DIST_RT`, `F_INV`, `F_INV_RT`, `F_TEST`, `FISHER`, `FISHERINV`, `FORECAST_ETS`, `FORECAST_ETS_CONFINT`, `FORECAST_ETS_SEASONALITY`, `FORECAST_ETS_STAT`, `FREQUENCY`, `GAMMA`, `GAMMA_DIST`, `GAMMA_INV`, `GAMMALN`, `GAMMALN_PRECISE`, `GAUSS`, `HYPGEOM_DIST`, `KURT`, `LOGEST`, `LOGNORM_DIST`, `LOGNORM_INV`, `MARGINOFERROR`, `MODE_MULT`, `MODE_SNGL`, `NEGBINOM_DIST`, `PEARSON`, `PERCENTILE_EXC`, `PERCENTRANK_EXC`, `PERCENTRANK_INC`, `PERMUT`, `PERMUTATIONA`, `PHI`, `POISSON_DIST`, `PROB`, `QUARTILE_EXC`, `RANK_AVG`, `SKEW`, `SKEW_P`, `STANDARDIZE`, `STDEVA`, `STDEVPA`, `STEYX`, `T_DIST`, `T_DIST_2T`, `T_DIST_RT`, `T_INV`, `T_INV_2T`, `T_TEST`, `TRIMMEAN`, `VARA`, `VARPA`, `WEIBULL_DIST`, `Z_TEST`

**Text · 19**

`ASC`, `ARRAYTOTEXT`, `BAHTTEXT`, `DBCS`, `FINDB`, `LEFTB`, `LENB`, `MIDB`, `NUMBERSTRING`, `PHONETIC`, `REGEXEXTRACT`, `REGEXMATCH`, `REGEXREPLACE`, `REPLACEB`, `RIGHTB`, `SEARCHB`, `UNICHAR`, `UNICODE`, `VALUETOTEXT`

**Add-in and currency · 3**

`CALL`, `EUROCONVERT`, `REGISTER_ID`

**Web · 3**

`ENCODEURL`, `FILTERXML`, `WEBSERVICE`

### B.3. Chart acceptance groups

The additional [think-cell chart inventory](#c2-chart-inventory) shares these primitives and adds Decks controls and data workflows.

Source · [Univer chart comparison](https://docs.univer.ai/overview/features/charts). Row numbers follow the reference order. The 19 local constructor kinds include purpose-built finance variants. Create the mapping by actual behavior. Avoid assuming a missing family based on raw counts.

| Rows | Work | Plot group | Specific fixture check |
| --- | --- | --- | --- |
| 01–03 | C1 | Vertical bars side by side, stacked and normalized | Use one dataset with negative values and verify each stack and denominator. |
| 04–06 | C3 | Depth projection of the three column modes | Check plane order, projection and category labels at two sizes. |
| 07–09 | C1 | Horizontal bars in the three corresponding modes | Verify category order, clipped labels and mixed signs. |
| 10–12 | C3 | Depth projection for the horizontal modes | Check overlap and selection against the projected shapes. |
| 13–14 | C1, C3 | Flat and projected line series | Distinguish missing values from zeros and verify series order. |
| 15–17 | C1 | Independent, stacked and normalized areas | Test a missing sample and a zero-total category. |
| 18–20 | C3 | Projected area variants | Verify contours and labels remain tied to their series. |
| 21–22 | C1 | Sector and ring plots | Verify angular totals, hole size and hidden categories. |
| 23–24 | C2 | Secondary sectors and secondary bars for small categories | Reconcile the grouped slice with the second plot and prevent double counting. |
| 25 | C3 | Depth-rendered sectors | Check perspective, edge ordering and annotation anchors. |
| 26–27 | C1 | XY positions and sized points | Check numeric axes, radius scaling and overlapping selections. |
| 28 | C2 | Radial comparisons | Keep spoke order and close the series correctly. |
| 29 | C1 | Mixed mark types | Bind line and bar measures to their chosen axes and units. |
| 30–32 | C2 | Binned frequencies, quartile summaries and Pareto ordering | Check boundaries, outliers and the cumulative percentage against an independent table. |
| 33 | C2 | Financial candles | Verify trading-date order and open, high, low and close semantics. |
| 34–35 | C2 | Nested rectangles and concentric hierarchy sectors | Conserve parent totals and retain stable identities after reordering. |
| 36–37 | C2, C1 | Stage funnel and cumulative bridge | Check stage ordering, signed movements, subtotal resets and the final value. |
| 38–40 | C3 | Node graph, proportional flow bands and circular relationships | Keep layout repeatable and reconcile edge weights and direction. |
| 41–43 | C3 | Color matrix, weighted words and dial indicator | Test color domain, placement collisions and the scale of the pointer. |

### B.4. Evidence handoff

The maintainer for each package should report the fixture IDs, commit, run environment, coverage by surface and remaining limitations. The release owner should publish exact versions, excluded cases and reasons, representative exported files, measured reliability and independently reproducible failures. Archive the previous manifest whenever the benchmark version changes.

## Appendix C. Decks with think-cell chart coverage

**Decision** · Build the full chart experience inside Agent Office Decks. Use Agent Office Sheets as the calculation and data source. Make each chart editable through the canvas, keyboard, SDK and agent, with consistent data and layout in presentation mode, PowerPoint and PDF. Require no think-cell installation, service, data format or runtime.

**Current feature ratings** · SH-55, DO-41, SL-32 and SL-33 are partial. For the full think-cell workflow, TC01–05 and TC08–14 are partial starting points. TC06–07 and TC15 need new implementations. The 19 starter kinds in `packages/draw/src/charts/new-chart.ts` do not imply 19 complete menu workflows. Complete the source mapping, direct manipulation, layout, refresh and export tests separately for every family. Reuse the existing shared chart edits and versioned links. A chart thumbnail or Office fallback cannot satisfy an editing test.

**Current verdict** · The present implementation is a sound starting point, with real cross-file data links. It cannot yet deliver the full workflow. A recurring reporting deck should be able to accept the next quarter of data, recalculate every dependent chart and annotation, flag conflicts, and retain a director’s edits to the slide. Make that the test of completion.

[Code evidence](#c1-what-decks-does-today) · [Chart inventory](#c2-chart-inventory) · [Compositions](#c3-named-compositions) · [Customisation](#c4-customisation-and-direct-editing) · [Sheet links](#c5-sheet-linking-and-refresh) · [PowerPoint](#c6-powerpoint-and-round-trips) · [Build sequence](#c7-implementation-order) · [Release tests](#c8-acceptance-and-reliability)

**Scope and counting.** The [think-cell product page](https://www.think-cell.com/en/product/think-cell-charts) describes over 40 types. Its [insertion menu](https://www.think-cell.com/en/resources/manual/basicconcepts) groups them into 15 entries. I found no official one-to-one numbering for the marketing total. Use the 15 groups below, their orientations, compositions, after-insertion conversions and controls as the documented target. Count distinct user tasks. A new orientation can require separate editing tests while sharing the same maths. Keep the [Univer inventory](https://docs.univer.ai/overview/features/charts) independent. Both sets are mandatory and overlap.

**What to verify before claiming equivalence.** Record source URL, date, product build if known, operating system, input, expected result and supporting example for each case. Compare each documented menu, rotation, contextual command, data layout and conversion against the public manual and release changes. Resolve discrepancies with authorized reference examples if available. Record unknown behavior as unverified. No hands-on competitor benchmark was performed. This plan targets independently authored charts and linked sheets. Reading private add-in state from third-party files, Tableau connectors, image scanning and a replica of the entire add-in suite are separate projects.

### C.1. What Decks does today

Static review of Agent Office `e70b653`. The chart paths below are unchanged from the main plan’s baseline. Paths are relative to the checkout. Tests cited here show the intended cases. They were not rerun during this review.

| Area | Evidence | Implication |
| --- | --- | --- |
| Insert and edit | `packages/deck/src/editor/dialogs.tsx:20–25` reads the shared 19-kind list in `packages/draw/src/charts/new-chart.ts:15–29`. `deck/src/editor/charted.tsx:6–10` hosts the common panel. Remaining paths in this table start at `packages/`. | The editor already reaches the shared constructors, including bridge, football field, totals and growth. Neither the constructor count nor rendering an imported object proves parity. |
| Change the appearance | `draw/src/editor/chart-panel/chart-panel.tsx:23–48`, `axis-part.tsx:12–18`, `series-part.tsx:20–46` and `finance-part.tsx:7–14` offer data, styles, axes, labels, individual marks, totals and growth settings. `deck/src/editor/slide-pointer.ts:128` selects the chart and opens the panel. | Keep the panel. Add picking and dragging of actual marks, labels, breaks, connectors, boundaries and dates. Selecting the outer object alone cannot do this. |
| Model and maths | `draw/src/charts/chart-spec.ts:106–130` defines axes, dots, pie and rings plus finance metadata. `new-chart.ts:90–94` and `change-finance.ts:18–24` restrict bridges to one series and fields to low/high with optional middle. `growth-arrow.ts:15–18` uses an explicit period or category distance. | Add variable widths and calendar items. Generalize the bridge and range models. Keep the existing growth operation for compatibility and offer a date-aware calculation with an explicit basis. |
| Link existing or new charts | `deck/src/editor/file-link-dialog.tsx:12–22` searches spreadsheets and sends one rectangular range in rows or columns. With no selected chart a range creates a column chart. `draw/src/changing/chart-source.ts:12–32,98–132` can also express separate series, label levels and XY/size/text ranges. | Expose the richer data roles in Decks and in a Sheets selection action. Cross-file cell blocks currently omit row and column keys. Retain identities through refresh, including duplicate names. |
| Concrete mismatch to reproduce first | The dialog sends `range`. `draw/src/charts/table-from-cells.ts:48–60` yields a table. `draw/src/edits/chart/set-chart-data.ts:15–21` passes that data through. `draw/src/charts/change-data.ts:82–84,119` requires points for XY charts and sizes for bubbles. | The current dialog path cannot supply the required shape for scatter and bubble charts. Test on a real selected bubble chart before changing it. The points API is the starting point. |
| Refresh workflow | `deck/src/editor/review-panels.tsx:36–47` exposes source navigation, end link and selected or bulk update. `deck/src/edits/links/update-links.ts:9–22` applies the changes. `draw/src/changing/linked-charts.ts:39–55,75–95` re-reads feeds and rejects incompatible data. `draw/src/changing/link-updates.ts:19–30` skips some unavailable inputs on bulk update. | Build on manual update. Add per-object automatic mode, a durable previous dataset, source replacement, grouped status, a reviewable change set and a result for every skipped object. A change notification alone does not refresh the slide. |
| Files and return from Office | `deck/src/model/charts.ts:42–57,94–109` handles chart parts, workbook and overlays. `deck/src/layout/draw-frame.ts:17–22` distinguishes newer and retained charts. `deck/src/returned/taken-chart.ts:11–46` compares returned data and raises linked changes for review. | A model saved only in a transient editor store will disappear. Extend the file and return paths at the same time. Newer cached values and placeholders have separate support levels. |
| Existing proof and limits | `checks/src/charts/linked-charts.test.ts:76–166` covers growing data, names, style, derived charts, scatter, refusals, copies and undo. `charts-on-slides.test.ts:62–156` covers workbook agreement, axes, identity and copies. `docs/implementation-plan.md:728–736` lists fixed computed bars and external workbook constraints. `docs/status.md:79–81` limits the Office evidence. | Extend the current suite. Do not count an XML pass as proof of editability in PowerPoint. |

### C.2. Chart inventory

**Base** means a relevant constructor exists. **Partial** means a narrower implementation or related primitive exists. **New** means a dedicated editable model or workflow is needed. These are planning classifications for the starting point. Every row must pass manual and linked authoring, restyling, update, undo, copy, reopen and export. The TC identifiers below are local test IDs.

| ID | Menu group and starting point | Required behavior and decisive test |
| --- | --- | --- |
| TC01 | Simple and stacked columns or bars · Base | One or multiple series. Rotate and flip, stack signed values, change global or category order, sort segments, combine small ones into a reversible Other, set gaps and show totals. Refresh after sorting and check identity. |
| TC02 | Percentage columns or bars · Base | Enter absolute values, shares or both. Map each category’s 100% base, support explicit denominators, totals above or below 100%, and simultaneous quantity and share labels. Verify 30 + 50 against a base of 100 stays at 80%. |
| TC03 | Clustered columns or bars · Base | Control spacing within and between groups, reverse groups, map repeated category levels and align comparison labels. A hidden series must not silently become a zero bar. |
| TC04 | Build-up waterfall · Partial | Multiple segments per step, mixed signs, automatic start, end and intermediate sums, editable connectors, reconnect, split flows, movement across zero, horizontal layout and percentage references. Starting at 100, add 30 and −5 together then −15. End at 110. |
| TC05 | Build-down waterfall · Partial | Share the bridge solver with TC04. Solve backwards from an anchored final total, support detached starts and reversed flow. Reconstruct 100 from the prior example. Report conflicting constraints and offer a correction. |
| TC06 | Mekko with units · New | Bind widths independently of heights. Support stacked values, width labels, ridges, ordering, Other and horizontal orientation. Widths 2 and 3 with heights 5 and 10 give a weighted mean of 8. |
| TC07 | Percentage Mekko or Marimekko · New | Compute widths from category totals or explicit bases, normalize heights and draw without gaps. Columns [30,10] and [10,50] occupy 40% and 60% of the width. First segments occupy 30% and 10% of total area. |
| TC08 | Stacked area · Base | Single or stacked area, order and reverse layers, handle blanks and optional interpolation consistently across the stack. Compare a genuine zero with a missing observation. |
| TC09 | Percentage area · Base | Normalize the same input to shares. Exercise explicit bases, blank periods, zero denominators and reordered layers. Never fabricate a valid share for a zero base. |
| TC10 | Line and rotated profile · Base line, new profile workflow | Categorical, numeric and date spacing, markers, smoothing, interpolation per series, secondary scale, end labels and error ranges. Rotate into a profile and check axes, point selection and label direction. |
| TC11 | Combination · Base | Assign series to columns or bars, stack or cluster, lines or profiles, and primary or secondary axis. Support net lines for targets and conversions without losing data. Test margin against revenue in different units. |
| TC12 | Pie and doughnut · Base | Angle, sequence, separation, hole radius through zero, selected-slice alignment, outside labels and leaders, multiple rings. Pin a sector boundary to a quadrant, change its value and retain the chosen boundary. |
| TC13 | Scatter · Base | Independent X/Y ranges per group, symbols and overrides, two point labels, independently scaled axes, fits, partitions and filled regions. Verify duplicate X coordinates and uneven group sizes. |
| TC14 | Bubble · Base | Bind X, Y, size, group and labels. Support area or diameter scaling, global resize, size legend, stacking order and size-weighted linear fit. For sizes 1 and 4, radius ratios must be 1 to 2 or 1 to 4 respectively. |
| TC15 | Gantt or project timeline · New | A chart on a slide with calendar scales, rows, multiple activities, bars, arrows, chevrons, pentagons, milestone symbols and lines, today, brackets, shading and linked date anchors. Move the time window away and back without losing tasks. |

The detailed references cover [columns, profiles, areas and combinations](https://www.think-cell.com/en/resources/manual/column-line-area-charts), [waterfall flows](https://www.think-cell.com/en/resources/manual/waterfall), [both Mekko modes](https://www.think-cell.com/en/resources/manual/mekko), [pie geometry](https://www.think-cell.com/en/resources/manual/pie), [XY and bubble behavior](https://www.think-cell.com/en/resources/manual/scatterbubble) and [linked project timelines](https://www.think-cell.com/en/resources/manual/gantt).

### C.3. Named compositions

Give each of these a gallery entry or a guided conversion and a saved example. Build them from the models above. The [product examples](https://www.think-cell.com/en/product/think-cell-charts) and [conversion guide](https://www.think-cell.com/en/resources/kb/0096) include constructions that would be missed by copying the insert menu alone. Specific thresholds and fixture values below are proposed Agent Office tests.

| Case | What a user can edit | How to prove it works |
| --- | --- | --- |
| CP01 · Butterfly and tornado | Two mirrored bar panels with synchronized scales and common category labels. Sort both sides by a chosen sensitivity measure. | Move or resize either side, then add an item. Identical magnitudes have identical lengths and the category remains aligned. |
| CP02 · Football field | Rotate a profile and bind several independently styled spans to low, midpoint, high and additional estimate series. Keep valuation reference lines and labels. | Extend the current two or three series model to five estimates. Move a bound or edit a middle value, then reorder peers and retain the right spans. |
| CP03 · Candlestick and interval charts | Map dates, open, high, low and close to bodies and whiskers. Also support confidence intervals with editable ends on lines and stacks. Share the financial marks from Univer row 33. | Invert open and close, preserve high and low, show equal ends and flag impossible bounds. |
| CP04 · Pareto | Descending categories, cumulative percentage line on a second axis, optional threshold and stable ties. | Input 2, 5, 3 becomes 5, 3, 2 with cumulative 50%, 80%, 100%. A data edit reorders categories and their highlights. |
| CP05 · Target, benchmark and net line | Show a short horizontal reference per category or a continuous total or average over a mixed chart. | Change one target and verify the reference stays attached to the category when clustered bars move. |
| CP06 · Gauge | Configure a visible arc, limits, bands, remaining arc, value and optional indicator with pie or ring geometry. Share the dial implementation with the Univer target. | Verify minimum, midpoint, maximum and out-of-range states. Spacer sectors stay out of totals and the legend. |
| CP07 · Pie of pie and linked breakdown | Group selected slices into an aggregate and connect it to a second plot or detail view. Connect related slices across periods. | Child values 2 and 3 render as 5 in the parent. Refresh from one source, resize both plots, then expand without double counting. |
| CP08 · Concentric doughnuts | Multiple series, ring order, common slice keys, individual bases and labels. | Reorder one source column and retain angular comparison, color identity and labeled denominators. |
| CP09 · Quadrants, portfolios and shaded regions | Linked or manually placed partitions, captions, shading and fit lines on XY or bubble plots. | Move a trendline to turn it into a manual boundary. Refresh and verify it stays fixed until explicitly fitted again. |
| CP10 · Chart with data table | Support bars, columns, lines, profiles, areas, combinations, waterfalls and Mekko. Move specific categories or series into an aligned table and back, resize or detach it. | Compare plotted and table values after transpose, filtering and resize. Check the linked source and denominator remain consistent. |

For CP10, implement the [linked chart and table behavior](https://www.think-cell.com/en/resources/manual/charts-with-data-tables) beyond the existing switch for a table under a chart. Include numerical and text rows, formulas, cell formatting, striped rows, Harvey balls and checkboxes driven by values. A linked table and a headline can reuse a chart’s dataset even when the chart is hidden.

### C.4. Customisation and direct editing

Treat these as reusable controls with capability rules by plot, orientation and mark type. Each applicable control must be reachable with a pointer, keyboard and typed edit, survive a refresh, and have a reset action. Disable unavailable controls with a reason. Verify the [axis options](https://www.think-cell.com/en/resources/manual/axes), [annotation rules](https://www.think-cell.com/en/resources/manual/chartdecorations), [formatting controls](https://www.think-cell.com/en/resources/manual/format-and-style-charts) and [release changes](https://www.think-cell.com/en/product/whats-new).

1. **Selection and layout.** First click selects a chart. A second click or keyboard traversal selects a series, segment, point, label, line, scale, table cell or timeline item. Provide related-item selection, multi-select, contextual actions, keyboard nudges, snap guides, drag preview, cancel and single-step undo. Store a semantic attachment and relative offsets. Resizing and changing orientation must reflow text, maintain plot alignment and update hit targets.
2. **Scales and comparison.** Support numeric, categorical, date and logarithmic scales where meaningful, custom ticks, baseline, reversal, grid lines, units and secondary axes. Add draggable axis breaks with visible marks and validation. Persist matched scale groups across slides with independent X/Y membership where applicable. A refresh must recompute the group once and flag clipping caused by pinned limits. Unlinking freezes or resets by explicit choice.
3. **Labels and legends.** Allow value, category, series, share, absolute, total, growth, data-cell text, prefixes and suffixes in combination. Preserve formats, locale, scaling, rounding, negative signs and optional zero suppression. Include series-end labels, multi-level categories, leaders, manual line breaks, symbols and legend order. Measure using real font metrics, reserve pinned positions, then lay out remaining labels deterministically. Flag any suppressed labels or overlap. Provide reset per label or chart.
4. **Comparison annotations.** Anchor difference arrows to levels or totals. Support absolute, forward-relative and reverse-relative values with matching arrowheads. Add series connectors, free connectors between meaningful anchors, 100% indicators, reference lines, means and width-weighted means. Recompute when data changes. When an endpoint disappears, mark it for repair. Never reattach to the next row by position.
5. **Growth.** Model total-based CAGR arrows separately from series CAGR labels. Use the category dates with a 30/360 year fraction where specified. For undated categories require a stated interval basis or clearly label period growth. From 100 on June 1, 2024 to 121 on June 1, 2026, expect 10% annually. Treating two adjacent labels as one period gives 21%. Test fractional years, reversed ends, zero and negative inputs with explicit undefined states.
6. **Trends and ranges.** Fit a linear trend for one group or all points and weight the bubble fit by size. For an eligible scatter group include power, exponential, logarithmic, quadratic, cubic and quartic fits. Reject insufficient or invalid observations with an explanation. Restrict movable partitions to linear axes. Attach error bars to chosen series pairs with editable caps, colors, thickness and intervals.
7. **Visual style.** Support theme and explicit colors, source fills when selected, outlines, gradients or patterns where supported, dash styles, line weight, smoothing, marker sets, point overrides, gap, overlap and layer order. Use a predictable priority from template to chart to series to point, with an explicit source-format policy. Save presets without data or access grants. Check dark backgrounds, print, slide master changes and high contrast.
8. **Timeline controls.** Include locale-aware day through year scales, zoom, fiscal/calendar boundaries, merged row headings, item date labels, date-linked edges, milestones shared across rows, non-working intervals and a supplied current date. Seed new linked rows from a chosen row template. Dragging a linked item offers source edit, local override or cancel. The relational-table Gantt may reuse the calendar renderer, but Decks must own slide selection and editing.

### C.5. Sheet linking and refresh

The reference supports [creating and adjusting linked ranges](https://www.think-cell.com/en/resources/manual/exceldatalinks), [automatic and manual updates, revert and replacing sources](https://www.think-cell.com/en/resources/manual/manage-data-links) and a [shared workbook for a slide](https://www.think-cell.com/en/resources/manual/slide-workbooks). Use the following Agent Office design to match these outcomes.

**User paths**

- **From Sheets.** Select a block, table, named range or pivot output. Choose an open or authorized deck, slide, placeholder and chart type. Show a live preview and the source outline. Offer a linked chart, embedded copy or static snapshot. Editing an existing link in Sheets can move or resize its outline, transpose it, include new rows, exclude hidden items and change field assignments.
- **From Decks.** Insert any chart or select an existing one. Search Sheets, click a range, choose a table or supply an address. Show the interpreted data and unmapped fields beside the plot. Adjust headings, totals, units, rows versus columns and source formatting. Support disjoint ranges for roles, repeated labels and independently sized XY groups. Create a local datasheet or a shared slide workbook when there is no source yet.
- **Shared slide workbook.** Use the sheet engine through a provider to evaluate formulas, display a grid and feed several charts, tables and inline figures. Provide move to standalone Sheets, save as XLSX, relink and detach. A slide copy gets an independent local workbook, while explicit external source references retain their identity subject to access checks.
- **Run the reporting cycle.** Show every dependent chart, table and text field grouped by source, slide and status. Jump both ways between the consuming object and its range. Update a selection or all, enable automatic refresh per object or group, revert the last refresh, pause, reconnect, or end a link retaining an authorized snapshot. Replace last quarter’s workbook once for the deck. Show mapped, ambiguous and missing fields before applying.

| Chart data contract | Assignable sheet fields | Refresh invariant |
| --- | --- | --- |
| Categories, lines, bars, areas, pies, tables | Hierarchy, dates, key, series name, values, percent base, unit, text, style and visibility | Preserve manually named series, colors and label positions across reorder. Distinguish excluded, empty, zero and error. |
| Bridge | Category, segment key, signed amount, step role, computed total, optional anchor or reset, reference base | A new driver flows through totals and linked arrows. Imported computed totals are distinct from literal zeros. |
| Mekko | Width or total basis, category, segment, amount or share, group | Resolve widths and heights from one revision. Reject ambiguous bases and report invalid widths. |
| XY and bubble | Point key, group, X, Y, size, label one and two, marker | Equal-length roles within a group. After sorting, highlight and note follow the same point. |
| Intervals and stocks | Company or date, paired bounds, median, marker, open, high, low, close | All endpoints update together. Reject an incomplete pair without partially applying. |
| Timeline | Activity key, title, row, milestone dates, start/end anchors, labels, status | Preserve undated manual items, reuse templates for new activities and show deletions before removing linked anchors. |
| Derived objects | Chart, scale group, calculation, endpoint IDs, numerator, denominator, date basis | No retyping of visible values. Show the source cells and derivation of any label to the agent or reviewer. |

**Engineering contract**

1. Extend the existing link and feed records. Resolve to organization, source file, stable sheet, range or table identity, row and column keys, role mappings, visibility and growth policies, formatting ownership, source revision and destination chart ID. Keep A1 text for display. Use stable source keys for cross-file refresh. Require a mapping preview when replacements or duplicate labels leave identity ambiguous.
2. Distinguish a fixed rectangle, a structural range that follows moves, a growing table and a dynamic calculation result. Preserve exclusions and category order independently from source order. Changes to filters, hidden rows, formatting and formula recalculation can change a chart even when its stored formula text is unchanged.
3. Read a committed, calculated source revision once per authorized group. Capture a revision for each source when several are involved. Derive affected marks, totals, annotations, tables, linked text and shared scales from those same values. Compare before and after, including newly hidden items, changed units, affected slides and layout warnings. A stale or uncertain calculation requires review.
4. Keep manual as the default. Automatic refresh subscribes to committed source changes, coalesces bursts, checks access again and applies only compatible updates. Use the binding version and source revisions to deduplicate retries. If a user changes the mapping or required data during preview, recompute the proposal. Preserve independent edits to color and layout. Never write back into Sheets during refresh.
5. Commit a consistent group as one undoable deck change. Record prior values, source revisions, target version and update provenance. Revert restores the prior data while keeping later unrelated slide edits, then pauses automatic updates. Show any still-newer source. If one object fails inside a defined reporting group, leave that group pending. Report success, skipped items and failures for every group.
6. Distinguish current, changed, refreshing, paused, needs mapping, stale calculation, unavailable and access denied. Use existing missing-number and viewer redaction behavior across editor, thumbnails, history, export, embedded workbooks and agent reads. Do not reveal restricted source names or retain unauthorized caches. A disconnected client should show permitted saved data with a clear freshness state. On reconnect recheck permissions before refreshing.
7. Keep source editing explicit. Choosing Edit source opens the relevant cells. Editing a slide’s local copy offers a clearly identified detach or override. An authorized write-through is a separate E2 transaction with validation, a version check and an audit entry. Reject feedback loops. A report refresh must never modify a financial model.

### C.6. PowerPoint and round trips

**Set two support levels per object.** Every case requires full editing and live Sheet refresh in Agent Office. Separately show what survives in the downloaded PPTX. A user choosing an export must know whether they can change a value in PowerPoint and expect all dependent geometry to follow. An embedded XLSX inside a PPTX is a local data copy. It does not establish a live connection back to an Agent Office file.

| Proposed export path | Expected use | Release test |
| --- | --- | --- |
| Native chart with editable source data | Ordinary columns, bars, lines, areas, combinations, circles and XY plots where Office supports the requested settings | Change a value with PowerPoint Edit Data, save, reopen and compare the picture, data cache, workbook, series order and formats. |
| Native chart with derived series or overlays | Bridges, ranges, benchmark markers, comparison labels and selected composites | Try formula-driven helper data first. Alter raw inputs and verify helpers, marks, arrows and totals recalculate. If overlays or computed bars remain fixed, disclose exactly which ones. Do not mark the whole chart natively editable. |
| Editable PowerPoint shapes or a mixed composition | Prototype for variable-width plots, calendar timelines and complex annotations where native marks cannot represent the chart | Test editable text, grouping, alignment, selection and reshaping in PowerPoint. Preserve recoverable chart meaning for Agent Office. This only passes the shapes column, never the native data-edit column. |
| Static rendition | Explicit preview, PDF, or an acknowledged fallback for an unrepresentable feature | Verify print geometry and label visibility. Keep the full source in Agent Office. Block an editable-only export or ask for an explicit choice before flattening. |

**Resolve the file constraints early.** Prototype a mixed-sign, multi-series waterfall, a variable-width Mekko and a date-linked Gantt before scaling the gallery. For each compare native data, native chart plus editable shapes, and grouped drawing objects against the same values and intended edits. Choose the simplest path that survives real PowerPoint saves. Keep an editable Agent Office model with versioned metadata and object identity. Test whether Office retains the metadata. Reopen a copy with the metadata stripped and report loss honestly. Never rebuild a live link solely from a matching filename or shape position.

**Treat native external Excel links separately.** Preserve existing external workbook relationships on safe edits. For users who want an independent PPTX/XLSX pair, add an explicit export mode with a user-selected workbook, mapped ranges and a relink workflow. Test moving, renaming and sharing both files on supported Office builds. Verify refresh behavior when Excel is closed, the workbook is unavailable, or a user changes the embedded data. Restrict embedded data to authorized inputs. Keep the standalone embedded-copy mode available. Automated refresh of a downloaded PowerPoint from a hosted Agent Office Sheet would require a separately tested connection. The core Decks experience has no such dependency.

**Return to Agent Office.** Compare the exported baseline, returned PowerPoint and current deck by chart and role IDs. Accept independent title and styling changes. If the workbook, linked data, geometry or group membership changed on both sides, offer keep source, accept as detached copy, remap or cancel. Recompute derived elements. Preserve unknown Office parts and existing formulas where safe. Refuse a destructive transformation that cannot maintain references.

### C.7. Implementation order

Start a dedicated Decks track alongside the shared chart and binding work. The following are ordered work packages. Each can ship incrementally behind per-feature availability checks. Do the export experiments in DC01 before committing to any one representation. Verify each new plot end to end before enabling it in the gallery.

| Work | Owner and entry points under `packages/` | Deliverable and exit condition |
| --- | --- | --- |
| DC01 · Inventory and export experiments | Checks, Draw and Decks · `checks/src/charts/office-chains.test.ts`, `deck/src/model/charts.ts` | Register TC01–TC15, CP01–CP10, controls, links and Office evidence separately. Produce three small Office specimens and record which parts remain editable. |
| DC02 · First complete linked chart | Decks and Draw · `deck/src/editor/file-link-dialog.tsx`, `draw/src/changing/chart-source.ts`, `draw/src/edits/chart/set-chart-data.ts` | Reproduce the table/points mismatch. Add role selection and preview for scatter and bubble first. Bind X/Y/size/group/label, update size, retain pinned formatting and undo. Test through the UI and agent. Depends on DC01 cases. |
| DC03 · Persistent bindings | Core, Sheet, Draw and Server · `draw/src/changing/linked-charts.ts`, `link-updates.ts`, `server/src/artifacts/link-states.ts`, `server/src/live/live-links.ts` | Extend the host range provider with stable field and row keys. Add source revision snapshots, role-aware refresh, affected-object preview, batch results and conflict rules. Verify duplicate labels, renamed sheets and changed source shapes. Builds on DC02 and E2. |
| DC04 · Chart model and editing surface | Draw and Decks · `draw/src/charts/chart-spec.ts`, `change-kind.ts`, `plot-space.ts`, `draw-data-labels.ts`, `deck/src/editor/slide-pointer.ts` | Add typed roles, annotation anchors, scale membership and semantic hit regions. Use the same geometry for rendering, interaction and inspection. Complete TC01–03, TC08–12 and CP01, CP03–08 in increments. Starts after DC01, uses DC03 keys. |
| DC05 · Finance and annotations | Draw · `finance-chart.ts`, `change-finance.ts`, `growth-arrow.ts`, `derived.ts`, `data-plan.ts` under `draw/src/charts/` | Introduce a bridge with input segments and constrained subtotal nodes. Solve independent connected runs in either direction. Generate helper series only at output. Complete TC04–05, CP02, differences, totals and dated growth. Validate current single-series files on migration. |
| DC06 · Mekko and analytical plots | Draw · `draw/src/charts/draw-bars.ts`, `draw-lines.ts`, `scale.ts`, `draw-axes.ts` | Use cumulative widths for both rendering and hit tests. Add normalized and absolute modes, ridges, fits, partitions and weighted summaries. Close TC06–07, TC13–14 and CP09. Reuse controls from DC04. |
| DC07 · Timeline | Draw and Decks · `draw/src/charts/chart-spec.ts`, `deck/src/layout/draw-frame.ts` and deck editor | Add a typed calendar with activity rows and named date anchors. Bind to Sheets through DC03. Test TC15 in presentation mode, resize, print and return from Office. This need not wait for the separate records product. |
| DC08 · Report authoring | Sheet, Decks and Server · `draw/src/editor/chart-panel/`, `deck/src/editor/review-panels.tsx`, `draw/src/charts/table-layout.ts` and the Sheets selection menu | Add create-from-Sheets, range handles, shared slide workbook, linked tables, data movement and CP10. Ship automatic refresh once revision checks, revert and pause pass under concurrent editing. |
| DC09 · Office and SDK completion | Draw, Decks, SDK and Checks · `draw/src/charts/read-chart.ts`, `write-chart.ts`, `embedded-workbook.ts`, `deck/src/returned/taken-chart.ts` | For every DC02–08 increment add read, write, return, inspect, agent edits, supported feature reporting and round-trip tests. Maintain the export classification for each configuration. Resolve incompatible files explicitly. |
| DC10 · Reporting release | Checks and release owner · `checks/src/charts/`, `checks/src/server/` and browser scenarios | Execute the matrix below, publish failed and unsupported cells, check prior releases and enable only the configurations with evidence. |

**Keep one implementation.** Extend the current typed plot model and add a registry of available commands, data roles and export capabilities. Use presets for variations with the same semantics. Introduce new model branches for different semantics, especially calendar timelines and variable-width plots. Persist inputs, user choices and IDs. Derive positions, helper series, fits and labels deterministically. Current time, fonts and resolved sheet data enter through providers. No editor imports another file engine.

**Apply every change through the same edit path.** Resolve chart, mark, field and endpoint IDs, check availability and constraints, declare data and layout dependencies, then apply atomically with an inverse. Keep existing edits for compatible changes. Add new operations for annotations, shared scales, mapping, refresh policy and timeline items. Update capability declarations, history decoding, public reads, generated contract examples and tests together. Existing files keep their old computation until the user chooses a new basis. An agent must be able to inspect an annotation’s calculation and preview the impact of an update before applying it.

### C.8. Acceptance and reliability

**First demonstration.** In Sheets create a table with stable company ID, company name, revenue, margin, enterprise value and sector. Select it, create a bubble chart in Decks, map the numeric fields to X, Y and size, color by sector and label by company. Pin one label. Sort the sheet, add a second company with the same display name, change the original company’s size and refresh. Verify identity, annotation position, scale and source revision, then undo and reopen. Repeat via the agent. This tests the highest-risk integration with an existing chart type.

**Release fixture.** One quarterly model feeds a deck with a revenue bridge, market-share Mekko, valuation ranges, bubble comparison, Pareto, segment breakdown, project timeline, and a headline linked to the same closing total. Update one quarter, add a segment and shift a milestone while another person edits a label. The reviewer sees every affected slide, a stale-source warning where applicable, the linked values and the exact changes. Approval updates all related objects consistently. Revert restores the numbers without losing the independent label edit.

| Test group | Required evidence |
| --- | --- |
| Inventory and authoring | Every TC and CP case has a reproducible input and expected state. Test insert, convert where valid, customize, direct manipulation, keyboard, API, agent read and edit, undo/redo, duplication, reopen, presentation and PDF. Each inapplicable combination needs a reason. |
| Data integrity | Assert raw values, roles, units, category order, visible marks, annotation results, embedded data, exports and source revisions independently. Compare with a hand-calculated golden result. Run all numerical examples in C.2–C.4. Include negative stacks, blanks, zero bases, repeated labels, leap days and unbalanced flows. |
| Link lifecycle | Test manual and automatic mode, stale view, update selected/all, revert, concurrent remap, source swap, detach, moved ranges, rename, growth, filters, hidden rows, deleted sheets, inaccessible sources and permission changes. Retry a committed refresh and require no duplicate update. |
| Collaboration and failure | Interrupt during source read, before commit and after commit but before acknowledgment. Reconnect two editors in both orders. Require one consistent revision per reporting group, visible conflicts and no lost local style changes. Verify independent slide copies and no unintended sheet writes. |
| Visual and accessible output | Capture plot bounds, marks, hit targets and text at multiple slide sizes and zooms, including dense labels, long localized strings and altered fonts. Check accessible summaries, source tables, keyboard focus, contrast and selection. Inspect presentation, PDF and PowerPoint separately. |
| Interoperability | Open, edit data, save, reopen and return PowerPoint files on supported Mac and Windows builds. Test a clean machine without the add-in. Record repair prompts, frozen overlays, content loss, embedded formulas and recoverability after metadata removal. Include legacy and newer chart files. |
| Performance | Benchmark 1, 10 and 100 linked charts with shared and separate sources. Include sparse 30,000-point and dense labeled cases. Measure source reads, bytes, recalculation, layout, memory, frame time, input delay and export separately. Set device-specific budgets from baseline runs before release. Count skipped frames and clipped labels as quality failures. |

**Release rule.** Track each cell as untested, failed, limited or verified, with build, fixture, operating system, artifact, expected result and actual result. Require every applicable Decks authoring and linking scenario to pass, zero silently wrong values, zero unauthorized data exposure, zero unreported dropped links or edits and zero unexpected repair dialogs in the release corpus. A rendered picture never qualifies for chart editing. Publish the PowerPoint editability matrix alongside the release. Until the documented controls and open inventory questions are resolved, describe the specific proven capabilities and keep the broader equivalence claim open.

## Appendix D. What the public Univer source tells us

**Evidence boundary.** I matched the [v1.6.3 feature catalog](https://docs.univer.ai/overview/features) to the [public v1.6.3 source](https://github.com/dream-num/univer/tree/fbd23961232b6704a14c4ff91ab567f20d89023e/packages). This is a static design study of the tagged source. The 52 badges indicate public support at the row level. An unbadged row may combine a public foundation with a separate module, host integration or service. Source links below identify relevant mechanisms, sometimes only one part of a multi-function row. They do not establish commercial licensing, quality or the internals of a private module.

### D.1. Implementation patterns and proposed extensions

**Read this table left to right.** The first column is observable in the tagged source. The middle column is an engineering inference about how an optional module could build on that surface. The last column is the proposed Agent Office implementation, independent of Univer code. Confidence refers to the extension inference. A public schema establishes a boundary, not its implementation.

| Public evidence | Plausible extension and confidence | Agent Office implementation and proof |
| --- | --- | --- |
| [Command categories](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/core/src/services/command/command.service.ts#L42-L58), [mutation attribution](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/core/src/services/command/command.service.ts#L576-L632) and [plugin resources](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/core/src/services/resource-manager/resource-manager.service.ts#L33-L88) | High for the extension point. New object types can register behavior and round-trip their own serialized state. | Keep `defineEdit` and file-local state. Add versioned chart, board, record and PDF variants with known read, apply, inverse, migration and export behavior. Verify older versions preserve unknown resources. |
| [Row insertion](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/insert-row-col.command.ts#L115-L190) consults other features before recording undo. [Value edits](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/set-range-values.command.ts#L95-L153) include dependent height changes. | High for structural dependencies. Outlines, pivot ranges and drawing anchors could contribute additional updates to a structural command. | Extend `sheet/src/changing` to plan reference, visibility, pivot, anchor and link moves together. Apply one inverse. Insert inside a filtered table feeding a deck, then undo and compare all IDs. |
| [Conditional rule invalidation](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-conditional-formatting/src/services/conditional-formatting.service.ts#L218-L257) and [spatial validation rule ownership](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-data-validation/src/models/rule-matrix.ts#L56-L107) are range-aware. | Medium. A priority and stop rule can compose cached styles in a defined sequence. Filter views could persist predicates while reusing masks. | Separate stored rules from evaluated styles and user-local filters. Dirty intersecting rules, handle formula dependencies, test equal priorities, theme changes and overlapping validators. |
| [Feature calculation hooks](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/services/feature-calculation-manager.service.ts#L28-L60) declare inputs. [Calculation steps](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/services/calculate-formula.service.ts#L517-L530) consume returned dirty ranges. [A pivot permission](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/services/permission/permission-point/worksheet/pivot-table.ts#L21-L30) exists. | Medium for the hook, low for the private algorithm. Pivots, summaries and slicers could consume range changes and republish result regions. A permission class reveals no aggregation strategy. | In Sheets store a pivot definition, typed dictionaries, grouping hash, stable member paths and source-row lineage. Reuse compatible caches. Separate filter state, measure projection and layout. Compare incremental and full rebuilds after insert, filter, drill and regroup. |
| [LET parser rewrite](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/engine/analysis/parser.ts#L146-L208), [dependency queries](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/services/calculate-formula.service.ts#L727-L750), [external loader plus empty default](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/services/external-reference-data-loader.service.ts#L25-L51) | High for these interfaces. A host can supply workbook values or drive a dependency inspector. This does not prove automatic refresh in Univer. | Resolve a pinned authorized source snapshot outside the engine. Deliver typed cells, keys and calculation freshness to the dependency graph. Use the same graph for watch, trace, preview, spills and scenario reads. |
| [Shared chart frame settings](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-drawing-ui/src/services/sheet-chart-render-object.config.ts#L19-L31), [drawing groups](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/drawing/src/services/drawing-manager-impl.service.ts#L609-L663) and [worksheet transform plans](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-drawing/src/services/sheet-drawing-transform-plan.service.ts#L42-L77) | Medium for mounting visuals, low for calculation or chart internals. An optional renderer could share a frame with print and update after data changes. | Own chart semantics in Draw. Bind its pure layout to Decks, Sheets, Docs, Boards, dashboards and Excel. Reuse a single mark ID for hit testing, API targeting and diagnostics. Verify the complete B/C inventory. |
| [Document actions and validation](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs/src/commands/mutations/core-editing.mutation.ts#L198-L218) compute an inverse. [Caret positions](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs/src/commands/mutations/core-editing.mutation.ts#L111-L139) transform with edits. | High for anchored edits. Tracked revisions, content controls, fields and comparison can use anchored ranges and inverse data. | Use document block IDs and span offsets. Store acceptance state separately from text. Reject invalid nested structure before commit. Test concurrent paragraph split, accepted deletion, note and surviving bookmark. |
| [Paragraph checkpoints](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/doc-skeleton.ts#L5010-L5044), [page fields](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/header-footer-field.ts#L22-L74), [note layout](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/footnote-layout.ts#L87-L117) and [table width resolution](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/table-auto-fit.ts#L35-L82) | Medium. Advanced section and flow controls can use selective repagination and subsequent reference resolution. | Cache by section, font revision and entry geometry. Restart at the first affected block, propagate until a matching boundary, then resolve fields. Compare incremental pages and full regeneration including endnotes and nested tables. |
| [Slide metadata](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/protocol/src/ts/univer/slide.ts#L19-L28) carries resources and an opaque payload. [Group operations](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/drawing/src/services/drawing-manager-impl.service.ts#L709-L764) manipulate drawing state. | Low for slide editing internals. A scene model can combine shape transforms with themes, masters, notes and playback. | Extend existing Decks master inheritance and part graph. Add semantic diagrams, chart editing, motion timeline, presenter-only state and separately test Office preservation. Never assume the opaque payload is a public slide format. |
| [Board metadata](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/protocol/src/ts/univer/board.ts#L19-L27) has document identity and resources. The drawing package exposes [focus, order and grouping events](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/drawing/src/services/drawing-manager-impl.service.ts#L223-L272). | Low. A spatial scene could use these capabilities with separate presence and routing. | Build B1–B4 with world bounds, spatial queries, parent transforms, graph ports and derived routes. Use typed frame children for timelines and record views. Test reparent, offscreen hit testing, permissions and export. |
| [Sheet table services](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-table/src/models/table-manager.ts#L111-L194) and [formula-table integration](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-formula/src/controllers/super-table.controller.ts#L60-L129) expose named columns. [Relational Table](https://docs.univer.ai/overview/features/relational-table) describes record products. | Low. Public sheet tables provide a useful analogy. No full relational product engine was established in this tag. | Give each field, record and relationship a persistent ID. Compile typed projections, indexes, inverse links and calculated fields into the records engine. Reuse only neutral calculation, ACL and rendering contracts. Verify aggregation after a row permission change. |
| [PDF metadata](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/protocol/src/ts/univer/pdf.ts#L17-L41) includes separate original file, model, decoding information, assets, schema version, editor state and export patch references. | Medium for the separation, low for the private decoder and writer. It is plausible that source bytes coexist with an editable projection and output patches. | Keep immutable original and typed edits with provenance. Decode pages lazily. Choose safe incremental output versus full reconstruction per operation. Compare text, image placement, page tree, annotations and independent reopen. |
| [Changeset metadata](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/protocol/src/ts/univer/changeset.ts#L20-L55) includes document and revision identifiers. [Threads](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/thread-comment/src/models/thread-comment.model.ts#L145-L198) index comments and invalidate pending synchronization. | Medium. History, drafts and comparison could reuse versioned changes and common snapshots. The wire shape does not establish an OT or CRDT algorithm. | Preserve Agent Office’s existing conflict rule. Use pinned base revisions, a durable request ledger, snapshots and deterministic three-way review. Verify a retry after lost acknowledgment, concurrent draft merge and late comment synchronization. |
| [Range policy updates](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/services/permission/range-permission/range-protection.service.ts#L44-L112) and [shared document comment preparation](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-thread-comment/src/commands/commands/create-doc-text-range-comment.command.ts#L117-L158) show reusable model-side services. | High for sharing logic. Commercial APIs can expose the same operations to headless and interactive clients. | Make every product command a public capability before adding its toolbar. Check authorization and policy on reads, aggregation, preview, apply, history, agent responses and exports. Run identical fixtures on both transports. |

### D.2. Source evidence for every marked row

Each source link uses the exact public commit. The row ID links the finding to the operation in Appendix E and the benchmark in Appendix A. Suggested implementation details after the observation are Agent Office design choices. Inspect additional executors for each formula family in B.1–B.2. A single example does not validate the whole family.

| Case | Reference source | Observed mechanism and design consequence |
| --- | --- | --- |
| SH-01 · source | [copy-worksheet.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/copy-worksheet.command.ts#L277-L326) | Large copies split synchronization from deferred application. Track progress and prevent reads of incomplete clones. |
| SH-02 · source | [insert-row-col.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/insert-row-col.command.ts#L105-L191) | Insertion constructs forward and inverse steps around interceptor contributions. Collect shifts once for all anchored features. |
| SH-03 · source | [set-range-values.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/set-range-values.command.ts#L97-L151) | Value changes contribute row height mutations to the same undo. Invalidate measured extents and restore prior dimensions. |
| SH-04 · source | [add-worksheet-merge.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/add-worksheet-merge.command.ts#L110-L176) | The merge path prepares displaced cell content. Capture covered cells before changing the anchor grid. |
| SH-05 · source | [freeze-sync.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/controllers/freeze-sync.controller.ts#L69-L150) | Structural listeners adjust freeze boundaries. Separate per-user viewport handling from shared hidden axes. |
| SH-07 · source | [clipboard.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-ui/src/services/clipboard/clipboard.service.ts#L424-L541) | The clipboard saves the destination and supports repeating paste with another mode. Persist a revision-bound source and destination. |
| SH-08 · source | [rules.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/services/auto-fill/rules.ts#L41-L104) | Date and number rules have separate matching and continuation tests. Decide a rule once before filling. |
| SH-09 · source | [sheet-find-replace.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-find-replace/src/controllers/sheet-find-replace.controller.ts#L512-L570) | Search is scoped to worksheets and tracks hits. Retain the target revision for replace-all. |
| SH-10 · source | [set-style.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/set-style.command.ts#L67-L151) | Style edits build cell changes and identify layout-sensitive attributes. Keep text-run formatting distinct from default cell style. |
| SH-11 · source | [set-style.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/set-style.command.ts#L108-L196) | A style command coordinates value changes. Use one composable patch with independent edge and alignment properties. |
| SH-12 · source | [numfmt-cell-content.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-numfmt/src/controllers/numfmt-cell-content.controller.ts#L127-L188) | Cell, format service and table style can all supply the pattern. Resolve precedence explicitly before converting numbers to text. |
| SH-13 · source | [f-range.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/facade/f-range.ts#L1358-L1377) | The range Facade delegates rotation to a command. Route ribbon, SDK and agent through one typed angle edit. |
| SH-14 · source | [sheet-drawing-placement.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-drawing/src/services/sheet-drawing-placement.ts#L35-L88) | Placement variants distinguish endpoints and dimensions. Store intrinsic image size and cell anchors separately. |
| SH-16 · source | [conditional-formatting.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-conditional-formatting/src/services/conditional-formatting.service.ts#L218-L257) | Changes identify intersecting rules and dirty their cached output. Include indirect formula inputs in invalidation. |
| SH-17 · source | [conditional-formatting.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-conditional-formatting/src/services/conditional-formatting.service.ts#L89-L136) | The formatting service composes visual results and resets caches on load. Aggregate extrema once per affected range. |
| SH-19 · source | [sheets-sort.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-sort/src/services/sheets-sort.service.ts#L51-L120) | Sort has range checks and registered comparison functions. Build a stable permutation only after validating the whole region. |
| SH-20 · source | [filter-model.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-filter/src/models/filter-model.ts#L81-L160) | Serialized criteria are distinct from excluded-row state. Rebuild masks from canonical predicates. |
| SH-21 · source | [filter-model.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-filter/src/models/filter-model.ts#L506-L534) | Fill and text comparisons use different sets and handle default colors. Include themed and default colors in tests. |
| SH-24 · source | [rule-matrix.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-data-validation/src/models/rule-matrix.ts#L41-L105) | A spatial index and range subtraction handle overlapping rules. Update only affected intersections and retain an inverse. |
| SH-25 · source | [checkbox-validator.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-data-validation/src/validators/checkbox-validator.ts#L33-L103) | A validator distinguishes checked and unchecked representations. Share stored value semantics with paste and API writes. |
| SH-29 · source | [table-manager.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-table/src/models/table-manager.ts#L88-L194) | Table ownership, headers and filters are managed together. Use stable column IDs to preserve identity across source refreshes. |
| SH-30 · source | [super-table.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-formula/src/controllers/super-table.controller.ts#L60-L133) | The formula integration reacts to active workbooks and sheets and registers table descriptions. Bind structured formulas independently of UI focus. |
| SH-31 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/math/sum/index.ts#L27-L58) | SUM consumes typed arguments. Test range and direct-argument coercion separately for each aggregate. |
| SH-32 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/logical/if/index.ts#L31-L104) | IF distinguishes scalar and array evaluation. Keep branch, date and formatting coercion in the evaluator. |
| SH-33 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/lookup/xlookup/index.ts#L112-L160) | The lookup executor separates shape and search handling. Test horizontal, vertical and array outputs with duplicate keys. |
| SH-34 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/lookup/filter/index.ts#L28-L96) | The filter executor chooses rows or columns according to input shapes. Preserve dimensions for downstream spills. |
| SH-36 · source | [parser.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/engine/analysis/parser.ts#L146-L208) | LET is lowered in the parser. A function class alone can look incomplete. Trace parsing, lexical bindings and execution together. |
| SH-38 · source | [array-formula-cell-interceptor.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-formula/src/controllers/array-formula-cell-interceptor.controller.ts#L34-L99) | Array origin and output display depend on interception. Keep one source formula with an addressable spill footprint. |
| SH-40 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/math/sequence/index.ts#L27-L89) | Array creation consults sheet dimensions. Enforce the same bounds for replayable generated matrices. |
| SH-42 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/financial/irr/index.ts#L81-L105) | IRR checks opposing signs and solves for an NPV root from a guess. Verify the residual and register a non-convergence outcome. |
| SH-43 · source | [index.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/functions/engineering/convert/index.ts#L47-L116) | Unit conversion handles factors separately from values. Keep domain errors distinct from absent function support. |
| SH-45 · source | [calculate-formula.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-formula/src/services/calculate-formula.service.ts#L457-L530) | Calculation steps carry cycle indices and runtime data. Exercise convergence and iteration limits independently. |
| SH-64 · source | [thread-comment.model.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/thread-comment/src/models/thread-comment.model.ts#L145-L202) | Thread and comment lookup use distinct identities and synchronization state. Retain anchor and conversation histories separately. |
| SH-65 · source | [sheets-note-ref-range.controller.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets-note/src/controllers/sheets-note-ref-range.controller.ts#L44-L125) | Range watchers transform note placement during structural changes. Include the note in a move inverse. |
| SH-70 · source | [set-worksheet-protection.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/commands/commands/set-worksheet-protection.command.ts#L28-L61) | Worksheet protection has a command and an old rule. Persist policy revisions and check them at the server. |
| SH-71 · source | [range-protection.ref-range.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/sheets/src/services/permission/range-permission/range-protection.ref-range.ts#L47-L116) | Protected ranges react to coordinate mutations. Version the resulting grants with the structural edit. |
| DO-01 · source | [inline-format.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/inline-format.command.ts#L53-L112) | Inline style commands funnel through common handling. Represent the changed text runs as anchored patches. |
| DO-02 · source | [inline-format.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/inline-format.command.ts) | The same module manages distinct inline decoration commands. Keep baseline, highlight and strike independent on partial runs. |
| DO-03 · source | [doc-paragraph-setting.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/doc-paragraph-setting.command.ts#L55-L102) | Paragraph changes build serialized text operations from selection positions. Resolve indent and alignment against stable paragraph IDs. |
| DO-04 · source | [paragraph-layout.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/block/paragraph/paragraph-layout.ts#L29-L91) | Paragraph layout runs multiple steps ending in line adjustment. Invalidate the next block when spacing changes. |
| DO-07 · source | [document-statistics.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/core/src/docs/data-model/document-statistics.ts#L71-L162) | Statistics operate on text fragments with cancellation and control-token handling. Support whole document and selection queries. |
| DO-11 · source | [set-heading.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/set-heading.command.ts#L41-L115) | Named paragraph styles determine outline levels. Derive a navigation index from those same style definitions. |
| DO-12 · source | [list.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/list.command.ts#L46-L172) | List application and type changes are distinct actions. Preserve counter identity through level changes. |
| DO-13 · source | [list.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/list.command.ts#L267-L343) | Checklist toggling builds a paragraph operation. Avoid replacing the label string to change state. |
| DO-16 · source | [table-of-contents.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-toc/src/commands/table-of-contents.command.ts#L116-L161) | TOC entries reference heading IDs. Reuse the heading index for navigation while keeping generated content independent. |
| DO-17 · source | [doc-page-setup.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/doc-page-setup.command.ts#L42-L104) | Page setup considers usable width and tables. Recompute table constraints after orientation changes. |
| DO-18 · source | [doc-page-setup.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/doc-page-setup.command.ts) | Margin and size changes share a page setup command. Persist section overrides and dirty only affected page runs. |
| DO-21 · source | [doc-header-footer.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/doc-header-footer.command.ts#L49-L116) | Header and footer editing has a separate command context. Resolve inherited story identity before applying a change. |
| DO-23 · source | [switch-doc-mode.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-ui/src/commands/commands/switch-doc-mode.command.ts#L34-L120) | The editor can switch document display mode. Retain page metadata while using continuous layout. |
| DO-24 · source | [header-footer-field.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/engine-render/src/components/docs/layout/header-footer-field.ts#L22-L74) | Header and footer fields use current page and total count. Resolve numbering after layout and detect unstable results. |
| DO-37 · source | [doc-drawing-adapter.service.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-drawing/src/services/doc-drawing-adapter.service.ts#L29-L99) | Drawing adapters return forward and inverse operations. Keep anchor, asset and layout adjustments together. |
| DO-58 · source | [create-doc-text-range-comment.command.ts](https://github.com/dream-num/univer/blob/fbd23961232b6704a14c4ff91ab567f20d89023e/packages/docs-thread-comment/src/commands/commands/create-doc-text-range-comment.command.ts#L117-L158) | Headless and UI creation share range validation and a comment decoration. Bind thread creation and anchor persistence together. |

## Appendix E. All 406 product features and their agent operations

**Full product target** · Cover every row of the six [comparison pages](https://docs.univer.ai/overview/features), including the 125 marked unsupported, and complete the missing portions of all 36 partial rows. The 281 supported and partial cases from Appendix A remain the Univer benchmark. This appendix is the complete engineering backlog. The IDs use the order on each page. A link at the start of each product leads to the exact reference wording and applicable platform notes.

**How to read a row.** Each first cell gives Agent Office’s status and the separate Univer reference classification. Beyond means unsupported by Univer in this catalog. The middle cell records current behavior, limitations, raw edits or actions and source locations at `e70b653`. Paths starting with a package name are relative to `packages/`. Paths starting with `docs/` are repository-relative. The last cell gives the proposed operation, main arguments and release target. Treat already implemented behavior as a regression assertion. A proposed identifier is not a currently callable endpoint. See Appendix F for the route convention and evidence requirements.

**Acceptance for every row.** Use the row’s design requirement as an observable assertion and run any related Appendix A test. On partial rows the arrow separates the existing reference scope from the additional target. For each operation run a minimal valid case, a boundary case, an unavailable or refused case and a stale or repeated request. Compare normalized outcomes via the UI, HTTP and MCP. For a change, reread the exact target, verify the inverse and reopen the persisted result. For a session or job check event ordering, cancellation and reconnect. For output inspect the actual artifact. The [companion CSV](Agent-Office-feature-coverage.csv) contains 406 acceptance scenarios, including 125 added for the extended goals. Filter by product, Agent Office status, scope, work package or current route. Declared identifies a named action or edit. Related covers a narrower supporting path. The separate run fields remain unverified until a reproducible result is attached.

### E.1. Sheets · 83 operations

**Agent Office** · 39 implemented · 19 partially implemented · 25 missing

[Reference table](https://docs.univer.ai/overview/features/sheets) · 64 full · 3 partial · 16 beyond. Use the `spreadsheet` artifact kind.

#### Worksheet structure

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-01** · Sheet copies and order<br>**Implemented**<br>Univer · Full · OSS | Worksheet creation, duplication, deletion and reordering are distinct edits. Test references and copy isolation on imported workbooks.<br>`addSheet` · `copySheet` · `moveSheet` · `deleteSheet`<br>`sheet/src/edits/sheets/copy-sheet.ts:20`<br>`sheet/src/edits/sheets/move-sheet.ts:14` | **Verify · S1**<br>`spreadsheet.worksheets` · edit · action, sheet, after, copyMode<br>Allocate new sheet and object IDs on copy. Translate local names, charts and formulas atomically.<br>**Check** · Duplicate a worksheet with a formula, move the copy and verify both references. |
| **SH-02** · Insert, remove and move grid axes<br>**Partially implemented**<br>Univer · Full · OSS | Insertion and deletion work. The move edit refuses whole axes and suggests a multi-step workaround. Add atomic row and column moves.<br>`insertRows` · `deleteRows` · `insertColumns` · `deleteColumns` · `moveCells`<br>`sheet/src/edits/rows/insert-rows.ts:20`<br>`sheet/src/edits/cells/move-cells.ts:30` | **Extend · S1**<br>`spreadsheet.axes` · edit · action, axis, span, before<br>Plan one reference shift for insert, delete and move. Invert merges, names and validation too.<br>**Check** · Move a populated column across a named range, insert and remove a row, then undo. |
| **SH-03** · Autofit and sizing<br>**Implemented**<br>Univer · Full · OSS | Dimension edits expose explicit size and fit. Verify merged, wrapped and rotated content with actual fonts.<br>`setSize`<br>`sheet/src/edits/look/set-size.ts:16`<br>`sheet/src/layout/row-heights.ts:29` | **Verify · S1**<br>`spreadsheet.dimensions` · edit · axis, span, size, fit<br>Measure formatted runs with actual fonts, visibility and wrap constraints. Cache by font and width.<br>**Check** · Fit mixed font sizes, change dimensions manually and reopen. |
| **SH-04** · Cell spans<br>**Implemented**<br>Univer · Full · OSS | Merge, split and across modes include displaced-content handling. Keep the refusal when joining would lose data.<br>`mergeCells`<br>`sheet/src/edits/cells/merge-cells.ts:18` | **Verify · S1**<br>`spreadsheet.merge` · edit · region, mode<br>Represent a merged region by its anchor. Preview displaced content before joining and preserve the inverse.<br>**Check** · Merge four cells, unmerge and check retained content and undo. |
| **SH-05** · Frozen panes and hiding<br>**Implemented**<br>Univer · Full · OSS | Frozen row and column counts and hidden axes are writable. Verify mixed frozen and hidden boundaries after insert.<br>`setSheetView` · `setHidden`<br>`sheet/src/edits/sheets/set-sheet-view.ts:18`<br>`sheet/src/edits/look/set-hidden.ts:15` | **Verify · S1**<br>`spreadsheet.panes` · edit · freezeAt, hiddenAxes<br>Separate frozen view coordinates from hidden dimension IDs. Recalculate the first visible cell after structural edits.<br>**Check** · Freeze headers, hide a row, scroll and verify the pane boundary after reopening. |
| **SH-06** · Nested outlines<br>**Implemented**<br>Univer · Full | Row and column groups carry a level and closed state. Retain nested expansion tests.<br>`setGroup`<br>`sheet/src/edits/look/set-group.ts:17` | **Verify · S1**<br>`spreadsheet.outline` · edit · axis, span, level, collapsed<br>Model nested groups as intervals. Preserve independent manual hiding on expansion.<br>**Check** · Collapse a nested outline, insert inside it and restore the expanded view. |

#### Cell content and drawing

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-07** · Paste by attribute<br>**Implemented**<br>Univer · Full · OSS | Values, formulas, formats, transpose, arithmetic paste and blank skipping exist. Exercise each independently.<br>`copyCells`<br>`sheet/src/edits/cells/copy-cells.ts:24`<br>`sheet/src/editor/commands.ts:43` | **Verify · S1**<br>`spreadsheet.paste` · edit · source, target, parts, transpose<br>Use a typed clipboard and rebase relative references. Preserve untouched attributes under selective paste.<br>**Check** · Paste only values, formulas or formatting into the same target and compare outcomes. |
| **SH-08** · Pattern fill<br>**Implemented**<br>Univer · Full · OSS | Directional fill shifts formulas and extends numeric and calendar series. Verify irregular seeds and reverse fills.<br>`fillCells`<br>`sheet/src/edits/cells/fill-cells.ts:15` | **Verify · S1**<br>`spreadsheet.fill` · edit · seed, target, rule<br>Detect pattern and direction, then expand relative references and date steps from the original seed.<br>**Check** · Drag dates through a month boundary and extend relative formulas in both directions. |
| **SH-09** · Search and replace<br>**Implemented**<br>Univer · Full · OSS | The find panel locates hits and replacement supports formulas and matching options. Compare search results with values after recalculation.<br>`search` · `replaceText`<br>`sheet/src/edits/cells/replace-text.ts:26`<br>`sheet/src/editor/find-panel.tsx:10` | **Verify · S1**<br>`spreadsheet.findReplace` · edit · query, scope, match, replacement<br>Index values, formulas and displayed strings separately. Replace a revision-bound set of hits.<br>**Check** · Find a calculated value, replace eligible matches and navigate back to one cell. |
| **SH-10** · Styled cell runs<br>**Partially implemented**<br>Univer · Full · OSS | Whole-cell font changes and rich-run-aware replacement exist. Add explicit run creation and formatting by text selection.<br>`setStyle` · `replaceText`<br>`sheet/src/edits/look/set-style.ts:16`<br>`sheet/src/changing/finding.ts:13` | **Extend · S1**<br>`spreadsheet.richText` · edit · cell, runs<br>Split styled runs at grapheme boundaries and keep hyperlink and field anchors aligned.<br>**Check** · Restyle half a cell without changing the second run or its hyperlink. |
| **SH-11** · Borders, fills, wrap and alignment<br>**Implemented**<br>Univer · Full · OSS | Alignment, wrap, fill and border patches exist. Verify shared borders and sparse row styles after export.<br>`setStyle`<br>`sheet/src/edits/look/set-style.ts:16`<br>`sheet/src/changing/style-input.ts:26` | **Verify · S1**<br>`spreadsheet.cellFormat` · edit · range, alignment, wrap, fill, borders<br>Intern sparse style patches, resolve shared edges and invalidate affected row heights.<br>**Check** · Wrap and align mixed text inside a bordered, filled range. |
| **SH-12** · Value display codes<br>**Implemented**<br>Univer · Full · OSS | Number format strings are independent of values. Retain locale, percentage and date-system fixtures.<br>`setStyle`<br>`sheet/src/changing/style-input.ts:25` | **Verify · S1**<br>`spreadsheet.numberFormat` · edit · range, pattern, locale<br>Parse format sections once. Preserve underlying numbers and the workbook date system.<br>**Check** · Switch display between currency, date and custom negative formats without changing the raw input. |
| **SH-13** · Vertical and angled text<br>**Implemented**<br>Univer · Full · OSS | Rotation and stacked letters are represented and laid out. Test fit and print at the angle limits.<br>`setStyle`<br>`sheet/src/changing/style-input.ts:26`<br>`sheet/src/layout/cell-text.ts:35` | **Verify · S1**<br>`spreadsheet.textAngle` · edit · range, degrees, vertical<br>Transform measured glyphs, hit regions, print bounds and fit estimates together.<br>**Check** · Rotate a narrow header and compare vertical text in the print preview. |
| **SH-14** · Anchored pictures<br>**Partially implemented**<br>Univer · Full · OSS | Existing pictures can be drawn and positioned. Add insertion, replacement and a distinct in-cell image model.<br>`placeOnSheet` · `deleteShapes`<br>`sheet/src/edits/drawings/place-on-sheet.ts:19`<br>`sheet/src/layout/picture-looks.ts:8` | **Extend · S1**<br>`spreadsheet.image` · edit · source, anchor, placement<br>Choose cell-owned or floating media. Track offsets across resize, sort and insert.<br>**Check** · Sort a picture-bearing table and distinguish a cell image from a floating image. |
| **SH-15** · Drawing objects<br>**Partially implemented**<br>Univer · Full | Imported objects can be placed or removed. Add native creation, editable text and attached connectors.<br>`placeOnSheet` · `deleteShapes`<br>`sheet/src/edits/drawings/place-on-sheet.ts:19`<br>`sheet/src/layout/shapes.test.ts:47` | **Extend · S1**<br>`spreadsheet.shape` · edit · kind, box, text, endpoints<br>Reuse drawing objects with cell-relative anchors and connector ports.<br>**Check** · Connect two new shapes, move one and verify attachment points after reopening. |

#### Rule formatting

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-16** · Predicate styling<br>**Implemented**<br>Univer · Full · OSS | Value, text and formula rules have writable definitions. Check changes in an indirectly referenced cell.<br>`setConditionalFormats`<br>`sheet/src/edits/data/set-conditional-formats.ts:28` | **Verify · S2**<br>`spreadsheet.condition` · edit · range, predicate, style<br>Compile formula rules relative to the origin and index all dependent ranges.<br>**Check** · Apply competing numeric, text and formula rules to a growing table. |
| **SH-17** · Visual indicators<br>**Implemented**<br>Univer · Full · OSS | Color scales, data bars and icon rules are available. Exercise ties and empty domains.<br>`setConditionalFormats`<br>`sheet/src/edits/data/set-conditional-formats.ts:28`<br>`sheet/src/changing/format-rule-input.ts:18` | **Verify · S2**<br>`spreadsheet.indicator` · edit · range, kind, thresholds<br>Cache shared extrema and percentiles for scales, bars and icons. Handle ties and blanks.<br>**Check** · Compare the thresholds of bars, icons and gradients with negative and blank inputs. |
| **SH-18** · Priority and early exit<br>**Implemented**<br>Univer · Full | Ordered rules and stopping behavior are represented and tested in layout. Recheck priority after replacing one rule.<br>`setConditionalFormats`<br>`sheet/src/edits/data/set-conditional-formats.ts:28`<br>`sheet/src/layout/sheet-view.test.ts:161` | **Verify · S2**<br>`spreadsheet.ruleOrder` · edit · ruleIds, stopAfterMatch<br>Persist ordered IDs, compose permitted properties and stop evaluation on the first matching stop rule.<br>**Check** · Reorder rules and stop evaluation on the first matching condition. |

#### Ordering and filters

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-19** · Multi-key ordering<br>**Implemented**<br>Univer · Full · OSS | Multiple sort keys, headings and descending order are available. Verify notes and linked cells move with their rows.<br>`sort`<br>`sheet/src/edits/data/sort.ts:20` | **Verify · S2**<br>`spreadsheet.sort` · edit · range, keys, header<br>Generate one stable row permutation with explicit null ordering. Move row-owned metadata with values.<br>**Check** · Sort tied rows on a second key and verify row identity and dependent links. |
| **SH-20** · Condition filters<br>**Implemented**<br>Univer · Full · OSS | Column conditions, values, blanks and top filters are handled. Test intersections with manual hiding.<br>`setFilter`<br>`sheet/src/edits/data/set-filter.ts:29`<br>`sheet/src/calculator/filtered-rows.ts:42` | **Verify · S2**<br>`spreadsheet.filter` · edit · range, conditions<br>Compute row masks per column and intersect them independently of manual hiding.<br>**Check** · Combine an inclusion list and a date condition, then clear the filter. |
| **SH-21** · Color masks<br>**Missing**<br>Univer · Full · OSS | Color filters are classified as Excel-only. Preserving criteria does not evaluate or author them.<br>No provider<br>`sheet/src/calculator/filtered-rows.ts:40`<br>`sheet/src/edits/data/set-filter.ts:28` | **Build · S2**<br>`spreadsheet.colorFilter` · edit · column, channel, color<br>Evaluate effective fill or font after conditional rules. Refresh when a rule changes.<br>**Check** · Filter by rendered text and background colors and check resulting row IDs. |
| **SH-22** · Personal filters<br>**Missing**<br>Univer · Beyond | Filters belong to the worksheet or table. Add named, per-user views isolated from shared visibility.<br>No provider<br>`sheet/src/edits/data/set-filter.ts:28`<br>`sheet/src/calculator/filtered-rows.ts:35` | **Build · S2**<br>`spreadsheet.filterView` · edit · owner, view, predicates<br>Persist private masks outside shared row visibility. Two users must see different subsets simultaneously.<br>**Check** · Use two actors to filter one shared table differently and edit the same visible row. |
| **SH-23** · Color ordering<br>**Missing**<br>Univer · Beyond | Sort keys accept column and direction. Add effective fill and font color ordering.<br>No provider<br>`sheet/src/edits/data/sort.ts:19` | **Build · S2**<br>`spreadsheet.colorSort` · edit · range, channel, palette<br>Snapshot effective colors before sorting. Keep equal-color rows stable and put unknown colors last.<br>**Check** · Sort by conditional fill, recalculate and verify equal colors keep their prior order. |

#### Validation and cleanup

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-24** · Validation and dropdowns<br>**Implemented**<br>Univer · Full · OSS | Dropdowns, formula validation and severity are represented. Retain paste and cross-sheet validation checks.<br>`setInputRule`<br>`sheet/src/edits/data/set-input-rule.ts:25`<br>`sheet/src/calculator/input-rules.ts:20` | **Verify · S2**<br>`spreadsheet.validation` · edit · range, rule, message<br>Index non-overlapping rule regions. Share formula validation across paste, direct input and agent batches.<br>**Check** · Reject a bad paste under a custom validation rule and check the dropdown after undo. |
| **SH-25** · Custom checkbox values<br>**Missing**<br>Univer · Full · OSS | No typed checkbox control or checked and unchecked value pair was found. Boolean cells alone do not toggle.<br>No provider<br>`sheet/src/edits/data/set-input-rule.ts:24` | **Build · S2**<br>`spreadsheet.checkbox` · edit · range, onValue, offValue<br>Map the toggle to typed stored values and distinguish blank or invalid entries.<br>**Check** · Toggle a checkbox with non-Boolean values and recalculate its total. |
| **SH-26** · Duplicate removal<br>**Missing**<br>Univer · Beyond | No built-in removal operation. A UNIQUE result cannot delete selected duplicates with an undo.<br>No provider<br>`sheet/src/public.ts:61` | **Build · S2**<br>`spreadsheet.deduplicate` · edit · range, keys, keep<br>Preview duplicate row IDs using typed composite keys. Ignore header and preserve survivors through undo.<br>**Check** · Deduplicate a two-column key with blanks, headers and linked rows, then undo. |
| **SH-27** · Delimited splitting<br>**Partially implemented**<br>Univer · Beyond | TEXTSPLIT supplies delimiter-based calculation. Add in-place conversion, collision preview and quoted-field handling.<br>`setCells`<br>`sheet/src/formulas/text/textsplit.ts:21` | **Extend · S2**<br>`spreadsheet.splitText` · edit · range, delimiter, quote, destination<br>Parse quoted fields and escaped delimiters. Refuse occupied output unless explicitly approved.<br>**Check** · Split quoted delimiters beside a populated cell and verify collision preview prevents overwrite. |
| **SH-28** · Whitespace cleanup<br>**Implemented**<br>Univer · Full | TRIM covers the catalog operation. Add tests for nonbreaking and locale-specific spaces before extending policy.<br>`setCells`<br>`sheet/src/formulas/text/trim.ts:3` | **Verify · S2**<br>`spreadsheet.trim` · edit · range, spacePolicy<br>Transform eligible text while preserving formulas, line breaks and non-target characters.<br>**Check** · Normalize surrounding and repeated spaces without dropping meaningful characters. |

#### Structured tables

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-29** · Table design<br>**Implemented**<br>Univer · Full · OSS | Table headers, style, filters, banding and totals are writable. Retest structured references after expansion.<br>`setTable` · `removeTable`<br>`sheet/src/edits/tables/set-table.ts:40` | **Verify · S2**<br>`spreadsheet.table` · edit · action, range, columns, style<br>Manage headers, filters, totals and banding through a table ID. Grow without overlapping neighbors.<br>**Check** · Extend a filtered table and verify headers and alternating formats. |
| **SH-30** · Table formulas<br>**Implemented**<br>Univer · Full · OSS | Structured table expressions resolve against the grid. Test renamed headers and current-row references.<br>`setTable` · `setCells`<br>`sheet/src/calculator/table-words.ts:3`<br>`sheet/src/calculator/table-box.ts:9` | **Verify · S2**<br>`spreadsheet.structuredRef` · edit · formula, tableId, fieldId<br>Resolve table selectors and row context by field ID. Regenerate text after a rename.<br>**Check** · Rename a table column and recompute current-row and whole-column expressions. |

#### Formula execution

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-31** · Basic totals<br>**Implemented**<br>Univer · Full · OSS | SUM, AVERAGE and COUNT have registered evaluators. Retain cross-type coercion comparisons.<br>`setCells` · `recalculate`<br>`sheet/src/calculator/function-list.ts:387` | **Verify · F1**<br>`spreadsheet.aggregate` · edit · range, operation, target<br>Compile SUM, AVERAGE and COUNT through the common evaluator with type-specific coercion.<br>**Check** · Check sums, means and counts with empty cells, strings and hidden rows. |
| **SH-32** · Conditions and dates<br>**Implemented**<br>Univer · Full · OSS | Conditional, text and date functions are registered. Separate semantic edge cases from missing function support.<br>`setCells` · `recalculate`<br>`sheet/src/calculator/function-list.ts:387` | **Verify · F1**<br>`spreadsheet.conditionalTextDate` · edit · target, expression, locale<br>Test lazy IF branches, TEXT formatting and DATE rollover on the same typed values.<br>**Check** · Test a date boundary and a formatted number in the selected branch of a condition. |
| **SH-33** · Index and key matching<br>**Implemented**<br>Univer · Full · OSS | The named lookup functions exist. Keep error precedence and approximate matching on the correctness backlog.<br>`setCells` · `recalculate`<br>`sheet/src/formulas/lookup/xlookup.ts:6`<br>`sheet/src/calculator/function-list.ts:382` | **Verify · F1**<br>`spreadsheet.lookup` · edit · keys, values, mode, direction<br>Resolve VLOOKUP, INDEX, MATCH and XLOOKUP with explicit approximate, exact and missing outcomes.<br>**Check** · Check exact, approximate, duplicate and missing lookup keys. |
| **SH-34** · Dynamic arrays<br>**Implemented**<br>Univer · Full · OSS | FILTER, SORT and UNIQUE have dynamic array execution. Verify downstream recalculation when shapes change.<br>`setCells` · `recalculate`<br>`sheet/src/calculator/function-list.ts:382`<br>`sheet/src/calculator/spills.ts:7` | **Verify · F1**<br>`spreadsheet.arrayQuery` · edit · source, expression, target<br>Preserve output shape and ordering for FILTER, SORT and UNIQUE. Recompute only affected spill areas.<br>**Check** · Sort a filtered array, remove repeats and verify its dimensions. |
| **SH-35** · Query expressions<br>**Missing**<br>Univer · Beyond | No spreadsheet QUERY language implementation in the runtime list. A filter or sort alone cannot express the complete query.<br>No provider<br>`sheet/src/calculator/function-list.ts:388` | **Build · F4**<br>`spreadsheet.query` · edit · source, projection, predicate, group, order<br>Parse a constrained table-query expression. Compare grouped output with an independent hand aggregate.<br>**Check** · Filter and aggregate mixed-type data, then insert rows and check the spilled result. |
| **SH-36** · Local functions and folds<br>**Implemented**<br>Univer · Full · OSS | LET, LAMBDA, MAP, REDUCE and SCAN are exercised with scoped parameters. Retain nested evaluation cases.<br>`setCells`<br>`sheet/src/calculator/spills.test.ts:61`<br>`sheet/src/calculator/function-list.ts:388` | **Verify · F1**<br>`spreadsheet.lambda` · edit · target, expression, bindings<br>Compile LET and LAMBDA lexical scope. Exercise MAP, REDUCE and SCAN with nested captures.<br>**Check** · Bind a reusable function and compare map, fold and cumulative results. |
| **SH-37** · Scoped names<br>**Implemented**<br>Univer · Full | Workbook and sheet names can refer to formulas and cross-sheet inputs. Check name shadowing and deletion.<br>`setName` · `deleteName` · `setCells`<br>`sheet/src/edits/names/set-name.ts:29`<br>`sheet/src/calculator/names.ts:22` | **Verify · F1**<br>`spreadsheet.name` · edit · scope, name, expression<br>Store scoped symbols and cross-tab reference IDs. Prefer local bindings and detect cycles.<br>**Check** · Move a reference across tabs and resolve local and workbook names. |
| **SH-38** · Spill blockers<br>**Implemented**<br>Univer · Full · OSS | Spill growth, shrinkage and blocking are covered in the calculation path. Recheck structural edits through a spill.<br>`setCells`<br>`sheet/src/calculator/spills.ts:7`<br>`sheet/src/calculator/spills.test.ts:8` | **Verify · F1**<br>`spreadsheet.spill` · edit · origin, expression<br>Reserve the entire output region atomically. Return a blocker address on collision and restore after removal.<br>**Check** · Block a spill, clear the obstruction and confirm dependent ranges recover. |
| **SH-39** · Spill references<br>**Implemented**<br>Univer · Full | A spill-reference consumer is explicitly tested. Keep shrink and error-propagation cases.<br>`setCells`<br>`sheet/src/calculator/spills.test.ts:8` | **Verify · F1**<br>`spreadsheet.spillRef` · edit · origin, dependent<br>Track dynamic extent as a dependency so A1# consumers follow growth and shrinkage.<br>**Check** · Resize a spill and recalculate a downstream reference using the spill operator. |
| **SH-40** · Generated matrices<br>**Partially implemented**<br>Univer · Full · OSS | SEQUENCE is available. RANDARRAY is recognized by the writer but lacks an evaluator in the registry.<br>`setCells`<br>`sheet/src/formulas/lookup/sequence.ts:5`<br>`sheet/src/calculator/function-list.ts:388` | **Extend · F1**<br>`spreadsheet.generateArray` · edit · expression, dimensions, seed<br>Bound generated matrices, supply randomness externally and keep volatile refresh explicit.<br>**Check** · Generate arrays of two shapes and test reproducible recalculation under an injected seed. |
| **SH-41** · Fixed array regions<br>**Partially implemented**<br>Univer · Full | Imported fixed arrays are distinguished and compiled. Add explicit fixed-region creation and replacement in the editor and public edits.<br>`recalculate`<br>`sheet/src/file/read-cells.ts:59`<br>`sheet/src/calculator/programs.ts:38` | **Extend · F1**<br>`spreadsheet.legacyArray` · edit · region, expression<br>Treat fixed multi-cell arrays as indivisible edit regions and preserve their dimensions on export.<br>**Check** · Reopen a legacy fixed-array formula and guard against a partial overwrite. |
| **SH-42** · Cash flows and returns<br>**Implemented**<br>Univer · Full · OSS | PMT, NPV and IRR are implemented. Qualify precision, convergence and known financial differences separately.<br>`setCells` · `recalculate`<br>`sheet/src/calculator/function-list.ts:387`<br>`sheet/src/calculator/finance-cases.data.ts:1` | **Verify · F2**<br>`spreadsheet.finance` · edit · expression, cashflows, guess<br>Apply signs and payment timing consistently. Validate PMT, NPV and IRR residual and convergence errors.<br>**Check** · Verify a cash-flow return, payment and present value with native saved answers. |
| **SH-43** · Units and complex numbers<br>**Missing**<br>Univer · Full · OSS | No CONVERT or complex-number family found in the runtime catalog. Add unit and complex value semantics.<br>No provider<br>`sheet/src/calculator/function-list.ts:388` | **Build · F3**<br>`spreadsheet.engineering` · edit · expression, units<br>Normalize compatible units and complex values with explicit domain errors.<br>**Check** · Convert a compound unit and check a complex-number identity and an error case. |
| **SH-44** · Reusable functions<br>**Partially implemented**<br>Univer · Full | Named functions can be evaluated, including recursion. Complete a dedicated import and collision workflow and verify callable definitions after exchange.<br>`setName` · `setCells`<br>`sheet/src/edits/names/set-name.ts:29`<br>`sheet/src/calculator/spills.test.ts:70` | **Extend · F1**<br>`spreadsheet.namedFunction` · edit · scope, parameters, body, import<br>Version callable definitions, check arity and collision policy, remap imported references.<br>**Check** · Save a reusable named calculation and call it after importing the workbook. |
| **SH-45** · Cycle convergence<br>**Implemented**<br>Univer · Full · OSS | Cycle mode, iteration count and tolerance exist. Qualify non-converging and multiple-root examples separately.<br>`setCalculation` · `recalculate`<br>`sheet/src/edits/calculation/set-calculation.ts:9`<br>`sheet/src/calculator/loops.test.ts:9` | **Verify · F1**<br>`spreadsheet.iteration` · edit · enabled, maxIterations, tolerance<br>Evaluate cyclic components deterministically. Report residuals and failure to converge.<br>**Check** · Run a convergent cycle and a divergent cycle using the workbook's stopping settings. |
| **SH-46** · Trace and watch<br>**Partially implemented**<br>Univer · Partial | Cell tracing exists with depth and range caps. Return explicit continuation, expression evaluation steps and persistent watches.<br>`fetch.trace`<br>`sheet/src/read/trace.ts:18`<br>`sheet/src/editor/trace-panel.tsx:12` | **Extend · R2**<br>`spreadsheet.inspectFormula` · fetch · cell, mode, watchIds<br>Expose paginated precedents, dependents, intermediate evaluation and revisioned watches with cycle markers. **Extend** · partial programmatic trace → interactive evaluator and persistent watches.<br>**Check** · Find inputs and consumers of a formula across worksheets with explicit truncation. |
| **SH-47** · Linked workbook refresh<br>**Partially implemented**<br>Univer · Partial | Saved results can be retained, converted or mapped to a local source. Add reliable external refresh with recalculation and freshness reports.<br>`setOutsideLinks` · `updateLinks`<br>`sheet/src/edits/data/set-outside-links.ts:22` | **Extend · F4**<br>`spreadsheet.refreshWorkbook` · job · source, rangeMap, policy<br>Separate cached from calculated values. Resolve approved sources and mark unreachable data stale. **Extend** · stored external values → source refresh and recalculation.<br>**Check** · Read a linked file's last saved answer offline and distinguish it from a fresh calculation. |
| **SH-48** · Registered functions<br>**Missing**<br>Univer · Full | The evaluator list is compiled in. No public runtime registration interface for user functions was found.<br>No provider<br>`sheet/src/calculator/function-list.ts:388` | **Build · F4**<br>`spreadsheet.customFunction` · edit · package, signature, version<br>Register approved deterministic functions, dependency metadata and limits. Missing versions return a named error.<br>**Check** · Register a typed customer function and verify the same result in editor and server. |

#### Pivot analysis

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-49** · Pivot definition<br>**Missing**<br>Univer · Full | Imported pivot outputs are fenced and their saved numbers retained. Build field selection, cache, aggregation and refresh.<br>No provider<br>`sheet/src/changing/shift-checks.ts:39`<br>`sheet/src/changing/awkward-cells.test.ts:127` | **Build · S3**<br>`spreadsheet.pivot` · edit · source, dimensions, measures, filters<br>Build a shared typed dictionary and aggregate cache. Materialize a protected result region with lineage.<br>**Check** · Drag fields onto both axes and filter a grouped sum with a blank category. |
| **SH-50** · Date buckets and drill<br>**Missing**<br>Univer · Full | No editable member grouping, pivot sort or source drill-through. Add stable member-to-row lineage first.<br>No provider<br>`sheet/src/changing/pivots.ts:10` | **Build · S4**<br>`spreadsheet.pivotGroup` · edit · field, calendar, order, drillKey<br>Bucket source dates, order members and expose the exact contributing rows for authorized drill-down.<br>**Check** · Group by quarter, sort by subtotal and drill from a value to contributing row IDs. |
| **SH-51** · Rank and cumulative measures<br>**Missing**<br>Univer · Full | No pivot measure projection. Implement share, running totals and ranking on grouped results.<br>No provider<br>`sheet/src/changing/pivots.ts:10` | **Build · S4**<br>`spreadsheet.pivotMeasure` · edit · field, aggregate, showAs, base<br>Apply percentage, running and rank transforms after grouping with explicit subtotal scope.<br>**Check** · Check running totals, percent of parent and tied ranks after filtering. |
| **SH-52** · Shared slicers<br>**Missing**<br>Univer · Full | No interactive member selection shared between pivot and chart consumers.<br>No provider<br>`sheet/src/changing/pivots.ts:10` | **Build · S4**<br>`spreadsheet.slicer` · edit · field, targets, members<br>Bind one selection to compatible pivot and chart caches. Invalidate all consumers together.<br>**Check** · Drive two summaries and a chart from one slicer, then clear it. |
| **SH-53** · Time window control<br>**Missing**<br>Univer · Full | No pivot time-window control. Implement typed date buckets before the timeline.<br>No provider<br>`sheet/src/changing/pivots.ts:10` | **Build · S4**<br>`spreadsheet.dateTimeline` · edit · field, granularity, interval<br>Map visual handles to half-open periods and persist date-system semantics.<br>**Check** · Adjust a timeline across a year boundary and verify the selected source rows. |
| **SH-54** · Calculated pivot members<br>**Missing**<br>Univer · Beyond | No pivot calculation context for derived fields or members. Define subtotal semantics separately.<br>No provider<br>`sheet/src/changing/pivots.ts:10` | **Build · S4**<br>`spreadsheet.pivotExpression` · edit · scope, formula, dependencies<br>Differentiate per-source calculation from derived members. Test subtotal order and reject circular measures.<br>**Check** · Change a calculated measure and compare each subtotal with a fresh grouped calculation. |

#### Visual analytics

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-55** · Editable charts<br>**Partially implemented**<br>Univer · Full | Core editable plots are real. The broader 43-entry catalog, some conversions and linked mark controls remain incomplete.<br>`addChart` · `setChartData` · `setSeries` · `setAxis`<br>`draw/src/charts/new-chart.ts:15`<br>`draw/src/edits/chart/set-series.ts:19` | **Extend · C1**<br>`spreadsheet.chart` · edit · kind, roles, style<br>Apply the complete chart registry in B and C. Keep object and mark IDs through conversion.<br>**Check** · Create and edit a chart, switch its mark type and preserve series identities. |
| **SH-56** · Pivot-driven plots<br>**Missing**<br>Univer · Full | A pivot-sourced chart is kept outside the editable path. Bind it to an editable pivot model.<br>No provider<br>`draw/src/charts/read-chart.ts:97` | **Build · S4**<br>`spreadsheet.pivotChart` · edit · pivotId, fieldMap, series<br>Bind to pivot cells by member path. Editing fields updates both chart and pivot.<br>**Check** · Rearrange a pivot axis and verify the chart follows without a second data model. |
| **SH-57** · Chart-only tabs<br>**Missing**<br>Univer · Beyond | Other sheet kinds and relationships can survive. No chart-only tab authoring or editor was found.<br>No provider<br>`sheet/src/file/read-workbook.ts:132`<br>`sheet/src/file/write-workbook.ts:240` | **Build · C1**<br>`spreadsheet.chartSheet` · edit · chartId, position<br>Introduce a non-grid tab with chart relationships and printable dimensions. Reopen with a single chart.<br>**Check** · Move a chart to its own sheet, reorder tabs, reopen and follow its original range. |
| **SH-58** · Bins and quartiles<br>**Missing**<br>Univer · Full | No authorable histogram or box plot. Add statistical marks and bin and quartile policies.<br>No provider<br>`draw/src/charts/new-chart.ts:15`<br>`draw/src/charts/newer-charts.ts:35` | **Build · C2**<br>`spreadsheet.distribution` · edit · source, bins, quartileRule<br>Calculate histogram boundaries and box statistics independently from paint geometry.<br>**Check** · Compare distribution bins, quartiles and outliers against a reference dataset. |
| **SH-59** · Inline trends<br>**Partially implemented**<br>Univer · Full | Saved sparkline data can render. Add create, change, group and delete controls with source bindings.<br>No direct mapping<br>`sheet/src/layout/sparklines.ts:25` | **Extend · S2**<br>`spreadsheet.sparkline` · edit · target, source, kind, axisGroup<br>Create line, column or win/loss marks with shared scale and empty-cell rules.<br>**Check** · Create a sparkline series with gaps, change its data and compare all three modes. |
| **SH-60** · Fits and error bars<br>**Partially implemented**<br>Univer · Partial | Secondary axes and series styling exist. Add fitted trends and paired error ranges.<br>`setAxis` · `setSeries`<br>`draw/src/edits/chart/set-axis.ts:13`<br>`draw/src/edits/chart/set-series.ts:19` | **Extend · C1**<br>`spreadsheet.chartAnalysis` · edit · series, fit, range, axis<br>Persist fitted series, paired error bounds and secondary scales. Validate fits independently. **Extend** · fits and second axis → paired error intervals.<br>**Check** · Fit a trend and put the second series on a separately scaled axis. |

#### Scenario analysis

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-61** · Goal seek<br>**Implemented**<br>Univer · Beyond | The single-input solver is already a public edit. Verify unsuccessful solves leave the workbook unchanged.<br>`goalSeek`<br>`sheet/src/edits/calculation/goal-seek.ts:25` | **Verify · S4**<br>`spreadsheet.goalSeek` · edit · variable, formula, target, tolerance<br>Run a bounded isolated solve and commit only an accepted input. Check a no-solution refusal.<br>**Check** · Solve for a known payment and refuse a second impossible target without changing the input. |
| **SH-62** · Sensitivity grids and scenarios<br>**Partially implemented**<br>Univer · Beyond | One- and two-input sensitivity tables exist. A named scenario library and restore workflow are outstanding.<br>`setSensitivityTable`<br>`sheet/src/edits/data/set-sensitivity-table.ts:21`<br>`sheet/src/calculator/sensitivity-tables.test.ts:11` | **Extend · S4**<br>`spreadsheet.scenarios` · edit · axes, outputs, cases<br>Evaluate one or two variable grids without mutating live inputs. Save and restore named cases.<br>**Check** · Compare a two-variable sensitivity grid with direct calculation and restore a saved scenario. |

#### Team workflows

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-63** · Shared edits<br>**Implemented**<br>Univer · Full | The editor shares file changes and presence. Expose agent session selection and presence controls separately.<br>`edit`<br>`core/src/messages/live.ts:8`<br>`react/src/connection/file-connection.ts:66` | **Verify · L1**<br>`spreadsheet.coedit` · session · session, selection<br>Publish ephemeral selection by stable axis IDs. Sequence durable edits separately.<br>**Check** · Observe another user's selection during row moves and simultaneous edits. |
| **SH-64** · Cell discussions<br>**Implemented**<br>Univer · Full · OSS | Cell threads include replies and resolution. Test anchors after row moves.<br>`addComment` · `replyToComment` · `resolveComment`<br>`draw/src/edits/margin/add-comment.ts:9`<br>`draw/src/edits/margin/resolve-comment.ts:9` | **Verify · L1**<br>`spreadsheet.thread` · edit · cell, action, body<br>Anchor threaded discussion through structural changes. Apply commenter permissions to resolve and reopen.<br>**Check** · Reply to a review thread on a moved cell and resolve it. |
| **SH-65** · Plain notes<br>**Implemented**<br>Univer · Full · OSS | Plain cell notes are distinct from discussion threads. Check copy conflicts with comments.<br>`setNote`<br>`sheet/src/edits/cells/set-note.ts:17` | **Verify · S1**<br>`spreadsheet.note` · edit · cell, text, display<br>Keep independent metadata on the cell and shift the anchor on move.<br>**Check** · Add a persistent cell note and check that it stays separate from threaded discussion. |
| **SH-66** · Version recovery<br>**Implemented**<br>Univer · Full | Revision reads and restore exist. Verify a restored workbook retains its earlier calculated values.<br>`fetch.history` · `restore`<br>`server/src/actions/past.ts:20`<br>`core/src/actions/restore.ts:5` | **Verify · L2**<br>`spreadsheet.history` · governed · revision, action<br>Restore through a new revision. Preserve prior history, actors and source-link status.<br>**Check** · Preview a previous workbook version and restore it as a new revision. |
| **SH-67** · Disconnected edits<br>**Partially implemented**<br>Univer · Full | Pending work retries after a connection loss. A durable reopenable offline replica and replay log were not established.<br>No direct mapping<br>`react/src/connection/own-steps.ts:32`<br>`react/src/connection/file-connection.ts:344` | **Extend · L2**<br>`spreadsheet.offline` · session · replica, checkpoint<br>Persist a local edit queue and rebase once against confirmed server revisions.<br>**Check** · Disconnect mid-edit, change another cell elsewhere and reconcile on reconnection. |
| **SH-68** · Value provenance<br>**Partially implemented**<br>Univer · Full | History and comparisons can reconstruct some changes. Add a paged cell-specific value and author timeline.<br>`fetch.history` · `fetch.comparison`<br>`server/src/actions/past.ts:20`<br>`sheet/src/read/differences.ts:12` | **Extend · L2**<br>`spreadsheet.cellHistory` · fetch · cell, revisionRange<br>Index changed stable coordinates to old and new values, actor and revision.<br>**Check** · Find the last two authors and values of a cell after sorting it. |

#### Protection

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-69** · Workbook structure rules<br>**Missing**<br>Univer · Full | Worksheet protection and file roles do not provide a separate workbook-structure policy over tab actions.<br>No provider<br>`sheet/src/edits/sheets/protect-sheet.ts:19`<br>`sheet/src/public.ts:61` | **Build · S2**<br>`spreadsheet.structurePolicy` · governed · workbook, allowedActions<br>Enforce tab operations centrally, including rename, copy and reorder through every interface.<br>**Check** · Lock tab structure while allowing input into an editable cell. |
| **SH-70** · Tab protection<br>**Implemented**<br>Univer · Full · OSS | Worksheet protection supports allowed actions and password handling. Verify limits separately from whole-file encryption.<br>`protectSheet`<br>`sheet/src/edits/sheets/protect-sheet.ts:20` | **Verify · S2**<br>`spreadsheet.sheetPolicy` · governed · sheet, allowedActions<br>Resolve sheet-specific permissions before validating edits and export restrictions.<br>**Check** · Verify each allowed worksheet action in a protected sheet. |
| **SH-71** · Cell permissions<br>**Partially implemented**<br>Univer · Full · OSS | Locked cells and editable exceptions work. Per-principal grants for independent ranges still need an authorization model.<br>`protectSheet` · `setStyle`<br>`sheet/src/edits/sheets/protect-sheet.ts:20`<br>`sheet/src/edits/look/set-style.ts:16` | **Extend · S2**<br>`spreadsheet.rangePolicy` · governed · range, grants<br>Intersect range rules for all affected cells. Reject mixed-authority batch edits atomically.<br>**Check** · Edit a permitted range while leaving its protected neighbor intact. |
| **SH-72** · Encrypted workbooks<br>**Missing**<br>Univer · Beyond | Password-protected files are refused. Worksheet protection does not supply encrypted open and save.<br>No provider<br>`docs/status.md:68` | **Build · X1**<br>`spreadsheet.encryptedBook` · governed · file, operation, keyHandle<br>Use an established Office encryption provider and host-supplied secret handle. Verify authorized encrypted reopen.<br>**Check** · Reopen with authorized credentials and reject a failed open without changing the source. |

#### Workbook exchange

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-73** · XLSX exchange<br>**Implemented**<br>Univer · Full | XLSX ingestion and output are implemented. Retain public-file refusals, formula differences and viewer sanitization in the release criteria.<br>`upload` · `create` · `download.office`<br>`server/src/deploy/spreadsheets.ts:13`<br>`sheet/src/file/write-workbook.ts:41` | **Verify · X1**<br>`spreadsheet.xlsx` · job · direction, file, settings<br>Round-trip workbook parts, chart caches and unknown content. Emit object-level loss findings.<br>**Check** · Round-trip a modern workbook with unknown parts and compare values and formulas. |
| **SH-74** · XLS reader<br>**Missing**<br>Univer · Full | The Office package reader does not import legacy binary XLS. Add a converter with a loss report.<br>No provider<br>`sheet/src/file/opened-file.ts:9` | **Build · X2**<br>`spreadsheet.importXls` · job · file, sheetMap<br>Translate legacy binary records through a converter and report unsupported formula tokens.<br>**Check** · Import an older binary workbook and reopen the converted modern file. |
| **SH-75** · XLS writer<br>**Missing**<br>Univer · Beyond | The writer has no XLS binary destination. Check legacy limits before implementing it.<br>No provider<br>`server/src/deploy/spreadsheets.ts:13` | **Build · X2**<br>`spreadsheet.exportXls` · job · selection, compatibility<br>Preflight legacy row, column and style limits. Fail on overflow before conversion.<br>**Check** · Export a legacy workbook and verify the reopened formulas and disclosed losses. |
| **SH-76** · CSV and TSV<br>**Partially implemented**<br>Univer · Full | Delimited import detects separators and CSV output exists. Add explicit TSV output and round-trip dialect controls.<br>`upload` · `create` · `download.csv`<br>`sheet/src/file/csv-text.ts:47`<br>`core/src/actions/download.ts:10` | **Extend · X2**<br>`spreadsheet.delimited` · job · direction, delimiter, encoding, locale<br>Separate values from formulas. Test quotes, newlines and leading zeros.<br>**Check** · Round-trip one worksheet with quoted delimiters, embedded lines and Unicode in both separators. |
| **SH-77** · VBA project fidelity<br>**Partially implemented**<br>Univer · Beyond | Macro projects are kept inert in supported files. Structural editing of macro workbooks and wider project fidelity remain limited.<br>`upload` · `create` · `download.office`<br>`sheet/src/file/read-workbook.ts:129` | **Extend · X1**<br>`spreadsheet.macroPackage` · job · direction, partsPolicy<br>Preserve permitted project parts as opaque data. Compare original and returned project bytes without executing.<br>**Check** · Reopen a macro-enabled copy after supported edits and check retained inert project parts. |
| **SH-78** · XLSB exchange<br>**Missing**<br>Univer · Beyond | XLSB is explicitly rejected. Both binary directions need independent adapters.<br>No provider<br>`sheet/src/file/opened-file.ts:14` | **Build · X2**<br>`spreadsheet.binaryBook` · job · direction, file<br>Map binary sheet streams to the same workbook model. Verify dates, styles and formulas with Excel.<br>**Check** · Import and export binary workbooks with mixed formulas and compare evaluated cells. |
| **SH-79** · ODS exchange<br>**Missing**<br>Univer · Beyond | No ODS reader or writer was found. Add OpenDocument translation.<br>No provider<br>`sheet/src/file/opened-file.ts:15` | **Build · X2**<br>`spreadsheet.ods` · job · direction, file<br>Translate namespaces, formulas and repeated cells. Reopen with an independent ODS reader.<br>**Check** · Round-trip an ODS sheet with dates and named ranges and inspect conversion diagnostics. |
| **SH-80** · PDF printing<br>**Implemented**<br>Univer · Full | Print setup and PDF output exist when the renderer is installed. Verify page breaks and font substitutions.<br>`download.pdf` · `setPageSetup`<br>`sheet/src/edits/sheets/set-page-setup.ts:17`<br>`server/src/artifacts/workbench.ts:103` | **Verify · X1**<br>`spreadsheet.pdf` · job · printArea, pageSetup<br>Use a deterministic paginator and compare print boundaries, repeating headers and chart labels.<br>**Check** · Check print titles, scaling, stale values and page breaks in exported pages. |

#### Automation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SH-81** · VBA execution<br>**Missing**<br>Univer · Beyond | The workbook reader deliberately never executes macros. Any approved legacy host is a separate product dependency.<br>No provider<br>`sheet/src/file/read-workbook.ts:129` | **Build · F4**<br>`spreadsheet.runMacro` · governed · approvedProject, entry, inputs<br>Use a separately authorized compatible desktop host. Exercise a benign macro and UDF on an isolated copy.<br>**Check** · Run an approved local macro fixture in the qualified host and verify denial elsewhere. |
| **SH-82** · Action capture<br>**Missing**<br>Univer · Beyond | History and edit batches exist. No recorder that parameterizes and replays a reusable script was found.<br>No provider<br>`core/src/actions/edit.ts:5` | **Build · K3**<br>`spreadsheet.recordOperations` · edit · action, steps, parameters<br>Record semantic edits with symbolic targets. Replay against a second sheet with different IDs.<br>**Check** · Record a formatting sequence, replay it on another range and undo once. |
| **SH-83** · Scripted workflows<br>**Implemented**<br>Univer · Full | Clients can script typed workbook changes and recalculation through both transports. Keep managed recipes and job scheduling separate.<br>`fetch` · `edit` · `recalculate`<br>`server/src/http/action-routes.ts:15`<br>`server/src/mcp/mcp-door.ts:39` | **Verify · K1**<br>`spreadsheet.automation` · job · recipe, inputs, mode<br>Compose approved SDK operations with a dry run, bounded resources and one attributable result.<br>**Check** · Run the same authorized report automation in a host page and a Node process. |

### E.2. Docs · 73 operations

**Agent Office** · 28 implemented · 20 partially implemented · 25 missing

[Reference table](https://docs.univer.ai/overview/features/docs) · 51 full · 6 partial · 16 beyond. Use the `document` artifact kind.

#### Text and paragraphs

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-01** · Font attributes<br>**Implemented**<br>Univer · Full · OSS | Run-level font, size, color, bold and italic changes are public. Retest inherited styles.<br>`setTextStyle`<br>`doc/src/edits/text/set-text-style.ts:15` | **Verify · D1**<br>`document.textStyle` · edit · range, font, size, color, weight, italic<br>Split runs on exact text anchors and preserve independent attributes at either edge.<br>**Check** · Mix fonts and sizes across adjacent runs, then edit at the boundary. |
| **DO-02** · Text decorations<br>**Implemented**<br>Univer · Full · OSS | Baseline, strike and highlight changes are represented for text selections.<br>`setTextStyle`<br>`doc/src/edits/text/set-text-style.ts:15` | **Verify · D1**<br>`document.emphasis` · edit · range, baseline, strike, highlight<br>Resolve baseline shifts with font metrics. Carry highlights over wrapped lines.<br>**Check** · Combine raised and lowered text, highlighting and strikeout through paste. |
| **DO-03** · Paragraph positioning<br>**Implemented**<br>Univer · Full · OSS | Paragraph alignment, first-line and hanging indents are directly editable.<br>`setParagraphStyle`<br>`doc/src/edits/text/set-paragraph-style.ts:14` | **Verify · D1**<br>`document.paragraph` · edit · paragraphs, alignment, firstLine, hanging<br>Calculate line origins from logical margins, list depth and writing direction.<br>**Check** · Align a paragraph and verify independent first-line and hanging indents. |
| **DO-04** · Line spacing<br>**Implemented**<br>Univer · Full · OSS | Line spacing and space before and after are typed style inputs.<br>`setParagraphStyle`<br>`doc/src/edits/text/set-paragraph-style.ts:14` | **Verify · D1**<br>`document.spacing` · edit · paragraphs, line, before, after<br>Separate line box metrics from space between neighboring paragraphs.<br>**Check** · Change paragraph spacing around a page break and inspect both pages. |
| **DO-05** · Paragraph frames<br>**Partially implemented**<br>Univer · Full | Paragraph fills and rules above and below exist. Add independently editable side borders and complete frame controls.<br>`setParagraphStyle`<br>`doc/src/edits/text/set-paragraph-style.ts:14` | **Extend · D1**<br>`document.paragraphFrame` · edit · range, border, shade, divider<br>Draw paragraph decorations across wrapped and continued fragments.<br>**Check** · Preserve shading, dividers and edge strokes across adjacent paragraphs. |
| **DO-06** · Text replacement<br>**Implemented**<br>Univer · Full | Selection and document searches support targeted or bulk replacement. Exercise mixed styles.<br>`replaceText` · `search`<br>`doc/src/edits/text/replace-text.ts:16`<br>`doc/src/editor/find-panel.tsx:14` | **Verify · D1**<br>`document.replace` · edit · scope, query, replacement<br>Map matches through text runs and apply in reverse order within each story.<br>**Check** · Replace a phrase crossing two runs and retain unaffected formatting. |
| **DO-07** · Selection counts<br>**Missing**<br>Univer · Full · OSS | Outline and page information exist. No document and selection word and character count operation was found.<br>No provider<br>`doc/src/read/outline.ts:47`<br>`doc/src/editor/status-line.tsx:20` | **Build · D1**<br>`document.statistics` · fetch · selection, scope<br>Count words and graphemes with locale-aware boundaries and explicit inclusion of notes.<br>**Check** · Count characters and words in a selection containing punctuation and non-Latin text. |
| **DO-08** · Spelling and grammar<br>**Missing**<br>Univer · Beyond | No proofing service with suggestions, accept and ignore controls was found.<br>No provider<br>`doc/src/public.ts:59` | **Build · D1**<br>`document.proofread` · edit · language, selection, fixes<br>Run a language provider against a revision. Accept a suggestion without overwriting later edits.<br>**Check** · Change language mid-paragraph and accept one suggestion without modifying names. |
| **DO-09** · Tab leaders<br>**Partially implemented**<br>Univer · Partial | Imported leaders and header tab placement exist. Add explicit paragraph tab editing, decimal alignment and bar stops.<br>`setHeaderFooter`<br>`doc/src/layout/shown-paragraph.ts:28`<br>`doc/src/edits/sections/set-header-footer.ts:16` | **Extend · D1**<br>`document.tabs` · edit · paragraphs, stops, leaders<br>Lay out left, center, right, decimal and bar stops. Keep decimal positions aligned after edits. **Extend** · basic tab types → decimal and bar alignment.<br>**Check** · Align headings and page references using tab leaders. |
| **DO-10** · Source code<br>**Missing**<br>Univer · Full | Styled paragraphs do not provide a language-aware code block with literal whitespace and syntax controls.<br>No provider<br>`doc/src/edits/blocks/insert-blocks.ts:12` | **Build · D1**<br>`document.codeBlock` · edit · language, text, theme<br>Preserve literal whitespace and apply language tokens without changing copied text.<br>**Check** · Paste a code sample, change language styling and preserve indentation. |

#### Document hierarchy

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-11** · Heading styles<br>**Implemented**<br>Univer · Full · OSS | Named styles, inheritance and heading levels are modeled. Test propagation through the outline and TOC.<br>`setNamedStyle` · `setParagraphStyle`<br>`doc/src/edits/styles/set-named-style.ts:17` | **Verify · D1**<br>`document.styleDefinition` · edit · name, parent, level, attributes<br>Resolve named styles and direct overrides separately. Recompute only affected paragraphs.<br>**Check** · Modify a named heading style and verify all inheriting paragraphs. |
| **DO-12** · List levels<br>**Implemented**<br>Univer · Full · OSS | Bullets, numbering, depth and continuation are editable.<br>`setList` · `setParagraphStyle`<br>`doc/src/edits/blocks/set-list.ts:14` | **Verify · D1**<br>`document.list` · edit · paragraphs, level, template, restart<br>Persist numbering definitions and per-instance counters. Continue correctly across breaks.<br>**Check** · Nest numbered items, interrupt a list and resume numbering. |
| **DO-13** · Task items<br>**Missing**<br>Univer · Full · OSS | No interactive checkbox state on list items. A bullet glyph cannot represent task completion.<br>No provider<br>`doc/src/edits/blocks/set-list.ts:13` | **Build · D1**<br>`document.task` · edit · itemId, checked<br>Toggle list metadata independently of the text and numbering sequence.<br>**Check** · Toggle an item, reorder its parent and check completion state after undo. |
| **DO-14** · Fold headings<br>**Missing**<br>Univer · Full | Section navigation and movement exist. No user-controlled subtree folding was found.<br>No provider<br>`doc/src/editor/outline-panel.tsx:9` | **Build · D1**<br>`document.collapse` · session · headingId, expanded<br>Derive descendant visibility from outline levels and store fold state per viewer.<br>**Check** · Collapse a heading, move the subtree and reveal the original content. |
| **DO-15** · Linked contents<br>**Implemented**<br>Univer · Full | Heading-driven contents and updates exist. Check page links under section restarts and nested fields.<br>`insertContents` · `updateContents`<br>`doc/src/edits/fields/insert-contents.ts:16`<br>`checks/src/documents/editing.test.ts:92` | **Verify · D1**<br>`document.contents` · edit · levelRange, template, update<br>Generate linked entries from heading IDs. Repaginate until page references stabilize.<br>**Check** · Regenerate the contents page after moving a section and follow each destination. |
| **DO-16** · Outline navigation<br>**Implemented**<br>Univer · Full · OSS | The navigator lists headings and supports section navigation. Agents can read the outline, but cannot drive a user viewport directly.<br>`fetch.outline`<br>`doc/src/editor/outline-panel.tsx:11`<br>`doc/src/read/outline.ts:18` | **Verify · D1**<br>`document.outline` · session · headingId, direction<br>Expose the same ordered heading tree for navigation and structured agent reads.<br>**Check** · Navigate an outline after inserting duplicate heading titles. |

#### Page layout

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-17** · Paper geometry<br>**Implemented**<br>Univer · Full · OSS | Paper size, custom dimensions and orientation are writable per section.<br>`setSection`<br>`doc/src/edits/sections/set-section.ts:15` | **Verify · D2**<br>`document.paper` · edit · section, size, orientation<br>Compute page and printable rectangles from section settings. Swap axis constraints on rotation.<br>**Check** · Change paper dimensions and orientation and verify the print box. |
| **DO-18** · Section margins<br>**Implemented**<br>Univer · Full · OSS | Section margin geometry and input bounds exist. Extend independent gutter behavior under DO-28.<br>`setSection`<br>`doc/src/edits/sections/set-section.ts:15` | **Verify · D2**<br>`document.margins` · edit · section, edges, mirror<br>Resolve facing pages and inherited section defaults before line layout.<br>**Check** · Apply a different margin to the second section only. |
| **DO-19** · Forced breaks<br>**Implemented**<br>Univer · Full | Page and section breaks are typed operations with section-start choices.<br>`insertBreak`<br>`doc/src/edits/sections/insert-break.ts:19` | **Verify · D2**<br>`document.break` · edit · position, kind, nextSection<br>Insert page or section boundaries with explicit inheritance and a reversible join.<br>**Check** · Insert a hard break and a new section and distinguish them after export. |
| **DO-20** · Column flow<br>**Implemented**<br>Univer · Full | Columns, intercolumn space and column breaks are implemented. Test imbalanced multi-column content.<br>`setSection` · `insertBreak`<br>`doc/src/edits/sections/set-section.ts:15`<br>`doc/src/edits/sections/insert-break.ts:19` | **Verify · D2**<br>`document.columns` · edit · section, widths, gaps, breaks<br>Use a sequence of column boxes and balance the final section.<br>**Check** · Flow text into columns and balance content around a forced break. |
| **DO-21** · Repeated stories<br>**Implemented**<br>Univer · Full · OSS | First, even and remaining page stories can be written. Check inherited headers in imported sections.<br>`setHeaderFooter`<br>`doc/src/edits/sections/set-header-footer.ts:16` | **Verify · D2**<br>`document.headerFooter` · edit · section, variant, story, inherit<br>Resolve first-page and odd/even stories separately. Preserve links to the previous section.<br>**Check** · Differentiate opening, even and odd running heads within a section. |
| **DO-22** · Keep and widow rules<br>**Partially implemented**<br>Univer · Full | Keep options are writable and imported widow control participates in layout. Expose the widow and orphan property explicitly.<br>`setParagraphStyle`<br>`doc/src/edits/text/set-paragraph-style.ts:14`<br>`doc/src/layout/stack.ts:64` | **Extend · D2**<br>`document.pagination` · edit · paragraphs, keep, widows, orphans<br>Measure connected groups before assigning pages. Split oversized groups with a diagnostic.<br>**Check** · Keep a heading near its text and avoid a single orphan line. |
| **DO-23** · Continuous mode<br>**Missing**<br>Univer · Full · OSS | The editor scrolls laid-out pages. A true continuous layout without page boundaries was not found.<br>No provider<br>`doc/src/layout/document-pages.ts:116`<br>`doc/src/editor/status-line.tsx:20` | **Build · D2**<br>`document.flowMode` · session · mode, viewport<br>Switch between continuous and paginated layout while preserving authored page settings.<br>**Check** · Switch to continuous editing, resize the viewport and restore print layout. |
| **DO-24** · Page counters<br>**Implemented**<br>Univer · Full · OSS | Counter formats, restart, current page and total fields exist. Retain independent pagination checks.<br>`setPageNumbers` · `setHeaderFooter`<br>`doc/src/edits/sections/set-page-numbers.ts:13`<br>`doc/src/model/page-fields.ts:12` | **Verify · D2**<br>`document.pageNumber` · edit · section, start, pattern, total<br>Resolve numbering restarts and page counts after pagination using a bounded second pass.<br>**Check** · Restart numbering and verify page count after another page is inserted. |
| **DO-25** · Line counters<br>**Missing**<br>Univer · Beyond | No generated line numbers or restart configuration in the section editor.<br>No provider<br>`doc/src/edits/sections/set-section.ts:14` | **Build · D2**<br>`document.lineNumbers` · edit · scope, step, restart<br>Derive line fragments from pagination. Restart at configured boundaries and exclude suppressed paragraphs.<br>**Check** · Restart line numbers at a section and verify the next page after reflow. |
| **DO-26** · Word breaks<br>**Missing**<br>Univer · Full | No language dictionary or automatic hyphenation control was found. Existing tab leader handling is unrelated.<br>No provider<br>`doc/src/layout/shown-paragraph.ts:30` | **Build · D2**<br>`document.hyphenation` · edit · language, zone, exceptions<br>Use language-specific break candidates and a distinct authored soft hyphen.<br>**Check** · Check language-specific line breaks with hyphenation on and off. |
| **DO-27** · Background marks<br>**Missing**<br>Univer · Full | Header content does not establish watermark authoring. Add repeated behind-text layers with placement and opacity.<br>No provider<br>`doc/src/edits/sections/set-header-footer.ts:15` | **Build · D2**<br>`document.watermark` · edit · section, kind, asset, opacity<br>Anchor text or image layers to the page with consistent repeated placement.<br>**Check** · Place a translucent image and a text mark behind page content. |
| **DO-28** · Borders and gutters<br>**Partially implemented**<br>Univer · Partial | The layout reads page borders and gutter geometry. Add editable border properties and facing-page gutter placement.<br>No direct mapping<br>`doc/src/layout/page-parts.ts:24`<br>`doc/src/model/measures.ts:14` | **Extend · D2**<br>`document.pageFrame` · edit · section, border, gutter, side<br>Separate binding space from content margins. Support mirrored gutters and individual border styles. **Extend** · basic borders → full styles and independent gutters.<br>**Check** · Apply a section border and check its supported placement on facing pages. |

#### Table editing

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-29** · Grid structure<br>**Partially implemented**<br>Univer · Full | Table creation and axis insertion and deletion exist. Add atomic row and column reordering within a table.<br>`addTable` · `insertTableRows` · `deleteTableRows` · `insertTableColumns` · `deleteTableColumns`<br>`doc/src/edits/tables/add-table.ts:13`<br>`doc/src/edits/tables/insert-table-rows.ts:16` | **Extend · D3**<br>`document.tableStructure` · edit · table, axis, operation, position<br>Use stable grid IDs for create, insert, move and remove. Remap selection and merged regions.<br>**Check** · Move a table row, insert a column and check retained cell IDs. |
| **DO-30** · Cell spans<br>**Implemented**<br>Univer · Full | A merge flag supports joining and splitting cells. Verify retained content in complex spans.<br>`mergeTableCells`<br>`doc/src/edits/tables/merge-table-cells.ts:10` | **Verify · D3**<br>`document.span` · edit · table, region, action<br>Normalize row and column spans. Preserve content ordering when splitting.<br>**Check** · Split a merged area and verify undo restores its spans. |
| **DO-31** · Grid styling<br>**Implemented**<br>Univer · Full | Widths, cell colors, borders and text positioning have typed inputs.<br>`setTableCells` · `setTableLayout`<br>`doc/src/edits/tables/set-table-cells.ts:14`<br>`doc/src/edits/tables/set-table-layout.ts:16` | **Verify · D3**<br>`document.cellFormat` · edit · cells, width, borders, fill, align<br>Solve grid widths with span constraints and resolve edge precedence.<br>**Check** · Resize a column and inspect cell alignment, fills and shared edges. |
| **DO-32** · Continued tables<br>**Implemented**<br>Univer · Full | Heading repetition and row break preferences are implemented. Retain multipage fixtures.<br>`setTableLayout`<br>`doc/src/edits/tables/set-table-layout.ts:16`<br>`doc/src/layout/table-strips.ts:12` | **Verify · D3**<br>`document.tableFlow` · edit · table, repeatRows, splitRows<br>Publish continuations with repeated headers and row fragment identity.<br>**Check** · Repeat headings across pages and control whether a long row can split. |
| **DO-33** · Nested grids<br>**Partially implemented**<br>Univer · Partial | Imported inner-cell text editing is tested. A general placement path exists. Qualify nested creation, grid restructuring and round-trip behavior before closing.<br>`addTable` · `replaceText`<br>`checks/src/documents/editing.test.ts:85`<br>`doc/src/model/targets.ts:118` | **Extend · D3**<br>`document.nestedTable` · edit · cell, grid, content<br>Allow recursive cell blocks and edits with bounded layout depth. Create inside an imported table. **Extend** · imported nested grids → create and restructure.<br>**Check** · Edit a cell inside an imported nested table and reopen the file. |
| **DO-34** · Row sorting<br>**Missing**<br>Univer · Full | No row sort by typed contents was identified. Preserve headers, references and spans when adding it.<br>No provider<br>`doc/src/model/table-changes.ts:12` | **Build · D3**<br>`document.sortTable` · edit · table, columns, header, locale<br>Permute complete rows by typed cell text and preserve the header and links.<br>**Check** · Sort a mixed numeric column while preserving the table heading. |
| **DO-35** · Table calculations<br>**Missing**<br>Univer · Beyond | No live Word table arithmetic evaluator was identified. Cached result text does not recalculate totals.<br>No provider<br>`doc/src/model/field-codes.ts:23` | **Build · D3**<br>`document.tableFormula` · edit · cell, expression<br>Evaluate supported field expressions against logical grid coordinates. Refresh totals after inserting a row.<br>**Check** · Recalculate a table total after a row insertion and verify the Word field. |
| **DO-36** · Table conversion<br>**Missing**<br>Univer · Beyond | There is no paired text-to-table and table-to-text command with delimiter semantics.<br>No provider<br>`doc/src/edits/tables/add-table.ts:12` | **Build · D3**<br>`document.convertTable` · edit · range, direction, delimiter<br>Map quoted delimiters and empty values to grid cells and back without losing trailing blanks.<br>**Check** · Convert tabbed text to a table and back, preserving empty and multiline fields. |

#### Media and diagrams

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-37** · Image placement<br>**Implemented**<br>Univer · Full · OSS | Image insertion, sizing and movement are available. Inline pictures are moved through their text placement.<br>`addPicture` · `setPosition` · `replacePicture`<br>`doc/src/edits/pictures/add-picture.ts:14`<br>`doc/src/edits/pictures/set-position.ts:13` | **Verify · D3**<br>`document.image` · edit · asset, anchor, box<br>Resolve inline or floating image dimensions and retain its paragraph association.<br>**Check** · Insert a picture at a paragraph anchor and resize it. |
| **DO-38** · Image flow<br>**Partially implemented**<br>Univer · Full | Crop and rotation exist. Expose wrapping choices and verify the paragraph exclusion geometry.<br>`cropPicture` · `setPosition`<br>`doc/src/edits/pictures/crop-picture.ts:11`<br>`doc/src/edits/pictures/set-position.ts:13` | **Extend · D3**<br>`document.imageLayout` · edit · imageId, crop, angle, wrap<br>Generate wrap exclusion bounds from cropped and rotated geometry.<br>**Check** · Crop and rotate a wrapped picture near a page break. |
| **DO-39** · Shape editing<br>**Partially implemented**<br>Univer · Full | Imported drawing objects can be positioned. Text inside imported text boxes cannot be edited. Add native shape creation and connector controls.<br>`setPosition`<br>`doc/src/edits/pictures/set-position.ts:13`<br>`docs/status.md:70` | **Extend · D3**<br>`document.drawing` · edit · kind, box, ports, text<br>Use shared shapes and route connectors as paragraph-anchored drawings.<br>**Check** · Edit an anchored text box and move its connector and neighboring text. |
| **DO-40** · Editable SmartArt<br>**Missing**<br>Univer · Partial | SmartArt is retained with a rendering warning. There is no editable semantic graph or diagram layout command.<br>No provider<br>`doc/src/file/read-document.ts:61` | **Build · D3**<br>`document.diagram` · edit · graph, layout, nodeEdit<br>Keep node text and edges separate from layout. Reflow subtree on reparent and re-export editable structure. **Extend** · rendered groups → editable graph and layout.<br>**Check** · Display an imported diagram group, preserve its part and disclose fallback rendering. |

#### Charts and child sheets

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-41** · Charts<br>**Partially implemented**<br>Univer · Full | Chart insertion and data editing work for supported plots. Complete shared controls, linked roles and extended plot coverage.<br>`addChart` · `setChartData` · `setSeries`<br>`doc/src/edits/charts/add-chart.ts:7`<br>`checks/src/documents/charts-in-documents.test.ts:31` | **Extend · C1**<br>`document.chart` · edit · anchor, kind, roles, data<br>Embed the common chart model with an editable datasheet and revision-aware refresh.<br>**Check** · Edit the values behind an inserted chart and reopen the document. |
| **DO-42** · Live sheet<br>**Missing**<br>Univer · Full | Linked numbers and chart data are available. There is no in-place editable worksheet with child calculation and selection.<br>No provider<br>`doc/src/public.ts:59` | **Build · E1**<br>`document.sheetEmbed` · edit · anchor, sheetId, range, mode<br>Use the child sheet provider for editing and recalculation. Restore document caret on exit.<br>**Check** · Change an input inside an embedded sheet and verify recalculation in place. |

#### References and notation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-43** · Math layout<br>**Missing**<br>Univer · Full | Imported equations are kept and displayed as plain text. Add mathematical layout and structured equation editing.<br>No provider<br>`doc/src/file/read-document.ts:59` | **Build · D4**<br>`document.equation` · edit · anchor, expression, mathStyle<br>Build a structured math tree with nested fraction, script and radical layout.<br>**Check** · Edit a fraction with nested radicals and compare the exported equation structure. |
| **DO-44** · Page notes<br>**Implemented**<br>Univer · Full | Insertion, text updates and automatic numbering exist. Test long notes across section boundaries.<br>`addFootnote` · `setFootnote`<br>`doc/src/edits/notes/add-footnote.ts:17`<br>`doc/src/edits/notes/set-footnote.ts:15` | **Verify · D4**<br>`document.footnote` · edit · reference, body, numbering<br>Reserve page space during line assignment. Continue long notes and renumber after deletion.<br>**Check** · Add a footnote before another and verify numbering and page placement. |
| **DO-45** · End notes<br>**Partially implemented**<br>Univer · Full | Existing endnotes participate in text handling and layout. Add explicit creation, numbering and placement controls.<br>`replaceText`<br>`doc/src/layout/layout-inputs.ts:24`<br>`doc/src/edits/text/replace-text.ts:23` | **Extend · D4**<br>`document.endnote` · edit · reference, body, section<br>Collect notes by section or document and resolve cross-page navigation.<br>**Check** · Move a section and verify endnotes at the intended boundary. |
| **DO-46** · Bookmark targets<br>**Partially implemented**<br>Univer · Full | Internal links can generate reference bookmarks. Expose named bookmark creation, rename, listing and deletion.<br>`setHyperlink` · `addReference`<br>`doc/src/edits/text/set-hyperlink.ts:23`<br>`doc/src/model/bookmarks.ts:10` | **Extend · D4**<br>`document.bookmark` · edit · anchor, end, name, link<br>Preserve target IDs through splits and signal deleted destinations.<br>**Check** · Rename a bookmark and follow the link after a paragraph move. |
| **DO-47** · Figure labels and lists<br>**Partially implemented**<br>Univer · Beyond | Automatic figure labels and numbering exist. Complete creation and refresh of figure and table lists.<br>`addCaption`<br>`doc/src/edits/fields/add-caption.ts:16`<br>`docs/implementation-plan.md:770` | **Extend · D4**<br>`document.caption` · edit · objectId, sequence, format<br>Maintain sequences by object class. Rebuild a linked figure list after reordering figures.<br>**Check** · Reorder two figures and rebuild the list with working destinations. |
| **DO-48** · Live references<br>**Implemented**<br>Univer · Beyond | Number, page and text references follow targets. Keep limitations for unsupported Word switches visible.<br>`addReference`<br>`doc/src/edits/fields/add-reference.ts:35`<br>`checks/src/documents/references-and-ranges.test.ts:22` | **Verify · D4**<br>`document.crossReference` · edit · target, displayMode<br>Track bookmark and numbered targets. Editing a heading refreshes all dependent fields.<br>**Check** · Move a referenced figure across pages and verify its new page and number. |
| **DO-49** · Source management<br>**Partially implemented**<br>Univer · Beyond | Source provenance can be attached to content. Add a publication-style citation store and a generated bibliography.<br>`citeSource` · `removeSource`<br>`doc/src/edits/margin/cite-source.ts:4` | **Extend · D4**<br>`document.bibliography` · edit · sources, style, citationIds<br>Store canonical source records and derive citation and bibliography runs. Test repeated citations.<br>**Check** · Cite a source twice, change its title and verify one updated bibliography entry. |
| **DO-50** · Subject index<br>**Missing**<br>Univer · Beyond | No term-marking and generated subject index workflow found.<br>No provider<br>`doc/src/model/field-codes.ts:23` | **Build · D4**<br>`document.index` · edit · marks, collation, levels<br>Collect marked terms against final page positions and deduplicate page ranges.<br>**Check** · Move a marked term across sections and refresh its index destinations. |
| **DO-51** · Word field evaluation<br>**Partially implemented**<br>Univer · Partial | Selected page, contents, sequence and reference fields work. Catalog remaining instructions and unsupported nested switches.<br>`setPageNumbers` · `addReference` · `updateContents`<br>`doc/src/model/shown-fields.ts:7`<br>`doc/src/model/field-codes.ts:23` | **Extend · D4**<br>`document.fields` · edit · scope, instructions, updatePolicy<br>Parse supported field instructions, preserve unknown codes and report stale cached results. **Extend** · selected page and date fields → REF, SEQ and IF evaluation.<br>**Check** · Update page, contents and date fields while preserving unsupported instructions. |

#### Forms and templates

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-52** · Interactive choices<br>**Missing**<br>Univer · Full | Existing content-control markup does not provide a typed interactive option or status editor.<br>No provider<br>`doc/src/file/shown-blocks.ts:76` | **Build · D5**<br>`document.control` · edit · anchor, options, selected, status<br>Bind content controls to stable option values with separate display labels.<br>**Check** · Select a status value and reject an option outside the allowed set. |
| **DO-53** · Reusable fragments<br>**Partially implemented**<br>Univer · Partial | A document can be copied and blocks inserted. Add a reusable fragment library, parameters and independent IDs.<br>`create` · `copyChart` · `insertBlocks`<br>`core/src/actions/create.ts:10`<br>`doc/src/edits/blocks/insert-blocks.ts:13` | **Extend · D5**<br>`document.buildingBlock` · edit · library, content, parameters<br>Save reusable subtrees and allocate fresh reference IDs on insertion. **Extend** · snapshot reuse → managed reusable parts.<br>**Check** · Instantiate a saved document block twice and obtain independent IDs. |
| **DO-54** · Protected forms<br>**Missing**<br>Univer · Full | Internal tagged content and preserved imported controls are not an authorable protected Word form.<br>No provider<br>`doc/src/file/shown-blocks.ts:21` | **Build · D5**<br>`document.form` · edit · fields, bindings, lockMode<br>Protect fixed content while allowing only schema-valid form responses.<br>**Check** · Fill a restricted form, verify lock semantics and preserve unknown content controls. |
| **DO-55** · Recipient merge<br>**Missing**<br>Univer · Beyond | No recipient-bound template expansion or one-output-per-record merge workflow found.<br>No provider<br>`doc/src/public.ts:59` | **Build · D5**<br>`document.mailMerge` · job · template, dataset, outputMode<br>Generate one isolated document per row with explicit blank handling. Verify recipient separation.<br>**Check** · Merge two recipients with different optional fields and verify no data crosses copies. |
| **DO-56** · API templates<br>**Partially implemented**<br>Univer · Full | Clients can populate text and linked values by composing edits. Add typed template slots and reports of unresolved bindings.<br>`create` · `replaceText` · `linkTo`<br>`doc/src/edits/text/replace-text.ts:16`<br>`doc/src/edits/links/link-to.ts:16` | **Extend · D5**<br>`document.populate` · job · template, fieldMap, dataRevision<br>Use typed business-data slots and return unresolved field locations.<br>**Check** · Populate the same template twice without duplicating repeated sections. |

#### Collaborative editing

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-57** · Coauthoring<br>**Implemented**<br>Univer · Full | Shared editing and presence are implemented. Verify precise caret transforms on split and join and expose session control for agents.<br>`edit`<br>`core/src/messages/live.ts:8`<br>`react/src/connection/file-connection.ts:66` | **Verify · L1**<br>`document.coedit` · session · session, selection<br>Translate remote cursors across text and structure changes by anchored offsets.<br>**Check** · Maintain another user's caret while inserting paragraphs before it. |
| **DO-58** · Range comments<br>**Implemented**<br>Univer · Full · OSS | Text-anchored threads and resolution are supported. Verify legacy reply fidelity separately.<br>`addComment` · `replyToComment` · `resolveComment`<br>`doc/src/edits/margin/add-comment.ts:4`<br>`draw/src/edits/margin/resolve-comment.ts:9` | **Verify · L1**<br>`document.thread` · edit · range, action, body<br>Keep comments over split or merged paragraphs. Flag deleted selections.<br>**Check** · Keep a discussion anchored while splitting and joining the cited sentence. |
| **DO-59** · Version recovery<br>**Implemented**<br>Univer · Full | Revision history and restoring earlier content are available.<br>`fetch.history` · `restore`<br>`core/src/actions/restore.ts:5`<br>`server/src/actions/past.ts:20` | **Verify · L2**<br>`document.history` · governed · revision, action<br>Preview and restore document versions including section and note relationships.<br>**Check** · Restore an earlier document and reopen the immediately preceding version. |
| **DO-60** · Track changes<br>**Partially implemented**<br>Univer · Beyond | Imported changes can be accepted or rejected by selection or author. The editor cannot originate tracked revisions.<br>`reviewChanges`<br>`doc/src/edits/review/review-changes.ts:15`<br>`docs/status.md:69` | **Extend · L1**<br>`document.trackedChange` · edit · range, operation, decision<br>Represent insertions, deletions and formatting as attributed revisions. Accept one and reject another independently.<br>**Check** · Track insertion and deletion by two authors and selectively reject changes after reopen. |
| **DO-61** · Semantic comparison<br>**Partially implemented**<br>Univer · Full | Revision and draft comparison exist. Complete arbitrary document pairing, style and layout deltas and uncapped review.<br>`fetch.comparison`<br>`doc/src/read/differences.ts:15`<br>`react/src/connection/papers.ts:87` | **Extend · R3**<br>`document.compare` · fetch · left, right, scope<br>Compare semantic blocks, inline styles and page geometry separately.<br>**Check** · Compare two independent documents and inspect insertions, moves and formatting. |
| **DO-62** · Multi-copy reconciliation<br>**Partially implemented**<br>Univer · Beyond | Returned copies can enter draft reconciliation. Add multi-copy reviewer attribution and conflict handling against a shared base.<br>`create` · `decide` · `merge`<br>`core/src/actions/create.ts:10`<br>`core/src/actions/merge.ts:5` | **Extend · L2**<br>`document.mergeReviews` · edit · base, reviewCopies, choices<br>Reconcile review copies against a common base and surface conflicting reviewer decisions.<br>**Check** · Reconcile two returned copies with overlapping edits and retain each decision. |
| **DO-63** · Offline replay<br>**Partially implemented**<br>Univer · Full | Transient reconnection and pending edits exist. Persist local document state and resolve overlaps after restart.<br>No direct mapping<br>`react/src/connection/own-steps.ts:32`<br>`react/src/connection/file-connection.ts:344` | **Extend · L2**<br>`document.offline` · session · replica, checkpoint<br>Replay queued text edits once, preserving unresolved overlaps as review items.<br>**Check** · Type offline, reconnect after a concurrent change and resolve overlaps. |

#### Document protection

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-64** · Roles<br>**Implemented**<br>Univer · Full | Role-based file access and approval flows exist. Test role revocation during comment and draft work.<br>`share`<br>`core/src/actions/share.ts:4`<br>`server/src/actions/perform.ts:46` | **Verify · L1**<br>`document.permissions` · governed · subject, role, scope<br>Apply viewer, commenter and editor rules to content and anchored annotations.<br>**Check** · Check viewing, commenting and editing with separate accounts. |
| **DO-65** · Protected files<br>**Missing**<br>Univer · Beyond | No password-protected document open and save path.<br>No provider<br>`docs/status.md:68` | **Build · X1**<br>`document.encryptedDocument` · governed · operation, keyHandle<br>Route protected files through an established document provider. Verify a wrong credential makes no changes.<br>**Check** · Open a protected document with permission and confirm protected output after editing. |
| **DO-66** · Signature workflow<br>**Missing**<br>Univer · Beyond | No signer, consent, signature field or signing provider workflow was found.<br>No provider<br>`doc/src/public.ts:59` | **Build · X1**<br>`document.signature` · governed · field, signer, action<br>Delegate signing to an approved provider with human consent. Verify status after document modification.<br>**Check** · Check a signed report before editing and show signature status on the changed copy. |

#### Word exchange

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **DO-67** · DOCX exchange<br>**Implemented**<br>Univer · Full | DOCX import and export exist. Keep unknown content, difficult files and native Word fidelity under independent checks.<br>`upload` · `create` · `download.office`<br>`server/src/deploy/documents.ts:9`<br>`doc/src/file/read-document.ts:18` | **Verify · X1**<br>`document.docx` · job · direction, file<br>Preserve styles, sections, anchors, numbering, revisions and relationships across a Word save.<br>**Check** · Save a DOCX with sections, tables and fields and reopen in Word. |
| **DO-68** · DOC reader<br>**Missing**<br>Univer · Full | The reader handles packaged Word XML. Legacy binary DOC import requires a converter.<br>No provider<br>`doc/src/file/read-document.ts:18` | **Build · X2**<br>`document.importDoc` · job · file<br>Use a legacy document reader and check section and list conversions.<br>**Check** · Convert an older binary document and account for every unsupported element. |
| **DO-69** · DOC writer<br>**Missing**<br>Univer · Beyond | No binary DOC writer or corresponding export mode was found.<br>No provider<br>`server/src/deploy/documents.ts:9` | **Build · X2**<br>`document.exportDoc` · job · selection<br>Preflight unsupported controls and compare the converted result in a compatible reader.<br>**Check** · Save an older Word format and verify headings and any reported unsupported features. |
| **DO-70** · ODT exchange<br>**Missing**<br>Univer · Beyond | No ODT import or export adapter in the document path.<br>No provider<br>`doc/src/file/read-document.ts:18` | **Build · X2**<br>`document.odt` · job · direction, file<br>Translate document styles and lists. Verify page breaks and nested tables on reimport.<br>**Check** · Edit a styled ODT paragraph and verify the reopened list and table structure. |
| **DO-71** · Rich text and HTML<br>**Missing**<br>Univer · Beyond | Clipboard HTML is available, but downloadable HTML and RTF document formats are missing.<br>No provider<br>`core/src/actions/download.ts:10`<br>`doc/src/editor/copy-html.ts:16` | **Build · X2**<br>`document.richExport` · job · format, scope<br>Map structure into RTF and HTML with media packaging and explicit loss warnings.<br>**Check** · Transfer styled lists and hyperlinks through both RTF and HTML with loss reporting. |
| **DO-72** · Page printing<br>**Implemented**<br>Univer · Full | Paginated output exists via the layout and print-ready PDF path. Direct printer control is separate.<br>`download.pdf`<br>`doc/src/layout/document-pages.ts:116`<br>`server/src/deploy/documents.ts:9` | **Verify · D2**<br>`document.print` · job · pages, layout<br>Freeze fonts and printer-independent page breaks. Check page count and clipped content.<br>**Check** · Print selected pages and compare their order and line endings. |
| **DO-73** · PDF creation<br>**Implemented**<br>Univer · Full | The server produces document PDF bytes with the configured painter. Verify text and destinations in external readers.<br>`download.pdf`<br>`server/src/artifacts/workbench.ts:103`<br>`server/src/deploy/documents.ts:9` | **Verify · X1**<br>`document.pdf` · job · pages, options<br>Emit a standalone PDF with selectable text and internal destinations.<br>**Check** · Compare PDF output with page count, numbers, text locations and font diagnostics. |

### E.3. Slides · 66 operations

**Agent Office** · 27 implemented · 15 partially implemented · 24 missing

[Reference table](https://docs.univer.ai/overview/features/slides) · 34 full · 8 partial · 24 beyond. Use the `deck` artifact kind.

#### Slide structure

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-01** · Slide order and duplication<br>**Implemented**<br>Univer · Full | Slide lifecycle and ordering are writable. Verify duplicated charts and speaker notes have independent owned parts.<br>`addSlide` · `duplicateSlide` · `deleteSlides` · `moveSlides`<br>`deck/src/edits/slides/add-slide.ts:15`<br>`deck/src/edits/slides/duplicate-slide.ts:11`<br>`deck/src/edits/slides/move-slides.ts:10` | **Verify · T1**<br>`deck.slides` · edit · operation, ids, after<br>Create or clone the complete part graph. Reorder without breaking links and delete with undo.<br>**Check** · Duplicate and rearrange slides without losing references, then delete one. |
| **SL-02** · Canvas dimensions<br>**Partially implemented**<br>Univer · Full | Custom sizes survive imported design handling. Add a direct page-size and orientation edit with explicit resize behavior.<br>`create`<br>`deck/src/returned/taken-design.ts:53` | **Extend · T1**<br>`deck.size` · edit · width, height, orientation, resizePolicy<br>Transform placeholder and object positions using an explicit fit or crop rule.<br>**Check** · Resize the slide canvas and verify object anchors in portrait orientation. |
| **SL-03** · Slide backgrounds<br>**Implemented**<br>Univer · Full | Background inputs include color, gradients and uploaded images. Verify inherited master and local overrides.<br>`setBackground`<br>`deck/src/edits/slides/set-background.ts:14` | **Verify · T1**<br>`deck.background` · edit · slide, fill, source<br>Resolve solid, gradient and image fills through slide inheritance.<br>**Check** · Switch from a solid background to a gradient and a picture. |
| **SL-04** · Undo and redo<br>**Implemented**<br>Univer · Full | Undo and redo are explicit in the editor. The public undo action takes change IDs, including a previous inverse.<br>`undo`<br>`deck/src/editor/commands.ts:44`<br>`core/src/actions/undo.ts:5` | **Verify · T1**<br>`deck.historyStep` · edit · direction, change<br>Preserve a redo inverse for the actor and verify conflicting edits are surfaced.<br>**Check** · Undo a group move and redo it after navigating between slides. |
| **SL-05** · Theme editing<br>**Partially implemented**<br>Univer · Partial | Theme values are resolved and design return handling exists. Add direct palette and font theme authoring.<br>No direct mapping<br>`deck/src/model/inherit.ts:21`<br>`deck/src/returned/taken-design.ts:13` | **Extend · T1**<br>`deck.theme` · edit · colors, fonts, scope<br>Edit design token maps, preview affected slides and preserve explicit overrides. **Extend** · imported design tokens → author and reapply.<br>**Check** · Import a theme, preserve font and color inheritance and reopen it. |
| **SL-06** · Master editing<br>**Partially implemented**<br>Univer · Partial | Existing layouts and placeholders can be used. Create and modify masters, layouts and placeholder geometry explicitly.<br>`setSlide` · `addSlide`<br>`deck/src/edits/slides/set-slide.ts:16`<br>`deck/src/model/inherit.ts:21` | **Extend · T1**<br>`deck.master` · edit · action, layout, placeholders<br>Expose editable master and layout trees. Rebind placeholders by ID and preview local override conflicts. **Extend** · preserved masters → edit layouts and placeholder bindings.<br>**Check** · Create from two imported layouts and retain master placeholders on export. |
| **SL-07** · Skipped slides<br>**Implemented**<br>Univer · Full | Hidden state is editable and affects slideshow navigation. It is not a viewing permission.<br>`setSlide`<br>`deck/src/edits/slides/set-slide.ts:16`<br>`deck/src/editor/presenting.ts:6` | **Verify · T1**<br>`deck.skip` · edit · slideIds, hidden<br>Exclude hidden slides in normal playback while retaining direct navigation.<br>**Check** · Hide a slide during playback and restore it to the sequence. |
| **SL-08** · Slide sections<br>**Partially implemented**<br>Univer · Beyond | Section boundaries and labels exist. Add collapsible groups, section moves and corresponding session operations.<br>`setSlide`<br>`deck/src/model/sections.ts:14`<br>`deck/src/editor/slide-strip.tsx:37` | **Extend · T1**<br>`deck.section` · edit · name, slides, collapsed<br>Persist section membership and fold state independently. Move all slides in a section together.<br>**Check** · Collapse a section, move it and verify skipped slides and headings after reopen. |
| **SL-09** · Slide counters<br>**Implemented**<br>Univer · Full | Slide numbers are supported by footer fields. Verify numbering after reorder.<br>`setFooter`<br>`deck/src/edits/slides/set-footer.ts:18` | **Verify · T1**<br>`deck.number` · edit · slides, format, start<br>Evaluate numbering fields from the ordered deck after slide insertion.<br>**Check** · Renumber after moving a slide and check footer settings. |

#### Typography

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-10** · Typography<br>**Implemented**<br>Univer · Full | Font and run-level formatting are public edits. Check replacements across style boundaries.<br>`setTextStyle` · `setText`<br>`deck/src/edits/text/set-text-style.ts:11` | **Verify · T1**<br>`deck.textStyle` · edit · shape, range, style<br>Preserve styled runs when replacing text across a selection.<br>**Check** · Edit multiple styled runs inside a title and retain paragraph settings. |
| **SL-11** · Text alignment<br>**Implemented**<br>Univer · Full | Alignment, indent and before, after and line spacing inputs exist.<br>`setParagraphStyle`<br>`deck/src/edits/text/set-paragraph-style.ts:14` | **Verify · T1**<br>`deck.paragraph` · edit · shape, paragraphs, alignment, spacing<br>Compute indentation and interline positioning in shape-local coordinates.<br>**Check** · Change a hanging indent and spacing across selected paragraphs. |
| **SL-12** · Lists<br>**Implemented**<br>Univer · Full | Bullet type, numbering and list level are writable. Test inherited list styles.<br>`setParagraphStyle`<br>`deck/src/edits/text/set-paragraph-style.ts:14` | **Verify · T1**<br>`deck.list` · edit · shape, level, template<br>Inherit list numbering and transitions from the current placeholder.<br>**Check** · Indent and reorder a numbered list and verify numbering. |
| **SL-13** · Format transfer<br>**Missing**<br>Univer · Full | No dedicated format picker or attribute-only transfer command. Shape duplication is a different operation.<br>No provider<br>`deck/src/editor/commands.ts:23` | **Build · T1**<br>`deck.copyFormat` · edit · source, targets, attributes<br>Transfer chosen presentation attributes while retaining content and geometry.<br>**Check** · Copy appearance between objects while keeping target text and identity. |
| **SL-14** · Deck search<br>**Implemented**<br>Univer · Beyond | Search and replacement already exist. Test selection scope and notes separately.<br>`replaceText` · `search`<br>`deck/src/edits/text/replace-text.ts:18`<br>`deck/src/editor/find-panel.tsx:9` | **Verify · T1**<br>`deck.replace` · edit · query, scope, replacement<br>Traverse grouped text, tables and optionally notes. Preserve run styling after replacement.<br>**Check** · Replace a repeated phrase and verify slide scope, notes and undo. |
| **SL-15** · Proofing<br>**Missing**<br>Univer · Beyond | No deck-level spelling suggestions and correction workflow. Browser text-input settings are insufficient.<br>No provider<br>`deck/src/editor/commands.ts:23` | **Build · T1**<br>`deck.proofread` · edit · slides, language, fixes<br>Collect revision-scoped suggestions and apply selected fixes without changing slide geometry unexpectedly.<br>**Check** · Apply one proofing correction and verify unchanged chart labels and notes. |
| **SL-16** · Vertical writing<br>**Partially implemented**<br>Univer · Full | Paragraph direction and imported vertical modes exist. Add explicit vertical writing controls and selection mapping.<br>`setParagraphStyle`<br>`deck/src/model/read-body.ts:33`<br>`deck/src/edits/text/set-paragraph-style.ts:14` | **Extend · T1**<br>`deck.writingMode` · edit · shape, direction, vertical<br>Rotate line boxes and selection mapping for vertical and bidirectional text.<br>**Check** · Rotate text flow into vertical layout and check the insertion caret. |
| **SL-17** · Text fitting<br>**Implemented**<br>Univer · Full | Shrink, fit settings and overflow diagnostics exist. Recheck actual fonts and imported clipping behavior.<br>`setShapeStyle`<br>`deck/src/layout/shape-text.ts:32`<br>`deck/src/read/fits-no-more.ts:12` | **Verify · T1**<br>`deck.autofit` · edit · shape, mode, minFont<br>Choose shrink, expand or warn. Return exact overflow positions and resulting size.<br>**Check** · Shrink an overflowing title and report the remaining clipped text. |
| **SL-18** · Warped text<br>**Missing**<br>Univer · Beyond | Warped text is explicitly drawn straight. No editable WordArt path was found.<br>No provider<br>`deck/src/layout/shape-text.ts:36` | **Build · T1**<br>`deck.textWarp` · edit · shape, path, preset<br>Preserve editable text and map glyph baselines to a shape path. Verify reset restores straight lines.<br>**Check** · Edit curved text and compare shape bounds and editable text after PowerPoint reopen. |

#### Images

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-19** · Picture replacement<br>**Implemented**<br>Univer · Full | Supported raster images can be inserted, replaced and cropped. Keep SVG separate.<br>`addPicture` · `replacePicture` · `cropPicture`<br>`deck/src/edits/pictures/add-picture.ts:22`<br>`deck/src/edits/pictures/crop-picture.ts:15` | **Verify · T2**<br>`deck.picture` · edit · operation, asset, crop, frame<br>Preserve aspect and crop on image replacement.<br>**Check** · Replace a bitmap and retain crop position and aspect ratio. |
| **SL-20** · Vector media<br>**Missing**<br>Univer · Full | The new picture command accepts PNG, JPEG, GIF and BMP. Imported SVG handling does not expose SVG insertion.<br>No provider<br>`deck/src/edits/pictures/add-picture.ts:22` | **Build · T2**<br>`deck.svg` · edit · asset, frame, mode<br>Preserve vector media and a compatible alternate rendition. Report raster-only fallbacks.<br>**Check** · Insert scalable vector artwork, zoom and compare export fallback. |
| **SL-21** · Picture effects<br>**Partially implemented**<br>Univer · Partial | Basic shadow and line controls exist. Complete picture-specific reflection, glow and artistic effect handling.<br>`setShapeStyle`<br>`deck/src/edits/shapes/set-shape-style.ts:11`<br>`deck/src/model/shape-look.ts:9` | **Extend · T2**<br>`deck.effect` · edit · shape, kind, parameters<br>Compose shadow, glow, reflection, border and artistic filters with bounded painted extents. **Extend** · shadows and borders → reflections and artistic filters.<br>**Check** · Change a picture's shadow, glow and outline and inspect the rendered bounds. |

#### Drawing and diagrams

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-22** · Shapes and edges<br>**Partially implemented**<br>Univer · Full | Preset shapes and connector lines can be created. Add attachable ports and rerouting when targets move.<br>`addShape` · `setShapeStyle` · `setPosition`<br>`deck/src/edits/shapes/add-shape.ts:22`<br>`deck/src/model/new-shape.ts:15` | **Extend · T2**<br>`deck.shape` · edit · kind, bounds, connectorPorts<br>Maintain local transforms and route attached endpoints after movement.<br>**Check** · Move two linked shapes and check connector endpoints. |
| **SL-23** · Nested groups<br>**Implemented**<br>Univer · Full | Grouping and ungrouping are modeled. Retain transformed child geometry under nested groups.<br>`groupShapes`<br>`deck/src/edits/shapes/group-shapes.ts:11`<br>`deck/src/model/grouping.ts:17` | **Verify · T2**<br>`deck.group` · edit · members, action<br>Compose or flatten nested transforms while keeping objects visually fixed.<br>**Check** · Nest and dissolve a group without changing screen coordinates. |
| **SL-24** · Alignment and depth<br>**Implemented**<br>Univer · Full | Alignment, distribution and stacking are implemented as shape operations.<br>`arrangeShapes`<br>`deck/src/edits/shapes/arrange-shapes.ts:15` | **Verify · T2**<br>`deck.arrange` · edit · targets, axis, distribution, order<br>Calculate common alignment coordinates and a stable stacking permutation.<br>**Check** · Distribute unequal objects and change their stacking order. |
| **SL-25** · Stroke and fill<br>**Implemented**<br>Univer · Full | Fill, gradient and line controls exist. Test theme and override resolution.<br>`setShapeStyle`<br>`deck/src/edits/shapes/set-shape-style.ts:11`<br>`deck/src/model/shape-look.ts:9` | **Verify · T2**<br>`deck.paint` · edit · targets, fill, gradient, stroke<br>Resolve theme colors and line styles in both editing and exported views.<br>**Check** · Edit gradient stops and dash patterns and round-trip the geometry. |
| **SL-26** · SmartArt tree<br>**Missing**<br>Univer · Full | Diagram display or a stored drawing does not supply node creation, hierarchy edits or layout changes.<br>No provider<br>`deck/src/layout/draw-frame.ts:25` | **Build · T3**<br>`deck.smartArt` · edit · diagram, nodeAction, layout<br>Maintain a node graph and ordered layout. Export both semantic and rendered parts.<br>**Check** · Promote, move and relabel diagram nodes, then switch the layout. |
| **SL-27** · Boolean paths and vertices<br>**Missing**<br>Univer · Partial | Preset geometry rendering exists. No Boolean path operations or vertex editor was identified.<br>No provider<br>`deck/src/layout/geometry.ts:36`<br>`deck/src/edits/shapes/add-shape.ts:21` | **Build · T2**<br>`deck.path` · edit · operation, operands, vertices<br>Apply union, subtract, intersect, combine or fragment then expose vertex edits. Check holes and winding. **Extend** · Boolean operations → vertex-level path editing.<br>**Check** · Combine overlapping supported shapes and compare filled regions after undo. |
| **SL-28** · 3D objects<br>**Missing**<br>Univer · Beyond | No authorable 3D asset or camera model was found.<br>No provider<br>`deck/src/public.ts:47` | **Build · T2**<br>`deck.model3d` · edit · asset, rotation, camera<br>Store the asset and camera separately. Verify rotation and provide a static fallback.<br>**Check** · Rotate a 3D model and verify the saved view and stated fallback on another host. |

#### Grid objects

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-29** · Table structure<br>**Implemented**<br>Univer · Full | Native table and grid operations exist. Verify structure after export and undo.<br>`addTable` · `insertTableRows` · `deleteTableRows` · `insertTableColumns` · `deleteTableColumns`<br>`deck/src/edits/tables/add-table.ts:26`<br>`deck/src/edits/tables/insert-table-columns.ts:14` | **Verify · T2**<br>`deck.table` · edit · action, grid, axis, index<br>Keep native grid relationships through row and column operations.<br>**Check** · Edit row and column structure in a slide table. |
| **SL-30** · Spanning cells<br>**Implemented**<br>Univer · Full | Joining and splitting spans use the merge option. Check cell-level comments during structural changes.<br>`mergeTableCells`<br>`deck/src/edits/tables/merge-table-cells.ts:11` | **Verify · T2**<br>`deck.cellSpan` · edit · table, range, mode<br>Validate rectangular spans and restore split cell content.<br>**Check** · Split a previously merged area and edit a new cell. |
| **SL-31** · Cell formatting<br>**Implemented**<br>Univer · Full | Borders, shading, margins, row dimensions and text runs are represented.<br>`setTableCells` · `setTableLayout`<br>`deck/src/edits/tables/set-table-cells.ts:11`<br>`deck/src/edits/tables/set-table-layout.ts:18` | **Verify · T2**<br>`deck.tableStyle` · edit · cells, edges, fill, text<br>Resolve table style inheritance and explicit cell overrides.<br>**Check** · Change a shared table border and retain cell text styles. |

#### Charts and embeds

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-32** · Chart authoring<br>**Partially implemented**<br>Univer · Full | Shared native chart authoring exists. Full B and C coverage, mark manipulation, Mekko, timelines and richer bridge calculations are open.<br>`addChart` · `setChartData` · `setSeries` · `setFinanceParts`<br>`draw/src/charts/new-chart.ts:15`<br>`deck/src/editor/charted.tsx:6` | **Extend · C1**<br>`deck.chart` · edit · chartId, kind, roles, format<br>Expose all B and C plots, annotations and underlying datasets.<br>**Check** · Reorder chart series and edit data without losing the chart's anchor. |
| **SL-33** · Linked data refresh<br>**Partially implemented**<br>Univer · Full | Manual linked chart and table-cell refresh exists. Add whole-table mapping, XY and size role controls, automatic updates and independent revert.<br>`linkTo` · `setChartData` · `updateLinks`<br>`deck/src/editor/file-link-dialog.tsx:16`<br>`draw/src/charts/change-data.ts:82` | **Extend · E1**<br>`deck.refresh` · edit · objects, sourceRevisions, policy<br>Recompute linked tables and charts as one consistent reporting group.<br>**Check** · Refresh a linked table and chart from a changed spreadsheet. |
| **SL-34** · Live sheet<br>**Missing**<br>Univer · Full | An embedded chart workbook is not an editable child spreadsheet. Add a mounted sheet with its own revision and selection.<br>No provider<br>`deck/src/model/charts.ts:42` | **Build · E1**<br>`deck.sheetEmbed` · edit · sheetId, range, bounds, mode<br>Keep child identity, calculation and access checks separate from the slide frame.<br>**Check** · Edit a model in the slide and verify the deck and model histories. |
| **SL-35** · OLE packages<br>**Partially implemented**<br>Univer · Beyond | Some embedded object preview pictures are displayed. No insert, activate or change-source interface for OLE.<br>No direct mapping<br>`deck/src/model/old-object.ts:7`<br>`deck/src/layout/pictures.test.ts:37` | **Extend · E1**<br>`deck.ole` · edit · object, asset, mode<br>Preserve embedded packages and preview icons. Activate only through an authorized compatible host.<br>**Check** · Insert and edit an embedded object, then reopen on a host without the application. |

#### Links and interactions

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-36** · Links<br>**Partially implemented**<br>Univer · Partial | Text and shape web and slide links can be written. The canvas slideshow needs explicit link hit testing and activation.<br>`setHyperlink`<br>`deck/src/edits/text/set-hyperlink.ts:17`<br>`deck/src/editor/present.tsx:32` | **Extend · T2**<br>`deck.hyperlink` · edit · object, range, destination<br>Support text ranges and whole shapes with external or internal destinations. **Extend** · text web links → whole shapes and internal playback navigation.<br>**Check** · Change the destination of a link on part of a text run. |
| **SL-37** · Navigation triggers<br>**Missing**<br>Univer · Beyond | Action-button outlines are available as shapes. Slide playback lacks a general click, hover and custom action dispatcher.<br>No provider<br>`deck/src/editor/present.tsx:32`<br>`deck/src/edits/shapes/add-shape.ts:21` | **Build · T4**<br>`deck.navigation` · edit · trigger, object, action<br>Map click and hover to typed slide targets and custom sequences. Reject missing destinations.<br>**Check** · Run a click action to a hidden target and test return navigation. |

#### Motion

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-38** · Transitions<br>**Missing**<br>Univer · Full | Existing transition XML can survive. Transition selection and playback are missing.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.transition` · edit · slide, effect, duration<br>Evaluate transition state separately from persistent slide content.<br>**Check** · Choose a native page transition and replay it with reduced motion enabled. |
| **SL-39** · Object motion<br>**Missing**<br>Univer · Beyond | Timing references are maintained during deletion. No entrance, emphasis or exit authoring and execution path was found.<br>No provider<br>`deck/src/model/timing.ts:8`<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.animation` · edit · object, phase, effect, timing<br>Maintain entrance, emphasis and exit tracks and a deterministic seek operation.<br>**Check** · Reorder two builds on a grouped shape and replay after saving. |
| **SL-40** · Morph<br>**Missing**<br>Univer · Beyond | No cross-slide matching and morph runtime.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.morph` · edit · fromSlide, toSlide, matches<br>Pair shapes by identity, interpolate compatible properties and crossfade unmatched objects.<br>**Check** · Pair moved objects across consecutive slides and verify the final geometry. |
| **SL-41** · Triggered paths<br>**Missing**<br>Univer · Beyond | Timing preservation does not expose editable motion paths or event triggers.<br>No provider<br>`deck/src/model/timing.ts:8` | **Build · T4**<br>`deck.motion` · edit · shape, path, trigger<br>Evaluate a timed path relative to the original shape. Test a trigger fired twice.<br>**Check** · Start a path with its trigger and confirm unrelated objects stay still. |

#### Media

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-42** · Audio<br>**Missing**<br>Univer · Beyond | No insert-and-play audio track path through the presentation editor.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.audio` · edit · asset, start, playback<br>Attach audio tracks to the slide timeline. Verify pause, seek and slide changes.<br>**Check** · Play a trimmed audio clip and verify it stops at slide exit. |
| **SL-43** · Video<br>**Missing**<br>Univer · Beyond | No video insertion and timed playback pipeline.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.video` · edit · asset, frame, poster<br>Keep media and poster references separate. Synchronize frame time and playback state.<br>**Check** · Insert and play a video, then inspect its offline fallback. |
| **SL-44** · Trimming and cues<br>**Missing**<br>Univer · Beyond | No video or audio clip model for trims, fades or bookmarks.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.mediaEdit` · edit · asset, trim, fades, bookmarks<br>Store non-destructive in/out points and timestamped events. Validate clipped bookmarks.<br>**Check** · Set in and out points and confirm a cue fires only inside the clip. |
| **SL-45** · Narration capture<br>**Missing**<br>Univer · Beyond | No capture session, consent, narration or camera workflow.<br>No provider<br>`deck/src/editor/commands.ts:23` | **Build · T4**<br>`deck.record` · session · session, tracks, consent<br>Use a consenting host for narration and camera capture. Bind captured timestamps to slide IDs.<br>**Check** · Record a short narration and verify timing after changing slide order. |

#### Presenting

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-46** · Audience view<br>**Implemented**<br>Univer · Full | Fullscreen, keyboard navigation, black screen and exit are implemented in the UI. Add an agent-controllable presentation session.<br>No direct mapping<br>`deck/src/editor/present.tsx:6`<br>`deck/src/editor/commands.ts:111` | **Verify · T4**<br>`deck.present` · session · session, slide, action<br>Keep presenter navigation and audience view synchronized across skip, fullscreen and exit.<br>**Check** · Present full screen, jump, skip and escape while preserving the editor selection. |
| **SL-47** · Speaker notes<br>**Implemented**<br>Univer · Full | Notes are editable by slide or text range with retained formatting.<br>`setNotes`<br>`deck/src/edits/slides/set-notes.ts:13`<br>`checks/src/decks/speaker-notes.test.ts:24` | **Verify · T4**<br>`deck.notes` · edit · slide, blocks<br>Maintain speaker-only content separately from audience rendering.<br>**Check** · Edit a speaker note and keep it out of audience output. |
| **SL-48** · Presenter controls<br>**Missing**<br>Univer · Partial | The audience canvas and editor notes exist separately. No synchronized private presenter console, timer or next-slide window.<br>No provider<br>`deck/src/editor/present.tsx:6` | **Build · T4**<br>`deck.presenter` · session · session, views, clock<br>Show notes, next slide and elapsed timing privately. Resume correctly after pause. **Extend** · separate presenter view → clock and timing.<br>**Check** · Display notes and the next slide separately from the audience window. |
| **SL-49** · Pointer and ink<br>**Missing**<br>Univer · Beyond | No temporary audience laser or freehand slideshow overlay.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.pointer` · session · session, tool, path, ttl<br>Route ephemeral laser and ink overlays independently of saved slide content.<br>**Check** · Draw during a presentation and check whether marks persist only on explicit save. |
| **SL-50** · Timed playback<br>**Missing**<br>Univer · Beyond | Manual navigation exists. No timed advance sequence or autoplay loop.<br>No provider<br>`deck/src/editor/present.tsx:32` | **Build · T4**<br>`deck.advance` · edit · slide, duration, loop<br>Support timed progression, manual interruption and explicit loop endpoints.<br>**Check** · Auto-advance two slides, pause and resume without double advancement. |

#### Review and access

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-51** · Coauthoring<br>**Implemented**<br>Univer · Full | Shared file changes and presence are implemented. Agent cursor control is a separate transport gap.<br>`edit`<br>`core/src/messages/live.ts:8`<br>`react/src/connection/file-connection.ts:66` | **Verify · L1**<br>`deck.coedit` · session · session, selection<br>Track concurrent object moves and separate presence from committed positions.<br>**Check** · Move a shape while a collaborator selects another and compare final positions. |
| **SL-52** · Slide discussions<br>**Implemented**<br>Univer · Full | Anchored threads include replies and resolution. Test merged cells and deleted targets.<br>`addComment` · `replyToComment` · `resolveComment`<br>`deck/src/edits/margin/add-comment.ts:4`<br>`draw/src/edits/margin/resolve-comment.ts:9` | **Verify · L1**<br>`deck.thread` · edit · anchor, body, action<br>Anchor a discussion to slide, shape or text and preserve it on movement.<br>**Check** · Reply to a comment attached to a shape that was regrouped. |
| **SL-53** · Version recovery<br>**Implemented**<br>Univer · Full | Earlier deck versions can be inspected and restored through shared history.<br>`fetch.history` · `restore`<br>`core/src/actions/restore.ts:5`<br>`server/src/actions/past.ts:20` | **Verify · L2**<br>`deck.history` · governed · revision, action<br>Restore slide order, layouts, notes and owned objects as one revision.<br>**Check** · Restore an earlier slide order and compare the resulting deck. |
| **SL-54** · Rights management<br>**Missing**<br>Univer · Beyond | File permissions exist in the service. There is no password document exchange or rights-management integration.<br>No provider<br>`docs/status.md:68` | **Build · X1**<br>`deck.protection` · governed · file, provider, policy<br>Use authorized password or rights-management integrations and respect export restrictions.<br>**Check** · Apply a supported usage policy and verify the resulting capabilities for two recipients. |

#### PowerPoint exchange

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-55** · PowerPoint import<br>**Partially implemented**<br>Univer · Full | PPTX import exists. Legacy binary PPT conversion is missing.<br>`upload` · `create`<br>`server/src/deploy/decks.ts:8`<br>`deck/src/file/read-deck.ts:20` | **Extend · X2**<br>`deck.importDeck` · job · file, format<br>Translate PPT or PPTX into slide, theme, layout and asset graphs with loss diagnostics.<br>**Check** · Open both PPT and PPTX versions of a sample and compare the object inventory. |
| **SL-56** · PPTX generation<br>**Implemented**<br>Univer · Full | PowerPoint package generation exists. Gate native chart fidelity and viewer transformations independently.<br>`download.office`<br>`server/src/deploy/decks.ts:8`<br>`deck/src/file/write-deck.ts:121` | **Verify · X1**<br>`deck.pptx` · job · slides, options<br>Write relationship-safe editable packages and verify in PowerPoint.<br>**Check** · Export PPTX and verify editable diagrams, notes and charts in PowerPoint. |
| **SL-57** · Notes fidelity<br>**Implemented**<br>Univer · Beyond | Speaker notes survive the supported author save path. Viewer and restricted cross-deck copies can intentionally omit notes.<br>`setNotes` · `download.office`<br>`checks/src/decks/files-and-roles.test.ts:25`<br>`checks/src/decks/speaker-notes.test.ts:24` | **Verify · X1**<br>`deck.notesExchange` · job · source, roundTrip<br>Restore note bodies and notes-master relationships after an independent save.<br>**Check** · Modify one slide and compare multiline speaker notes before and after PPTX reopen. |
| **SL-58** · Transition fidelity<br>**Implemented**<br>Univer · Beyond | The preservation test checks a retained fade when a shape is removed. Verify other effects in Office. This row measures preservation only.<br>`upload` · `create` · `download.office`<br>`checks/src/decks/slides-and-text.test.ts:57`<br>`deck/src/returned/taken-slide.ts:27` | **Verify · X1**<br>`deck.transitionExchange` · job · source, roundTrip<br>Map slide transition definitions and timing. Compare playback before and after reopen.<br>**Check** · Change a title and check the same transition and parameters on the returned slide. |
| **SL-59** · Animation fidelity<br>**Implemented**<br>Univer · Beyond | Timing pruning retains surviving animation targets and supports undo. Native replay needs external verification.<br>`upload` · `create` · `download.office`<br>`deck/src/model/timing.ts:8`<br>`checks/src/decks/slides-and-text.test.ts:57` | **Verify · X1**<br>`deck.animationExchange` · job · source, roundTrip<br>Preserve target IDs and timing trees. Verify grouped-shape animation after a PowerPoint save.<br>**Check** · Remove one animated target and verify the order and triggers of remaining objects. |
| **SL-60** · VBA and controls<br>**Missing**<br>Univer · Beyond | No supported VBA or ActiveX execution host.<br>No provider<br>`deck/src/public.ts:47` | **Build · X1**<br>`deck.legacyControl` · governed · approvedHost, project, action<br>Use an authorized desktop provider for approved VBA or ActiveX use. Preserve inactive controls otherwise.<br>**Check** · Round-trip a macro-enabled slide file and check retained controls without executing code. |

#### Output

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-61** · Print layouts<br>**Partially implemented**<br>Univer · Full | Slide page output exists. Add handout layouts, notes pages and their print controls.<br>`download.pdf`<br>`server/src/deploy/decks.ts:8`<br>`core/src/actions/download.ts:10` | **Extend · T4**<br>`deck.print` · job · slides, layout, notes<br>Render slides, handouts and notes pages with predictable pagination.<br>**Check** · Print regular pages, compact handouts and annotated presenter pages. |
| **SL-62** · Notes and handout masters<br>**Missing**<br>Univer · Beyond | No authoring surface for handout or notes masters was found.<br>No provider<br>`deck/src/public.ts:47` | **Build · T4**<br>`deck.printMaster` · edit · kind, placeholders, grid<br>Make handout and note templates independently editable. Compare repeated printed slots.<br>**Check** · Change the notes master and compare the printed result on two pages. |
| **SL-63** · Direct PDF<br>**Implemented**<br>Univer · Beyond | Configured server rendering produces PDF independently of system printing.<br>`download.pdf`<br>`server/src/artifacts/workbench.ts:103`<br>`server/src/deploy/decks.ts:8` | **Verify · T4**<br>`deck.pdf` · job · slides, profile<br>Export directly with embedded fonts, links and an explicit hidden-slide policy.<br>**Check** · Export a slide deck to PDF in a headless session and compare page bounds and fonts. |
| **SL-64** · Still images<br>**Partially implemented**<br>Univer · Partial | PNG output and slide pictures exist. Add JPEG and explicit resolution, batch and background controls.<br>`download.png` · `fetch.picture`<br>`core/src/actions/download.ts:10`<br>`core/src/actions/fetch.ts:9` | **Extend · T4**<br>`deck.images` · job · slides, format, dpi<br>Write PNG and JPEG with explicit dimensions and background, independent of browser screenshots. **Extend** · browser PNG capture → direct PNG and JPEG files.<br>**Check** · Export a single slide to a bitmap at two resolutions. |
| **SL-65** · Movie render<br>**Missing**<br>Univer · Beyond | No video encoder or timing-driven slideshow export.<br>No provider<br>`core/src/actions/download.ts:10` | **Build · T4**<br>`deck.renderVideo` · job · slides, fps, timing, media<br>Render a fixed frame sequence from the playback timeline and verify duration and audio alignment.<br>**Check** · Render a short timed show and compare duration, audio alignment and final frame. |

#### Accessible navigation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **SL-66** · Alt text and reading sequence<br>**Partially implemented**<br>Univer · Partial | Object descriptions are writable. Add an independent reading order and verify keyboard and screen-reader results.<br>`setShapeStyle` · `addPicture`<br>`deck/src/edits/shapes/set-shape-style.ts:11`<br>`deck/src/edits/pictures/add-picture.ts:22` | **Extend · T2**<br>`deck.accessibility` · edit · object, altText, order<br>Store reading order separately from paint order. Export descriptions and verify keyboard navigation. **Extend** · descriptions → independent reading sequence.<br>**Check** · Add an alternative description to a non-text object and retain it after export. |

### E.4. Boards · 51 operations

**Agent Office** · 0 implemented · 0 partially implemented · 51 missing

[Reference table](https://docs.univer.ai/overview/features/canvas) · 32 full · 3 partial · 16 beyond. Introduce the proposed `board` kind after K2.

#### Spatial structure

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-01** · Infinite workspace<br>**Missing**<br>Univer · Full | Slide coordinates are bounded. No camera or spatial board index.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.viewport` · session · center, zoom, region<br>Use world coordinates, a spatial index and tile culling. Return exact world bounds for agents.<br>**Check** · Pan and zoom between distant objects without moving their world coordinates. |
| **BO-02** · Containers<br>**Missing**<br>Univer · Full | No frame membership, clipping or parent transforms.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.frame` · edit · children, bounds, clip<br>Store parent identity and child transforms. Preserve positions when reparenting.<br>**Check** · Move a parent frame across the canvas and keep its children aligned. |
| **BO-03** · Swimlanes<br>**Missing**<br>Univer · Full | No lane model that reflows child objects.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.lane` · edit · frame, index, size<br>Resize swimlanes with minimum dimensions and adjust related connectors.<br>**Check** · Resize lanes around existing objects and inspect their membership. |
| **BO-04** · Groups and alignment<br>**Missing**<br>Univer · Full | Slide groups have no board selection or alignment commands.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.arrange` · edit · objects, group, align, distribute<br>Calculate common world bounds before transforming nested groups.<br>**Check** · Align several grouped shapes with different local rotations. |
| **BO-05** · Layer order<br>**Missing**<br>Univer · Full | Slide stacking has no frame-aware z-order.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.order` · edit · objects, relativeTo, position<br>Persist a stable sibling order and test overlap hit selection.<br>**Check** · Send a group behind another and compare hit testing with the visible stack. |
| **BO-06** · Edit locks<br>**Missing**<br>Univer · Full | File roles cannot lock individual board nodes.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.lock` · edit · objects, mode<br>Distinguish accidental-edit locks from access rights. Require explicit unlock.<br>**Check** · Lock an object against an accidental move and restore its previous position. |
| **BO-07** · Template library<br>**Missing**<br>Univer · Partial | No board template or instantiation path.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B1**<br>`board.template` · edit · action, selection, library<br>Publish reusable board templates with fresh IDs and no inherited private links. **Extend** · copied snapshot → searchable template collection.<br>**Check** · Duplicate an entire saved board and verify new independent object identities. |

#### Board primitives

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-08** · Typography<br>**Missing**<br>Univer · Full | Text primitives exist without a board text editor.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.text` · edit · bounds, runs, style<br>Reuse rich text and font measurements across zoom and export.<br>**Check** · Style a label and edit it at high magnification. |
| **BO-09** · Images<br>**Missing**<br>Univer · Full | Deck picture insertion cannot create a board image.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.image` · edit · asset, transform<br>Keep source bytes separate from tiled previews and move by stable ID.<br>**Check** · Insert a picture and resize it while preserving proportions. |
| **BO-10** · Freehand<br>**Missing**<br>Univer · Full | No strokes stored in world coordinates.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.stroke` · edit · samples, pressure, brush<br>Simplify sampled paths deterministically while preserving editable source points.<br>**Check** · Draw a freehand stroke and undo it as a single action where supported. |
| **BO-11** · Shape presets<br>**Missing**<br>Univer · Full | Shared geometry has no board shape owner.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.shape` · edit · preset, style, bounds<br>Use the same local path for drawing, snapping and selection.<br>**Check** · Switch shape styles and keep the text centered. |
| **BO-12** · Connectors<br>**Missing**<br>Univer · Full | No routed edges attached to board ports.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.edge` · edit · endpoints, route, label<br>Attach to ports and recompute routes around obstacles after moves.<br>**Check** · Move a labeled arrow and reroute it after moving an endpoint. |
| **BO-13** · Sticky notes<br>**Missing**<br>Univer · Full | No sticky-note type with an editable body.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B2**<br>`board.sticky` · edit · text, color, owner<br>Provide resizable note objects with wrapping and bulk edits.<br>**Check** · Create a sticky note, wrap its contents and change its background. |

#### Semantic diagrams

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-14** · Mind maps<br>**Missing**<br>Univer · Full | No hierarchy or branch layout for board nodes.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B3**<br>`board.mindMap` · edit · root, branch, operation<br>Store ordered branches and incrementally lay out the affected subtree.<br>**Check** · Add a branch to a mind map and recompute the subtree layout. |
| **BO-15** · Mermaid flow import<br>**Missing**<br>Univer · Full | No flow parser producing editable nodes.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B3**<br>`board.flowchart` · edit · source, syntax, layout<br>Parse Mermaid flow graphs into independent nodes and edges. Surface unsupported constructs.<br>**Check** · Turn a Mermaid flow into editable nodes and reconnect two of them. |
| **BO-16** · UML, ER and sequence<br>**Missing**<br>Univer · Full | No board schema for specialized diagram elements.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B3**<br>`board.diagram` · edit · kind, participants, relations<br>Model UML types, ER cardinality and sequence messages separately from their visual styles.<br>**Check** · Draw typed associations and attach messages to sequence lifelines. |
| **BO-17** · Mermaid semantic import<br>**Missing**<br>Univer · Full | No semantic round trip between diagrams and source.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B3**<br>`board.importDiagram` · edit · syntax, source<br>Convert Mermaid class or ER input into editable entities. Preserve semantic connection ends.<br>**Check** · Import class and entity relationships, then rename one entity. |

#### Schedules and tasks

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-18** · Kanban<br>**Missing**<br>Univer · Full | No card move between board columns.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.kanban` · edit · view, groupField, cards<br>Bind cards to records and translate movement into a field update.<br>**Check** · Move a card to a different status and verify the record view follows. |
| **BO-19** · Schedule views<br>**Missing**<br>Univer · Partial | No task bars tied to a board time scale.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.timeline` · edit · items, start, end, lane<br>Offer editable standalone schedules alongside embedded record views. Move a dependency and reflow its dates. **Extend** · linked record schedules → standalone calendar objects.<br>**Check** · Show a project schedule through an embedded record view. |

#### Data objects

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-20** · Cell editing<br>**Missing**<br>Univer · Full | Worksheet edits cannot target a board grid.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.table` · edit · grid, cellPatch<br>Keep one native cell model with range selection and reusable layout.<br>**Check** · Edit cells in a native board table and resize one row. |
| **BO-21** · Record projections<br>**Missing**<br>Univer · Full | No record source or board projection.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.recordView` · edit · source, fields, filter, groups<br>Render typed field projections and delegate updates to the authorized records engine.<br>**Check** · Filter an embedded record collection and group it on the board. |
| **BO-22** · Computed summaries<br>**Missing**<br>Univer · Full | No board query for derived totals.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.summary` · edit · source, formula, groups<br>Evaluate record calculations once and refresh summaries after linked edits.<br>**Check** · Change a record value and reconcile its derived summary. |
| **BO-23** · Live sheets<br>**Missing**<br>Univer · Full | File links do not mount a live worksheet.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.sheetEmbed` · edit · source, range, frame<br>Translate child pointer coordinates into the spreadsheet. Preserve its independent calculation state.<br>**Check** · Edit a sheet inside a frame and recalculate without leaving the board. |

#### Visual analytics

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-24** · Charts<br>**Missing**<br>Univer · Full | No board host for shared chart layouts.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.chart` · edit · frame, kind, fields<br>Insert the common chart model at world coordinates and expose editable parts.<br>**Check** · Create a chart on the board from a selected dataset. |
| **BO-25** · Plot updates<br>**Missing**<br>Univer · Full | No chart invalidation on a board source revision.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.refreshChart` · edit · chartId, revision<br>Recompute from source roles and invalidate affected tiles across zoom levels.<br>**Check** · Change a chart input and check redraw at two zoom levels. |

#### Shared work

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-26** · Live cursors<br>**Missing**<br>Univer · Full | Existing presence lacks a board viewport.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`board.coedit` · session · session, selection, pointer<br>Send viewport presence separately from durable spatial changes.<br>**Check** · Edit separate frames together and display remote pointers. |
| **BO-27** · Anchored discussions<br>**Missing**<br>Univer · Full | No node or region comment anchors.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`board.thread` · edit · object, point, body, action<br>Store object-relative comment anchors and handle deletion explicitly.<br>**Check** · Resolve a thread anchored to a moved board element. |
| **BO-28** · Roles<br>**Missing**<br>Univer · Full | No board ACL target in the file registry.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`board.access` · governed · subject, role, frame<br>Apply content and embedded child permissions consistently to all viewers.<br>**Check** · Confirm that all three file roles behave consistently in the board editor. |
| **BO-29** · Version recovery<br>**Missing**<br>Univer · Full | No board snapshot to restore.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L2**<br>`board.history` · governed · revision, action<br>Restore graph hierarchy and references while rechecking current access.<br>**Check** · Restore a previous frame hierarchy and inspect the changes. |
| **BO-30** · Private collaboration<br>**Missing**<br>Univer · Beyond | No participant-specific board state.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.privateSession` · governed · group, devicePolicy<br>Integrate an established end-to-end collaboration provider. Test authorized devices, revoked access and explicitly joined agent endpoints.<br>**Check** · Have two participants edit privately and verify isolation before sharing. |

#### Facilitation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-31** · Voting<br>**Missing**<br>Univer · Beyond | No ballot state, voter scope or tally.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.vote` · session · session, options, allocation<br>Deduplicate participant votes and reveal the same tally to all authorized clients at close.<br>**Check** · Submit a vote twice on retry and count a single ballot. |
| **BO-32** · Countdown<br>**Missing**<br>Univer · Beyond | No shared board timer.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.timer` · session · session, deadline, action<br>Calculate remaining time from a shared deadline and reconcile late joins.<br>**Check** · Rejoin a running timer and compare remaining time on both clients. |
| **BO-33** · Private reveal<br>**Missing**<br>Univer · Beyond | No private contribution set or reveal transaction.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.brainstorm` · session · session, revealAt, scope<br>Keep private submissions separate until reveal. Verify previews and agents respect visibility.<br>**Check** · Reveal a private batch once and verify history records its new audience. |
| **BO-34** · Follow viewport<br>**Missing**<br>Univer · Beyond | No subscription to another camera.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.follow` · session · session, leader, mode<br>Subscribe to one participant viewport. Local navigation cancels following.<br>**Check** · Follow a moving camera, break away locally and verify the leader is unaffected. |
| **BO-35** · Host focus<br>**Missing**<br>Univer · Beyond | No moderator broadcast of focus.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.focusGroup` · session · session, frame, participants<br>Broadcast an authorized focus request with local opt-out and a clear return action.<br>**Check** · Broadcast a frame and verify receiver focus without changing object positions. |
| **BO-36** · Breakouts<br>**Missing**<br>Univer · Beyond | No isolated rooms with controlled return.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.breakout` · session · session, groups, frames<br>Assign participants to rooms with scoped frames and restore main context on exit.<br>**Check** · Move between rooms and confirm each participant sees only permitted work. |
| **BO-37** · Calls and screen share<br>**Missing**<br>Univer · Beyond | No board media session or screen stream.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.meeting` · session · session, media, consent<br>Integrate a live meeting provider. Require participant consent for screen or camera input.<br>**Check** · Start and stop sharing, then confirm capture ends on disconnect. |

#### Presentation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-38** · Frame show<br>**Missing**<br>Univer · Beyond | Deck playback cannot sequence board frames.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.present` · session · frames, session, step<br>Define a frame itinerary and keep the audience viewport independent from the editor.<br>**Check** · Present selected frames and verify their sequence on the audience surface. |
| **BO-39** · Presenter transfer<br>**Missing**<br>Univer · Beyond | No presenter ownership handoff.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.handoff` · session · session, presenter, notes<br>Transfer one presenter role without revealing private notes to the audience.<br>**Check** · Hand off control and confirm the previous presenter cannot advance. |
| **BO-40** · Staged reveal<br>**Missing**<br>Univer · Partial | No visibility stages attached to frames.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.reveal` · edit · frame, items, sequence<br>Store presentation visibility separately from editor access. Step through individual objects. **Extend** · manual visibility → host-driven staged reveal.<br>**Check** · Hide a frame for presentation and show it again without altering permissions. |
| **BO-41** · Temporary ink<br>**Missing**<br>Univer · Beyond | No ephemeral overlay for a board session.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.ink` · session · session, path, ttl<br>Render time-limited pointer trails and remove them on expiry or session end.<br>**Check** · Draw temporary ink and verify it is absent on reopening the board. |
| **BO-42** · Recorded walkthrough<br>**Missing**<br>Univer · Beyond | No capture of the camera path or narration.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B5**<br>`board.record` · session · session, region, tracks<br>Capture consenting narration, viewport and board revisions. Verify seek and replay.<br>**Check** · Replay a walkthrough and compare camera positions and narration at two timestamps. |

#### Board exchange

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **BO-43** · Native save<br>**Missing**<br>Univer · Full | No serializable board artifact.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.snapshot` · job · direction, assets<br>Round-trip all objects and references as a versioned native package.<br>**Check** · Save a board with references and reopen every supported object as editable. |
| **BO-44** · Offline replay<br>**Missing**<br>Univer · Full | No board operation log or disconnected replay.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.offline` · session · replica, checkpoint<br>Queue local graph operations and reconcile deleted parents on reconnect.<br>**Check** · Reopen local changes offline and later reconcile shared changes. |
| **BO-45** · PNG<br>**Missing**<br>Univer · Full | Raster output lacks board-region selection.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.png` · job · bounds, scale<br>Composite tiles without seams and verify the requested transparent pixel dimensions.<br>**Check** · Export a cropped region to PNG at a chosen scale. |
| **BO-46** · JPEG<br>**Missing**<br>Univer · Full | No board raster encoder for JPEG.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.jpeg` · job · bounds, scale, quality<br>Flatten alpha against the chosen background and report pixel size.<br>**Check** · Export a JPEG with a predictable background and dimensions. |
| **BO-47** · SVG<br>**Missing**<br>Univer · Beyond | No board vector scene exporter.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.svg` · job · bounds, fontPolicy<br>Preserve paths and text as vector elements. Report any rasterized subobjects.<br>**Check** · Export a cropped region and verify vector labels, paths and clipping. |
| **BO-48** · Direct PDF<br>**Missing**<br>Univer · Beyond | Existing PDF output has no board pagination.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.pdf` · job · frames, pageSize<br>Generate one PDF page per selected frame without a printer dependency.<br>**Check** · Export two frames of different sizes and compare both PDF page boxes. |
| **BO-49** · PowerPoint output<br>**Missing**<br>Univer · Full | No board-frame to slide conversion.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.pptx` · job · frames, scale<br>Map native objects to slide shapes and flag groups that become images.<br>**Check** · Convert a board frame to PPTX and reopen supported objects as native shapes. |
| **BO-50** · PDF and PowerPoint import<br>**Missing**<br>Univer · Beyond | No importer that places pages or slides on a board.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.importPages` · job · file, mode<br>Turn PDF pages or PPT slides into frames. Distinguish editable imports from backdrops.<br>**Check** · Place one PDF page and one slide on the board and inspect editability and coordinates. |
| **BO-51** · CSV extracts<br>**Missing**<br>Univer · Beyond | No board data extraction in spatial order.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · B4**<br>`board.csv` · job · tables, textOrder, encoding<br>Export selected table rows and spatially ordered text with escaping for multiline notes.<br>**Check** · Export multiline text and a table then reparse the CSV and compare order and quoting. |

### E.5. Relational tables · 63 operations

**Agent Office** · 0 implemented · 0 partially implemented · 63 missing

[Reference table](https://docs.univer.ai/overview/features/relational-table) · 38 full · 8 partial · 17 beyond. Introduce the proposed `records` kind after K2.

#### Typed fields

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-01** · Contact data<br>**Missing**<br>Univer · Full | Cells lack contact-field identity and validation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.contact` · edit · field, kind, validation<br>Retain human-readable display and a validated typed URL, email or phone value.<br>**Check** · Validate contact fields separately from ordinary text and URLs. |
| **RT-02** · Numeric and date fields<br>**Missing**<br>Univer · Full | Worksheet formats are not typed record fields.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.scalar` · edit · field, kind, unit, precision<br>Keep decimal quantity, currency and timezone policy distinct from display format.<br>**Check** · Sort nullable currency and date values with their original precision. |
| **RT-03** · Choice fields<br>**Missing**<br>Univer · Full | No record choice dictionary or multi-select storage.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.choice` · edit · field, optionIds, multiple<br>Persist option IDs so labels can change without rewriting records.<br>**Check** · Rename an option without losing existing single and multiple choices. |
| **RT-04** · Rating and toggle<br>**Missing**<br>Univer · Full | No typed rating or switch values.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.rating` · edit · field, maximum, checked<br>Validate bounded ratings and preserve unset versus false.<br>**Check** · Toggle a flag and enforce the configured rating bounds. |
| **RT-05** · People<br>**Missing**<br>Univer · Full | No field references to organization members.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.person` · edit · field, principalIds<br>Resolve tenant members by ID. Keep historical assignments when an account is disabled.<br>**Check** · Assign a person and display the record correctly after membership changes. |
| **RT-06** · File assets<br>**Missing**<br>Univer · Full | No per-record attachments or download policy.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.attachment` · edit · record, field, assets<br>Store protected references and thumbnails. Check access at retrieval time.<br>**Check** · Attach a file and image, then restore a prior revision of the record. |
| **RT-07** · Authorship<br>**Missing**<br>Univer · Full | No row creator and editor metadata.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.auditFields` · edit · field, event<br>Derive creation and update actors and times from the commit, including agent attribution.<br>**Check** · Separate creation and modification metadata after a collaborator edits. |
| **RT-08** · Auto numbering<br>**Missing**<br>Univer · Full | No record sequence allocator.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.sequence` · edit · field, format<br>Allocate once per durable new record. Retry without incrementing twice.<br>**Check** · Create simultaneous records and verify unique generated numbers. |
| **RT-09** · Barcode input<br>**Missing**<br>Univer · Beyond | No scan-to-field input.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.barcode` · edit · field, symbology, value<br>Store normalized identifiers and validate camera or typed input. Verify leading zeros after a scan.<br>**Check** · Scan a code with leading zeros and verify the stored value on a second device. |
| **RT-10** · Elapsed time<br>**Missing**<br>Univer · Beyond | No duration field with elapsed time rules.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.duration` · edit · field, unit, value<br>Store canonical durations and render configurable units. Test a sum spanning multiple days.<br>**Check** · Edit a duration over 24 hours and compare grouped totals. |
| **RT-11** · Record actions<br>**Missing**<br>Univer · Beyond | No row-bound button invocation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.button` · edit · field, label, actionRef<br>Bind an approved command to a record. Check action permissions at invocation.<br>**Check** · Invoke a row action twice with one request ID and expect one effect. |

#### Relationships and computation

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-12** · Related rows<br>**Missing**<br>Univer · Full | No relation endpoints between stable row IDs.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.relation` · edit · field, targetTable, inverse<br>Maintain a typed relationship index and enforce deletion policy.<br>**Check** · Connect records across two tables in the same file. |
| **RT-13** · Multi-links<br>**Missing**<br>Univer · Full | No many-to-many edge storage.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.links` · edit · record, field, targetIds<br>Update ordered multi-links without duplicates. Maintain inverse references in the same transaction.<br>**Check** · Add and remove several links from one record and reconcile reverse links. |
| **RT-14** · Hierarchy<br>**Missing**<br>Univer · Full | No parent chain with cycle checks.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.parent` · edit · record, parentId, position<br>Reject hierarchy cycles and preserve subtree order during moves.<br>**Check** · Reparent a subtree and reject a cycle. |
| **RT-15** · Lookup column<br>**Missing**<br>Univer · Partial | Lookup formulas lack a record relation graph.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.lookup` · edit · field, link, targetField<br>Expose computed linked values as a typed field. Invalidate on relink and target edit. **Extend** · formula lookup → typed lookup column.<br>**Check** · Read a value from a related record using a formula. |
| **RT-16** · Aggregate column<br>**Missing**<br>Univer · Partial | No rollup invalidation along relations.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.rollup` · edit · field, link, measure, aggregate<br>Maintain incremental group state and check empty-link results and source visibility. **Extend** · aggregate expression → dedicated rollup definition.<br>**Check** · Recalculate a related sum after a child record is moved. |
| **RT-17** · Link counts<br>**Missing**<br>Univer · Partial | No edge counts maintained on deletion.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.countLinks` · edit · field, link, distinct<br>Count visible linked IDs with explicit duplicate semantics. Zero links must return zero. **Extend** · linked-ID formula → distinct count field.<br>**Check** · Count a changing set of valid related records and handle broken links. |
| **RT-18** · Calculated fields<br>**Missing**<br>Univer · Full | No field dependency graph per schema.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A2**<br>`records.formula` · edit · field, expression<br>Compile field IDs into a dependency graph. Recompute changed records and detect loops.<br>**Check** · Change a computed field's expression and verify recalculation order. |

#### Projections

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-19** · Grid<br>**Missing**<br>Univer · Full | Spreadsheet grids do not project a record query.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewGrid` · edit · view, columns, frozen<br>Project records through a paginated stable cursor and preserve per-view column settings.<br>**Check** · Edit a grid with thousands of rows while retaining scroll position. |
| **RT-20** · Kanban<br>**Missing**<br>Univer · Full | No grouped record lanes or drag-to-edit.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewKanban` · edit · view, group, order<br>Move a card by changing its grouping field and ordered position.<br>**Check** · Drag a card between groups and update the underlying field once. |
| **RT-21** · Calendar<br>**Missing**<br>Univer · Full | No calendar projection of date fields.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewCalendar` · edit · view, start, end, timezone<br>Use interval queries and convert a drag into a date edit across daylight changes.<br>**Check** · Move a calendar item through a time-zone boundary. |
| **RT-22** · Cards<br>**Missing**<br>Univer · Full | No field layout for gallery cards.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewGallery` · edit · view, cover, fields<br>Render a selected attachment and an authorized subset of record fields.<br>**Check** · Change the cover field for a gallery of records. |
| **RT-23** · Outline list<br>**Missing**<br>Univer · Beyond | No record hierarchy to expand.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewList` · edit · view, parent, expanded<br>Represent flat and nested lists with persistent expansion choices. Keep order after reparenting.<br>**Check** · Collapse a subtree and move its parent without losing child order. |
| **RT-24** · Gantt<br>**Missing**<br>Univer · Full | No time bars backed by task records.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewGantt` · edit · view, taskDates, scale<br>Use the shared timeline renderer with interval virtualization and record-backed dates.<br>**Check** · Resize a task on the project schedule and verify its dates. |
| **RT-25** · Task dependencies<br>**Missing**<br>Univer · Full | No dependency edges or scheduling rules.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.dependency` · edit · fromTask, toTask, kind, lag<br>Check schedule cycles and preview successor movement before applying changes.<br>**Check** · Link two scheduled tasks and report conflicting constraints. |
| **RT-26** · Baseline tracking<br>**Missing**<br>Univer · Full | No baseline snapshot for planned dates.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.baseline` · edit · view, revision, fields<br>Freeze planned intervals separately and report drift against current dates.<br>**Check** · Compare current dates with an unchanged baseline after rescheduling. |
| **RT-27** · Timeline<br>**Missing**<br>Univer · Beyond | No timeline projection of a saved view.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.viewTimeline` · edit · view, lanes, range<br>Create a standalone time-axis view with lane packing independent from task dependencies.<br>**Check** · Move a date span across a month boundary and verify the corresponding record. |

#### Intake

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-28** · Forms<br>**Missing**<br>Univer · Partial | No form-to-record submission.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.form` · edit · table, fields, submitPolicy<br>Store a versioned form and validate submissions server-side into new records. **Extend** · host forms → embedded form editor and submissions.<br>**Check** · Submit a form through the host and trace the created entry. |
| **RT-29** · Conditional intake<br>**Missing**<br>Univer · Partial | No branching question rules.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.formRule` · edit · form, condition, required, visible<br>Evaluate visibility and required fields consistently in preview and submission. **Extend** · host conditions → native validation and visibility.<br>**Check** · Make one form field conditionally required and check both branches. |
| **RT-30** · Public intake<br>**Missing**<br>Univer · Partial | No scoped submit-only public form.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.publishForm` · governed · form, audience, expiry<br>Grant create-only access without record listing. Verify revocation and duplicate submission handling. **Extend** · host sharing → scoped external create-only intake.<br>**Check** · Open a shared form only for an audience allowed by the deployment. |

#### Query controls

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-31** · Filtering<br>**Missing**<br>Univer · Full | Worksheet filters cannot query related records.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.filter` · edit · view, predicate<br>Compile a typed Boolean predicate with explicit null semantics.<br>**Check** · Combine two predicates and recover the original view after clearing them. |
| **RT-32** · Sorting<br>**Missing**<br>Univer · Full | No stable order on a saved record view.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.sort` · edit · view, orderedKeys<br>Apply stable multi-key sorting with an ID tie-breaker for pagination.<br>**Check** · Sort on a second key and keep the first key stable. |
| **RT-33** · Grouping<br>**Missing**<br>Univer · Full | No nested group keys or subtotals for a projection.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.group` · edit · view, dimensions<br>Use typed bucket keys and consistent subtotal membership across levels.<br>**Check** · Group on a nullable field and reconcile subtotals. |
| **RT-34** · Color rules<br>**Missing**<br>Univer · Full | Sheet formatting cannot style a record view.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A3**<br>`records.color` · edit · view, rules, priority<br>Resolve conditional highlighting against authorized fields and display precedence.<br>**Check** · Apply conditional styling without changing any stored records. |

#### Dashboards

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-35** · Dashboards<br>**Missing**<br>Univer · Full | No dashboard widgets over record queries.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.dashboard` · edit · widgets, layout, source<br>Compose metrics and charts from a shared versioned query result.<br>**Check** · Present a chart and metric from one revision of a filtered view. |
| **RT-36** · Grouped analytics<br>**Missing**<br>Univer · Full | No analytics over revision-bound record groups.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.aggregate` · edit · dimensions, measures, window<br>Build group aggregates once and expose contributing records within access limits.<br>**Check** · Aggregate by dimension and compare against a known grouping. |
| **RT-37** · Linked controls<br>**Missing**<br>Univer · Full | No synchronized widget filter state.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.dashboardFilter` · edit · filters, targets<br>Propagate dashboard choices as a single query revision across all widgets.<br>**Check** · Filter the entire dashboard and verify consistent totals across widgets. |

#### Application design

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-38** · App builder<br>**Missing**<br>Univer · Partial | No record app definition or publishing.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.appLayout` · edit · pages, components, bindings<br>Persist a declarative page tree with typed inputs and responsive layout. **Extend** · external apps → built-in visual composer.<br>**Check** · Assemble a host interface from views and dashboard controls. |
| **RT-39** · Detail pages<br>**Missing**<br>Univer · Partial | No record detail route or layout.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.detailLayout` · edit · sections, fields, visibility<br>Version the form used to inspect a record independently of grid column order. **Extend** · view-driven fields → custom detail layout.<br>**Check** · Configure a record detail panel and verify its field order follows the view. |
| **RT-40** · Extensions<br>**Missing**<br>Univer · Full | No registered record view extension.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.extension` · governed · package, version, grants<br>Install reviewed components using a scoped data interface and reversible version selection.<br>**Check** · Register a custom field display and remove the extension cleanly. |

#### Team changes

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-41** · Concurrent edits<br>**Missing**<br>Univer · Full | No row mutation or conflict footprint.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.coedit` · session · session, selection<br>Merge distinct field edits and return typed conflicts on the same field.<br>**Check** · Edit separate fields on the same row and verify convergence. |
| **RT-42** · Row discussions<br>**Missing**<br>Univer · Full | No record thread anchors.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.thread` · edit · record, field, action, body<br>Anchor discussions to record IDs and optional fields across filtered views.<br>**Check** · Attach a thread to a record and keep it after reordering. |
| **RT-43** · Audit history<br>**Missing**<br>Univer · Full | File revisions cannot reconstruct field histories.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L2**<br>`records.history` · governed · revision, scope, action<br>Expose row-level change history and restore with schema compatibility checks.<br>**Check** · Compare and restore an earlier field configuration and record set. |

#### Access control

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-44** · Role rules<br>**Missing**<br>Univer · Full | No record role target.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.role` · governed · member, role<br>Compute effective edit rights per base and role.<br>**Check** · Check read and edit roles through the UI and record API. |
| **RT-45** · Column and table rights<br>**Missing**<br>Univer · Full | No table or field-level authorization.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A1**<br>`records.fieldPolicy` · governed · table, field, grants<br>Check target fields individually and refuse a mixed-permission patch.<br>**Check** · Allow one field to be changed while another table remains read-only. |
| **RT-46** · Row visibility<br>**Missing**<br>Univer · Beyond | No row predicate on reads or exports.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.rowPolicy` · governed · table, predicate, role<br>Filter before joins, aggregation, search and export. Hidden records cannot affect visible counts.<br>**Check** · Restrict one record and verify view, count, export and agent results agree. |
| **RT-47** · View sharing<br>**Missing**<br>Univer · Beyond | No shared saved view.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.shareView` · governed · view, audience, mode<br>Provide revocable read-only projections with explicit allowed fields and no underlying base access.<br>**Check** · Publish a restricted saved view and confirm hidden fields stay excluded. |
| **RT-48** · Protected links<br>**Missing**<br>Univer · Beyond | No protected record-view link.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · L1**<br>`records.linkPolicy` · governed · share, expiry, credentialRef<br>Delegate password and audience management to the host. Verify expiry and recipient restrictions.<br>**Check** · Revoke a protected view link and verify an open session observes the change. |

#### Exchange

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-49** · Excel intake<br>**Missing**<br>Univer · Full | Workbook ingestion never creates a record schema.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.importXlsx` · job · file, columnMap<br>Infer field types in staging and preview conversion failures before commit.<br>**Check** · Import typed rows from a workbook and inspect coercion warnings. |
| **RT-50** · CSV output<br>**Missing**<br>Univer · Full | Sheet CSV cannot export a filtered record view.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.csv` · job · view, columns, encoding<br>Export exactly the authorized view in stable order.<br>**Check** · Export the selected table with correct delimiters and column order. |

#### Programmatic data flow

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-51** · Record API<br>**Missing**<br>Univer · Full | No record action provider in HTTP or MCP.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.records` · edit · operation, ids, patches, cursor<br>Expose typed create, query, patch and delete with revisions and per-record results.<br>**Check** · Create, query and update through stable record IDs and cursors. |
| **RT-52** · Inbound sync<br>**Missing**<br>Univer · Full | No external record key and sync cursor.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.syncIn` · job · source, mapping, watermark<br>Upsert by source ID and track tombstones. Retries after interruption cannot duplicate records.<br>**Check** · Replay an externally scheduled one-way update without duplicates. |
| **RT-53** · Bidirectional sync<br>**Missing**<br>Univer · Full | No per-field sync conflict policy.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.syncBoth` · job · endpoints, mapping, conflicts<br>Track origin and last common state. Avoid echo and review concurrent changes.<br>**Check** · Detect simultaneous changes on both sides of a host-managed sync. |
| **RT-54** · Source consolidation<br>**Missing**<br>Univer · Full | No multi-source key reconciliation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A4**<br>`records.consolidate` · job · sources, keys, precedence<br>Keep provenance by field and surface conflicting source values.<br>**Check** · Combine two data sources, preserve origin and report duplicate keys. |

#### Workflow execution

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **RT-55** · Visual workflow<br>**Missing**<br>Univer · Beyond | No executable workflow graph.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.workflow` · edit · nodes, edges, parameters<br>Compile a visual graph into versioned steps and preview outputs for a sample input.<br>**Check** · Save a connected workflow, reopen it and compare node order and inputs. |
| **RT-56** · Change triggers<br>**Missing**<br>Univer · Beyond | No durable record-change trigger.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.trigger` · edit · event, fields, predicate<br>Compare before and after on commit. Emit once when a predicate first becomes true.<br>**Check** · Change one watched field and replay the event without duplicate runs. |
| **RT-57** · Schedules<br>**Missing**<br>Univer · Beyond | No scheduled workflow run.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.schedule` · edit · timezone, recurrence, catchup<br>Persist a next-run cursor and deduplicate missed occurrences across restarts.<br>**Check** · Run across a daylight-saving boundary and verify the documented schedule. |
| **RT-58** · Webhook intake<br>**Missing**<br>Univer · Beyond | No incoming event mapped to a flow.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.webhook` · governed · workflow, source, eventSchema<br>Validate provider deliveries and deduplicate event IDs before starting a workflow.<br>**Check** · Receive the same event twice and verify one workflow run. |
| **RT-59** · Branching<br>**Missing**<br>Univer · Beyond | No condition nodes or branch results.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.branch` · edit · condition, thenStep, elseStep<br>Type-check paths and verify only the chosen branch runs.<br>**Check** · Test true, false and unknown inputs and verify the selected branch. |
| **RT-60** · Iteration<br>**Missing**<br>Univer · Beyond | No per-record loop checkpoint.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.loop` · edit · collection, body, limit<br>Use bounded iteration with resumable item checkpoints. Retry just the failed record.<br>**Check** · Interrupt a loop halfway and resume without duplicating earlier effects. |
| **RT-61** · JavaScript steps<br>**Missing**<br>Univer · Beyond | No isolated script step or execution budget.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.script` · governed · approvedModule, inputs, limits<br>Run a reviewed JavaScript step in an isolated worker with typed output and termination limits.<br>**Check** · Run a bounded transformation and verify a time limit leaves the row unchanged. |
| **RT-62** · HTTP delivery<br>**Missing**<br>Univer · Beyond | No outbound workflow delivery state.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.request` · governed · connection, operation, body<br>Use host-approved requests with scoped connections and explicit effect preview. Record delivery status.<br>**Check** · Retry after a simulated timeout and reconcile the destination receipt. |
| **RT-63** · Connector delivery<br>**Missing**<br>Univer · Beyond | No connector action bound to a flow.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · A5**<br>`records.notify` · governed · connector, template, recipients<br>Resolve authorized recipients and require approval for external sends. Deduplicate on retry.<br>**Check** · Change a connector mapping and verify delivery and attribution in a test account. |

### E.6. PDF · 70 operations

**Agent Office** · 0 implemented · 2 partially implemented · 68 missing

[Reference table](https://docs.univer.ai/overview/features/pdf) · 26 full · 8 partial · 36 beyond. Introduce the proposed `pdf` kind after K2.

#### Reader

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-01** · Open and render<br>**Partially implemented**<br>Univer · Full | Cited PDFs open in a browser frame. Page counts are stored. A standalone PDF reader and render API are missing.<br>No direct mapping<br>`react/src/review/sources-panel.tsx:31`<br>`react/src/hooks/page.ts:23`<br>`server/src/artifacts/source-files.ts:31` | **Extend · P1**<br>`pdf.render` · fetch · pages, scale, region<br>Decode assets lazily and return page transforms, warnings and a deterministic rendition.<br>**Check** · Open a mixed vector and scanned document and render selected pages. |
| **PD-02** · Page previews<br>**Missing**<br>Univer · Full | No Agent Office thumbnail service or page strip.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`react/src/review/sources-panel.tsx:31` | **Build · P1**<br>`pdf.thumbnails` · fetch · pages, size<br>Cache small page previews by revision and invalidate changed pages.<br>**Check** · Navigate using thumbnails while only visible pages are loaded at full size. |
| **PD-03** · Page navigation<br>**Partially implemented**<br>Univer · Full | A citation opens a specific page using a URL fragment. No programmatic page selection or navigation history.<br>No direct mapping<br>`react/src/review/sources-panel.tsx:31`<br>`react/src/hooks/page.ts:23`<br>`server/src/artifacts/source-files.ts:31` | **Extend · P1**<br>`pdf.navigate` · session · page, zoom, position<br>Convert page coordinates to viewport bounds consistently across rotation.<br>**Check** · Zoom around a selected point and navigate to a page number. |
| **PD-04** · Text search<br>**Missing**<br>Univer · Full | No application text index or match coordinates.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`react/src/review/sources-panel.tsx:31` | **Build · P1**<br>`pdf.search` · fetch · query, pageRange, options<br>Index selectable text with glyph quadrilaterals and stable search order.<br>**Check** · Locate selectable text across adjacent runs on a rotated page. |
| **PD-05** · Outline destinations<br>**Missing**<br>Univer · Partial | No parsed outline or destination tree.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`react/src/review/sources-panel.tsx:31` | **Build · P1**<br>`pdf.bookmark` · edit · hierarchy, target, position<br>Edit imported and new outline entries. Remap destinations on reorder. **Extend** · generated outlines → edit imported destinations.<br>**Check** · Write hierarchical destinations into a generated PDF and reopen them. |
| **PD-06** · Link editing<br>**Missing**<br>Univer · Partial | No mutation of PDF links or destinations.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`react/src/review/sources-panel.tsx:31` | **Build · P1**<br>`pdf.link` · edit · region, destination, action<br>Create and edit web, named and page targets with validated action types. **Extend** · existing links → create and resolve named destinations.<br>**Check** · Change an existing web or page target and verify navigation. |
| **PD-07** · Layers<br>**Missing**<br>Univer · Beyond | No optional-content visibility model.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`react/src/review/sources-panel.tsx:31` | **Build · P1**<br>`pdf.layer` · edit · group, visibility, order<br>Model optional content groups and their view and print states. Verify hidden layers remain editable.<br>**Check** · Toggle two optional layers and compare the saved and printed state. |

#### Text editing

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-08** · New text<br>**Missing**<br>Univer · Full | No PDF text object writer.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.textBox` · edit · page, box, text<br>Insert a positioned editable story with line and baseline metrics.<br>**Check** · Add a text box and reopen it for another edit. |
| **PD-09** · Font control<br>**Missing**<br>Univer · Full | No font mapping or embedding controls for PDF edits.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.textStyle` · edit · selection, font, weight, color<br>Check font coverage and preserve compatible character mappings.<br>**Check** · Modify a subset of glyphs and report any font substitution. |
| **PD-10** · Text positioning<br>**Missing**<br>Univer · Full | No editable PDF text transform.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.textBounds` · edit · object, box, fit<br>Reflow owned text within the resized rectangle and report clipping.<br>**Check** · Resize and move text within the visible crop. |
| **PD-11** · Imported text changes<br>**Missing**<br>Univer · Full | No editable runs reconstructed from page streams.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.editText` · edit · runId, range, replacement<br>Identify editable imported runs and compatible fonts. Rewrite source content without leaving duplicate hidden text.<br>**Check** · Edit selectable text in an imported document and verify the old run was replaced. |
| **PD-12** · Replacement<br>**Missing**<br>Univer · Partial | No search and replace over PDF operators.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.replace` · edit · hits, replacement, policy<br>Preview geometry and font changes for replace-next or all. Refuse ambiguous spans. **Extend** · search → replace next and all.<br>**Check** · Find matching text and target a supported occurrence for editing. |
| **PD-13** · Undo and redo<br>**Missing**<br>Univer · Full | No reversible PDF change log.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.historyStep` · edit · direction, change<br>Reverse modified objects and page references as a group.<br>**Check** · Undo and redo a text change after navigating away. |

#### Raster content

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-14** · Image insertion<br>**Missing**<br>Univer · Full | No image object insertion into an existing PDF.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.image` · edit · page, asset, box<br>Reuse image streams by identity and maintain placement separately.<br>**Check** · Insert a bitmap and check its saved dimensions. |
| **PD-15** · Placement<br>**Missing**<br>Univer · Full | No stored placement matrix for imported artwork.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.imageBounds` · edit · object, bounds<br>Apply transforms to one image placement without changing others using the same asset.<br>**Check** · Move and scale a picture relative to page coordinates. |
| **PD-16** · Rotation<br>**Missing**<br>Univer · Full | No image-level PDF transform.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.imageRotation` · edit · object, angle, origin<br>Compose local and page rotations and test rotated hit targets.<br>**Check** · Rotate a picture without moving its center. |
| **PD-17** · Crop<br>**Missing**<br>Univer · Full | No editable image clip path.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.imageCrop` · edit · object, clip<br>Keep a reversible clip path independent from irreversible content removal.<br>**Check** · Crop an image and preserve its intended visible area. |
| **PD-18** · Paint order<br>**Missing**<br>Univer · Full | No page-stream ordering commands.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P2**<br>`pdf.order` · edit · objects, position<br>Reorder drawing commands within valid graphics-state boundaries.<br>**Check** · Reorder overlapping content and verify printed stacking. |

#### Page arrangement

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-19** · New pages<br>**Missing**<br>Univer · Full | No PDF page creation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.insertPage` · edit · after, size, rotation<br>Allocate a stable page ID and update the page tree.<br>**Check** · Insert a blank page and check subsequent destinations. |
| **PD-20** · Page removal<br>**Missing**<br>Univer · Full | No page-tree deletion and reference repair.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.deletePages` · edit · ids, destinationPolicy<br>Report orphan destinations and fields before removal.<br>**Check** · Remove a page and report any broken references. |
| **PD-21** · Page order<br>**Missing**<br>Univer · Full | No reorder preserving destinations.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.movePages` · edit · ids, before<br>Move logical pages and preserve links by identity.<br>**Check** · Reorder pages and keep annotations on their original targets. |
| **PD-22** · Orientation<br>**Missing**<br>Univer · Full | No editable page rotation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.rotatePages` · edit · ids, angle<br>Persist page rotation and normalize annotation and crop transforms.<br>**Check** · Rotate a page permanently and reopen it. |
| **PD-23** · Document merge<br>**Missing**<br>Univer · Full | No resource reconciliation between source PDFs.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.combine` · job · files, pageRanges, naming<br>Remap resource IDs and colliding field names when joining documents.<br>**Check** · Combine documents with different page sizes and duplicate resource names. |
| **PD-24** · File splitting<br>**Missing**<br>Univer · Partial | No extractor for independent page sets.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.split` · job · pages, partitions, output<br>Produce independently readable files with only required resources, bookmarks and fields. **Extend** · page extraction → independent output files.<br>**Check** · Extract a page subset through the SDK and open it independently. |
| **PD-25** · Page boxes<br>**Missing**<br>Univer · Partial | No media or crop box editing.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.pageBoxes` · edit · pages, media, crop, scale<br>Edit physical and visible boxes on imported pages. Check saved coordinates against an independent reader. **Extend** · API page geometry → visual editing and persisted imported page boxes.<br>**Check** · Adjust supported crop regions and disclose any export limitation. |

#### Page markings

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-26** · Running headers and numbering<br>**Missing**<br>Univer · Beyond | No PDF running furniture or counters.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.pageFurniture` · edit · pages, header, footer, number<br>Derive repeated content from page templates and update numbering after insert.<br>**Check** · Insert a page and verify running headers and numbering update on later pages. |
| **PD-27** · Background layers<br>**Missing**<br>Univer · Beyond | No PDF background content layer.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.watermark` · edit · pages, layer, asset, opacity<br>Distinguish background and foreground placement. Remove just the generated layer.<br>**Check** · Add a background to rotated pages and check foreground text remains selectable. |
| **PD-28** · Bates sequence<br>**Missing**<br>Univer · Beyond | No durable Bates sequence across files.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.bates` · edit · pages, prefix, start, padding<br>Allocate deterministic consecutive identifiers and report collisions on repeat runs.<br>**Check** · Number two source files in order and verify no duplicate or skipped page IDs. |

#### Review tools

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-29** · Highlight<br>**Missing**<br>Univer · Full | No persisted PDF highlight geometry.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.highlight` · edit · page, quads, color<br>Anchor translucent highlights to selected glyphs and save compatible appearances.<br>**Check** · Highlight a wrapped phrase and preserve the annotation geometry. |
| **PD-30** · Underline<br>**Missing**<br>Univer · Full | No PDF underline annotation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.underline` · edit · page, quads, style<br>Follow each selected baseline over multiple lines and rotations.<br>**Check** · Underline selected text on a rotated page. |
| **PD-31** · Strike<br>**Missing**<br>Univer · Full | No PDF strikeout annotation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.strike` · edit · page, quads, style<br>Place the mark through glyph midlines and verify on another reader.<br>**Check** · Strike through text across multiple spans. |
| **PD-32** · Ink<br>**Missing**<br>Univer · Full | No PDF ink paths.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.ink` · edit · page, paths, stroke<br>Record editable pressure-aware paths and save compatible appearance streams.<br>**Check** · Draw an ink annotation and reopen the original path. |
| **PD-33** · Stamps<br>**Missing**<br>Univer · Beyond | No stamp appearances.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.stamp` · edit · page, template, box<br>Place reusable seals with explicit dates. Keep visual stamps distinct from verified signatures.<br>**Check** · Stamp a rotated page and compare location after save and reopen. |
| **PD-34** · Review history<br>**Missing**<br>Univer · Beyond | Artifact threads have no PDF markup anchors.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.review` · edit · annotation, reply, state<br>Store thread IDs, author, state transitions and review history.<br>**Check** · Reply to an annotation then restore a previous review state. |
| **PD-35** · Version diff<br>**Missing**<br>Univer · Beyond | No PDF revision or visual diff provider.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.compare` · fetch · left, right, regions<br>Align corresponding pages and return text, drawing and visual differences independently.<br>**Check** · Compare reordered pages with one changed word and locate both operations. |

#### Form operations

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-36** · AcroForm input<br>**Missing**<br>Univer · Full | No AcroForm value update or appearance rewrite.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.fill` · edit · fieldId, value<br>Update field data and widget appearances consistently across repeated controls.<br>**Check** · Fill existing form fields and compare stored values and visible appearances. |
| **PD-37** · Widget design<br>**Missing**<br>Univer · Beyond | No widget authoring or tab order.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.formField` · edit · kind, name, widgets, options<br>Build a field tree and place typed widgets with tab order.<br>**Check** · Create two named widgets and verify focus order and appearance in a second reader. |
| **PD-38** · Field detection<br>**Missing**<br>Univer · Beyond | No document analysis generating field candidates.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.detectFields` · fetch · pages, confidence<br>Propose likely blanks and checkboxes with bounding boxes. Require confirmation before authoring controls.<br>**Check** · Detect fields on a scan and keep a manually corrected field after a retry. |
| **PD-39** · Validation and formulas<br>**Missing**<br>Univer · Beyond | No form field calculation or validation runtime.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.formRule` · edit · field, format, predicate, calculation<br>Evaluate typed dependencies in a deterministic order and flag validation loops.<br>**Check** · Reject an invalid field and update dependent totals on valid input. |
| **PD-40** · Form data exchange<br>**Missing**<br>Univer · Beyond | No form data import or export.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.formData` · job · direction, format, fieldMap<br>Map FDF and XML field values through an explicit schema and test Unicode round trips.<br>**Check** · Export and reimport answers with Unicode and repeated field names. |
| **PD-41** · XFA input<br>**Missing**<br>Univer · Beyond | No XFA data binding.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.xfaFill` · edit · form, data, provider<br>Use a compatible XFA provider and verify bound datasets against rendered values.<br>**Check** · Fill a repeating XFA group and check values in a compatible reader. |
| **PD-42** · XFA design<br>**Missing**<br>Univer · Beyond | No XFA template editor.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.xfaDesign` · edit · form, template, bindings<br>Version template and dataset edits together. Validate repeated subforms in a compatible reader.<br>**Check** · Change a repeating template and verify generated instances still bind. |
| **PD-43** · PDF scripting<br>**Missing**<br>Univer · Beyond | No PDF-specific script handling surface.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.documentEvent` · governed · provider, event, approvedScript<br>Use a controlled compatibility runtime for authorized scripts. Keep imported events inactive until explicitly enabled.<br>**Check** · Verify a supported calculated field and a clear refusal for unsupported actions. |

#### Output and conversion

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-44** · PDF output<br>**Missing**<br>Univer · Full | Office files produce PDFs. No edited PDF can be saved back.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`server/src/artifacts/workbench.ts:103` | **Build · P3**<br>`pdf.save` · job · revision, mode, profile<br>Choose incremental or full rewrite based on the operation. Reopen with an independent parser.<br>**Check** · Save an edited PDF and verify both content and geometry in a second reader. |
| **PD-45** · Word conversion<br>**Missing**<br>Univer · Beyond | No PDF to editable document conversion.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · X2**<br>`pdf.toDocx` · job · pages, layoutPolicy<br>Rebuild reading order, paragraphs and tables with confidence flags. Compare editable Word output.<br>**Check** · Convert a two-column report and edit the recovered table in Word. |
| **PD-46** · Excel conversion<br>**Missing**<br>Univer · Beyond | No PDF table reconstruction to worksheets.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · X2**<br>`pdf.toXlsx` · job · regions, headers, types<br>Infer table boundaries, merged cells and number types. Reconcile totals after conversion.<br>**Check** · Extract a split table and compare numeric types and totals in Excel. |
| **PD-47** · Slide conversion<br>**Missing**<br>Univer · Beyond | No PDF to editable deck conversion.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · X2**<br>`pdf.toPptx` · job · pages, objects, layout<br>Map each page to slide objects and label preserved image-only content.<br>**Check** · Convert pages to slides and inspect text editability and image positions. |
| **PD-48** · Printing<br>**Missing**<br>Univer · Full | No application print controls for an existing PDF.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10`<br>`server/src/artifacts/workbench.ts:103` | **Build · P3**<br>`pdf.print` · job · pages, scale, annotations<br>Respect page boxes and print rules and return a reviewable spool artifact.<br>**Check** · Print a page range and compare its visible bounds. |

#### Scans

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-49** · Searchable OCR<br>**Missing**<br>Univer · Partial | No OCR text layer attached to scans.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.ocrLayer` · job · pages, language, provider<br>Align a searchable text layer to scanned pixels, report confidence and avoid duplicate text. **Extend** · external recognition → managed searchable text integration.<br>**Check** · Place a searchable layer on a scan using a configured OCR provider. |
| **PD-50** · Editable OCR<br>**Missing**<br>Univer · Partial | No OCR-to-editable-object workflow.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.ocrEdit` · job · pages, language, provider<br>Create editable blocks with coordinates and provenance. Flag uncertain text for correction. **Extend** · external recognition → editable text with provenance.<br>**Check** · Create editable recognized text with source coordinates and uncertainty. |
| **PD-51** · Scanner capture<br>**Missing**<br>Univer · Beyond | No scanner acquisition path.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.scan` · session · device, settings, consent<br>Use an authorized device bridge. Preview pages, reorder and retry a failed acquisition.<br>**Check** · Capture three pages, cancel one and confirm final order and rotation. |

#### Production batches

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-52** · Compression<br>**Missing**<br>Univer · Beyond | No PDF image or object optimization pass.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.optimize` · job · pages, profile<br>Deduplicate assets and bound image resampling. Report size and visual delta before acceptance.<br>**Check** · Reduce file size and compare image quality, searchable text and links. |
| **PD-53** · Batch processing<br>**Missing**<br>Univer · Partial | No resumable job over PDF inputs.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P4**<br>`pdf.batch` · job · files, recipe, checkpoint<br>Record per-file success, failures and checkpoints. Resume without rerunning completed outputs. **Extend** · external orchestration → durable resumable batches.<br>**Check** · Batch-process a directory through a host and resume a partially failed job. |

#### Embedded files

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-54** · File attachments<br>**Missing**<br>Univer · Beyond | No embedded PDF attachment manager.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.attachment` · edit · action, fileId, metadata<br>Manage embedded file references with explicit extraction and removal. Verify no orphan assets after rewrite.<br>**Check** · Attach a named file and compare its contents after extraction. |
| **PD-55** · Portfolios<br>**Missing**<br>Univer · Beyond | No portfolio manifest or navigation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P3**<br>`pdf.portfolio` · edit · members, columns, order<br>Manage collection metadata and preserve each member’s content. Test a reader without portfolio support.<br>**Check** · Reorder portfolio members and verify metadata and embedded bytes. |

#### Signatures

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-56** · Certificate signing<br>**Missing**<br>Univer · Beyond | No signing operation for a PDF revision.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.sign` · governed · revision, field, signerRef<br>Use a trusted signing service with explicit consent and a pinned revision. Verify the resulting document.<br>**Check** · Sign an approved revision and verify the signer and covered pages independently. |
| **PD-57** · Trust checks<br>**Missing**<br>Univer · Beyond | No PDF signature trust report.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.verifySignatures` · fetch · revision, trustProfile<br>Use the configured validation provider and report unknown trust or subsequent changes explicitly.<br>**Check** · Check valid, expired and indeterminate trust states in two readers. |
| **PD-58** · Signing workflow<br>**Missing**<br>Univer · Beyond | No multi-party PDF signing state.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.requestSignature` · governed · recipients, fields, deadline<br>Issue approved requests through a provider and track state without duplicate notifications.<br>**Check** · Route a document to two signers and verify retry creates no duplicate request. |

#### Privacy and permissions

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-59** · Password control<br>**Missing**<br>Univer · Beyond | No PDF password settings.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.password` · governed · file, action, keyHandle<br>Use a standard protected-document library for authorized opening and saving. Never expose passwords to the agent.<br>**Check** · Change a password and verify the authorized open and old-password refusal. |
| **PD-60** · Usage restrictions<br>**Missing**<br>Univer · Beyond | No PDF use-policy writer.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.rights` · governed · policy, restrictions<br>Enforce allowed actions in application, download and print paths. Document external reader limits.<br>**Check** · Apply usage settings and document the reader-specific enforcement result. |
| **PD-61** · Recipient encryption<br>**Missing**<br>Univer · Beyond | No recipient-based PDF protection.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.recipients` · governed · revision, recipientRefs<br>Use a supported recipient protection provider. Verify permitted access with an authorized test identity.<br>**Check** · Deliver to two approved recipients and check their independent access. |
| **PD-62** · Redaction<br>**Missing**<br>Univer · Beyond | No permanent removal and verification of selected content.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.redact` · governed · regions, reason, previewRevision<br>Remove underlying text, images and affected objects via full rewrite. Confirm no recoverable old revision in output.<br>**Check** · Redact a term and verify it is absent from saved content, search and extracted text. |
| **PD-63** · Sanitization<br>**Missing**<br>Univer · Beyond | No hidden-data cleanup pass.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P5**<br>`pdf.sanitize` · governed · categories, previewRevision<br>Inventory hidden layers, metadata, attachments and residual objects. Verify their absence after a clean rewrite.<br>**Check** · Remove hidden metadata and embedded files while preserving visible text. |

#### Print standards

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-64** · PDF/A<br>**Missing**<br>Univer · Beyond | No archival profile or conformance check.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.archive` · job · profile, repairPolicy<br>Validate PDF/A with an independent checker after font embedding and profile fixes.<br>**Check** · Validate the selected archival profile with an independent checker. |
| **PD-65** · PDF/X<br>**Missing**<br>Univer · Beyond | No press profile or output intent validation.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.printExchange` · job · profile, outputIntent<br>Validate PDF/X color, trim and bleed settings against a named print profile.<br>**Check** · Validate a press-ready copy and reject the fixture with a missing output intent. |
| **PD-66** · Preflight<br>**Missing**<br>Univer · Beyond | No PDF production rules or findings.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.preflight` · job · rules, repairs<br>Report findings by page and object. Preview repairs, apply to a copy and rerun the same checks.<br>**Check** · Report the exact page and object for a known print violation. |
| **PD-67** · Color management<br>**Missing**<br>Univer · Beyond | No document color profile conversion.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.color` · job · profile, separations, preview<br>Convert through named color profiles and verify spot plates and separation previews.<br>**Check** · Convert a color-managed page and inspect its profile and selected swatches. |

#### Accessible documents

| Feature and status | Current implementation and evidence | Next action, proposed operation and release test |
| --- | --- | --- |
| **PD-68** · Structure tags<br>**Missing**<br>Univer · Beyond | No structure tree editor.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.structure` · edit · tags, readingOrder, altText<br>Build the logical tag tree and map marked content and descriptions to reading order.<br>**Check** · Tag a heading, table and figure and inspect the structure tree after reopen. |
| **PD-69** · Accessibility repairs<br>**Missing**<br>Univer · Beyond | No reading-order or accessibility repair actions.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.accessibility` · job · checks, repairs<br>Identify missing descriptions, incorrect heading levels and untagged content. Review repairs with a reader.<br>**Check** · Repair reading order on two columns and verify with a screen reader. |
| **PD-70** · PDF/UA<br>**Missing**<br>Univer · Beyond | No tagged PDF conformance report.<br>No provider<br>`core/src/define/fields.ts:4`<br>`server/src/deploy/joined-types.ts:10` | **Build · P6**<br>`pdf.accessiblePdf` · job · profile, repairPolicy<br>Validate PDF/UA with a named checker and a manual screen-reader task. Report remaining human checks.<br>**Check** · Run a PDF/UA validator and verify the known missing-tag defect is reported. |

## Appendix F. Complete HTTP, SDK and MCP coverage

**Release rule** · An agent with the same permissions must be able to discover, inspect, create, modify, automate and verify every artifact feature. This includes features that today exist only as editor state, format options, asynchronous services, setup screens or conditional controls. Support invocation through both HTTP and MCP without browser automation. Human consent, operating-system dialogs and applicable authorization still belong to the authorized person. In those cases expose proposal, status, resume and verification rather than silently committing.

### F.1. Start from the actual contract

At `e70b653`, `packages/core/src/define/fields.ts:4` lists three kinds. `packages/server/src/contract/announced.json` names 66 spreadsheet, 57 document and 53 deck edit entries, plus four folder and one common file entry. Shared names appear under several kinds. These counts measure contract entries, not verified features. A registered edit can implement several catalog rows or only one facet.

- `packages/server/src/http/action-routes.ts:10–25` serves the description and calls the same execution path as `packages/server/src/mcp/mcp-door.ts:37–43`. Preserve `actions/perform.ts:53–90` for identity, retries, validation and response tokens.
- The 13 current actions are `search`, `fetch`, `create`, `edit`, `undo`, `download`, `open`, `upload`, `restore`, `merge`, `share`, `delete` and `decide`. Today `GET /v1/description` and `fetch(what=edits)` support discovery. The common examples in `server/src/mcp/tool-list.ts:11–29` do not enumerate the entire catalog. Extend structured discovery before creating hundreds of new tools.
- Keep the public wire shape for existing clients. Generate the served action list, handler registration, role filtering, JSON Schema, examples, TypeScript SDK and tool list from one validated registry. Today the action names also appear in `server/src/actions/handlers.ts:17–24`. Extend `server/src/contract/published.ts`, version negotiation and replay fixtures together. Filter caller-specific capabilities through authenticated discovery rather than returning private permissions in the public cached schema.

**Read the current routes carefully.** Appendix E lists raw edit names or action names. Send an edit inside `edit.edits[]`. For `fetch.outline` use `fetch` with `what=outline`. For `download.pdf` use `download` with `format=pdf`. HTTP uses `POST /v1/{action}` and MCP invokes the named action. Presence, presentation and preview may still require a separate client surface. The mapping does not establish verb completeness or a successful run.

**First contract tests.** For SH-61, send a known Goal Seek model over both paths, compare the resulting raw value and undo. For DO-60 verify the imported review command, then demonstrate the missing authoring verb. For SL-33 change a source row, inspect changed point IDs, refresh once and retry. For SL-46 require session discovery and a typed refusal before an authorized show exists. For BO-01, RT-01 and PD-01 ensure unsupported kinds cannot be advertised as editable. Re-run those negative cases as positive lifecycle tests when each provider lands. Snapshot the 13 actions, 181 edit entries and 188 history kinds independently.

### F.2. Bind each operation once

Use a closed record for each capability with stable ID, feature IDs, artifact kind and version, verbs, target address variants, command or query handler, schema for each verb, role and provider requirements, read dependencies, effects, validation, inverse or compensation, examples, output diagnostics and test fixture IDs. Every enum branch, subtype and editable property needs a discovery entry or a structured option in its parent. Administrative or user-interface-only presentation details may be marked inapplicable with an explicit reason. A missing domain action blocks the build.

Every operation in E gets an authorized inspect projection through `fetch`, whether it also changes content or runs a job. Read the effective and authored properties, inherited values, source lineage, stable IDs, available actions and limits. Expose list, get, create, patch, move, copy, delete, clear, reset, restore and bulk variants wherever meaningful. A record query, a formula evaluation and a chart alteration each have typed arguments. Never accept opaque code as a substitute for an omitted operation.

| E route | HTTP and MCP mapping, proposed where new | Expected result |
| --- | --- | --- |
| All | Extend `POST /v1/fetch` and MCP `fetch` with `what=capabilities` and `what=object`. Query by kind, operation, object, version and mode. Page results and return one detailed schema on demand. | Stable IDs, typed value, available verbs, effective permissions, missing modules and a revision-bound cursor. Allow discovery before creating a file. |
| fetch | Add structured projections such as findings, dependency walks, selection statistics and signatures. Continue using picture and comparison where they fit. | Machine-readable facts and optional bounding boxes, sampled or truncated flags, continuation and confidence. |
| edit | Generate a typed SDK method that compiles to existing edit names where possible. Use `POST /v1/edit` and MCP `edit` with the same edits array for durable single-artifact changes. Add a typed edit when no safe mapping exists. | One atomic revision, returned IDs, changes, warnings and next read token. Use draft creation for previews and `undo` for reversal. |
| job | Reuse upload and download for normal file operations. Add `POST /v1/job` and MCP `job` for start, status, results, cancel and retry of conversion, OCR, export, sync or large recalculation. | Pinned input revisions, progress, cancellation point, resumable cursor, per-object losses, output handles and expiry. Keep uncommitted results private. |
| session | Add `POST /v1/session` and MCP `session` for start, inspect, set state, send control, poll events, resume and close. Use an optional live subscription for latency. | Capability-scoped session ID, sequence, expiry, state and pending host interaction. Only explicitly saved output enters file history. |
| governed | Reuse `share`, `restore`, `decide`, `delete` or scoped edit/job handlers as appropriate. Mark the effect and approval requirement up front. | Allowed, refused or waiting for approval. Retry the original request after a decision. No agent may grant itself authority or consent on behalf of someone else. |

**Existing envelope example.** After reading a deck, HTTP clients submit this body to `POST /v1/edit`. MCP clients pass exactly the same object as the arguments to tool `edit`. Substitute real returned tokens, revision, slide address and generation. A reply has one seen token. An edit sends an array of one or more tokens as required by `packages/core/src/define/fields.ts:12–17` and `packages/core/src/actions/edit.ts:8–12`. This illustrates today’s `addChart` path in `packages/draw/src/edits/chart/add-chart.ts`. The additional capabilities in E are proposed.

```json
{
  "id": "<deck-id>",
  "baseRevision": 18,
  "request": "<request-from-read>",
  "seen": ["<seen-from-read>"],
  "changeId": "g1-quarterly-chart-001",
  "draft": "new",
  "edits": [{
    "edit": "addChart",
    "on": "Slide 1",
    "kind": "column",
    "title": "Revenue",
    "data": {"artifact": "<sheet-id>", "range": "Revenue!A1:B5", "seriesIn": "columns"}
  }]
}
```

Read back the returned draft and object ID. Fetch its roles, source revision, numeric values, warnings and slide image. Compare the image and structured plot, then review before merge. If the acknowledgement is lost, resend the same payload and change ID. If the read basis is stale, fetch the changed objects and generate a new proposal. Never turn an uncertain result into a second independent edit.

**Proposed chart request sequence.** Discover `deck.chart` with variant TC07. Bind categories, segment IDs, amounts and optional width bases. Preview row count, unmatched categories, invalid widths, totals and permissions. Create the chart in a draft, add a weighted mean and pin a label by segment ID. Inspect marks and source lineage, verify area ratios, request native export analysis, then render and compare. After a Sheet change use `deck.refresh` with the reviewed source revisions. The same sequence must work from an empty MCP client that knows only the advertised tools.

### F.3. Shared capability obligations

| Catalog group | Required agent operations on both transports |
| --- | --- |
| U01 · Charts | Enumerate every B row, TC and CP recipe and legal host. Inspect marks, bind data, insert, convert, format parts, add or move annotations, set scales, fit, update, revert, detach, duplicate, export and read back. Include table movement and every C.4 control. |
| U02 · Conversion | List formats and directions, preflight, import, report loss by object, export, inspect output and reconcile returned Office files. |
| U03 · Calculation | Parse, list signatures and compatibility for all 528 formula entries, evaluate, trace, recalculate a range or file, tune iteration and inspect blocked or stale outputs. |
| U04 · Collaboration | Start or rejoin sessions, inspect visible presence, focus a target, follow change cursors, process conflicts and close without persisting pointers. |
| U05 · History | List, inspect, diff, name and restore versions, undo or redo selected authorized operations and fetch their provenance. |
| U06 · Authorization | Inspect effective rights, request scoped changes, revoke, list outstanding approvals and verify the result across child objects and exports. |
| U07 · Discussions | Search, inspect, add, reply, edit, mention, move anchor, resolve, reopen and remove with permissions. |
| U08 · Drafts | Create a branch, stage operations, inspect all dependencies, update, detect conflicts, propose choices, review, merge or discard. Preserve explicit delegation. |
| U09 · Comparison | Compare base, draft and head by typed value, structure, format, layout and source. Page to completion and retrieve highlighted views. |
| U10 · Binding | Inspect consumers, preview mapping, bind, validate, refresh, pause, resume, switch source, inspect stale data, revert and detach. |
| U11 · Embeds | Insert snapshot, live view or editable child. Traverse into the child, change within its own revision, inspect permissions and export the parent. |
| U12 · Automation | Discover, compose, validate, dry-run, execute, cancel, retry and audit typed workflows across artifact kinds. |
| U13 · Inspection | Request a region, page, slide, frame or selection. Return image, bounding boxes, accessible text, clipping and model values at one revision. |
| U14 · Extensions | Discover installed features and versions, inspect schemas and register or remove approved extensions through the host policy. Expose plugin actions through the same registry. |
| U15 · Localization | Enumerate locales, set language and theme, inspect fallback fonts and preview dark, print, RTL and locale-specific formats. |

**Do not collapse subfeatures.** Register B01–B43 as chart configuration tests with separate orientation, shape, projection and data contracts. Register TC01–TC15 and CP01–CP10 independently even when they reuse a renderer. Generate a valid and invalid fixture for every supported choice of chart kind and role map. Enumerate all formula identifiers including aliases. Every new chart control, export flag, template slot, record trigger, accessibility action or add-in command must have a schema and positive test.

### F.4. Prove feature completeness continuously

1. **Inventory.** Use the 406 CSV records as input, append U01–U15, charts, formulas, artifact lifecycle, add-ins and local features beyond the catalog. Generate a reverse index from editor commands, registered edits, query handlers, session actions, plugin contributions and service jobs. Fail on missing handlers, unbound controls, schema drift, duplicate operation keys, missing CLI/SDK generation or an unclassified feature.
2. **Exercise separately.** On cloned fixtures, perform the same operation in a real editor, through an installed SDK, over HTTP and through MCP initialization, tool listing, discovery and tool call. Use the same role. No internal model helper may stand in for an interface. Compare normalized snapshots, affected IDs, history, preview, persisted files, side effects and warnings. Include viewer, commenter, editor, revoked user and delegated agent cases.
3. **Check reliability.** Repeat with missing providers, stale revisions, lost acknowledgments, disconnect during a long job, changed role, concurrent edit and unsupported host. Verify bounded paging through the last result, no duplicate writes, approval replay safety and rollback or an explicit non-reversible action. Include the current 1,000-edit batch boundary and the 501-warning case.
4. **Test complete tasks.** An agent must build and correct a workbook, a linked deck, a styled report, a board, a relational dashboard and a reviewed PDF from a clean workspace. It must also import a foreign example of each, inspect, modify, export and reopen it, explaining remaining losses. Exercise every type as an input and output where supported.
5. **Publish evidence.** For every cell record build, client version, scope, fixture, expected and actual values, run ID, output artifact and any provider requirement. A test that only lists a tool cannot pass execution. Required API and MCP coverage is 100% of applicable, independently verified operations and variants. Report parity coverage, additional capabilities and blocked dependencies separately. Keep new release claims disabled until the corresponding evidence is complete.

**Special dependencies.** Isolate host-only tasks such as capture, enterprise rights management, signing and legacy macro execution behind typed providers. Give the agent explicit prepare, availability, request, observe, cancel and result paths. When a host or provider is absent return a reason and the affected object IDs. Never label preserved VBA, inactive controls, a signature picture, OCR coordinates without text, or an image of a chart as verified execution.

## Appendix G. Excel add-in and PowerPoint companion

**Current state** · No Excel task pane, PowerPoint companion or host-specific link synchronization was found. The plugin package serves the agent integration. Treat XL work as new, gated on the mixed native/custom chart round trip and host-specific API checks below.

**Feasibility decision** · Build an Excel Office Add-in using Office.js and the Agent Office chart engine. It can read selected ranges, insert supported native Excel charts, manage custom chart representations on a worksheet and publish linked data to Decks. The task pane can expose the entire Agent Office chart model, including advanced controls. Native Excel chart handles, freeform interaction on the Excel surface, unattended refresh and the editability of every exported object require separate verification. This is an implementation specification. No add-in has been built, installed or published.

### G.1. The workflow to deliver

1. In Excel select a structured table, named range or ordinary rectangle. Choose **Agent Office → Insert chart**. Detect headers, units, date fields, formulas, hidden rows and possible stable keys. Show the interpreted fields and allow transpose, resizing and independent role assignments. Offer all TC and CP choices in Appendix C, plus the broader B inventory when compatible.
2. Choose **Worksheet**, **Agent Office Decks**, or **Both**. Pick a slide or placeholder if publishing. Display precisely which values, formats, labels and metadata would leave the workbook. Default to workbook-local editing until the user explicitly links or publishes.
3. Edit directly with Excel controls where a native object provides them. For managed charts use the task pane’s selectable, zoomable chart preview, inspector and keyboard controls. Select individual segments, connectors, breaks, labels, error ranges, dates and series. Offer a larger editing surface if needed. Apply one validated change and preserve worksheet position and dimensions.
4. Change source cells in Excel. Recompute formulas in the host, display affected charts and downstream slides and show automatic or manual mode. Refresh or revert a group, remap rolled-forward workbooks and inspect the last successful revision. Open a chart from Decks and trace it back to the appropriate workbook, sheet and range.
5. Close and reopen the workbook, duplicate a sheet and use Save As. Recover the original chart definition, distinguish copies, and ask where ambiguous links should point. Verify that a colleague without the add-in can still view the saved output. Clearly label which features require Agent Office for editing.

### G.2. What Microsoft supports and what to prototype

| Choice | Verified platform surface | Implementation and acceptance |
| --- | --- | --- |
| Native chart | Microsoft documents [range-based chart creation and formatting](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-charts) and [chart types by API version](https://learn.microsoft.com/en-us/javascript/api/excel/excel.charttype?view=excel-js-preview). | Choose this path when the specific type, series, labels and axes can be expressed by the target Excel build. Read back the actual chart after creation. Test an Excel-native data and style edit and reconcile it on reopen. A waterfall enum alone cannot prove editable multi-series bridges. |
| Managed geometry | Excel provides [shape creation](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-shapes) and [shape collections](https://learn.microsoft.com/en-us/javascript/api/excel/excel.shapecollection?view=excel-js-preview). | Prototype grouped marks, text and connectors for small custom plots. Keep relative positions, selection IDs and chart-owned shapes separate from user drawings. Measure creation cost for 50, 500 and 5,000 marks before choosing a threshold. |
| Managed preview | The worksheet can hold an image. An add-in can present a full editor in its own surface. | Render a vector or bitmap view when native geometry loses information or exceeds measured budgets. Preserve the chart definition and update it in the pane. Label this as an add-in-editable chart with a static worksheet rendering. A picture without its model fails. |
| Native Excel data | [Range access](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-ranges-get) and [bindings](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/bind-to-regions-in-a-document-or-spreadsheet) support reading and tracking source regions. | Prefer named tables or bindings. Batch reads with Excel.run and context.sync. Keep raw values, formatted strings, number formats, visible state, date system, errors and optional styles distinct. Test row insertion, rename, filter and pasted replacements. |
| Refresh | The [event documentation](https://learn.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-events) describes worksheet, selection, binding and chart events. Subscriptions end with the add-in session. | Subscribe again on launch, compare saved and current values and reconcile missed updates. Data movement or a formula recalculation can matter even without an edit in the bound cells. Never claim a closed local workbook is continuously synchronized. |
| PowerPoint | Microsoft documents [persistent shape bindings and image refresh](https://learn.microsoft.com/en-us/office/dev/add-ins/powerpoint/bind-shapes-in-presentation). | Build a separate PowerPoint host adapter for existing desktop presentations. Verify stable binding support per host. This example proves image refresh, not complete native chart rewriting. Test native generation through the existing PPTX writer independently. |

**Platform qualification.** Start with Excel on macOS and Windows, then Excel for the web. Use [requirement sets](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/excel/excel-api-requirement-sets) and runtime capability checks at the individual API level. Keep preview-only features experimental. Pin Office build, OS, deployment channel and workbook format for each result. Prototype an Office.js task pane with native charts, a pane with managed shapes, and a pane with a persistent rendered representation. Compare correctness, latency, undo, portability, direct manipulation and macro-free deployment on the same fixture. Consider a platform-specific companion only for a measured gap. Keep the common chart model usable on Mac and the web.

### G.3. Architecture and persistence

- **Host adapter.** Propose a separate `packages/office-addin` with Excel and PowerPoint entry points, manifest, ribbon, pane, Office.js adapters and runtime detection. Add its boundary to `packages/checks/lint/places.mjs`. Extract shared chart controls into the existing Draw editor. Office.js proxy objects stay inside host requests. The chart engine consumes immutable values and emits a layout and edit plan. It never invokes Office APIs.
- **Chart identity.** Persist schema version, workbook instance ID, worksheet reference, chart ID, source role map, provider and binding IDs, presentation target, object IDs, previous source fingerprint, model revision, owned display properties, relative geometry and refresh policy. Use [document-scoped add-in persistence](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/persisting-add-in-state-and-settings) for a small index. Prototype a workbook-owned versioned model part where supported, or an explicit local data sheet for larger definitions. Test file retention in each supported host. No credentials inside workbooks. A hidden sheet is not an access boundary.
- **Native ownership.** Excel owns source formulas and cells. Track which visual properties Excel can change independently. On activation compare the prior projection, current native object and proposed model. Preserve independent native changes, flag conflicting edits and distinguish a user-deleted shape from a missing source. Refuse to overwrite unknown chart extensions. Offer adopt, repair, detach or duplicate.
- **Managed ownership.** Store semantic input separately from output geometry. Create replacement marks with a temporary identity, verify bounds and membership, then swap. Remove only known owned objects. Record pending changes before writing. On interruption reconcile old and new object sets and retain the last complete view. Do not promise multi-call Office transactions. Provide a recoverable update and a visible restore command.
- **Workbook copies.** Detect new workbook or sheet instances during reassociation. Preserve relative local references and mint fresh chart IDs for clones. Keep original external links only after resolving the destination and access policy. A missing binding, changed header or duplicate key must give a mapping prompt rather than a positional guess.
- **Data movement.** Keep local mode free of server dependencies for editing. For linked publication send only approved role data, IDs, relevant styles, a calculation freshness indicator, source revision and versioned chart definition. The server checks destination and source authority, compares expected revisions and stages a Decks change. Keep one canonical data owner per link. Write-back into Excel requires an explicit authorized action and a connected host.
- **Reconciliation.** Coalesce related changes, wait for a settled calculation snapshot, compute the smallest impacted chart group and suppress echoes using the request ID and value fingerprint. On reopen reread even if no event was received. Recheck after sort, formatting, filtering, workbook rename and sheet duplication. Preserve the last good view with a stale indicator on failure, subject to access restrictions.
- **Closed-file mode.** For a local file use refresh on next connected session. For an explicitly connected cloud file, assess a separate permissioned version reader and calculation worker. Validate cloud revisions and recalculation semantics before enabling unattended publication. Never infer live Excel access from a filename, URL or previously saved snapshot.

### G.4. Chart coverage in Excel

| Target | First implementation candidate | Decisive prototype |
| --- | --- | --- |
| TC01–03, TC08–12 | Native Excel first, managed labels or full rendering when required | Switch between stacked, normalized, clustered and combination forms. Reopen and verify the manual base, profile rotation and labels. |
| TC04–05 | Native waterfall for substantiated simple cases. Derived series or custom geometry for connected mixed flows | Use the 100 → 110 bridge from C.2, reverse it, change Excel inputs and verify the editable endpoints and PowerPoint result. |
| TC06–07 | Shared variable-width layout drawn in a managed group or rendered view | Reorder and resize a source table. Check area conservation, linked labels and weighted mean. |
| TC13–14 | XY or bubble chart with native roles where available. Managed partitions, point labels and regression as needed | Move one label, add a company with an identical name and verify role IDs and fit results. |
| TC15 | Calendar and row renderer with workbook date anchors | Add an activity and milestone, change locale and roll the calendar forward. Verify hidden periods return. |
| CP01–10 | Parameterized recipes with common renderer and source mappings | Exercise each C.3 test in the add-in. Inspect every parameter through the SDK and MCP and verify which parts survive as native Excel properties. |

**Agent commands.** Add `excel.inspectSelection`, `excel.listBindings`, `excel.bindRange`, `excel.insertChart`, `excel.adoptChart`, `excel.applyChartEdit`, `excel.previewPublish`, `excel.publish`, `excel.reconcile`, `excel.refresh`, `excel.revert`, `excel.relink`, `excel.detach` and corresponding PowerPoint inspection, selection, refresh and repair commands. Bind them through Appendix F’s session, edit and job routes. A host lease scopes each operation to an approved workbook and selection with a revision and expiry. Return host unavailable when no authorized host is connected. An agent can still work on an imported copy with a distinct artifact ID. Give users a visible activity log and a way to revoke the session.

### G.5. Delivery and go or stop decisions

| Ticket | Deliverable | Evidence before proceeding |
| --- | --- | --- |
| XL01 | Development manifest, task pane, feature probes and a local data reader | Sideload in a test profile, select the same fixture on Mac and Windows, read typed data, insert a native chart and reopen. Record API support. |
| XL02 | Source mapper and object persistence | Save As, duplicate sheet, rename tab, grow a table and delete a binding. No unexpected retargeting or lost definitions. |
| XL03 | Multi-series bridge, Mekko and Gantt prototypes | Compare all three output strategies. Inspect with and without the add-in, edit values, interrupt halfway through replacement and recover. |
| XL04 | Full common chart controls and formatting | Run C.2–C.4 with keyboard and pointer, then via both agent transports. Keep visual, numerical and native-editability results separate. |
| XL05 | Manual and automatic refresh and publication to Decks | Show a selected-data preview. Refresh two slides and a linked table from one revision. Handle concurrent edits, approval, disconnect, revert and a lost reply. |
| XL06 | PowerPoint companion and standalone Office exports | Refresh a bound object in an open presentation. Separately open a standalone PPTX, change its native data, save and reimport. Document per-feature limitations. |
| XL07 | Deployment and lifecycle | Qualify signed release assets, HTTPS hosting, narrowly scoped permissions, test tenant rollout, updates, prior-version model reads, rollback and removal while preserving workbook content. Include Excel web tests. |

**First investment decision.** Run XL01–03 with DC01–03. A successful basic column chart alone is insufficient. Proceed to broad rollout only after a user can reopen an advanced chart, edit its underlying Excel values, adjust labels or connectors, refresh a linked deck and recover after a failed update. If only the pane can edit advanced charts, describe that limitation explicitly. Keep a separate test for native worksheet manipulation before claiming full interaction parity.
