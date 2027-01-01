# Bun 1.5 qualification

All migration work inherits M04, M07 and the release reliability gates. Work on the dedicated branch from verified local main `3d47d81c67543302c08b29ca29452f164d405720`. Keep the feature workstreams idle until migration and main verification pass. Do not publish packages, deploy, modify existing reference results or sign off owner or native Office decisions.

## Baseline

Both clean development runs used one test worker. Combined verification took 50 minutes 55 seconds and main verification took 54 minutes 49 seconds including setup. Sampled process tree RSS reached approximately 3,207 and 2,964 MiB respectively. Sampling every five seconds includes test browsers, compilation and the coordinator, excludes the database service and can miss short peaks. Measure the same way after migration. Each run passed the same 8,002 cases in 913 files. The [baseline inventory](test-inventory.json) records the relative file, exact enclosing suites and case name in order. Duplicate registrations count separately. The speed suite remains a separate mandatory release step.

## M04 and M07 — BUN-TEST

The operator and the verification agent must be able to enumerate, select and run the same suites from a clean checkout using only Bun. Discover product and app tests, runnable case modules and the separate speed group. Keep the reviewed helper content checks. Validate worker counts, cap expensive runs, use separate globals and module registries for each test file, preserve the 30 second default and all explicit timeouts. Do not load environment files or install missing dependencies while executing tests. Keep temporary files outside the checkout and remove them on success or failure.

Accept only a complete run with a successful process exit and a matching report. Preserve case identity through nested suites, duplicate titles, non-ASCII characters and XML escapes. Reject unknown paths, absent tests, empty suites, inconsistent counts, errors, skipped tests, failed attempts, malformed or truncated data and stale output. Additions cannot replace lost tests. Pass the exact per-case results to the expanded, release and first-failure checks. Never copy host properties or secrets into receipts. Compare case inventories independently of execution order.

## Remaining migration contracts

* BUN-BUILD covers a frozen workspace install, explicit trusted scripts, strict compiler projects, custom lint, native bundling, declarations, archives, compiled distribution and installation from built artifacts. Verify a fresh consumer with no Node or pnpm executable available.
* BUN-SERVER covers the HTTP and WebSocket lifecycle, authorization and isolation, database transactions and migrations, retries and recovery. Preserve public typed refusals and integrity of stored artifacts. Check the same SDK, HTTP, MCP and browser cases.
* BUN-WORKER requires an enforced memory ceiling per isolated worker including external allocations, task and startup deadlines, typed exhaustion, queue fairness and recovery after termination. Do not rely on ignored thread resource limits. Verify normal results and over-budget tasks in isolated processes before cutover.
* BUN-RELEASE covers all existing gates, CI, build and deployment definitions, measured performance, resource cleanup and customer package checks. Keep native Office, reference, licensing and owner holds visible. No dual runtime is required.

## M04, M07 and M08 — BUN-BUILD workspace installation

An operator or agent must install the entire workspace with the pinned Bun 1.5.0 executable and a frozen text lock. A missing dependency, changed lock, unreviewed lifecycle script or package from an undeclared sibling must stop the check. Use isolated links for packages, app and plugin. At conversion, retain the 298 distinct SHA-512 pins from the verified checkout. Only esbuild may run install scripts. The factory must classify the lock and runtime configuration as protected, including nested configurations and legacy names, before executing a submitted change.

A closed test copy must use the libraries for its own lock. It must load workspace imports, run without Node or pnpm in PATH, keep its library cache read-only, and preserve the same denied file, network and process operations. Never read a user's environment file to prepare a test. Require the correct Bun version before a check, reject non-integral worker counts and run speed checks separately. Record cold installation and frozen repeat results separately. The snapshot must not import a lock from another branch or remove any existing package evidence.

## M01 — BUN-GENERATOR

The synthetic model generator has two separate entry points. The launcher validates the requested output outside the source tree, resolves symlinks and starts one isolated writer. The writer cannot launch itself. It must prove that the repository directory and licensed model path are unreadable before loading model code. Refuse a direct invocation with ordinary file access, an explicitly unrestricted invocation, an output in or containing the project, an unverified sandbox or an unsupported host. A missing sandbox cannot produce files. Keep the environment free of service keys. Write only to the specified external output and allow read access only to the code, dependencies and runtime files needed. On the Mac, check the existing ten linked sets by reopening XLSX, PPTX and DOCX and verifying the values in the links. Preserve all of the existing M01 assertions.

## WORK-H1 — BUN-WORKER isolation and memory refusal

For a queued server operation, preserve the existing scoped fairness keys, immutable file input, task result type, queue size, startup deadline, task deadline and shutdown refusals. The caller must receive no output from a worker that crossed the configured budget. Start a separate process for each active worker, forward only the requested worker data and task, and supply no database credentials, session keys, service tokens or environment files to it. Worker imports may use the installed libraries and explicit fonts. A fatal failure must be confined to that worker. Always release its queue slot and replace it for subsequent work.

A deterministic probe uses the ordinary page count request, replies with its process identifier, and performs a bounded, touched allocation larger than its test budget. Assert process isolation, worker reuse below budget, refusal for memory including temporary external buffers before returning a result, and recovery under another tenant. Reject an over-budget startup before taking work. Preserve the T14, V11 and R05 file, queue, memory, error and timeout cases. Run the bounded probes before permitting any resource-intensive trials. Test hard operating-system protection separately from detection of an exceeded budget. No runtime promotion until both are qualified. This is a partial WORK-H1 result. Remote storage, lease recovery and complete service load verification remain independent requirements.

### Bun 1.5.0 worker qualification

The original 128 MiB T14 and R05 cases failed on the CPU-only loop with a memory refusal instead of a timeout. In the isolated notes worker, RSS rose from 74 to 203 MiB in under a second. Neither changing the module URL to a file nor using the smaller heap resolved the growth. With just the FTL tier disabled in the child, the same task stayed below the ceiling until the 20-second deadline. Keep the 128 MiB limit, the timeouts and the refusal checks. Recheck this behavior on runtime upgrades. The server and test runner keep their normal JIT settings.

The three WORK-H1 probes and slow startup passed. In a separate guarded run the six stress cases passed before an independent test watchdog interrupted the larger spreadsheet worker. All four spreadsheet cases passed separately with the standard worker budget. These are focused observations only. A sampled process memory check can overshoot between observations. It does not demonstrate a kernel-enforced ceiling.

### M01 and M07 — deterministic replay and operator commands

The CLI must list the available seeded runs and replay a minimized failure without a Node loader, environment file or dependency installation. Keep the same seed, selected steps, timeout, reporting and exit status. With only the pinned Bun directory on PATH, replay the printed command and observe the same fault. A nightly report must name the Bun repair command with its original report path. The existing diagnostic, line number and timing comparison stay required. Factory help and follow-up commands must select the workspace script, including the isolated test runner. CI must install the pinned runtime, use the frozen lock, retain all the existing verification stages and check a real server response.

### WORK-H1 — worker diagnostics

If the file reader throws, the server must return the existing damaged-file refusal and record the original reason for the operator. No stack frame may contain the executable source of the worker. The existing small notes fixture must report the thrown reason in fewer than 4096 characters and accept the next valid file. This bounds the diagnostic for this one fixture, without truncating reports. Use only the server-provided entry point. Tasks and uploaded content can never specify executable code. Preserve the environment isolation, process budget and recovery checks for file and bundled workers.

### V01 and WORK-H4 — local SDK distribution under Bun

An operator builds the complete SDK with the pinned runtime and no npm, Node or pnpm executable. Require the public entry of each package, reject unrecognized packages and imports from another checkout before writing distribution files. Include Board, Table, PDF and Office add-ins alongside the original eight SDKs when building this workspace. A standalone smaller repository can pack its own public package set. Never publish as part of this operation.

Each package is private, declares its exact Bun requirement, exports JavaScript and declarations and contains the MIT license and notices for runtime dependencies and fonts. License collection must include installed dependencies even when the runtime recognizes their names as built-ins. Resolve declared packages from disk. Missing dependencies, missing type outputs and unavailable mandatory license information fail the build. Preserve React compilation, worker URLs, CSS, migrations and fonts. Use gzip tar archives under package/ with the existing file naming convention, safe file modes and executable signing command. Verify the archived entries independently using tar, install local archives into a clean consumer without an installed Node or npm, and check the real public entry. Keep synthetic packaging results separate from customer installation and production release evidence.

### WORK-H4 — public declaration emission

The real workspace must emit declarations for all public modules under the existing strict settings. This includes board chart drawings and arrangements, PDF text, relational form, authorization, schedule, audit, card, attachment and lane results. Expose stable, nameable types through the existing public functions. Do not expose new entry points to private modules. Require compiler success and a declaration per entry. Write only to a private temporary output directory and remove it after success or failure. Exercise the built package from a clean consumer separately.

### C09 and WORK-H4 — installed consumer

A developer who follows the integration guide in an empty folder must be able to install the SDK with Bun 1.5.0 and local archives. Bun must read each indirect Office dependency from the same archive set as the direct React and server dependencies. A changed archive path or unresolved internal package must fail verification. The guide and consumer use Bun to check TypeScript, execute the workbook example and run the browser build. Keep the existing invalid edit diagnostics, SVG path comparisons, Office import, review, save, undo and redo checks. The closed build may use only its pinned runtime. Keep database and browser checks local.

### M04 and M07 — memory between test groups

The single-worker trial of access, served and editor cases retained over 3 GiB RSS in one Bun test process and the host reported elevated pressure. Keep processes short even in serial mode. Run at most 32 test files per invocation and finish each group before starting the next. Keep the same per-case timeouts, worker count, global four-hour deadline and exact suite multiset, including repeated titles. A group must match its own requested files. A failed case anywhere must fail the overall check and must never leave a passing report. A malformed or missing report is a failed run. Prove process replacement with real process IDs and check the combined XML with the same parser used by the release gate.

### C09 and WORK-H4 — installed chat page

Build the real chat page in a checkout containing only the Bun lock and configuration. Include both in the content cache key and copy both to the isolated build. Identical inputs must reuse the same result. The chat page must have the expected title and a compiled script that exists. A missing dependency input must stop the build. Test this with no legacy workspace configuration, no fetched packages, no service connection and no model calls.

### V01 and WORK-H4 — Bun server and maintenance images

Stage only local SDK archives and declared production dependencies for Linux ARM64 or AMD64 using the pinned Bun runtime, a hoisted install, no lifecycle scripts and explicit glibc selection. Reject invalid targets and a missing image renderer. Preserve offline builds and the file audit. The build must support a separate local verification tag so a trial never replaces a previous package. Use a digest-pinned upstream image and the same executable in the PostgreSQL tools image.

Compose must start its isolated secret initializer with Bun and disable automatic installation and environment-file loading. Keep the existing dropped capabilities, no-new-privileges settings, read-only secrets, non-root user and data permissions. Check the rendered Compose configuration, build locally, inspect runtime identity, exercise real image rendering and verify backup and restore before release. A staging check alone does not qualify a release.

### M04 — deployment source evidence

The expanded coverage check must fingerprint Dockerfiles, Compose files and shell entry points under packaging, including the startup, backup and restore commands. A file omitted from the immutable historical inventory is newly tracked work. Require its current digest and associated claim. Preserve the original baseline and continue excluding generated distribution folders.

### V01 and WORK-H4 — local startup recovery

When the app has no built entry page, the local command must exit with status 1 before starting Docker, reading a trial file or using a database. Tell the operator to run the Bun workspace build that produces the missing page. When a local database comes from an incompatible migration, retain its data, give the migration history command first, and use the Bun start command in the optional reset instructions. The diagnostic must never perform a reset. Exercise startup in a temporary checkout with only Bun available and no inherited credentials.

### V01 and WORK-H4 — operator command examples

Invoking the chat example, licence tool, installation trial or restore trial without arguments must show a usable Bun command on its usual stream and exit with its existing nonzero usage code. No keys, servers, customer data, model endpoint or archives are needed to ask for usage. Show both licence modes. Use the same interpreter and explicit environment and dependency controls for the image build recipe, bundled tools and operator instructions.

### V01 and WORK-H4 — isolated deployment bundles

A local verification build must select exactly the same image tag for the server, initializer, tools, export and rendering check. The manifest inside the archive must use those tags so a restore trial never starts older or unrelated images. Keep PostgreSQL 16 and the default version unchanged. A named trial must write to a separate archive and staging folder, retaining existing packages. Reject invalid tags before resolving paths, invoking Docker or writing output. Require matching architectures and retain the rendering warning. Stream large image archives from disk to keep memory bounded. Verify the actual compressed archive and execute backup and restore against only disposable projects.

### M04 and M07 — workspace environment isolation

A normal invocation of the workspace check and each subprocess it starts must ignore project environment files. Preserve explicit environment values supplied by the caller, including the isolated test database settings. Never print private variables. Exercise both the package command and the direct coordinator in a disposable copy using only synthetic markers. Confirm that a failed stage still fails the command and that the private report folder is removed. The chat application may still deliberately read its own key when requested.

### V01 and WORK-H4 — deployment interpreter identity

The server and maintenance images must resolve Bun 1.5.0 for a non-root user. Neither node nor pnpm may resolve on the default executable path, including a Bun executable under another name. Require explicit Bun invocation. Keep the tools image tied to the selected server image, including the default deployment version. Verify inside a read-only container with no network and no added capabilities. Require a valid PNG and a worker-created spreadsheet before qualifying the images.

The first ARM64 trial built both images and passed the 7,430-file audit. The command check exited 1 because the upstream image provided `/usr/local/bun-node-fallback-bin/node`. In an independent disposable container the kernel reported a 134,217,728-byte memory limit and killed the over-budget process with exit 137. That probe covers only the container. Per-worker enforcement remains open.

## First combined Bun check on 21 December 2026

At clean revision `2259c299b0dd610778dbb27b4cacbcff60ead72d`, the frozen offline install and serial `bun run check` passed all six stages including strict types, 21 repository rules plus Oxlint, and the expanded audit. All 8,040 tests in 931 files passed in 30 groups. The complete baseline multiset is present and 38 additional tests passed. All 1,492 registered rows remain on hold. A successful development check does not qualify the migration or a customer release.

| Serial run | Wall time including setup | Peak sampled process tree RSS |
| --- | ---: | ---: |
| Integrated baseline | 50m 55s | 3,207 MiB |
| Verified main | 54m 49s | 2,964 MiB |
| First combined Bun check | 42m 11s | 3,671 MiB |

The five-second sampler recorded 501 readings. The peak occurred at 04:19:12 during the group containing the access and heavy calculation cases. The process tree then consisted of Bun and the coordinator. The host reported elevated memory pressure. Keep the heavy tests serialized while investigating. This single run includes different tests and cache conditions. Repeat the comparison after the remaining changes.

The local full log SHA-256 is `1ee9c40c360fa7b3dbc797dbd03addd871ec50b6ff00b91d19a3b11d6fe54b2d`. The expanded report SHA-256 is `f557b95d6c7c9f784226348021a7d898276f962c48c5d552e0aa9617c941a2fd`. Earlier mixed-revision trials are excluded. Replay `19ac7afb` reproduces the three operator command failures with the final test sources before the fixes.

On ARM64, the local images built with the product sources at `940226f0` ran Bun 1.5.0 as uid 1000 with neither node nor pnpm on the executable path. Both rendered a PNG. A server worker returned a 4,348-byte spreadsheet snapshot. The separate bundle SHA-256 was `2c19045cb553559564b2b0a416ffbc5c60abb3e5867790797d86cd6acd145e9a`. All 21 disposable restore checks passed, including revocation, permanent deletion, reopening three file types, renewed editing and rejection of a damaged backup. Both Compose projects and their volumes were removed.

Remaining work includes native server and database integration, per-worker enforcement, compiled distribution, final performance and release comparison, and repeating the full checks before and after promotion. No hosted CI, native Office sign-off, publication or deployment is implied.

### M07 — isolate high-memory cases

Replaying the 32-file access group with one-second process-tree sampling passed 239 cases and reached 3,811 MiB during the large-file cases. Running that suite alone passed all nine and reached 2,422 MiB. A second peak of 3,373 MiB occurred in the slow-pattern suite. Start these two files in individual processes, each with one worker, with no concurrent test group. Preserve caller-selected files, sorted order, timeouts, report checks and the 32-file cap. Verify distinct process IDs before, during and after the isolated cases, failure propagation and the same 239-case inventory. Measure with the same one-second sampler.

The initial process isolation replay retained exactly 239 cases in 32 files. At one-second intervals, sampled time above 2 GiB fell from about 37 seconds to one. The sampled peak increased from 3,811 to 4,090 MiB. Two isolated repeats at roughly 100 ms intervals recorded peaks of 4,005 and 3,870 MiB. The initial isolated reading of 2,422 MiB was an underestimate. Preserve the separate processes to avoid overlap and retained memory. The short peak remains a performance hold. Do not reduce the test data or thresholds.

Worker budgets must be integers from one through six, including when only one file is requested. Reject invalid values before reducing concurrency to the number of files in a group.

### V01 and WORK-H4 — native local transport

The same Office listener must serve HTTP, MCP and live editing with Bun.serve, using the requested host and port or an OS-assigned port when zero is requested. A trusted host extension installed with morePages must be able to read the connection's peerAddress and the native pendingRequests and pendingWebSockets counts for this listener in its Hono bindings. Do not create any public monitoring endpoint or pass keys, the server object or session details into the bindings. Obtain the peer from the socket. Only deployments with a configured address header may use the last forwarded value for rate limits. In-process Office requests have no remote peer.

Serve /live only for WebSocket requests from permitted origins or clients with no origin. Preserve line, silent-client, message, request body and header limits, three unanswered heartbeats, binary refusal, room cleanup, typed domain errors and termination on shutdown. A host must be able to observe a live connection appearing and disappearing from native counts, and reopen the same port after close. Use a real local connection and no public traffic. Verify HTTP, MCP, live access, rate, file and browser suites and the Linux package separately. Keep the existing request and header deadlines as cutover gates, including slow streams and incomplete headers.

### V01 and WORK-H4 — static pages on the native listener

Keep the same authorized application extension points, cache lifetimes, content policy, asset and font roots, MIME types, HEAD, partial requests and missing-file behavior. A complete asset advertises byte ranges and a Last-Modified validator. Return the requested bytes and a 206 only when an optional If-Range matches the current modification date. Return the whole representation for a stale validator. Report an unsatisfiable range with 416 and the full size. Keep assets on disk until requested. Use the existing Hono routing and path validation. The server must no longer import the Node listener or ws package. Retain dependencies required transitively by other installed libraries.

### M04 — removing vendor declarations

A server runtime replacement may retire an ambient dependency declaration only when the exact `.d.ts` path and SHA-256 digest are in the protected original inventory, the file is really gone, and the same claim links a changed live implementation, a behavioral test and a verified red receipt. Record each retirement once under retiredDeclarations. Keep deleted paths in the change set and in the ledger. Reject a missing claim, mismatched hash, duplicate retirement, restored file, unchanged replacement or attempt to retire a test or implementation. Continue rejecting a missing original implementation, test, fixture or reference. Do not edit the protected source inventory.

### M06 and M07 — native host boundaries

Keep Bun runtime capabilities out of deterministic engines and browser components. Permit the SQL client in packages/server/src/store/db only. A deployment module may open listeners, read an asset and bundle a worker. It must go through the store for SQL. Reject a reference to the whole runtime, destructuring or a computed lookup that could conceal the selected capability. Retain the existing import map and apply the rule to product code, including new files. Exercise the actual lint command on temporary files and check permitted uses too. Do not introduce exceptions.

### V05 and WORK-H4 — PostgreSQL owner and verification sessions

Use dedicated Bun SQL connections for installation, migration, consistent backup snapshots, restore and disposable verification databases. Identify them to PostgreSQL with the stable application names office-maintenance and office-verification without user, tenant or credential data. Each operation that uses a transaction or advisory lock must keep one physical connection until it finishes. Always close it on success and failure. Allow multiple statements only for the existing trusted parameter-free programs. Keep values as parameters and preserve row counts, dates, byte arrays, nullable values, typed arrays and PostgreSQL error codes. No automatic retry of an ambiguous commit. Check a real local database, failed statements, repeatability, migration refusal and backup and restore. Keep ordinary role-restricted transactions and live notifications separate until their privileges, explicit revocation recording and lost-connection recovery are verified.

### V10 and WORK-H4 — role transactions and revocations

Reserve a physical SQL connection for each app, door or work transaction. Use only its restricted account, with a stable office-app, office-door or office-work application name. Preserve row policies, typed values, statements with bound JSON, transaction-local identity, fair admission, timeouts, deadlock reporting and ambiguous commit handling. Discard broken connections. Do not retry an uncertain write.

When external recovery records are configured, removing a member must append the revocation and advance the stored recovery position before returning success even if notices are muted. A failed append must roll back the membership change. A subsequent read must not write a recovery entry or acquire the exclusive recovery lock. Keep existing backup formats and migration history. Exercise real restricted accounts on a disposable database, then repeat the restore and multi-server suites.

The native maintenance and verification clients passed all 31 tests in the eight-file maintenance group on the second trial. The first trial exposed four restore failures from double-encoded JSON. The second trial bound the original structures directly.

### P03 and WORK-H4 — live permission and file notifications

Use the work account and identify the listener as office-news. Subscribe to office_access and office_files without exposing identities or keys in monitoring metadata. A server must hear its own fresh round trip through the same subscription connection before treating that connection as healthy. An ordinary successful query on another connection is insufficient. Expire health within 2.5 seconds of the last successful probe, give up a stalled attempt after ten seconds and verify all open viewers on recovery. A late reply from a previous subscription cannot restore health. Keep unaffected users editing during an outage with permission checks. After reconnection an administrator on another server must still end a viewer's access within one second. Release every subscription and its pool on shutdown.

Verify listener loss and recovery by terminating only the test server's listener in its scratch database, then exercise a real access removal. Also run the two-server silent transport tests and lease handoff. Scheduled idle connection expiry must not produce an incident. Unexpected disconnects must remain observable.

### V05 and WORK-H4 — demand-driven SQL capacity

An authenticated request on a newly opened server must acquire only one app database session when no other request needs one. Reuse it for later sequential requests. Grow the app, door and work pools independently, only for concurrent work, up to their existing ceilings. Keep fair admission, the original 15 second acquisition deadline including queue time, restricted logins and transactional isolation. Release every slot on success or failure and cancel waiting callers on shutdown. A connection failure during startup must not multiply attempts by the entire configured capacity.

Exercise sequential and concurrent access on the real server. Measure physical sessions in an isolated database, cross the concurrency limit and verify subsequent requests and shutdown. Repeat interrupted saves and interrupted undo with the original timeouts and results, plus simultaneous edits and commit reply loss. The first native reserve trial used 12 app sessions for one call. A loopback peer that closed before PostgreSQL startup caused 228 connection attempts over 15 seconds for 12 slots, versus 19 for one.

### E20 and WORK-H4 — verifying undo past the first page

Keep every existing crash point and response expectation when replaying interrupted undo. More database messages can result in more than 100 saved folders in this suite. The verification client must follow item cursors to identify the exact restored folder, fail on a repeated cursor, and distinguish a missing folder from a folder listed later. Check both file texts and the restored folder title after a real request undo beyond page one. Leave the service page size, file contents, stored expectations and all deadlines unchanged.

### E06 and WORK-H4 — making progress after connection loss

A fresh app session must fetch an outline and commit an ordinary one-line edit within the existing 60-message fault window after the server has subscribed. Verify with the local PostgreSQL wire harness, a released file lease and a new server. Check the returned status, exactly one saved revision and re-read the actual line. Preserve bound values, validated rows, the full connection deadline, and all three interrupted-connection seeds. Never retry an unacknowledged commit in the driver. Save and undo must retain their existing crash coverage. The first trial recorded 81 total client writes including listener startup and 42 then 38 for warm edits.

### Native SQL verification checkpoint

The initial role pool tried all twelve connections on first use. With demand-driven admission, the same test observed one backend for two sequential reads and four for 24 simultaneous reads by the same caller. The interrupted undo replay fell from 429 to 143 seconds with the original timeouts. Both interrupted-save directions passed. The extra saved folders crossed the default 100-item boundary. The E20 case at 2b135850 confirmed the restored title on the next page while the first-page-only verification client failed. Following cursors fixed the lookup with all original expectations unchanged.

All three fault seeds then timed out at 60 seconds each with named prepares. At 97ebb25b the E06 probe needed 70 wire messages after subscription for a fetch and edit. Using bound parameters without named prepares on the app, door and work pools brought the probe within the original 60-message window. In a separate trace including listener startup, the first edit fell from 81 to 64 messages. Warm edits rose from 42 and 38 to 47 and 44. The same three seeds passed in 12.97, 8.09 and 8.85 seconds. The six-file group passed 22 tests. The full repository, installed SDK, packaged server and native host trials have independent gates.

### C02 and WORK-H4 — folder constraint refusals on native SQL

The server must retain PostgreSQL's constraint identifier together with SQLSTATE when it translates a database error. A signed-in editor who adds a folder with a slash in its name or duplicates an existing sibling name must receive the existing invalid refusal and HTTP 400. Do not treat a known name collision as a retryable serialization conflict. Preserve the workspace and return no server diagnostics or internal database identifiers to the caller. Keep genuine transactional conflicts distinct. Use the public action, a real HTTP request and a fresh read after both refusals. Repeat the multi-user folder and validation tests without changing their expectations.

### Native SQL constraint replay

The serial check at 529bcb27 passed types, lint, rule examples and the original capability checks. It stopped after 343 files, with 2,578 passing tests and two failures. Its partial report cannot qualify a release. Both failures lost PostgreSQL constraint identifiers during error translation. The focused HTTP case at 80e032c0 observed 500 instead of 400. Retaining the identifier alongside SQLSTATE restored the existing domain refusals for bad folder names and duplicates. The real HTTP and direct action test, original input validation, five-browser coordination and folder suites passed 37 tests across four files in 102 seconds.

### SQL, listener and server verification at 5d2053f4

The isolated frozen install and serial Bun 1.5.0 development check passed all six stages. The 33 groups reported 8,054 passes across 940 files. All 8,002 original cases and all 8,040 from the first Bun run were present, including duplicate counts. Elapsed time was 47 minutes 23 seconds and peak process-tree RSS sampled every five seconds was 3,357 MiB. The original main check was 54 minutes 49 seconds and 2,964 MiB. These single observations include different test counts and exclude the database.

An independent consumer imported all 12 archives without Node or pnpm. The workbook, DOM, React, document and deck examples passed. The Linux ARM64 images ran as UID 1000, rendered PNG and produced a 4,348-byte spreadsheet in a restricted file worker. The 417 MiB test bundle passed all 21 deployment and restore checks. Its SHA-256 was a1fc0c79ed75630e02c658711ff6246e1f64a087846d74d378960191eda8fe7c. Temporary Compose projects and volumes were removed. Release remains on hold. The 1,492 entries have zero structural errors and none is release qualified.

### V01 and WORK-H4 — compiled Linux server

Compile the production entry, settings and startup code into an executable with the pinned Bun build on the image's target architecture. Keep the installed SDK, migrations, public licence key, app assets, fonts, native libraries and file workers relative to the staged installation. The executable must run from an unrelated directory without reading a local environment file, bunfig or tsconfig. Resolve its external packages from the build's installed modules. Never copy private settings, tests, source fixtures or credentials into the image. Preserve the existing non-root user, secure worker environment, HTTP, liveness, shutdown, backup and restore contracts.

Exercise an actual native executable, use a real isolated worker to begin a spreadsheet with no runtime in PATH, and check the executable and worker do not read the caller's environment file. A missing entry or unresolved dependency must stop the build. Run this check in CI. Verify the compiled image and repeat the offline restore independently before cutover. A hosted CI pass and AMD64 verification require separate evidence.

### Compiled distribution verification at 9c3aa360

The complete check passed all six stages in 47 minutes 48 seconds. The 33 groups reported 8,055 passes across 941 files, including all 8,002 original cases. Peak sampled process-tree RSS was 3,444 MiB. The expanded check reported 1,492 entries on hold and zero structural errors. All 12 SDK archives were exercised separately. The compiled Linux ARM64 test bundle passed the 21 installation and restore checks. Its SHA-256 was ff0dd30410a20c7e252bf020dfcc70f0def8f9984c879af13f56963357937f5b. This run predates the upload case below.

The non-root Linux image has no writable delegated memory cgroup. A separate 128 MiB container limit stopped a bounded allocation with exit 137. That limit covers the entire container. A data segment limit allowed a spreadsheet at 512 and 2,048 MiB but interrupted font setup at 256 MiB and broke startup at smaller budgets. Keep the per-worker kernel limit gate open.

### V01 and WORK-H4 — upload timing

A user or agent may send a body over a slow connection within the existing 600-second request budget. The 75-second wait between requests must not terminate a current upload. Retain the 20-second header setting, request size checks, access checks, client cancellation and bounded cleanup. Accept all bytes in order exactly once. If the upload deadline expires, terminate body consumption and close the request without accepting incomplete content. Preserve ordinary responses and live lines.

Using an ephemeral local listener, send 13 bytes in three parts 42 seconds apart. Verify the complete body and HTTP 200. At 3d47d81c the response arrived after 84 seconds. At 9c3aa360 the listener aborted at 76 seconds with no response. Separately verify an incomplete header, a completed upload and an upload extending beyond 600 seconds against the actual clock. Keep these timing observations independent of the complete development run.

### M06 and M07 — bounded verification memory and parallel execution

The upload repair at 1c9522cb passed 8,056 cases in 942 files in 48 minutes 44 seconds, including the original 8,002. The 84-second upload completed, the ten-minute trial stopped the partial body and the independent handler returned 408. All 12 archives and 21 Linux ARM64 restore checks passed. The 569 MiB test bundle digest was 821df243197ce3a2a78ba988b75238cc14aa64fc48e107711683c8acb50ae838. The five-second peak of 3,591 MiB included lint and its compiler process. The standalone lint command reached 3,152 MiB on a shorter sampling interval. Bun's small-heap option alone measured 3,399 MiB.

The operator and factory must lint the same sorted input files with one project snapshot. Limit the explicit source-tree batch to 128 files. Release completed source trees between batches. Retain import resolution, typed checks across batches, diagnostics including line numbers, exception expiry, script checks and the complete type-aware Oxlint pass. With OFFICE_CHECK_PROFILE=1 print the file count of each completed lint batch and process RSS in bytes without paths or file contents. In an isolated copy, prove an early and late violation and a reference across a batch boundary. Compare wall time and aggregate resident memory on all sources.

Run memory-intensive verification stages separately by default. Never overlap compiler projects, lint, test groups or release reconciliation. Inside a test group, run at most two independent files at once by default. Respect a lower explicit limit, keep the existing validation of one through six and use one worker for speed, serial mode, high-memory files and expensive shared fixtures. Keep both isolated memory trials alone. Bound process lifetimes for integration suites. Verify a real overlap of isolated test files, serial execution of expensive work, exact case multiplicities, failed-run cleanup and the original deadlines. Require identical selected inventories for development and release. Do not rely on log order for coverage. Report measurements with the same sampling method and keep external service and native Office holds independent.

### M07, E06, E13, E20 and U01 — remove idle time without losing coverage

Compare the six successful development runs at 3d47d81c (twice), 2259c299, 5d2053f4, 9c3aa360 and 1c9522cb. The browser retention case took 313–357 seconds. Interrupted saves rose from 9–11 to 196–197 seconds. Interrupted undo went from 26–63 to 141–142 seconds. On the native driver an isolated connection closed during startup produced 19 connection attempts over 15 seconds for reserve, connect and a direct query. The first six wire positions in each save direction waited for the original acquisition timeout. Preserve the deadline, real pool, packet order, separate wires, both loss modes, all edits, retry identities, durable reads, atomicity checks, folder pagination and all outcomes.

The interruption runner may overlap only the first 24 positions, which always fail because a save needs 57 messages and an undo 111. Positions 0 to 5 and 10 to 20 cut a pool that is still connecting and wait for the whole acquisition timeout. Prepare distinct artifacts in order. Drain all 24 attempts and report any failure. Check that each was interrupted. Continue one step at a time through the first undisturbed operation. Preserve the minimum step counts and all existing assertions. Exercise ordering and cleanup on failure and record total attempted positions on the actual database. Keep the scratch database local and independent of active workstreams.

The browser must still open, wait for save and close all 120 real files in the same order, using the same 2,000-row workbook and three real Chrome heap snapshots with the same exact thresholds. Each group of 20 opens must cross a new server rate-limit minute. Advance the clock handed to the test server to the next minute instead of delaying Chrome. Keep actual rendering, network, editing, persistence, JS collection and timing assertions on real time. Verify the original request limits with a live server crossing the minute and preserve the separate real-time transport deadline checks.

### WORK-H1 • Linux file worker limits

The packaged server uses two private file worker services. Each has one 2,048 MiB cgroup v2 memory limit, zero swap, no networking, no Linux capabilities, no privilege escalation, a read-only image and a separate socket volume. The service receives no database, user, settings, backup or working-directory mount. The server can connect to each socket through a read-only mount. Only the fixed installed file worker runs. No path, environment or worker code may arrive from a request. Verify the kernel settings before listening. Reject a missing limit or unrestricted swap.

Keep the original queue, fairness, tenant keys, deadlines and typed outcomes. A slot serves only one active client and one pending task at a time. Use length-delimited local frames, reject malformed or unexpected messages and terminate on disconnect, retaining structured maps, sets and binary values. Keep startup and task timeouts separate. If a slot is required, losing it cannot run work outside the limit. Report a transient refusal for an unavailable channel. A worker stopped for memory must return too_large without a partial result. Recycle the slot after a failure or client cancellation. Release all processes on shutdown. Preserve local SDK execution and the independent process peak checks.

Check the two services in the distributed configuration. Exercise missing sockets and actual work including creating and reopening a spreadsheet. Verify a bounded over-budget external allocation under a real Linux memory limit, survival of the second slot and recovery for another tenant. Only accept the delivered deployment after package, backup, restore and complete regression checks on the new revision.

### WORK-H1 • First Linux isolation observations

At `1cfa9b63` the compiled JavaScript modules were mounted read-only over the previous local Linux ARM64 image. Both production services ran as user 1000 with no network or capabilities. Each reported 2,147,483,648 bytes of cgroup memory, zero swap and zero OOM kills. The client concurrently created and reopened a spreadsheet in each service, with identical 4,348-byte snapshots in each case. The rendered Compose file exposes only its own private volume to each worker.

For an independent pressure trial, the first service used the same supervisor with a 128 MiB test cgroup and a synthetic reader that touched 160 MiB. The second remained the production service. The first returned `too_large`, recorded one kernel kill and served a new tenant. The second returned three spreadsheets before, during and after that event and recorded zero kills. The test used private disposable volumes and containers. It did not issue an oversized request against the production limit. Both stages still require repetition against newly packaged images. Keep the direct local SDK process monitor separate from the packaged Linux hard limit.

## M04, M06, M07 — BUN-DIAGNOSTICS

The local runner and CI must use the pinned Bun checker, linter and formatter. A focused type check accepts exactly one of engine, browser and server. The complete check must run every project sequentially, show all failures, carry on through other checks, clean up reports and fail on any failed stage. Keep all existing compiler options. Compare an invalid strict project with the independent TypeScript compiler by diagnostic code and location. Never run the workspace check script recursively.

Use the same lint configuration and preserve every previous diagnostic, including the custom typed rules. Test incorrect hooks, cycles, unsafe assignments, floating promises, promise callbacks used as void, and React ref reads. Bun 1.5.0 diagnoses awaited Promise.finally cleanup as discarded and treats a callback ref's containing object as a ref. Delegate these two rule implementations to the pinned Oxlint verifier. Run its entire unchanged type-aware suite on the same inputs, even when the native pass fails. A missing tool, unsupported configuration or crashed process must fail verification.

Check formatting on new and changed JS and TS source files in packages, app, plugin and packaging since the immutable pre-formatter revision. Include untracked sources and renames. Do not rewrite historical tests, reference material, credentials, dependencies or generated output during checks. A separate explicit write command formats only the selected changes. A second write must be idempotent. A missing baseline or invalid selection must fail closed. Preserve the exact test inventory, failure receipts and release holds.

## M07, C09, R07 — single entry points for verification

All six coordination prompts must link to a single command guide. Its focused Bun invocation must select an actual suite with one worker and fail on a misspelled selection. Use the same native project check for the embedded app guide and the standalone archive trial. Verify all five invalid edit lines as well as valid declarations and retain independent TypeScript compiler tests.

A caller using only the editor HTTP address must not allocate a browser. Concurrent requests for pages share one launch and keep independent browser contexts. Closing must release the HTTP listener and temporary output even after launch failure. The external Chrome rest test must still exercise all seven idle and return-to-front checks.

## C09 and WORK-H4 — standalone archive checker

The deployment guide, its archive harness and the browser sample must agree. Validate the guide manifest before copying an archive, validate the returned calculation and browser output, and use the Vite installed in the customer folder. Include the launcher in the server type project and keep the TypeScript implementation in the factory under normal lint. A malformed guide must identify the invalid input even when no archives have been built. Preserve the exact expected values, image decode, Office reopen, undo, valid and invalid type comparisons. Never log local environment values.

## Focused diagnostic qualification

The first run at `433d84cc` exposed seven failures. The project selector silently accepted a typo, the existing runner lacked the native compiler and formatting stage, and only one linter inspected the invalid fixture. Twenty cases passed after cutover. The follow-up set with archive checks passed 23 cases in eight suites. Native checks and the TypeScript reference agreed on all invalid source locations and error codes in the strict fixture, including the last of 55 repeated errors.

The original config resolves to 160 enabled rules. Bun runs 158 directly. Oxlint runs all 160 under Bun, including both rules with divergent behavior. Neither a failure of the native pass nor a failure of the independent pass can be ignored. The custom rules remain separate. TypeScript is also used for declaration emission, compiler APIs and independent comparisons. The development and runtime commands require no Node or pnpm executable.

The formatting gate checks changed JavaScript and TypeScript relative to `76d305320669273486e800357a6eca37853297ea` to preserve byte-exact historical proof. Report-only checks leave the worktree unchanged. The regression covers staged and untracked files, repeated writes and invalid selections.

## M07, H14 — scheduling built Office task panes

Trial seven at `76d30532` stopped on the 30-second H14 Pareto task pane case. The runner rejected its incomplete report. Retain the original timeout and all expectations. The isolated case passed in 1.19 seconds. Four parallel repetitions passed all 78 cases in the original 32 files. Each trace recorded 12 Chrome launches and two live simultaneously. The precise timeout cause remains unconfirmed.

Run the shared Office add-in package under the same one-worker ceiling as the other shared browser fixtures, independent of the ordinary worker budget. Exercise an Excel and a PowerPoint suite in one request and prove their lifetimes cannot overlap. Keep the independent-server concurrency test, fresh processes, native reports and complete inventory comparison. A timeout must always fail the run.

## WORK-H4 and WORK-H1 — private worker launch files in server archives

At `0d2c1491` a clean server image had no worker-slot.js. Public export reachability alone dropped the private entry point and service. The production packaging path must include private runtime entry points and their dependency graph without exposing a new public API. Retain independent exclusion of unrelated files. Fail when a declared launch file is missing. A test must read the Compose commands for both workers and inspect the actual archive and its module dependencies. Check real listener startup, concurrent spreadsheet save and reopen, kernel memory refusal, tenant recovery and the offline restore trial on the new image.

## WORK-H4 — accept the isolated worker contract at startup

At `6fa853db` both isolated listeners started and the Linux pressure test passed, but the offline server refused the worker setting from Compose. Read the actual server environment contract in a behavioral test. Permit exactly the value `required` for the worker isolation setting, with absence preserving the local path. Reject empty, misspelled and alternate values as well as unknown keys. Keep the protected workers mandatory in Compose and repeat the full offline restore.

## CHECK-C09 — compare generated Word relationships by binding

For CMD-DOCUMENT-SET-HEADER-FOOTER the HTTP and MCP downloads must compare equal after a consistent rename of generated relationship IDs, including all-letter names. Compare each reference against its own XML part's relationship list. Preserve repeated use, different destinations, relationship types, external modes, missing targets and literal customer text. Reject ambiguous bindings. Compare offline without fetching targets or modifying either archive. Exercise a deterministic pair and the real finance task. Keep the same time limit and inventory.

## CHECK-H03 — verify both linked values independently

For CMD-DECK-UPDATE-LINKS and CMD-DOCUMENT-UPDATE-LINKS a refresh from 320 to 777 must update both the linked revenue statement and the 2025 chart value. Reject a stale value anywhere in visible text, a missing item, or two matches in one item. Changing transport or object IDs must never affect the result. Keep the real agent calls, original trace snapshots, access checks and deadlines. Validate the response shape before reading it. Apply the same text selection to the H14 interpolation and value checks.
