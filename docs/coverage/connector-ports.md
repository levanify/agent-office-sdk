# SL-22 · D08 · Connector attachments

Start from `a70b80dcf635e6d1f7bddf24d58939d23c49dc45`. The
[roadmap case](expanded-plan.md#L1626) requires attaching lines and
keeping both ends aligned when shapes move. Existing imported ties
already follow compatible movement and release on target deletion.
Reuse those native ties and existing movement semantics.

## Contract

Add an optional `connectorPorts` to addShape and setPosition. Each
`start` or `end` names `target` by shape address or stable anchor and
`site` by the nonnegative, zero-based index from the actual geometry.
An omitted end keeps its existing coordinates and association. A null
end on an existing connector detaches it in place. For new lines, use
the requested position as the seed for unattached ends. On setPosition,
reconnect one line at a time in a separate edit from any manual move.
Keep straight, bent and curved line transforms, including group-local
coordinates. A site follows its target's rotation, flips and group
transforms. Use native drawing numbers and indices in the slide.

Expose `connectionSites` on supported shapes and pictures and
`connector` on lines in object and targeted content replies. Give x
and y in slide points. Give a stable `target` and a `site` for each
attached endpoint. Preserve text extraction and ordinary unbound
drawing behavior. Reject inaccessible, cross-slide, non-shape,
connector-to-connector, unknown and out-of-range sites atomically.
Honor locks. Detect conflicting movement or removal of an attachment
target, including any containing group.

## Checks

Start with 80 × 40 rectangles at (20, 30) and (300, 90). Their right
and left sites are (100, 50) and (300, 110). Move the first, rotate
and flip the second, then verify both endpoints in content and in
independently parsed PPTX XML. Reattach one end, detach the other and
verify deletion, copy, undo, redo, snapshot and PPTX reopening.
Exercise the editor, typed SDK, HTTP and MCP agent workflows with
role, isolation and retry checks. Native Office trials remain separate.

## Focused evidence

The initial SDK case at `41c621a1` reproduced all four failures. A
strict SDK check required a mutable array for the fixture’s shape list.
At `d3cd1420` only the edit discriminant uses a const assertion.
The assertions and product remained unchanged and all four cases
failed again. The additional client contract test also failed on the
original product. The SDK titles already existed in the preceding
commit, so their typed replays count as regression cases. Only the
new reply test and new browser case supply first-failure receipts.

### Retained SDK failures

Both runs used `bun test --isolate --parallel=1 --timeout=120000`
with JUnit reporting. The first ran only
`packages/checks/src/engines/connector-ports.test.ts`. The second
also ran `packages/core/src/define/connector-fields.test.ts`.

#### 41c621a1c9a7ce37b8d58671c8b8b4deefab64b1

D08 attaches two native ports, follows translated and turned shapes and reopens the presentation [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:63:36
```

D08 attaches a curved line by anchor, releases either end and keeps history and copies independent [cap:SL-22] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:117:36
```

D08 refuses invalid ports atomically and permits one port on a straight line [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:173:37
```

D08 conflicts with moving or deleting a new target but commutes with independent text [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).toMatchObject(expected)

- {
-   "clash": true,
+ Refused {
+   "message": ""connectorPorts" is not known",
+   "old": [],
+   "refused": "invalid",
+   "tryAgainIn": undefined,
  }

- Expected  - 2
+ Received  + 5

      at packages/checks/src/engines/connector-ports.test.ts:189:20
```

#### d3cd1420a2b706d46f7e3ddedd951209307a847b

D08 attaches two native ports, follows translated and turned shapes and reopens the presentation [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:63:36
```

D08 attaches a curved line by anchor, releases either end and keeps history and copies independent [cap:SL-22] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:117:36
```

D08 refuses invalid ports atomically and permits one port on a straight line [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).not.toHaveProperty(path)

Expected path: not "refused"

Received value: "invalid"

      at packages/checks/src/engines/connector-ports.test.ts:173:37
```

D08 conflicts with moving or deleting a new target but commutes with independent text [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]

```text
AssertionError: expect(received).toMatchObject(expected)

- {
-   "clash": true,
+ Refused {
+   "message": ""connectorPorts" is not known",
+   "old": [],
+   "refused": "invalid",
+   "tryAgainIn": undefined,
  }

- Expected  - 2
+ Received  + 5

      at packages/checks/src/engines/connector-ports.test.ts:189:20
```

### Implementation and follow-up

`7e286c54` added the two edit inputs and native connection nodes.
Targeted reads resolve shape identities and site positions. Text
extraction skips geometry enumeration. The SDK and reply cases,
slide movement and concurrent deck regressions passed 32/32.
Engine and server type checks, lint and source formatting passed.
The browser test at `ca4b8320` found zero Start connection controls
after opening an HTTP-created connector in Format.

`92d733dc` added the Format selectors. The isolated editor and agent
test passed 28 assertions with one PostgreSQL instance and Chromium.
An agent inserted the line, the editor adjusted it, and both transports
inspected the result. Discovery, invalid input, viewer denial, tenant
isolation, deduplicated retries, undo, redo, stale edits and reimport
passed. Server and browser types, lint and format checks passed.

`3fa2393b` added two passing checks on a rotated and flipped target
group, stale group movement and movement or resizing locks on
imported connectors. The final focused SDK, client, concurrent,
movement and Office return suites passed 95/95 across six files.
The ten updated claim histories and all 79 linked file hashes passed
targeted verification. The isolated editor test is a separate pass.

The controls use existing native line presets. Inverse lines and
connector-to-connector links are outside this authoring contract.
The engine follows native ties when the target moves. It does not
compute paths around intervening objects. Native PowerPoint edit
and save, larger editor performance, combined checks and qualification
remain open. Shared reply contracts need their integrated source
hashes from the coordinator.
