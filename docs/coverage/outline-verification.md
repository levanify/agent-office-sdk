# W02 and DO-16 · Duplicate heading navigation

Two editors open the same document containing two Sales sections, each with a Profit heading at level three. Each editor selects a different Profit in Outline. Both selections must stay private and navigation must leave the shared revision unchanged. A remote move of one section must carry its child and preserve both selections by paragraph identity. Show the new position to both editors even when the text is identical.

An agent discovers the outline read, checks the ordered heading IDs and their nearest parents through HTTP and MCP, and reads each duplicate by its stable target. A repeated read on the same revision must agree. A continuation from before the move must fail after it. An unrelated tenant cannot read either target. Reopening the document must recover the new order.

The selected heading, outline order and revisions are observable results. Use independent browser contexts, real shared changes and the saved file. Preserve the separate installed SDK requirement, independent Word save and re-import, raw integration observations and measured scrolling on the agreed machine. A passing navigation case alone cannot qualify the feature.

## Evidence

At the isolated test commit ce9b6df8 the two browser selections followed the move, then the [old continuation was accepted](evidence/do-16-ce9b6df8-red.json). Document outline requests used an unscoped position. At fb59fc5c they use the same revision and session binding as object reads. File content reads moved into file-reading.ts to keep formatted dispatch and reading code within the source limit.

At clean 88f6dbfe the unchanged two-editor case passed 57 assertions. A second case verified that the same agent can continue over MCP and repeat over HTTP while a separate session starts from the beginning. The coordinated isolated database run passed nine cases in six files, including the existing heading-depth, formula discovery, plain-note and Board frame cases. The two local document outline identity cases also passed on ce9b6df8.

The feature remains partial. Capture the same approved and denied scenarios through an installed SDK and both transports with per-operation observations. Verify the duplicate hierarchy and navigation in an independently saved Word document. Measure 300 consecutive normal scrolling frames with the outline open on the agreed machine and retain raw observations. Keep the separate owner and release gates.

## DO-16 · Scrolling with the outline visible

Use the existing 125-part long document with two duplicate Sales and Profit sections added at the beginning. Open Outline, choose the second Profit and verify its selection survives normal scrolling. Measure the document viewport, leaving the outline visible. Check actual travel over the entire run. Keep the existing 420-pixel step, 60 Hz judge, blank-page controls and Chrome presentation counts. The first picture after the pause has a 50 ms limit. Collect two startup intervals plus 300 further consecutive intervals to measure normal scrolling without discarding or padding samples. Require zero missed frames both individually and over the full sequence. An incomplete trace or interrupted run cannot pass.

The ordinary case verifies the workload and adjudication deterministically. The separate timing trial needs the agreed quiet machine, real Chrome, an unchanged clean commit and a raw record of all observations. Only a successful measured run can supply a performance receipt. Keep all earlier attempts and the existing speed inventory.

### Running the trial

Use a clean measured revision with Bun 1.5.0, the frozen dependencies, local fonts, Chrome and no concurrent heavy work. Run the ordinary fixture case first, then schedule the browser trial by itself through the workstation guard. No database or Office application is required for scrolling.

```sh
bun run test packages/checks/src/doc-editor/outline-scroll.test.ts
bun --no-env-file --no-install packages/checks/run/outline-scroll.mjs
```

The second command prints a fresh folder under `.local/factory/outline-scroll/`. Retain trace.json for every completed attempt. It records the exact commit, machine and browser, test digest, two 300-frame idle controls, all 302 scroll intervals, Chrome frame counts and the verdict. Each run gets one attempt. Exit 2 is inconclusive and exit 1 fails. Preserve that evidence before a separate retry.

Only exit 0 with an unchanged source tree and a quiet measurement produces measurements.json. Keep the trace with that body. Verify the test and source digests at the measured commit before attaching a performance report with one matched series. Re-run after changes to the measured implementation or test. This is a DO-16 normal-scroll comparison. It does not replace the protected speed suite, native Word, transport comparisons or the complete release gate.

## DO-16 · Installed client and authorized transport comparison

Install the public core entry point and its pinned dependency from local archives in a fresh directory with an empty cache, no registry and no install scripts. Type-check a standalone consumer. Send its validated fetch requests directly to the real service in the caller's session. Exercise HTTP and MCP in a separate case with separate credentials and the same role.

Use two Sales headings at level one and two Profit headings at level three. Independently identify the four paragraphs by position before reading any outline. Compare the ordered labels, stable IDs, navigation targets, depths, nearest parents and revision against a fixed expected tree. Move the first section after the second and repeat the comparison. Inspect both moved and stationary Profit targets. Require an unrelated tenant's read to return not_found without content.

Keep only canonical position names, heading labels, levels, relationships, revision numbers and refusal reasons in the comparison. Never persist session or document identifiers, access tokens, cursors or request metadata. A real installed client and both transports must each match the same independent answer for every operation. A passing case alone cannot supply the separate integration receipt.

### Combined comparison on 899cb7b5

The clean isolated server run at `899cb7b57f88abb5b424a63db9611c75911e2331` passed both cases in `packages/checks/src/server/outline-clients.test.ts` with 23 assertions. The [integration report](evidence/do-16-899cb7b5-integration.json) links [all 15 observations](evidence/do-16-899cb7b5-observations.json). Each entry in a tree records the original paragraph number, target number, label, heading depth and parent number in that order. A null parent means a top-level heading. The numbers continue to refer to the same paragraphs after the move.

To repeat, run `bun run test --workers=1 packages/checks/src/server/outline-clients.test.ts` with an isolated local database and the frozen dependencies. Preserve the three DO16_OBSERVATIONS lines with the run log. Check every expected and observed value against the fixed tree, both target paragraphs and the unrelated tenant refusal before recording a new comparison. The installed client, service and transport evidence leaves the separate Word and scrolling checks open.

### Browser performance on b1bc8df8

The attempts at 00:38:25 UTC on 99079a18 and 00:44:51 UTC on b1bc8df8 on 22 December 2026 each dropped zero frames. Both were inconclusive because host load exceeded the quiet limit. Their traces stay with the local run records.

The separate 00:45:55 UTC trial on the unchanged b1bc8df8 tree passed both idle controls. Chrome showed 301 frames, with the first picture at 34.1 ms and zero dropped frames across [all 300 measured intervals](evidence/do-16-b1bc8df8-frames.json). The second Profit heading remained selected after scrolling 126,840 pixels. The [performance report](evidence/do-16-b1bc8df8-performance.json) records the exact browser, runtime, fixture and build.

### Implementation decision

Ten cases cover the 22 required surfaces. The three independent comparisons above and in the [Word trial](word-outline.md) use the same nine product file digests. The Word trial reached four destinations and the public SDK matched all 24 observations after reopening the saved document. No child capability is pending under DO-16. Record implementation separately from the full execution result. Require all ten linked cases to pass once in the combined run. Keep WORK-D1, W02 and the customer release subject to their own requirements.
