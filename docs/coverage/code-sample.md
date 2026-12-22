# DO-10 · Source code in a document

## Editing one sample

In Insert, offer Code sample to a document editor on a single body paragraph. Open the paragraph in a multiline field. Make it clear that applying the sample replaces that paragraph. Let the editor paste a literal sample, choose Plain text or JSON and Light or Dark, then apply the change in one undoable edit. Use the existing setText source object and its validation. Do not trim spaces, expand tabs or split the text into separate paragraphs. Treat line endings as line feeds. Copying must yield exactly the sample, without syntax markup.

Check a real clipboard paste with a tab, indentation, blank line and trailing spaces. Compare the saved text, font and token colours against the selected palette. Reopen the document, show the same sample and restore the styling apparent in its runs. Changing the language or theme must leave every source character and the paragraph identity intact. Cancelling, attempting to apply an empty sample or discovering that someone changed the paragraph must leave the document untouched. Retain the draft for copying when the open paragraph changes.

## Client comparison

Ask an authorized agent to inspect the paragraph, apply the JSON dark sample, read back its literal text and distinct key and literal colours, switch to plain light, then read the same paragraph again. Confirm a repeated command does not add another revision. An unrelated tenant must learn nothing from a read. Check discovery of the source object and rejection of unsupported input. Exercise the installed typed client separately from authenticated HTTP and MCP. Compare all three to independent expectations for the same synthetic content. Keep transient identifiers and access material outside evidence.

The browser, integration, Word save and reopen, and quiet scrolling measurements are distinct. Preserve every previous case and first failure. Require an unchanged revision and the full development execution before claiming qualification.

## Browser and client replay

The browser initially found [zero Code sample entries](evidence/do-10-868bb38b-red.json) at `868bb38b`. The document engine already accepted source edits, but the Insert menu had no command to submit them. At `df0aa5cc35b9990a986f06e04fe3ffc3de739e55` the same case passed with 20 assertions. The editor sent a single setText edit. The reopened paragraph showed JSON dark from its fill, font and token colours. A paragraph with no visible syntax tokens opens as plain text. A remote change disabled Apply and left the draft available for copying.

Both client cases passed with 29 assertions. The [integration report](evidence/do-10-df0aa5cc-integration.json) links all [24 comparisons](evidence/do-10-df0aa5cc-observations.json). Each surface discovered the JSON and plain choices and both themes. Each preserved identity, text, formatting and revision on retry. Each refused an unsupported language without a new revision and hid the document from an unrelated tenant.

Use an isolated test database and the standard runner for both suites.

```sh
bun run test --workers=1 packages/checks/src/beside-chat/code-sample.test.ts packages/checks/src/server/code-clients.test.ts
```

## Independent trials

The [Word fixture](../../packages/checks/src/documents/word-code.ts) exports the sample twice as a synthetic two-paragraph DOCX, first JSON dark and then plain light. Check each paragraph's literal content, tab, blank line, trailing spaces, font and token colours. Have desktop Word save a separate DOCX, reopen it and inspect its contents independently. Pass the exact saved bytes to reopenedCode and compare both paragraphs against the original answer. Keep native files and any host metadata private.

The [scrolling trial](../../packages/checks/run/code-scroll.mjs) uses 128 paragraphs of 83 lines each, alternating JSON dark and plain light. Check every literal before and after scrolling, all 302 intervals, the first picture within 50 ms, two 300-frame idle controls and full travel at 420 pixels per frame. Require 300 consecutive normal intervals with zero missed frames and the matching Chrome presentation counts. Preserve every trace. Only a quiet and successful measured run on a clean build can supply the separate performance receipt.

```sh
bun run test --workers=1 packages/checks/src/documents/word-code.test.ts packages/checks/src/doc-editor/code-scroll.test.ts
bun --no-env-file --no-install packages/checks/run/code-scroll.mjs
```

The first command exercises the deterministic fixtures without opening Word or measuring time. Schedule the second separately on the quiet workstation. Exit 2 means inconclusive. Exit 1 means failure.
