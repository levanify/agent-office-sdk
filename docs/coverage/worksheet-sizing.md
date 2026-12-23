# SH-03 · Autofit and manual sizing

Measure column content using the advances of the fonts shipped with the renderer. Preserve the displayed number format, rich text, explicit wrapped lines, indentation, stacked letters and projected size of rotated labels. Exclude hidden rows and titles spanning multiple columns. Do not change visibility when fitting. Respect the spreadsheet limits on column width and row height. A row in automatic mode must reflow when text or width changes and recover after undo. Retain manual sizes and fitted column widths when reopening.

Use the actual loaded faces as an independent check of stored column widths in XLSX. Exercise explicit and fitted sizes through the editor and the registered setSize command, undo and redo, atomic refusal, retry, access and revision checks. Keep all dimension decisions deterministic on replay, including on servers without a drawing surface. Record any limitations for fonts, shaping and native Office separately.

## Measurements and replay

At `9df93814` the [XLSX tests](../../packages/checks/src/engines/worksheet-sizing.test.ts) caught a mixed heading fitted to 78 pixels instead of 163, a wrapped label fitted to 185 instead of 40 because of a hidden row, and a missing width for a vertical label requiring 46 pixels. The previous character classes ignored rich runs and discarded rotated text.

At `d59d1ced` fitting scans visible populated rows once, looks up the selected columns, and uses a per-edit font and format cache. Wrapped row heights still use the renderer and its width-dependent cache. The three cases passed alongside the authoring, repeated-target and every-edit suites, 456 tests with 2,027 assertions. The [measurements](../../packages/checks/src/engines/fit-metrics.ts) use the repository's shipped faces under the existing [font notices](../../packages/draw/fonts/LICENCES.txt). To regenerate the numeric table from the project root with the pinned Bun toolchain, run

```sh
bun --no-env-file --no-install -e "import { fitMetrics } from './packages/checks/src/engines/fit-metrics.ts'; console.log(await fitMetrics())" > packages/sheet/src/changing/fit-advances.data.ts
bun run format packages/sheet/src/changing/fit-advances.data.ts
```

At `bd6feddd` the [font tests](../../packages/checks/src/engines/fit-faces.test.ts) compared exported widths against 28 family, weight and slant combinations, including substitutions. They also checked number formatting, indentation and limits. The five sizing cases passed 45 assertions. The [browser](../../packages/checks/src/beside-chat/worksheet-sizing.test.ts) verified reflow after fitting, manual dimensions, undo and reload in 11 assertions. The [three clients](../../packages/checks/src/server/worksheet-sizing-clients.test.ts) passed 59 assertions including 39 matched observations across SDK, HTTP and MCP, inspecting downloaded XLSX dimensions after retry and undo. Engine, server and browser types, lint and format passed.

The deterministic column table covers printable ASCII, Latin-1 and selected currency and punctuation. Characters outside it use estimated widths. Contextual shaping, host-supplied fonts, symbol translations and exact native Office metrics remain unqualified. The checks cover internal XLSX export and import. Native Office, combined checks and release gates remain open.
