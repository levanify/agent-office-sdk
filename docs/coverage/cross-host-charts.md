# Four chart commands in three file formats

Run each scenario independently in a spreadsheet, document and deck through the same edit engine. Use editor privileges on a disposable file. The registered command contracts and standard access, retry, performance, compatibility and release requirements apply separately to each host.

| Command | Input and observable result |
| --- | --- |
| addSeries | Add a fixed comparison on the second axis while the main series remains on the first. Reopen the Office file and inspect both groups. Undo removes only the comparison. |
| setSeries | Move B to the second axis. Its mean must follow after reopen. Undo restores both on the first axis. |
| setChartStyle | Close the hole of a doughnut. The SDK restores zero after an Office export and import, with the documented one percent native fallback. Undo restores the prior hole. |
| setChartData | Give a linked category ID range shorter than the linked label and value ranges. Refuse different_lengths before changing data or history. Accept a matching range and verify the saved values. |

The synthetic host supplies exactly two permitted rows. A failed attempt cannot change the original view. Do not count these local checks as customer installation, HTTP, MCP or native Office application tests.

## SH-55 and SL-32 • Change numeric columns to scatter points and back

Allow the author to use numeric category labels as X values in the chart editor. The inverse choice uses shared X values as category labels. Do not offer this shortcut for text categories, incompatible X values between series or bubbles with a size field. Keep the command's existing identity and data-loss checks for unsupported conversions.

For a kind-only setSeries edit, keep the original series numbers, categories as X coordinates, Y values, point keys, individual colors and custom labels. Check two series, with a distinctive mark in just the second one. Write, reopen, inspect and undo the converted chart in a spreadsheet and a deck. Keep the shared document behavior covered. Check the chart panel against the same numeric source in both editors and verify the stored Office chart after each direction.

### Numeric chart comparison

At `80020129`, switching from columns to scatter dropped the color on Costs point 2 in [XLSX](evidence/sh-55-80020129-colour-red.json), [PPTX](evidence/sl-32-80020129-colour-red.json) and [DOCX](evidence/tc13-80020129-colour-red.json). The custom label, series numbers and point keys remained. The author could not choose Points in [Sheets](evidence/sh-55-80020129-editor-red.json) or [Decks](evidence/sl-32-80020129-editor-red.json). The converter had already translated point styles but discarded them on the way to a scatter plot.

At `9ba37583`, the [engine comparison](../../packages/checks/src/charts/numeric-to-points.test.ts) verified all three Office packages, both directions and undo. The [browser comparison](../../packages/checks/src/beside-chat/numeric-to-points.test.ts) created the chart over HTTP, set the individual mark over MCP and changed kind both ways in the editor. Downloaded files showed that the color and label remained together. Additional [choice checks](../../packages/checks/src/charts/point-choices.test.ts) excluded text categories, different X values and sized bubbles from this shortcut.

The 15 focused suites passed 125 cases and 630 assertions. Strict engine, server and browser types, scoped lint and formatting passed. The current behavior covers kind-only switches. Supplying replacement data, verifying installed clients and checking rendering in desktop Office are separate concerns.
