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
