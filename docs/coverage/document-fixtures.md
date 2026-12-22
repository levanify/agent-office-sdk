# M04 · Document reader fixtures

Document reader tests use the shared section widths case builder for synthetic Word files and fonts. Evidence must bind each direct runtime import to the exact source file and digest. Within packages/doc/src/read permit a top-level TypeScript test to import ../layout/section-widths.cases.ts using that exact relative spelling. Do not infer links from a path that normalizes to the same destination, another project, a helper, a re-export, dynamic code, an import without bindings or types alone. Keep the existing sibling and browser rules and the digest checks. Exercise a real reader test and rejected alternatives.

## Replay

The [first run](evidence/work-g1-dfe3a699-document-fixtures.json) at `dfe3a699f8b8245701900c8e6383cac7c3a4801e` returned no fixture for the visible picture reader. All 21 exclusions held. At `38acc8428a77cc8f8536ee1e203cb9b528293f5d` the original reader bound the expected file, the mixed type and value import did too, and all exclusions still held. The document fixture, expanded coverage, fixture collection and registered builder suites passed all 16 tests with 105 assertions. Server types, lint and formatting passed.

An independent scan at this revision matched the test title, source digest, builder digest and direct import for 29 existing references across 11 document reader suites. The covered rows are DO-31 through DO-39 and the document commands add table, drawing, insert blocks, move blocks, set table cells and set table layout. Combined replay must retain the separate browser rule and verify the merged source digest.
