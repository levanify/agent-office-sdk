# N05 and FN-DGET · source formulas and exact criteria

Start at `0abfedf5648ca9114e1168ca84146593b26a7472` with the
[existing N05](n05-calculations.md) and [named criteria](excel-beta.md)
checks intact. Keep the original saved answers, public conversion, reference
rules and comparison tolerances unchanged.

## Source fidelity

Separate a changed input from a changed answer. Read BIFF8 names and formula
tokens from the original workbook, independently of its formula result cache.
For workbook-level names with no definition, compare the original expression
with the counterpart that lost a field operand on conversion. Require a
matching sheet, coordinate, operator and constants. Reject unsupported tokens,
defined or ambiguous names and distinct expressions. Never derive an operand
from a saved answer or infer it from a worksheet error alone.

Use a disposable copy for an additional replay. Compare it and the unmodified
conversion separately to the original Excel cache at exactly the same
coordinates with the same judge. Report all restored inputs and outstanding
differences. Check that neither file changes. Do not use a converted cache as
an Excel answer. Verify a synthetic case with other names and positions and
negative controls before accepting a replay.

## Tilde semantics

Measure a synthetic database in desktop Excel using exact and unprefixed
criteria. Include independent records ending in one and two tildes, question
mark and asterisk, and a table containing only one of the tilde variants.
Compare escaped wildcards, ordinary names and arithmetic controls. Read cached
values directly from a separate native save after clearing the input caches.
Check the actual field comparisons separately from the literal error operands
left behind by conversion.

If current Excel and the original cache disagree, preserve both results. If
current Excel demonstrates a mismatch in the engine, isolate a failing test
before changing the narrowest supported matching rule. Exercise other criteria
consumers and an edited workbook across a save. A fixture-specific lookup, a
changed expected answer or a general change based on an ambiguous pairing
does not meet this contract.

## Paired replay at `4ac4c71c8356dc183b73018887a71d6853913aba`

[The existing public runner](../../packages/checks/run/functions-public.mjs)
converts legacy files with an external LibreOffice process. Its standard
comparison uses the original Excel answers. Neither the conversion nor the
comparison rule is changed here. The shared stream reader in
[old-workbook.ts](../../packages/checks/src/engines/old-workbook.ts)
is now exported for reuse. The other changes in that file are formatting.

Use a trusted public BIFF8 workbook and its unedited LibreOffice conversion.
Run this from the repository root with the two paths as arguments.

```sh
bun --no-env-file --no-install packages/checks/run/criteria-source.mjs "$ORIGINAL_XLS" "$CONVERTED_XLSX"
```

[The diagnostic](../../packages/checks/run/criteria-source.mjs) compares the
unmodified conversion first. A [separate reader](../../packages/checks/src/engines/named-criteria.ts)
uses BOUNDSHEET offsets and NAME records, then reads the FORMULA token
sequences at the original worksheet positions. The narrow grammar accepts a
single unbound workbook name, optional division by an integer, a comparison
and a Boolean or integer literal. For Boolean tokens the converter spells
the literal as a zero-argument function. The reader requires this spelling
on the converted side and retains the original Boolean literal on replay.

The second comparison uses the same original XLS and a temporary XLSX. The
command checks unchanged input hashes and identical reference locations and
answers. It reports every changed expression and result and removes the
temporary directory. It exits with status 1 if either run has unexplained
differences or no operands could be restored.

The [paired observation](evidence/dget-source-4ac4c71c.json) identifies both
inputs and the disposable package by SHA-256. The old workbook stores three
unbound names in order, age, glasses and size. Each standalone criterion
retains the original #NAME? result. The three corresponding DGET formulas
stay identical in both runs.

| Criteria cell | Original token bytes in hex | Decoded comparison | DGET cell | Converted result | Original Excel cache and replay |
| --- | --- | --- | --- | --- | --- |
| H47 | `43020000001d010b` | `glasses=TRUE` | B47 | #VALUE! | Scrooge |
| I47 | `43010000001e070009` | `age<7` | B48 | #VALUE! | Huey |
| J47 | `43030000001e0700061e0a000b` | `size/7=10` | B49 | #VALUE! | Donald |

The standard conversion matched 159 of 163 original answers. The separate
replay matched 162. The original Z22 tokens `1706003d6361707e7e` encode
the text `=cap~~`. It survived conversion. Both runs matched the single
literal tilde in I3 and returned Huey at B41. The original answer is #VALUE!.
No wildcard rule or saved answer was changed. The separate testRVA.xls
control had no unexplained results in 68 comparisons.

## Verification and hold

The paired diagnostic repeated byte for byte with the expected nonzero exit
status. The [synthetic tests](../../packages/checks/src/engines/named-criteria.test.ts)
use a different sheet, fields, addresses and deliberately stale dependent
caches. Both passed. Together with database records, summaries and the prior
named-field XLSX test, 21 cases passed in four files with 547 assertions.
Focused lint and formatting passed. The structural audit reported zero errors
with 1,492 entries on hold. The tests cover a separate evidence tool and
exercise existing product behavior. No new product failure is claimed.

The first Mac trial used a new synthetic worksheet with 91 uncached outputs
including an arithmetic control. Its SHA-256 is
`d58576610136741de597d0acc053475b563cfc3e1c41337d9c26915fd4a1d294`.
Excel 16.118 timed out on open with Apple event error −1712. A second private
location returned no open workbook. Excel reported zero workbooks after the
attempts. No native result was inferred. Row 41 still requires independent
evidence. The protected standard conversion remains a separate hold for
rows 47–49. FN-DGET is partial.

## FN-DGET · literal tildes in database text criteria

The subsequent Launch Services retry opened the same uncached synthetic XLSX
in Excel 16.118. The 91 displayed results included 84 database text criteria,
six formula criteria and one arithmetic control. The single-tilde record was
102 and the double-tilde record was 107. The exact criterion `=cap~~` gave
#VALUE! without record 107 and gave 107 with that record present. The
unprefixed criterion `cap~~` gave #NUM! when a longer matching string was
added. The engine selected 102 in all three exact and all three unprefixed
cases.

In the database text predicate, keep tildes literal when neither asterisk nor
question mark is present. Compare the entire string for a leading equals sign
and compare the prefix otherwise. Keep comparisons case insensitive. Leave
inequality operators and patterns containing asterisk or question mark on
their existing paths. Keep non-database criteria and search operations
unchanged. Test different input strings, shifted outcomes after edits, and
reopened XLSX caches alongside the complete observed matrix. Only DGET was
measured in this trial.

### Results at `4f69f2d6971fb134bb0f8517c89705a296c5bf46`

The [displayed Excel values](evidence/dget-display-4f69f2d6.json) came from
the 91 cells after worksheet calculation. The workbook generated before the
fix and the one regenerated after it, both without formula caches, were
byte-identical. Excel's Save and Save As commands were disabled. Closing the
synthetic workbook through the normal application and automation commands
left the window open at the end of the slot. These are display observations
only. They cannot serve as a native save and reopen receipt.

The [isolated regression](evidence/fn-dget-b4101d3b-red.json) shows an
independent pair of DGET formulas returning 11 and 11 where the double-tilde
criterion requires 29 and #VALUE!. In the Excel matrix, the first difference
was 102 in all three ranges for `=cap~~`. The wildcard and non-database
controls already passed. All 21 differences in the 91 results involved a
tilde with neither wildcard character present.

The [database predicate](../../packages/sheet/src/values/database.ts) had
routed any tilde through the wildcard matcher. Database text conditions
without asterisk or question mark now use the literal text comparison for
such values. Exact and prefix checks retain their distinct meanings. The
shared wildcard matcher and ordinary criteria code are unchanged.

The [tests](../../packages/sheet/src/file/record-tildes.test.ts) now match
all 91 displayed observations. They verify edited and reopened SDK caches,
escaped asterisks and question marks, mixed patterns and COUNTIF, SUMIF and
SEARCH controls. The focused run passed 31 tests in nine files with 619
assertions. Changed-file lint and formatting passed.

The [new comparison](evidence/dget-source-4f69f2d6.json) matches all 163
original Excel values with the three original expressions present. The
unchanged conversion matches 160. Both now agree with the original Excel
cache for B41. Rows 47–49 still fail for the unmodified conversion and the
diagnostic retains its nonzero exit. The testRVA.xls control again had
zero unexplained differences in 68 comparisons. FN-DGET remains partial.

Structural verification reported zero errors and 1,492 entries on hold.
The twelve database claims retain prior receipts and now reference the
shared source fingerprint. Only FN-DGET gained new cases.
