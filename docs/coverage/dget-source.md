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
