# OOXML quirks

What Office files leave unsaid, and what we got wrong because of it. Read this before you change how a chart, a shape or text is drawn. [ooxml.md](ooxml.md) is the research on the format as a whole.

Each entry has the same five lines, so that a page can later be split off by area.

- **Spec** is ISO/IEC 29500-1, the same text as ECMA-376 Part 1, with the section. "Silent" means that we looked and found nothing.
- **PowerPoint** is what we measured, with the version. It is not a rule of the standard and can change.
- **We assumed** is our mistake.
- **Now** is what the code does.
- **Proof** is the test that fails if the mistake comes back.

To add an entry, copy the last one, give it a short heading in the right area, and add it in the same pull request as the fix. Use invented data.

## Axes

### Display units also scale the data labels

`c:valAx/c:dispUnits`

- **Spec:** §21.2.2.45 sets the scaling of the display units for the value axis. Silent on data labels.
- **PowerPoint:** Mac 16.118.1 divides the data labels by the same unit. An axis in thousands shows 90, and a value of 96,000 is labelled 96.
- **We assumed:** the unit concerns the axis only, so the label said 96,000.
- **Now:** a label uses the unit of the axis that its series belongs to.
- **Proof:** `packages/checks/src/charts/display-values.test.ts`, [#39](https://github.com/levanify/agent-office-sdk/issues/39)

## Error bars

### Error bars can run along the x axis

`c:ser/c:errBars/c:errDir`

- **Spec:** §21.2.2.57 sets the direction of the error bars, `x` or `y` (§21.2.3.13). A scatter series can hold one of each.
- **PowerPoint:** Mac 16.118.1 draws both, each with its own values and look.
- **We assumed:** error bars are always vertical. `x` was treated as not supported and left out with a warning.
- **Now:** horizontal bars in scatter charts are drawn. Standard error and standard deviation are still left out in both directions.
- **Proof:** `packages/checks/src/charts/scatter-ranges.test.ts`, [#49](https://github.com/levanify/agent-office-sdk/issues/49)

## Chart labels, axes and series

### Labels on clipped bars

`c:dLblPos`

- **Spec** §21.2.2.48 places labels inside the base or end of a bar. Clipping is unspecified.
- **PowerPoint** Mac 16.118.1 keeps the label even if the entire segment falls outside the axis.
- **We assumed** A segment with no visible area could drop its label.
- **Now** Keep labels at the base and end of a stack and respect each point’s position before using the series setting.
- **Proof** `packages/checks/src/charts/range-endpoint.test.ts`, [#40](https://github.com/levanify/agent-office-sdk/issues/40)

### Calendar steps across leap years

`c:dateAx / c:majorTimeUnit`

- **Spec** §21.2.2.103 gives the major interval in the specified time unit.
- **PowerPoint** Mac 16.118.1 steps through the calendar even on a daily axis.
- **We assumed** A month was 30 days and a year was 365 days.
- **Now** Step by whole months from the original date, clipping to the last day of shorter months. Half a year counts as six months. Fractional months retain the approximate day conversion.
- **Proof** `packages/checks/src/charts/calendar-major.test.ts`, [#43](https://github.com/levanify/agent-office-sdk/issues/43)

### Category names on a visible axis

`c:cat / c:axId`

- **Spec** §21.2.2.24 associates the category names with a series and §21.2.2.9 links each group to its axes.
- **PowerPoint** Mac 16.118.1 shows the names on the visible axis even if a hidden axis comes first.
- **We assumed** The first list of names in the file supplied the categories.
- **Now** Prefer categories belonging to visible axes.
- **Proof** `packages/checks/src/charts/visible-categories.test.ts`, [#44](https://github.com/levanify/agent-office-sdk/issues/44)
