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

## Data labels

### A moved label can keep a line to its point

`c:dLbls/c:extLst/c:ext/c15:showLeaderLines`

- **Spec:** `c:showLeaderLines` (§21.2.2.183) and `c:leaderLines` (§21.2.2.92). Office 2013 added `c15:showLeaderLines` and `c15:leaderLines` as an extension ([MS-ODRAWXML] §2.6.1.23 and §2.6.1.18). Silent on the path of the line.
- **PowerPoint:** Mac 16.118.1 draws a line with one short bend at the side of the label.
- **We assumed:** nothing. We never read these settings for line and scatter charts, so the line was missing.
- **Now:** line and scatter charts draw it when the file asks for it. A rotated label gets a warning instead.
- **Proof:** `packages/checks/src/charts/event-leaders.test.ts`, [#47](https://github.com/levanify/agent-office-sdk/issues/47)
