import { areaStack, incomplete } from './area-blanks.ts'
import { isStock } from './chart-spec.ts'
import type { Axis, ChartSpec, Dots, Group, Line } from './chart-spec.ts'
import { blanksOf, dotAt, missingIn, valueExtent, valueScaleOf, zeroBase, type Missing } from './chart-scales.ts'
import { formatOf, shown } from './formats-of-values.ts'
import { stockNotes } from './stock.ts'
import { extentOf, numberScale, type Extent } from './scale.ts'

const usualRoom = 8
interface Measured {
  readonly name: string
  readonly axis: Axis
  readonly seen: Extent | undefined
  readonly ends?: readonly number[]
  readonly percent: boolean
  readonly apart: boolean
  readonly filled: boolean
  readonly format: string | undefined
}
function measuredIn(spec: ChartSpec): readonly Measured[] {
  const { plot } = spec,
    blanks = blanksOf(spec)
  if (plot.kind === 'pie' || plot.kind === 'rings' || plot.kind === 'blocks') return []
  if (plot.kind === 'dots') {
    const spots = plot.series.flatMap((s) =>
        s.keys.flatMap((_, i) => {
          const dot = dotAt(s, i, blanks)
          return typeof dot === 'string' ? [] : [dot]
        }),
      ),
      [one] = plot.series
    return [
      { name: 'x axis', axis: plot.first.x, seen: extentOf(spots.map((d) => d.x)), format: one.x.format },
      { name: 'y axis', axis: plot.first.y, seen: extentOf(spots.map((d) => d.y)), format: one.y.format },
    ].map((m) => ({ ...m, percent: false, apart: true, filled: false }))
  }
  return (['first', 'second'] as const).flatMap((on) => {
    const { axis, ends, from, covers, percent, format } = valueScaleOf(plot, on),
      groups = plot.groups.filter((g) => covers === 'both' || g.on === on)
    return plot[on] === undefined || from !== on
      ? []
      : [
          {
            name: on === 'first' ? 'value axis' : 'second value axis',
            axis,
            seen: valueExtent(plot, covers, false, blanks),
            ends,
            percent,
            apart: false,
            filled: groups.some((g) => g.kind !== 'line' && !isStock(g.kind)),
            format,
          },
        ]
  })
}
function outside({ name, axis, seen, format }: Measured, from1904: boolean): readonly string[] {
  const said = (v: number): string => shown(v / (axis.unit?.size ?? 1), formatOf(axis.format, format), from1904),
    { least, most } = axis
  if (seen === undefined || !((least !== undefined && seen.least < least) || (most !== undefined && seen.most > most)))
    return []
  return [
    `Some numbers lie outside the ${name}, which was set to ${least === undefined ? '' : `start at ${said(least)}`}${least !== undefined && most !== undefined ? ' and ' : ''}${most === undefined ? '' : `end at ${said(most)}`}`,
  ]
}
export function axisReply(before: ChartSpec, now: ChartSpec): readonly string[] {
  const was = measuredIn(before)
  return measuredIn(now).flatMap((m) => {
    const { name, axis, seen } = m,
      old = was.find((o) => o.name === name),
      held = old?.seen === undefined || seen === undefined || axis.log !== undefined ? undefined : old.axis
    const below =
        held?.least === 0 && axis.least === undefined && (old?.seen?.least ?? -1) >= 0 && (seen?.least ?? 0) < 0,
      above = held?.most === 0 && axis.most === undefined && (old?.seen?.most ?? 1) <= 0 && (seen?.most ?? 0) > 0
    return [
      ...(below || above
        ? [
            `The ${name} ${below ? 'starts' : 'ends'} automatically now, and no longer at 0, because a number ${below ? 'below' : 'above'} 0 came in`,
          ]
        : []),
      ...outside(m, now.from1904),
    ]
  })
}
export function axisNotes(spec: ChartSpec): readonly string[] {
  return measuredIn(spec).flatMap((measured) => {
    const { name, axis, seen, ends = [], percent, apart, filled, format } = measured
    if (seen === undefined || axis.log !== undefined) return []
    const extent = extentOf([...ends, seen.least, seen.most]),
      { least, most } = numberScale(axis, { extent, percent, apart }, () => usualRoom),
      said = (v: number): string => shown(v / (axis.unit?.size ?? 1), formatOf(axis.format, format), spec.from1904),
      notes: string[] = []
    const [word, at, fixed] =
      least > 0
        ? (['starts', least, axis.least !== undefined] as const)
        : (['ends', most, axis.most !== undefined] as const)
    if (least > 0 || most < 0)
      notes.push(
        `The ${name} ${word} at ${fixed ? said(at) : `about ${said(at)}`}, not at 0, because ${fixed ? 'it was set so' : 'it is automatic and the numbers lie close together'}${filled ? `. The sizes of the marks do not compare the numbers. Set its "${least > 0 ? 'least' : 'most'}" to 0 for that` : ''}`,
      )
    return [...notes, ...outside(measured, spec.from1904)]
  })
}

type Outcome = Missing | 'zero without a label'
const shownAs: Readonly<Record<Outcome, string>> = {
  gap: 'a gap',
  joined: 'a line across the gap',
  zero: 'zero',
  'zero without a label': 'zero, without a label',
}
export function missingNotes(spec: ChartSpec, list: readonly (Line | Dots)[]): readonly string[] {
  const { plot } = spec,
    blanks = blanksOf(spec),
    homes = new Map<number, Group>(
      plot.kind === 'axes'
        ? plot.groups.flatMap((g) => g.series.map((s): readonly [number, Group] => [s.number, g]))
        : [],
    ),
    blank = new Map<Outcome, number>(),
    failed = new Map<Outcome, number>()
  const gaps = new Map<Group, Set<number>>(),
    areas = new Set<Group>(),
    areaNotes: string[] = []
  if (plot.kind === 'axes')
    for (const group of plot.groups) {
      if (isStock(group.kind)) {
        areas.add(group)
        areaNotes.push(...stockNotes(spec, group))
        continue
      }
      const stack = areaStack(group, blanks.area)
      if (stack === undefined && group.stack !== 'percent') continue
      const rows = new Set<number>()
      let estimated = 0,
        skipped = 0
      for (let row = 0; row < plot.rows.keys.length; row++) {
        if (stack !== undefined && incomplete(stack, row)) {
          skipped++
          continue
        }
        if (zeroBase(stack ?? group, row)) rows.add(row)
        else if (stack !== undefined && incomplete(group, row)) estimated++
      }
      if (stack !== undefined) {
        areas.add(group)
        if (estimated > 0) areaNotes.push(`${estimated} categories use interpolated values. The source is unchanged`)
        if (skipped > 0) areaNotes.push(`${skipped} incomplete categories leave gaps in the whole stack`)
        if (estimated + skipped > 0) areaNotes.push('Office may show empty cells as zero when drawing this chart')
      }
      if (rows.size > 0) gaps.set(group, rows)
    }
  for (const s of list)
    for (const [i, v] of ('keys' in s ? s.y : s.values).values.entries()) {
      if (typeof v === 'number') continue
      const home = homes.get(s.number)
      if (home !== undefined && (areas.has(home) || gaps.get(home)?.has(i) === true)) continue
      const kind = home?.kind ?? (plot.kind === 'dots' ? 'line' : 'column'),
        isError = typeof v === 'string' && !blanks.errorsToo,
        as = missingIn(
          kind,
          home !== undefined && home.stack !== 'none',
          isError,
          blanks,
          'keys' in s ? undefined : s.lineBlanks,
        ),
        outcome = isError && as === 'zero' && kind !== 'column' && kind !== 'bar' ? 'zero without a label' : as,
        counts = typeof v === 'string' ? failed : blank
      counts.set(outcome, (counts.get(outcome) ?? 0) + 1)
    }
  return [
    ...areaNotes,
    ...(list.some((s) => 'lineBlanks' in s && s.lineBlanks !== undefined)
      ? [`Office uses the chart setting for missing values · ${spec.blanks}`]
      : []),
    ...[...gaps.values()].map(
      (rows) =>
        `A zero base makes percentages undefined at ${rows.size} ${rows.size === 1 ? 'category' : 'categories'}. The chart leaves a gap`,
    ),
    ...[...blank].map(
      ([as, n]) => `${n} ${n === 1 ? 'number is' : 'numbers are'} missing, and shown as ${shownAs[as]}`,
    ),
    ...[...failed].map(
      ([as, n]) => `${n} ${n === 1 ? 'value is an error' : 'values are errors'}, shown as ${shownAs[as]}`,
    ),
  ]
}
