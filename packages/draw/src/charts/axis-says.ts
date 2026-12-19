import type { Axis, ChartSpec, Dots, Group, Line } from './chart-spec.ts'
import { blanksOf, dotAt, isPercent, missingIn, valueExtent, type Missing } from './chart-scales.ts'
import { formatOf, shown } from './formats-of-values.ts'
import { extentOf, numberScale, type Extent } from './scale.ts'

const usualRoom = 8
interface Measured { readonly name: string; readonly axis: Axis; readonly seen: Extent | undefined; readonly percent: boolean; readonly apart: boolean; readonly filled: boolean; readonly format: string | undefined }
function measuredIn(spec: ChartSpec): readonly Measured[] {
  const { plot } = spec, blanks = blanksOf(spec)
  if (plot.kind === 'pie' || plot.kind === 'rings') return []
  if (plot.kind === 'dots') {
    const spots = plot.series.flatMap((s) => s.keys.flatMap((_, i) => { const dot = dotAt(s, i, blanks); return typeof dot === 'string' ? [] : [dot] })), [one] = plot.series
    return [{ name: 'x axis', axis: plot.first.x, seen: extentOf(spots.map((d) => d.x)), format: one.x.format }, { name: 'y axis', axis: plot.first.y, seen: extentOf(spots.map((d) => d.y)), format: one.y.format }].map((m) => ({ ...m, percent: false, apart: true, filled: false }))
  }
  return (['first', 'second'] as const).flatMap((on) => {
    const axis = plot[on]?.y, groups = plot.groups.filter((g) => g.on === on)
    return axis === undefined ? [] : [{ name: on === 'first' ? 'value axis' : 'second value axis', axis, seen: valueExtent(plot, on, false, blanks), percent: isPercent(plot, on), apart: false, filled: groups.some((g) => g.kind !== 'line'), format: groups[0]?.series[0].values.format }]
  })
}
export function axisNotes(spec: ChartSpec): readonly string[] {
  return measuredIn(spec).flatMap(({ name, axis, seen, percent, apart, filled, format }) => {
    if (seen === undefined || axis.log !== undefined) return []
    const { least, most } = numberScale(axis, { extent: seen, percent, apart }, () => usualRoom), said = (v: number): string => shown(v, formatOf(axis.format, format), spec.from1904), notes: string[] = []
    const [word, at, fixed] = least > 0 ? ['starts', least, axis.least !== undefined] as const : ['ends', most, axis.most !== undefined] as const
    if (least > 0 || most < 0) notes.push(`The ${name} ${word} at ${fixed ? said(at) : `about ${said(at)}`}, not at 0, because ${fixed ? 'it was set so' : 'it is automatic and the numbers lie close together'}${filled ? `. The sizes of the marks do not compare the numbers. Set its "${least > 0 ? 'least' : 'most'}" to 0 for that` : ''}`)
    if ((axis.least !== undefined && seen.least < axis.least) || (axis.most !== undefined && seen.most > axis.most)) notes.push(`Some numbers lie outside the ${name}, which was set to ${axis.least === undefined ? '' : `start at ${said(axis.least)}`}${axis.least !== undefined && axis.most !== undefined ? ' and ' : ''}${axis.most === undefined ? '' : `end at ${said(axis.most)}`}`)
    return notes
  })
}

type Outcome = Missing | 'zero without a label'
const shownAs: Readonly<Record<Outcome, string>> = { gap: 'a gap', joined: 'a line across the gap', zero: 'zero', 'zero without a label': 'zero, without a label' }
export function missingNotes(spec: ChartSpec, list: readonly (Line | Dots)[]): readonly string[] {
  const { plot } = spec, blanks = blanksOf(spec), homes = new Map<number, Group>(plot.kind === 'axes' ? plot.groups.flatMap((g) => g.series.map((s): readonly [number, Group] => [s.number, g])) : []), blank = new Map<Outcome, number>(), failed = new Map<Outcome, number>()
  for (const s of list) for (const v of ('keys' in s ? s.y : s.values).values) {
    if (typeof v === 'number') continue
    const home = homes.get(s.number), kind = home?.kind ?? (plot.kind === 'dots' ? 'line' : 'column'), isError = typeof v === 'string' && !blanks.errorsToo, as = missingIn(kind, home !== undefined && home.stack !== 'none', isError, blanks), outcome = isError && as === 'zero' && kind !== 'column' && kind !== 'bar' ? 'zero without a label' : as, counts = typeof v === 'string' ? failed : blank
    counts.set(outcome, (counts.get(outcome) ?? 0) + 1)
  }
  return [
    ...[...blank].map(([as, n]) => `${n} ${n === 1 ? 'number is' : 'numbers are'} missing, and shown as ${shownAs[as]}`),
    ...[...failed].map(([as, n]) => `${n} ${n === 1 ? 'value is an error' : 'values are errors'}, shown as ${shownAs[as]}`),
  ]
}
