import { errorExtent } from './series-analysis.ts'
import { areaBlanks, areaStack, incomplete, type AreaBlanks } from './area-blanks.ts'
import { calendarOf } from '../locale/number-format.ts'
import { child } from '@office/ooxml'
import { valueOf } from './assembled.ts'
import { uris } from './chart-rules.data.ts'
import { isStock } from './chart-spec.ts'
import type { Axes, Axis, ChartSpec, Data, Dots, Group, LineBlanks, Plot } from './chart-spec.ts'
import { extensionIn } from './extensions.ts'
import { bounded, extentOf, type Extent } from './scale.ts'

export function percentageBase(plot: Plot): { readonly target: number | undefined } | undefined {
  if (plot.kind !== 'axes' || plot.groups.length !== 1) return undefined
  const [group] = plot.groups,
    { format, unit } = plot.first.y
  if (group.stack !== 'stacked' || group.kind === 'line' || group.on !== 'first') return undefined
  return { target: format?.linked === false && /^0(?:\.0+)?%$/.test(format.code) ? unit?.size : undefined }
}

export const barSpacing = (group: Group): { readonly gap: number; readonly overlap: number } => ({
  gap: group.gap ?? 150,
  overlap: group.overlap ?? 0,
})
export interface Stacked {
  readonly from: number
  readonly to: number
}
export const numberAt = (data: Data | undefined, i: number): number | undefined => {
  const v = data?.values[i]
  return typeof v === 'number' ? v : undefined
}
export interface Blanks {
  readonly area?: AreaBlanks
  readonly shown: ChartSpec['blanks']
  readonly errorsToo: boolean
}
export type Missing = 'gap' | 'joined' | 'zero'
export function blanksOf({ blanks, keptInside }: ChartSpec): Blanks {
  const asBlank = valueOf(
    child(extensionIn(keptInside, uris.gaps), 'c16r3:dataDisplayOptions16'),
    'c16r3:dispNaAsBlank',
  )
  return { area: areaBlanks(keptInside), shown: blanks, errorsToo: asBlank === '1' }
}
export const isError = (data: Data | undefined, i: number, { errorsToo }: Blanks): boolean =>
  typeof data?.values[i] === 'string' && !errorsToo
export function missingIn(
  kind: Group['kind'],
  stacked: boolean,
  failed: boolean,
  { shown }: Blanks,
  line?: LineBlanks,
): Missing {
  if (kind === 'column' || kind === 'bar') return shown === 'zero' && (stacked || !failed) ? 'zero' : 'gap'
  if (isStock(kind)) return 'gap'
  if (stacked) return 'zero'
  if (kind === 'filled_radar') return 'zero'
  if (kind === 'area') return shown === 'gap' ? 'gap' : 'zero'
  return failed ? 'joined' : (line ?? shown)
}
export interface Dot {
  readonly x: number
  readonly y: number
}
export function dotAt(s: Dots, row: number, blanks: Blanks): Dot | 'gap' | 'joined' {
  if (s.withoutValues === true) return 'gap'
  const x = numberAt(s.x, row) ?? (s.x.values.some((v) => typeof v === 'number') ? undefined : row + 1),
    y = numberAt(s.y, row),
    missing = missingIn('line', false, isError(s.y, row, blanks), blanks)
  if (y === undefined && missing !== 'zero') return missing
  return x === undefined ? 'gap' : { x, y: y ?? 0 }
}
export function zeroBase(group: Group, row: number): boolean {
  if (group.stack !== 'percent') return false
  let observed = false
  for (const series of group.series) {
    const n = numberAt(series.values, row)
    if (n === undefined) continue
    if (n !== 0) return false
    observed = true
  }
  return observed
}
function missingRange(group: Group, row: number): boolean {
  return (
    numberAt(group.series.at(-3)?.values, row) === undefined || numberAt(group.series.at(-2)?.values, row) === undefined
  )
}

export function stackOf(
  original: Group,
  count: number,
  blanks: Blanks,
): ReadonlyMap<number, readonly (Stacked | 'gap' | 'joined')[]> {
  const stack = areaStack(original, blanks.area),
    group = stack ?? original
  const bars = group.kind === 'column' || group.kind === 'bar',
    out = new Map<number, (Stacked | 'gap' | 'joined')[]>(group.series.map((s) => [s.number, []]))
  for (let i = 0; i < count; i++) {
    if (
      (stack !== undefined && incomplete(stack, i)) ||
      (isStock(group.kind) && missingRange(group, i)) ||
      zeroBase(group, i)
    ) {
      for (const points of out.values()) points.push('gap')
      continue
    }
    const most =
        group.stack === 'percent'
          ? group.series.reduce((top, s) => Math.max(top, Math.abs(numberAt(s.values, i) ?? 0)), 0)
          : 1,
      unit = most === 0 ? 1 : most
    const whole =
      group.stack === 'percent'
        ? group.series.reduce((sum, s) => sum + Math.abs(numberAt(s.values, i) ?? 0) / unit, 0)
        : 1
    let up = 0,
      down = 0
    for (const s of group.series) {
      if (s.withoutValues === true) {
        out.get(s.number)?.push('gap')
        continue
      }
      const given = numberAt(s.values, i),
        missing = missingIn(group.kind, group.stack !== 'none', isError(s.values, i, blanks), blanks, s.lineBlanks),
        v = (given ?? 0) / unit / (whole === 0 ? 1 : whole),
        below = bars && v < 0,
        from = group.stack === 'none' ? 0 : below ? down : up,
        to = bounded(from + v)
      if (group.stack !== 'none') {
        if (below) down = to
        else up = to
      }
      out.get(s.number)?.push(given === undefined && missing !== 'zero' ? missing : { from, to })
    }
  }
  return out
}
type AxesPlot = Extract<Plot, { readonly kind: 'axes' }>
export interface ValueScale {
  readonly axis: Axis
  readonly ends: readonly number[]
  readonly from: 'first' | 'second'
  readonly covers: 'first' | 'second' | 'both'
  readonly percent: boolean
  readonly format: string | undefined
}
export function valueScaleOf(plot: AxesPlot, on: 'first' | 'second'): ValueScale {
  const { first, second } = plot,
    isShared = second !== undefined && (first.y.deleted === true || second.y.deleted === true),
    from = !isShared ? on : first.y.deleted === true && second.y.deleted !== true ? 'second' : 'first',
    own = (on === 'second' ? second : first)?.y ?? first.y,
    remaining = (from === 'second' ? second : first)?.y ?? first.y
  return {
    axis: own.backwards === remaining.backwards ? remaining : { ...remaining, backwards: own.backwards },
    ends: isShared && from === 'second' ? [first.y.least, first.y.most].filter((v) => v !== undefined) : [],
    from,
    covers: isShared ? 'both' : on,
    percent: isPercent(plot, from),
    format: plot.groups.find((g) => g.on === from)?.series[0].values.format,
  }
}
export function valueExtent(
  plot: Extract<Plot, { readonly kind: 'axes' }>,
  on: 'first' | 'second' | 'both',
  log: boolean,
  blanks: Blanks,
  ends: readonly number[] = [],
): Extent | undefined {
  const count = plot.rows.keys.length,
    seen: number[] = [...ends]
  if (on !== 'second' && plot.sharedPoints !== undefined) {
    const { series, coordinate } = plot.sharedPoints
    for (const s of series) {
      for (const i of s.keys.keys()) {
        const point = dotAt(s, i, blanks)
        if (typeof point !== 'string') seen.push(point[coordinate])
      }
      if (coordinate === 'y') for (const end of errorExtent(s.kept, s.y.values)) seen.push(end)
    }
  }
  for (const g of plot.groups) {
    if (on !== 'both' && g.on !== on) continue
    for (const series of g.series) for (const end of errorExtent(series.kept, series.values.values)) seen.push(end)
    for (const list of stackOf(g, count, blanks).values())
      for (const s of list) if (typeof s !== 'string') seen.push(s.to)
  }
  return extentOf(log ? seen.filter((v) => v > 0) : seen)
}
export const isPercent = (plot: Extract<Plot, { readonly kind: 'axes' }>, on: 'first' | 'second'): boolean =>
  plot.groups.find((g) => g.on === on)?.stack === 'percent'

export interface Categories {
  readonly count: number
  readonly centre: (i: number) => number
  readonly slot: number
  readonly ticks: readonly { readonly at: number; readonly row: number; readonly serial: number | undefined }[]
  readonly edge: (row: number) => number
  readonly order: readonly number[]
}
type Step = 'days' | 'months' | 'years'
const inSteps = (serial: number, step: Step, from1904: boolean): number => {
  if (step === 'days') return Math.floor(serial)
  const { year, month } = calendarOf(serial, from1904)
  return step === 'years' ? year : year * 12 + month - 1
}
const lastDay = 2_958_465,
  asDay = (v: number | string | null): number | undefined =>
    typeof v === 'number' && v >= 0 && v <= lastDay ? v : undefined,
  within = (v: number): number => Math.min(lastDay, Math.max(0, v))
const serialAt = (n: number, step: Step, from1904: boolean): number => {
  if (step === 'days') return n
  const year = step === 'years' ? n : Math.floor(n / 12),
    month = step === 'years' ? 1 : (n % 12) + 1,
    y = month > 2 ? year : year - 1,
    m = month > 2 ? month - 3 : month + 9
  return (
    365 * y +
    Math.floor(y / 4) -
    Math.floor(y / 100) +
    Math.floor(y / 400) +
    Math.floor((153 * m + 2) / 5) -
    693_899 -
    (from1904 ? 1_462 : 0)
  )
}
const stepIn = (axis: Axis, name: string): Step | undefined => {
  const word = axis.kept.find((e) => e.name === name)?.attributes['val']
  return word === 'days' || word === 'months' || word === 'years' ? word : undefined
}
function usualStep(days: readonly number[], from1904: boolean): Step {
  const sorted = [...new Set(days)].sort((a, b) => a - b),
    least = sorted.slice(1).reduce((gap, v, i) => Math.min(gap, v - (sorted[i] ?? v)), Infinity)
  return least >= 365 &&
    sorted.every((d) => calendarOf(d, from1904).month === calendarOf(sorted[0] ?? d, from1904).month)
    ? 'years'
    : least >= 28
      ? 'months'
      : 'days'
}
export function majorTimeUnit(axis: Axis, spec: ChartSpec): Step | undefined {
  const unit = stepIn(axis, 'c:majorTimeUnit') ?? stepIn(axis, 'c:baseTimeUnit')
  if (unit !== undefined) return unit
  const labels = spec.plot.kind === 'axes' ? spec.plot.rows.labels.levels[0] : undefined,
    days = (labels ?? []).map(asDay).filter((day) => day !== undefined)
  return days.length === 0 ? undefined : usualStep(days, spec.from1904)
}
const jumps: Readonly<Record<Step, readonly number[]>> = {
  days: [1, 2, 7, 14, 28, 56, 91, 182, 364, 728, 1_820],
  months: [1, 2, 3, 6, 12, 24, 60, 120],
  years: [1, 2, 5, 10, 20, 50, 100],
}

const mostDays = 2_000
function calendarTicks(first: number, last: number, months: number, from1904: boolean): number[] {
  const start = inSteps(first, 'months', from1904)
  const end = inSteps(last, 'months', from1904)
  const every = Math.max(months, Math.ceil((end - start) / mostDays / months) * months)
  const day = calendarOf(first, from1904).day
  const ticks = [first]
  for (let m = start + every; m <= end; m += every) {
    const next = serialAt(m, 'months', from1904)
    const following = serialAt(m + 1, 'months', from1904)
    const serial = Math.min(next + day - 1, following - 1)
    if (serial <= last) ticks.push(serial)
  }
  return ticks
}
export function categoriesOf(spec: ChartSpec, axes: Axes, count: number, most: number): Categories {
  const { x, y } = axes,
    labels = spec.plot.kind === 'dots' ? undefined : spec.plot.rows.labels,
    serials = (labels?.levels[0] ?? []).map(asDay),
    flip = (at: number): number => (x.backwards ? 1 - at : at)
  if (x.kind === 'dates' && labels?.kind === 'numbers' && serials.some((s) => s !== undefined)) {
    const days = serials.filter((s) => s !== undefined),
      major = stepIn(x, 'c:majorTimeUnit'),
      step = stepIn(x, 'c:baseTimeUnit') ?? (major === 'days' ? major : usualStep(days, spec.from1904)),
      units = serials.map((s) => (s === undefined ? undefined : inSteps(s, step, spec.from1904))),
      seen = extentOf(units.filter((u) => u !== undefined)) ?? { least: 0, most: 0 },
      rowOf = new Map<number, number>()
    for (const [row, u] of units.entries()) if (u !== undefined && !rowOf.has(u)) rowOf.set(u, row)
    const least = x.least === undefined ? seen.least : inSteps(within(x.least), step, spec.from1904),
      last = Math.max(least, x.most === undefined ? seen.most : inSteps(within(x.most), step, spec.from1904)),
      span = last - least + (y.between ? 1 : last === least ? 1 : 0),
      place = (u: number): number => flip((u - least + (y.between ? 0.5 : 0)) / span)
    const months =
        step === 'days' && x.every !== undefined && (major === 'years' || major === 'months')
          ? x.every * (major === 'years' ? 12 : 1)
          : undefined,
      asked =
        x.every === undefined
          ? undefined
          : x.every *
            (months !== undefined ? (major === 'years' ? 365 : 30) : major === 'years' && step === 'months' ? 12 : 1),
      every = Math.ceil(
        Math.max(1, span / mostDays, asked ?? jumps[step].find((j) => span / j <= most) ?? span / Math.max(1, most)),
      )
    const stops =
      months !== undefined && Number.isInteger(months) && months > 0
        ? calendarTicks(least, last, months, spec.from1904)
        : Array.from({ length: Math.floor((last - least) / every) + 1 }, (_, i) => least + i * every)
    const ticks = stops.map((u) => {
      const row = rowOf.get(u) ?? -1
      return { at: place(u), row, serial: serials[row] ?? serialAt(u, step, spec.from1904) }
    })
    return {
      count,
      slot: 1 / span,
      ticks,
      centre: (i) => {
        const u = units[i]
        return u === undefined ? Number.NaN : place(u)
      },
      edge: (row) => flip(row / Math.max(1, ticks.length)),
      order: [...units.keys()].filter((i) => units[i] !== undefined).sort((a, b) => (units[a] ?? 0) - (units[b] ?? 0)),
    }
  }
  const spans = y.between ? Math.max(1, count) : Math.max(1, count - 1),
    centre = (i: number): number => flip(count === 1 && !y.between ? 0.5 : (i + (y.between ? 0.5 : 0)) / spans)
  return {
    count,
    slot: 1 / spans,
    centre,
    ticks: Array.from({ length: count }, (_, i) => ({ at: centre(i), row: i, serial: undefined })),
    edge: (row) => flip(row / spans),
    order: Array.from({ length: count }, (_, i) => i),
  }
}
export const unitNames: ReadonlyMap<string, string> = new Map([
  ['hundreds', 'Hundreds'],
  ['thousands', 'Thousands'],
  ['tenThousands', '×10,000'],
  ['hundredThousands', '×100,000'],
  ['millions', 'Millions'],
  ['tenMillions', '×10,000,000'],
  ['hundredMillions', '×100,000,000'],
  ['billions', 'Billions'],
  ['trillions', 'Trillions'],
])
export const keptNumber = (axis: Axis, name: string): number | undefined => {
  const n = Number(axis.kept.find((k) => k.name === name)?.attributes['val'] ?? 'x')
  return Number.isFinite(n) ? n : undefined
}
