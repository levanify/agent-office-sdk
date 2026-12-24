import { refuse, type Refusal } from '@office/core'
import { formatNumber } from '../locale/number-format.ts'
import { formatAt } from './formats-of-values.ts'
import { linesOf } from './chart.ts'
import { arrowValues, growthFrom } from './growth-arrow.ts'
import type { ChartSpec, Data, Finance, Straight, Value } from './chart-spec.ts'
import { dialStart, gaugeValues } from './gauge-values.ts'
import { largest } from './largest.ts'

export type OwnFinance = Extract<Finance, { readonly kind: 'bridge' | 'football_field' | 'gauge' }>
export const ownFinance = (finance: Finance | undefined): OwnFinance | undefined =>
  finance?.kind === 'bridge' || finance?.kind === 'football_field' || finance?.kind === 'gauge' ? finance : undefined
export function givenTo(
  finance: Finance | undefined,
): readonly { readonly name: string; readonly data: Data }[] | undefined {
  switch (finance?.kind) {
    case 'bridge':
      return [{ name: 'Step', data: finance.steps }]
    case 'football_field':
      return [
        { name: 'Low', data: finance.low },
        ...(finance.middle === undefined ? [] : [{ name: 'Middle', data: finance.middle }]),
        { name: 'High', data: finance.high },
      ]
    case 'gauge':
      return [{ name: 'Value', data: finance.dial }]
    case 'stacked_totals':
    case 'growth':
    case undefined:
      return undefined
  }
}

const at = (data: Data | undefined, i: number): number | undefined => {
  const v = data?.values[i]
  return typeof v === 'number' ? v : undefined
}
const broken = (v: Value | undefined): boolean => typeof v === 'string' && v.startsWith('#')
export type BridgePart = keyof Extract<Finance, { readonly kind: 'bridge' }>['parts']
export const bridgeConnectors = ({ parts }: Extract<Finance, { readonly kind: 'bridge' }>): readonly number[] => [
  parts.joinA,
  parts.joinB,
  parts.joinC,
]
type Opening = { readonly level: number; readonly anchor?: number } | 'missing' | 'blocked'
export interface BridgeValues {
  readonly opening: Opening
  readonly parts: Readonly<Record<BridgePart, readonly Value[]>>
  readonly texts: readonly (string | null)[]
  readonly misses: readonly { readonly row: number; readonly says: number; readonly adds: number }[]
}

function openingLevel(steps: Data, totals: ReadonlySet<number>): Opening {
  if (!totals.has(0) || steps.values[0] !== null) return { level: 0 }
  let change = 0
  for (let row = 1; row < steps.values.length; row++) {
    const value = steps.values[row]
    if (typeof value === 'string') return 'blocked'
    if (typeof value !== 'number') continue
    if (totals.has(row)) return Number.isFinite(value - change) ? { level: value - change, anchor: row } : 'blocked'
    change += value
  }
  return 'missing'
}

export function bridgeValues(steps: Data, totals: ReadonlySet<number>): BridgeValues {
  const count = steps.values.length,
    blank = (): Value[] => Array.from({ length: count }, (): Value => null)
  const parts = {
    base: blank(),
    up: blank(),
    down: blank(),
    total: blank(),
    upBelow: blank(),
    downBelow: blank(),
    joinA: blank(),
    joinB: blank(),
    joinC: blank(),
    top: blank(),
  }
  const misses: { readonly row: number; readonly says: number; readonly adds: number }[] = [],
    format = (row: number): string => formatAt(steps, row) ?? '#,##0'
  const opening = openingLevel(steps, totals)
  let level = typeof opening === 'string' ? undefined : opening.level
  const texts = steps.values.map((_, i): string | null => {
    const step = at(steps, i),
      isTotal = totals.has(i),
      from = isTotal ? 0 : level,
      to: number | undefined =
        typeof steps.values[i] === 'string'
          ? undefined
          : isTotal && step !== undefined
            ? step
            : level === undefined
              ? undefined
              : level + (step ?? 0)
    if (
      isTotal &&
      i > 0 &&
      step !== undefined &&
      level !== undefined &&
      Math.abs(step - level) > 1e-6 * Math.max(1, Math.abs(step), Math.abs(level))
    )
      misses.push({ row: i, says: step, adds: level })
    level = to
    if (to === undefined || from === undefined) return null
    parts.top[i] = Math.max(from, to)
    const join = i % 3 === 0 ? parts.joinA : i % 3 === 1 ? parts.joinB : parts.joinC
    if (i + 1 < count) {
      join[i] = to
      join[i + 1] = to
    }
    if (isTotal) {
      parts.total[i] = to
      return formatNumber(to, format(i)).text
    }
    if (step === undefined) return null
    const low = Math.min(from, to),
      high = Math.max(from, to),
      grows = to >= from
    if (low >= 0) {
      parts.base[i] = low
      ;(grows ? parts.up : parts.down)[i] = high - low
    } else if (high <= 0) {
      parts.base[i] = high
      ;(grows ? parts.upBelow : parts.downBelow)[i] = low - high
    } else {
      ;(grows ? parts.up : parts.down)[i] = high
      ;(grows ? parts.upBelow : parts.downBelow)[i] = low
    }
    return formatNumber(step, format(i)).text
  })
  return { opening, parts, texts, misses }
}

export interface FieldValues {
  readonly base: readonly Value[]
  readonly lower: readonly Value[]
  readonly upper: readonly Value[]
  readonly tail: readonly Value[]
  readonly lowTexts: readonly (string | null)[]
  readonly texts: readonly (string | null)[]
}
export function fieldValues(low: Data, high: Data, middle: Data | undefined): FieldValues | Refusal<'invalid'> {
  const rows = low.values.map((_, i) => ({ low: at(low, i), high: at(high, i), middle: at(middle, i) })),
    most = largest(rows.map((r) => r.high ?? 0)),
    format = (data: Data, row: number): string => formatAt(data, row) ?? high.format ?? low.format ?? '#,##0'
  for (const r of rows) {
    if (r.low === undefined || r.high === undefined) continue
    if (r.low < 0) return refuse('invalid', 'A football field starts at zero, so a low value cannot be below it')
    if (r.low > r.high || (r.middle !== undefined && (r.middle < r.low || r.middle > r.high)))
      return refuse('invalid', 'In each row, the low value comes first, then the middle one, then the high one')
  }
  const of = (
    read: (r: { readonly low: number; readonly high: number; readonly middle: number | undefined }) => Value,
  ): readonly Value[] =>
    rows.map((r) =>
      r.low === undefined || r.high === undefined ? null : read({ low: r.low, high: r.high, middle: r.middle }),
    )
  return {
    base: of((r) => r.low),
    lower: of((r) => (r.middle ?? r.high) - r.low),
    upper: of((r) => (r.middle === undefined ? null : r.high - r.middle)),
    tail: of(() => most * 0.15),
    lowTexts: rows.map((r, i) =>
      r.low === undefined || r.high === undefined ? null : formatNumber(r.low, format(low, i)).text,
    ),
    texts: rows.map((r, i) =>
      r.low === undefined || r.high === undefined ? null : formatNumber(r.high, format(high, i)).text,
    ),
  }
}
export function totalValues(lines: readonly Data[], count: number): readonly Value[] {
  return Array.from({ length: count }, (_, i) => {
    const all = lines.map((d) => at(d, i)).filter((v) => v !== undefined)
    return all.length === 0 || lines.some((d) => broken(d.values[i]))
      ? null
      : Number(all.reduce((sum, v) => sum + v, 0).toPrecision(15))
  })
}

export function straightValue(values: readonly Value[]): number | undefined {
  const all = values.filter((v) => typeof v === 'number')
  return all.length === 0 || values.some(broken)
    ? undefined
    : Number((all.reduce((sum, v) => sum + v, 0) / all.length).toPrecision(15))
}
const close = (a: Value | undefined, b: Value | undefined): boolean =>
  typeof a === 'number' && typeof b === 'number'
    ? Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b))
    : (a ?? null) === (b ?? null) || ((a ?? 0) === 0 && (b ?? 0) === 0)
const equal = (a: readonly Value[], b: readonly Value[]): boolean =>
  (a.length > b.length ? a : b).every((_, i) => close(a[i], b[i]))
export const stackedLines = (spec: Pick<ChartSpec, 'plot'>): readonly Data[] =>
  spec.plot.kind === 'axes'
    ? spec.plot.groups
        .filter((g) => g.stack === 'stacked' && g.kind !== 'line')
        .flatMap((g) => g.series.map((s) => s.values))
    : []
export const straightHolds = (spec: ChartSpec, straight: Straight): boolean => {
  const lines = linesOf(spec),
    own = lines.find((l) => l.number === straight.series)?.values.values,
    of = lines.find((l) => l.number === straight.averageOf)?.values.values,
    level = straight.averageOf === undefined ? own?.[0] : of === undefined ? undefined : straightValue(of)
  if (own !== undefined && of !== undefined && level === undefined) return own.every((v) => v === null)
  return own !== undefined && typeof level === 'number' && own.every((v) => close(v, level))
}
export function financeHolds(spec: ChartSpec, finance: Finance): boolean {
  const lines = linesOf(spec),
    line = (number: number): readonly Value[] | undefined => lines.find((l) => l.number === number)?.values.values
  const keys = spec.plot.kind === 'dots' ? [] : spec.plot.rows.keys
  const agrees = (number: number, wanted: readonly Value[], optional = false): boolean => {
    const has = line(number)
    return has === undefined ? optional && wanted.every((v) => v === null || v === 0) : equal(has, wanted)
  }
  switch (finance.kind) {
    case 'bridge': {
      const derived = bridgeValues(finance.steps, new Set(finance.totals.map((key) => keys.indexOf(key)))).parts,
        { parts } = finance
      return (
        agrees(parts.base, derived.base) &&
        agrees(parts.up, derived.up) &&
        agrees(parts.down, derived.down) &&
        agrees(parts.total, derived.total) &&
        agrees(parts.top, derived.top) &&
        agrees(parts.joinA, derived.joinA) &&
        agrees(parts.joinB, derived.joinB) &&
        agrees(parts.joinC, derived.joinC) &&
        agrees(parts.upBelow, derived.upBelow, true) &&
        agrees(parts.downBelow, derived.downBelow, true)
      )
    }
    case 'football_field': {
      const derived = fieldValues(finance.low, finance.high, finance.middle),
        { parts } = finance
      return (
        'base' in derived &&
        agrees(parts.base, derived.base) &&
        agrees(parts.lower, derived.lower) &&
        agrees(parts.upper, derived.upper, true) &&
        agrees(parts.tail, derived.tail)
      )
    }
    case 'gauge': {
      const derived = gaugeValues(finance.dial),
        { parts } = finance,
        { plot } = spec
      return (
        plot.kind === 'rings' &&
        plot.turned === dialStart &&
        agrees(parts.text, derived.parts.text) &&
        agrees(parts.limits, derived.parts.limits) &&
        (parts.bands < 0 ? keys.length <= 3 : agrees(parts.bands, derived.parts.bands)) &&
        agrees(parts.value, derived.parts.value)
      )
    }
    case 'stacked_totals': {
      return agrees(finance.total, totalValues(stackedLines(spec), keys.length))
    }
    case 'growth': {
      const derived = new Set([finance.arrow, ...spec.straights.map((s) => s.series)]),
        given = lines.filter((l) => !derived.has(l.number)).map((l) => l.values)
      return (
        line(finance.series) !== undefined &&
        keys.includes(finance.fromRow) &&
        keys.includes(finance.toRow) &&
        finance.fromRow !== finance.toRow &&
        agrees(finance.arrow, arrowValues(growthFrom(spec, finance), given, keys.length).values)
      )
    }
  }
}
