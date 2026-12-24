import { refuse, type Refusal } from '@office/core'
import { formatNumber } from '../locale/number-format.ts'
import type { Data, Finance, Value } from './chart-spec.ts'
import { formatAt } from './formats-of-values.ts'

export type Gauge = Extract<Finance, { readonly kind: 'gauge' }>
export const gaugeParts = ['text', 'limits', 'bands', 'value'] as const
export type GaugePart = (typeof gaugeParts)[number]
export const gaugeNames: Readonly<Record<GaugePart, string>> = {
  text: 'Text',
  limits: 'Limits',
  bands: 'Bands',
  value: 'Value',
}
export const dialStart = 270
export const upperHalf = 180
export const limitAngles = { gap: 52, most: 282, least: 26 } as const
export const hasBands = (rows: number): boolean => rows > 3
export const isBand = (row: number, rows: number): boolean => hasBands(rows) && row > 0 && row < rows - 1

export interface GaugeValues {
  readonly parts: Readonly<Record<GaugePart, readonly Value[]>>
  readonly texts: Readonly<Record<'text' | 'limits', readonly (string | null)[]>>
  readonly outside: 'minimum' | 'maximum' | undefined
}
export const limitsWrong = 'Limits not in order'
const exact = (n: number): number => Number(n.toPrecision(15))
const order = 'Give the value first, then the minimum, then where each further band starts, and the maximum last'
export function gaugeFault({ values }: Data): Refusal<'needs_data' | 'bad_limits'> | undefined {
  const limits = values.slice(1).filter((v) => typeof v === 'number'),
    [least] = limits,
    most = limits.at(-1)
  if (values.length < 3 || least === undefined || most === undefined)
    return refuse('needs_data', `A gauge needs a value, a minimum and a maximum. ${order}`)
  if (limits.length < values.length - 1)
    return refuse('bad_limits', `The minimum, the maximum and the start of each band have to be numbers. ${order}`)
  return !Number.isFinite(most - least) || limits.some((v, i) => i > 0 && v <= (limits[i - 1] ?? v))
    ? refuse('bad_limits', `From the minimum to the maximum, each number has to be larger than the last. ${order}`)
    : undefined
}
export const gaugeGiven = (
  series: readonly { readonly values: Data }[],
): ReturnType<typeof gaugeFault> | Refusal<'not_that_kind'> => {
  const [first] = series
  return series.length > 1
    ? refuse('not_that_kind', `A gauge takes one series. ${order}`)
    : first === undefined
      ? undefined
      : gaugeFault(first.values)
}
export function gaugeValues(dial: Data): GaugeValues {
  const count = dial.values.length,
    last = count - 1,
    right = gaugeFault(dial) === undefined,
    at = (row: number): number => {
      const v = dial.values[row]
      return right && typeof v === 'number' ? v : 0
    },
    least = at(1),
    most = at(last),
    value = right && typeof dial.values[0] === 'number' ? dial.values[0] : undefined,
    shown = value === undefined ? undefined : Math.min(Math.max(value, least), most),
    whole = exact(most - least),
    rows = <T>(first: T, second: T, between: (row: number) => T, end: T): readonly T[] =>
      dial.values.map((_, row) => (row === 0 ? first : row === last ? end : row === 1 ? second : between(row))),
    nothing = (): null => null,
    width = (row: number): number => exact(at(row + 1) - at(row)),
    text = (row: number): string | null => {
      const v = dial.values[row]
      return right && typeof v === 'number' ? formatNumber(v, formatAt(dial, row) ?? 'General').text : null
    }
  return {
    outside: value === undefined || value === shown ? undefined : value < least ? 'minimum' : 'maximum',
    texts: {
      text: rows(right ? text(0) : limitsWrong, null, nothing, null),
      limits: rows(null, text(last), nothing, text(1)),
    },
    parts: {
      text: rows<Value>(upperHalf, null, nothing, upperHalf),
      limits: rows<Value>(limitAngles.gap, limitAngles.most, nothing, limitAngles.least),
      bands: rows<Value>(null, width(1), width, whole),
      value: rows<Value>(
        shown === undefined ? null : exact(shown - least),
        exact(most - (shown ?? least)),
        nothing,
        whole,
      ),
    },
  }
}

export const gaugeTarget = (
  { dial, parts }: Gauge,
  series: number,
  row: number,
): { readonly value: number } | undefined => {
  const seen = series === parts.value ? row === 0 : series === parts.bands && isBand(row, dial.values.length),
    value = dial.values[row]
  return seen && typeof value === 'number' ? { value } : undefined
}
