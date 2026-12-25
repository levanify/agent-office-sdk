import { exponent, logarithm, refuse, type Refusal } from '@office/core'
import { child, element, textOf, type Element } from '@office/ooxml'
import { put, value, valueOf } from './assembled.ts'
import type { Dot } from './chart-scales.ts'
import { withLine, type LineChange } from './looks.ts'

export const fitKinds = ['linear', 'exponential', 'logarithmic', 'power', 'polynomial', 'moving_average'] as const
export type FitKind = (typeof fitKinds)[number]
export interface FitChange extends LineChange {
  readonly kind: FitKind
  readonly order?: number | undefined
  readonly over?: number | undefined
  readonly name?: string | undefined
}
export type Fit = FitKind | FitChange
const inFile: Readonly<Record<FitKind, string>> = {
  linear: 'linear',
  exponential: 'exp',
  logarithmic: 'log',
  power: 'power',
  polynomial: 'poly',
  moving_average: 'movingAvg',
}

export interface FitHere {
  readonly kind: FitKind
  readonly order: number
  readonly over: number
}
export function fitOf(e: Element): FitHere | undefined {
  if (e.name !== 'c:trendline') return undefined
  const word = valueOf(e, 'c:trendlineType'),
    kind = fitKinds.find((k) => inFile[k] === word),
    whole = (name: string): number => {
      const n = Number(valueOf(e, name))
      return Number.isInteger(n) && n > 1 ? n : 2
    }
  return kind === undefined ? undefined : { kind, order: Math.min(6, whole('c:order')), over: whole('c:period') }
}
export const withoutFits = (kept: readonly Element[]): readonly Element[] =>
  kept.filter((e) => e.name !== 'c:trendline')

export function withFit(kept: readonly Element[], fit: Fit, count: number): readonly Element[] | Refusal<'invalid'> {
  const asked: FitChange = typeof fit === 'string' ? { kind: fit } : fit,
    { kind, order, over, name } = asked
  if (order !== undefined && kind !== 'polynomial') return refuse('invalid', 'Only a polynomial fit has an "order"')
  if (over !== undefined && kind !== 'moving_average')
    return refuse('invalid', 'Only a moving average goes "over" a number of points')
  if (over !== undefined && over >= count)
    return refuse('invalid', `This series has ${count} points. Average over fewer points than that`)
  const old = kept.find((e) => fitOf(e)?.kind === kind)
  let line =
    old ??
    element('c:trendline', {}, [value('c:trendlineType', inFile[kind]), value('c:dispRSqr', 0), value('c:dispEq', 0)])
  const lacks = (part: string): boolean => child(line, part) === undefined
  if (kind === 'polynomial' && (order !== undefined || lacks('c:order')))
    line = put('c:trendline', line, value('c:order', order ?? 2))
  if (kind === 'moving_average' && (over !== undefined || lacks('c:period')))
    line = put('c:trendline', line, value('c:period', over ?? 2))
  if (name !== undefined) line = put('c:trendline', line, element('c:name', {}, [name]))
  if (asked.colour !== undefined || asked.width !== undefined || asked.dash !== undefined)
    line = put('c:trendline', line, withLine(child(line, 'c:spPr'), asked))
  return old === undefined ? [...kept, line] : kept.map((e) => (e === old ? line : e))
}
export const nameOfFit = (e: Element): string => textOf(child(e, 'c:name')).trim()

type Curve = (x: number) => number | undefined
function straight(spots: readonly Dot[]): Curve | undefined {
  const n = spots.length,
    wide = spots.reduce((m, p) => Math.max(m, Math.abs(p.x)), 0),
    tallest = spots.reduce((m, p) => Math.max(m, Math.abs(p.y)), 0),
    high = tallest === 0 ? 1 : tallest
  if (n < 2 || wide === 0) return undefined
  const mx = spots.reduce((s, p) => s + p.x / wide / n, 0),
    my = spots.reduce((s, p) => s + p.y / high / n, 0),
    sxx = spots.reduce((s, p) => s + (p.x / wide - mx) * (p.x / wide - mx), 0),
    sxy = spots.reduce((s, p) => s + (p.x / wide - mx) * (p.y / high - my), 0)
  return sxx === 0 ? undefined : (x) => (my + (sxy / sxx) * (x / wide - mx)) * high
}
function polynomial(spots: readonly Dot[], order: number): Curve | undefined {
  if (new Set(spots.map((p) => p.x)).size <= order) return undefined
  const steps: { readonly share: number; readonly shift: number; readonly back: number }[] = [],
    dot = (a: readonly number[], b: readonly number[]): number => a.reduce((s, v, i) => s + v * (b[i] ?? 0), 0),
    xs = spots.map((p) => p.x),
    least = Math.min(...xs),
    half = (Math.max(...xs) - least) / 2,
    scaled = xs.map((x) => (x - least) / half - 1),
    ys = spots.map((p) => p.y)
  let before = scaled.map(() => 0),
    now = scaled.map(() => 1),
    size = 1
  for (let degree = 0; degree <= order; degree++) {
    const own = dot(now, now)
    if (own === 0) return undefined
    const shift =
        dot(
          now.map((v, i) => v * (scaled[i] ?? 0)),
          now,
        ) / own,
      back = degree === 0 ? 0 : own / size
    steps.push({ share: dot(ys, now) / own, shift, back })
    const next = now.map((v, i) => ((scaled[i] ?? 0) - shift) * v - back * (before[i] ?? 0))
    before = now
    now = next
    size = own
  }
  return (x) => {
    const at = (x - least) / half - 1
    let total = 0,
      was = 0,
      value = 1
    for (const { share, shift, back } of steps) {
      total += share * value
      const next = (at - shift) * value - back * was
      was = value
      value = next
    }
    return total
  }
}
export function curveOf({ kind, order }: FitHere, spots: readonly Dot[]): Curve | undefined {
  if (kind === 'linear') return straight(spots)
  if (kind === 'polynomial') return polynomial(spots, order)
  const across = kind === 'logarithmic' || kind === 'power',
    up = kind === 'exponential' || kind === 'power'
  if (spots.some((p) => (across && p.x <= 0) || (up && p.y <= 0))) return undefined
  const line = straight(spots.map((p) => ({ x: across ? logarithm(p.x) : p.x, y: up ? logarithm(p.y) : p.y })))
  return line === undefined
    ? undefined
    : (x) => {
        const y = line(across ? logarithm(x) : x)
        return y === undefined || !up ? y : exponent(y)
      }
}
export function movingAverage(spots: readonly Dot[], over: number): readonly Dot[] {
  return spots.flatMap((p, i) => {
    const part = spots.slice(Math.max(0, i - over + 1), i + 1)
    return part.length < over ? [] : [{ x: p.x, y: part.reduce((s, q) => s + q.y / over, 0) }]
  })
}
