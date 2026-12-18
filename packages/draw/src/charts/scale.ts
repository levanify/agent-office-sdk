import { logarithm, power } from '@office/core'
import type { Axis } from './chart-spec.ts'

export interface Scale { readonly least: number; readonly most: number; readonly every: number; readonly ticks: readonly number[]; readonly minor: readonly number[]; readonly place: (v: number) => number; readonly log: boolean }
export interface Extent { readonly least: number; readonly most: number }
const tidy = (n: number): number => Number(n.toPrecision(12))
const mostTicks = 1_000

export function extentOf(values: Iterable<number>): Extent | undefined {
  let least = Infinity, most = -Infinity
  for (const v of values) { if (v < least) least = v; if (v > most) most = v }
  return least > most ? undefined : { least, most }
}
function limitsFor({ least, most }: Extent, step: number): Extent {
  const span = most - least, up = (v: number): number => tidy(Math.ceil(tidy(v / step)) * step), down = (v: number): number => tidy(Math.floor(tidy(v / step)) * step)
  if (span === 0) return most === 0 ? { least: 0, most: step } : most > 0 ? { least: 0, most: up(most * 1.05) } : { least: down(least * 1.05), most: 0 }
  if (least >= 0) return { least: span / most > 1 / 6 ? 0 : Math.max(0, down(least - span / 2)), most: up(most + span * 0.05) }
  if (most <= 0) return { least: down(least - span * 0.05), most: span / -least > 1 / 6 ? 0 : Math.min(0, up(most + span / 2)) }
  return { least: down(least - span * 0.05), most: up(most + span * 0.05) }
}
function* niceSteps(span: number): Generator<number> {
  const size = Math.abs(span) > 0 && Number.isFinite(span) ? span : 1
  let exponent = Number(size.toExponential().split('e')[1]) - 3
  for (;; exponent++) for (const n of [1, 2, 5]) yield Number(`${n}e${exponent}`)
}
const steps = (least: number, most: number, every: number): readonly number[] => {
  const count = Math.min(mostTicks, Math.floor(tidy((most - least) / every)) + 1)
  return Array.from({ length: Math.max(1, count) }, (_, i) => tidy(least + i * every))
}
type Wanted = Pick<Axis, 'least' | 'most' | 'every' | 'minorEvery' | 'log' | 'backwards'>
export function numberScale(wanted: Wanted, extent: Extent | undefined, room: number, percent = false): Scale {
  if (wanted.log !== undefined) return logScale(wanted, extent, wanted.log)
  const seen = extent ?? { least: 0, most: 1 }, known = { least: wanted.least ?? seen.least, most: Math.max(wanted.most ?? seen.most, wanted.least ?? -Infinity) }
  const limitsAt = (step: number): Extent => {
    const auto = percent ? { least: seen.least < 0 ? Math.max(-1, tidy(Math.floor(tidy(seen.least / step)) * step)) : 0, most: seen.most > 0 ? Math.min(1, tidy(Math.ceil(tidy(seen.most / step)) * step)) : 0 } : limitsFor(seen, step), least = wanted.least ?? auto.least, most = wanted.most ?? auto.most
    return most > least ? { least, most } : wanted.least !== undefined && wanted.most === undefined ? { least, most: least + step * 5 } : { least: most - step * 5, most }
  }
  const allowed = Math.max(1, Math.floor(room))
  let every = wanted.every ?? 0
  if (every <= 0) for (const step of niceSteps(Math.max(known.most - known.least, Math.abs(seen.most) * 1e-12))) { const { least, most } = limitsAt(step); if ((most - least) / step <= allowed + 1e-9) { every = step; break } }
  const { least, most } = limitsAt(every), span = most - least, small = wanted.minorEvery ?? every / 5
  const place = (v: number): number => { const at = (v - least) / span; return wanted.backwards ? 1 - at : at }
  return { least, most, every, ticks: steps(least, most, every), minor: steps(least, most, small), place, log: false }
}
function logScale(wanted: Wanted, extent: Extent | undefined, base: number): Scale {
  const of = (v: number): number => logarithm(v) / logarithm(base), seen = extent ?? { least: 1, most: base }
  const low = Math.floor(tidy(of(wanted.least ?? Math.max(seen.least, Number.MIN_VALUE)))), high = Math.max(low + 1, Math.ceil(tidy(of(wanted.most ?? Math.max(seen.most, Number.MIN_VALUE)))))
  const least = wanted.least ?? tidy(power(base, low)), most = wanted.most ?? tidy(power(base, high)), from = of(least), to = of(most)
  const ticks = Array.from({ length: Math.min(60, high - low + 1) }, (_, i) => tidy(power(base, low + i))).filter((v) => v >= least * (1 - 1e-9) && v <= most * (1 + 1e-9))
  const place = (v: number): number => { const at = v <= 0 ? 0 : (of(v) - from) / (to - from); return wanted.backwards ? 1 - at : at }
  return { least, most, every: base, ticks, minor: ticks, place, log: true }
}
