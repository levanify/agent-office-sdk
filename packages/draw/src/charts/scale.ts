import { logarithm, power } from '@office/core'
import type { Axis } from './chart-spec.ts'

export interface Extent { readonly least: number; readonly most: number }
export interface Steps extends Extent { readonly every: number }
export interface Scale extends Steps { readonly ticks: readonly number[]; readonly minor: readonly number[]; readonly place: (v: number) => number; readonly log: boolean }
export interface Content { readonly extent: Extent | undefined; readonly percent: boolean; readonly apart: boolean }
export type Room = (steps: Steps) => number
type Wanted = Pick<Axis, 'least' | 'most' | 'every' | 'minorEvery' | 'log' | 'backwards'>

const mostIntervals = 10, mostTicks = 1_000, margin = 0.05, smallest = 1e-300, largest = Number.MAX_VALUE, equal = 1e-12
const tidy = (n: number): number => Number(n.toPrecision(15))
export const bounded = (n: number): number => Math.min(largest, Math.max(-largest, n))
const up = (v: number, step: number): number => bounded(tidy(Math.ceil(tidy(v / step)) * step)), down = (v: number, step: number): number => bounded(tidy(Math.floor(tidy(v / step)) * step))
const farthest = 1e6, turned = (share: number, backwards: boolean): number => { const at = Math.min(farthest, Math.max(-farthest, share)); return backwards ? 1 - at : at }
const intervals = ({ least, most, every }: Steps): number => most / every - least / every

export function extentOf(values: Iterable<number>): Extent | undefined {
  let least = Infinity, most = -Infinity
  for (const v of values) { if (v < least) least = v; if (v > most) most = v }
  return least > most ? undefined : { least, most }
}
const isFlatIn = ({ least, most }: Extent): boolean => most / 2 - least / 2 <= Math.max(-least, most) * equal
export function liesCloseTogether({ least, most }: Extent): boolean {
  const [near, far] = most <= 0 ? [-most, -least] : [least, most]
  return near > 0 && !isFlatIn({ least, most }) && tidy(near / far) >= tidy(5 / 6)
}
interface Ends extends Extent { readonly isLeastFixed: boolean; readonly isMostFixed: boolean }
function withMargins({ least, most, isLeastFixed, isMostFixed }: Ends, apart: boolean): Extent {
  if (most <= 0 && least < 0) { const other = withMargins({ least: -most, most: -least, isLeastFixed: isMostFixed, isMostFixed: isLeastFixed }, apart); return { least: -other.most, most: -other.least } }
  const isFlat = isFlatIn({ least, most }), isFromZero = isFlat || (!isLeastFixed && least >= 0 && !liesCloseTogether({ least, most })), start = isFromZero ? 0 : least
  if (isFlat && most === 0) return { least, most: 1 }
  return { least: isLeastFixed ? least : start - (isFromZero ? 0 : bounded(most - least) * (least > 0 && !apart ? 0.5 : margin)), most: isMostFixed ? most : most + (most * margin - start * margin) }
}
function endsFor(wanted: Wanted, { extent, percent, apart }: Content): Ends & { readonly isPercent: boolean } {
  const seen = extent ?? { least: 0, most: 1 }, least = wanted.least ?? Math.min(seen.least, wanted.most ?? Infinity), most = wanted.most ?? Math.max(seen.most, least), isPercent = percent && most > least && least >= -1 && most <= 1
  const fixed = { isLeastFixed: wanted.least !== undefined, isMostFixed: wanted.most !== undefined }, auto = isPercent ? { least: fixed.isLeastFixed ? least : Math.min(0, least), most: fixed.isMostFixed ? most : Math.max(0, most) } : withMargins({ least, most, ...fixed }, apart)
  return { ...fixed, isPercent, least: bounded(auto.least), most: bounded(auto.most) }
}
function stepsFrom(least: number): readonly number[] {
  const first = Number(least.toExponential().split('e')[1]), all = [0, 1, 2].flatMap((more) => [1, 2, 5].map((n) => Number(`${n}e${first + more}`)))
  return all.filter((step) => step >= tidy(least) && Number.isFinite(step)).slice(0, 6)
}
function stepsOf(wanted: Wanted, content: Content, room: Room): Steps {
  const ends = endsFor(wanted, content), part = Math.max(smallest, ends.most / mostIntervals - ends.least / mostIntervals), rounded = (every: number): Steps => {
    const least = ends.isLeastFixed ? ends.least : down(ends.least, every), most = ends.isMostFixed ? ends.most : up(ends.most, every)
    return ends.isPercent ? { least: Math.max(-1, least), most: Math.min(1, most), every } : { least, most, every }
  }
  if (wanted.every !== undefined && part / wanted.every <= mostTicks / mostIntervals) return rounded(wanted.every)
  const all = stepsFrom(part).map(rounded)
  return all.find((s) => intervals(s) <= room(s) + 1e-9) ?? all.reduce((best, s) => (intervals(s) < intervals(best) - 1e-9 ? s : best))
}
function multiples({ least, most }: Extent, every: number, isFixed: boolean): readonly number[] {
  const start = isFixed ? least : up(least, every), last = Math.floor(tidy(most / every - start / every))
  return last > mostTicks * 5 ? [] : Array.from({ length: Math.max(0, last) + 1 }, (_, i) => tidy(start + i * every))
}
export function numberScale(wanted: Wanted, content: Content, room: Room): Scale {
  if (wanted.log !== undefined) return logScale(wanted, content.extent, wanted.log, room)
  const steps = stepsOf(wanted, content, room), { least, most, every } = steps, isFixed = wanted.least !== undefined, half = Math.max(smallest / 1e6, most / 2 - least / 2)
  const place = (v: number): number => turned((v / 2 - least / 2) / half, wanted.backwards)
  return { ...steps, ticks: multiples(steps, every, isFixed), minor: multiples(steps, wanted.minorEvery ?? every / 5, isFixed), place, log: false }
}

const mostCycles = 60, finest = 20
function logScale(wanted: Wanted, extent: Extent | undefined, base: number, room: Room): Scale {
  const of = (v: number): number => logarithm(v) / logarithm(base), at = (n: number): number => bounded(tidy(power(base, n)))
  const below = (v: number): number => Math.ceil(tidy(of(v))) - 1, above = (v: number): number => Math.floor(tidy(of(v))) + 1, seen = extent ?? { least: 1, most: base }
  const usualLow = seen.least >= 1 ? 0 : Math.floor(tidy(of(Math.max(smallest, seen.least)))), low = wanted.most === undefined ? usualLow : Math.min(usualLow, below(wanted.most))
  const least = wanted.least ?? at(low), high = Math.max(Math.ceil(tidy(of(seen.most))), above(least)), most = wanted.most ?? at(high), from = of(least), to = of(most)
  const cycles = tidy(to - from), asked = wanted.every === undefined ? Math.ceil(cycles / Math.max(1, room({ least, most, every: base }))) : Math.round(of(wanted.every)), jump = Math.max(1, asked, Math.ceil(cycles / mostCycles)), every = at(jump)
  const ticks = Array.from({ length: Math.floor(cycles / jump) + 1 }, (_, i) => tidy(least * power(base, i * jump))).filter(Number.isFinite)
  const parts = jump === 1 && base <= finest ? Array.from({ length: Math.ceil(base) - 2 }, (_, i) => i + 2) : [], minor = ticks.flatMap((t) => [t, ...parts.map((n) => t * n)]).filter((v) => v <= most)
  const place = (v: number): number => turned(v <= 0 ? 0 : (of(v) - from) / (to - from), wanted.backwards)
  return { least, most, every, ticks, minor, place, log: true }
}
