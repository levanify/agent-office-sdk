import type { Frame, Instruction } from '@office/draw'
import { grids } from './random-charts.ts'

export interface Place { readonly x: number; readonly y: number }
export interface DrawnPath { readonly path: string; readonly fill: string | undefined; readonly stroke: string | undefined; readonly clip: Frame | undefined; readonly box: Frame }
export interface DrawnText { readonly text: string; readonly x: number; readonly y: number; readonly width: number }
export interface Seen { readonly paths: readonly DrawnPath[]; readonly texts: readonly DrawnText[]; readonly numbers: readonly number[] }
const number = String.raw`(-?(?:\d+(?:\.\d+)?(?:e[+-]?\d+)?|NaN|Infinity))`
export const numbersOf = (path: string): readonly number[] => [...path.matchAll(new RegExp(number, 'g'))].map(([n]) => Number(n))

export function corners(path: string): readonly (readonly Place[])[] {
  const pieces: Place[][] = []
  let x = 0, y = 0
  for (const [, word = '', rest = ''] of path.matchAll(/([MLHVCZ])([^MLHVCZ]*)/g)) {
    const at = numbersOf(rest)
    if (word === 'Z') continue
    if (word === 'H') x = at[0] ?? NaN; else if (word === 'V') y = at[0] ?? NaN; else { x = at.at(-2) ?? NaN; y = at.at(-1) ?? NaN }
    if (word === 'M') pieces.push([{ x, y }]); else pieces.at(-1)?.push({ x, y })
  }
  return pieces
}
export function boxOf(path: string): Frame {
  const all = corners(path).flat(), xs = all.map((p) => p.x), ys = all.map((p) => p.y), [left, right, top, bottom] = [xs.reduce((m, v) => Math.min(m, v), Infinity), xs.reduce((m, v) => Math.max(m, v), -Infinity), ys.reduce((m, v) => Math.min(m, v), Infinity), ys.reduce((m, v) => Math.max(m, v), -Infinity)]
  return { x: left, y: top, width: right - left, height: bottom - top }
}
export function seenIn(list: readonly Instruction[]): Seen {
  const paths: DrawnPath[] = [], texts: DrawnText[] = [], numbers: number[] = []
  const walk = (some: readonly Instruction[], clip: Frame | undefined, across: number, down: number): void => {
    for (const one of some) {
      if (one.kind === 'clip') { numbers.push(...numbersOf(one.path)); walk(one.inside, boxOf(one.path), across, down) }
      if (one.kind === 'group') { numbers.push(...one.matrix); walk(one.inside, clip, across + one.matrix[4], down + one.matrix[5]) }
      if (one.kind === 'path') { numbers.push(...numbersOf(one.path)); paths.push({ path: one.path, fill: one.fill?.kind === 'solid' ? one.fill.colour.toUpperCase() : undefined, stroke: one.stroke?.colour.toUpperCase(), clip, box: boxOf(one.path) }) }
      if (one.kind === 'glyphs') { const [first] = one.glyphs, width = one.glyphs.reduce((sum, g) => sum + g.advance, 0); numbers.push(...one.glyphs.flatMap((g) => [g.x, g.y, g.advance])); texts.push({ text: one.text, x: across + (first?.x ?? 0) + width / 2, y: down + (first?.y ?? 0), width }) }
    }
  }
  walk(list, undefined, 0, 0)
  return { paths, texts, numbers }
}

export interface ReadAxis { readonly isCrowded: boolean; readonly lines: readonly number[]; readonly labels: readonly { readonly value: number; readonly line: number; readonly at: number }[] }
export function readAxis({ paths, texts }: Seen, sign: 'x' | 'y' | 'z', upright: boolean): ReadAxis {
  const lines = paths.filter((p) => p.stroke === grids[sign]).flatMap((p) => corners(p.path)).map(([from]) => (upright ? from?.y : from?.x) ?? NaN), belongs = new RegExp(`^-?${sign}[-\\d]`)
  const labels = texts.filter((t) => belongs.test(t.text)).flatMap((t) => {
    const gaps = lines.map((at) => (upright ? t.y - at - 3.5 : Math.abs(t.x - at))), nearest = gaps.reduce((best, gap, i) => (Math.abs(gap) < Math.abs(gaps[best] ?? Infinity) ? i : best), 0), at = lines[nearest]
    return at === undefined ? [] : [{ value: Number(t.text.replace(sign, '')), line: nearest, at }]
  })
  return { lines, labels, isCrowded: lines.some((at, i) => i > 0 && Math.abs(at - (lines[i - 1] ?? at)) < (upright ? 8 : 2)) }
}
