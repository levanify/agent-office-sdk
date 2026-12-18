import type { Frame, Instruction, Paint } from '../model/drawing.ts'
import { patterns, dashes } from './patterns.data.ts'
import { cosine, sine } from './turning.ts'

export interface Stop { readonly at: number; readonly colour: string; readonly opacity?: number }
export interface Dotted { readonly fore: string; readonly back: string | undefined; readonly opacity?: number }
const dot = 0.75, most = 60_000, round = (n: number): number => Math.round(n * 1000) / 1000

export const dashLengths = (name: string, width: number): readonly number[] | undefined => dashes.get(name)?.map((n) => n * Math.max(width, 0.75))

export function linearPaint({ x, y, width, height }: Frame, degrees: number, stops: readonly Stop[], scaled: boolean): Paint {
  const own = scaled && width > 0 && height > 0, c = cosine(degrees), s = sine(degrees), across = own ? c * height : c, down = own ? s * width : s, long = Math.sqrt(across * across + down * down), dx = long === 0 ? 1 : across / long, dy = long === 0 ? 0 : down / long
  const reach = (Math.abs(dx) * width + Math.abs(dy) * height) / 2, middleX = x + width / 2, middleY = y + height / 2
  return { kind: 'linear', from: [middleX - dx * reach, middleY - dy * reach], to: [middleX + dx * reach, middleY + dy * reach], stops: inOrder(stops) }
}
export function radialPaint({ x, y, width, height }: Frame, centre: { readonly x: number; readonly y: number }, stops: readonly Stop[]): Paint {
  const at: readonly [number, number] = [x + width * centre.x, y + height * centre.y], far = (a: number, b: number): number => Math.max(Math.abs(a), Math.abs(b)), right = far(at[0] - x, x + width - at[0]), down = far(at[1] - y, y + height - at[1])
  return { kind: 'radial', centre: at, radius: Math.sqrt(right * right + down * down), stops: inOrder(stops) }
}
const inOrder = (stops: readonly Stop[]): readonly Stop[] => [...stops].sort((a, b) => a.at - b.at)

export function patternFill(name: string, path: string, frame: Frame, { fore, back, opacity = 1 }: Dotted): readonly Instruction[] {
  const bits = patterns.get(name) ?? patterns.get('pct50') ?? '', rows = Array.from({ length: 8 }, (_, i) => Number.parseInt(bits.slice(i * 2, i * 2 + 2), 16)), behind: readonly Instruction[] = back === undefined ? [] : [{ kind: 'path', path, fill: { kind: 'solid', colour: back, opacity } }]
  const down = Math.ceil(frame.height / dot), across = Math.ceil(frame.width / dot)
  if (down * across > most * 8) {
    const share = rows.reduce((sum, row) => sum + Array.from({ length: 8 }, (_, i) => (row >> i) & 1).reduce((a, b) => a + b, 0), 0) / 64
    return [...behind, { kind: 'path', path, fill: { kind: 'solid', colour: fore, opacity: share * opacity } }]
  }
  let dots = ''
  for (let row = 0; row < down; row++) {
    const bitsHere = rows[row % 8] ?? 0, top = round(frame.y + row * dot)
    for (let column = 0; column < across;) {
      let long = 0
      while (column + long < across && ((bitsHere >> (7 - (column + long) % 8)) & 1) === 1) long++
      if (long > 0) dots += `M${round(frame.x + column * dot)} ${top}h${long * dot}v${dot}h${-long * dot}Z`
      column += long + 1
    }
  }
  return [...behind, { kind: 'clip', path, inside: [{ kind: 'path', path: dots, fill: { kind: 'solid', colour: fore, opacity } }] }]
}

export interface Shadow { readonly blur: number; readonly distance: number; readonly angle: number; readonly colour: string; readonly opacity: number }
const layers = 8
export const shadowNote = 'A soft shadow is drawn in steps, and its edge can look different'
export function shadowBehind(paths: readonly { readonly path: string; readonly filled: boolean; readonly line: number }[], { blur, distance, angle, colour, opacity }: Shadow): readonly Instruction[] {
  const soft = blur > 0.5, count = soft ? layers : 1, strength = (i: number): number => (soft ? 1 - (1 - opacity * (i + 1) / count) / (1 - opacity * i / count) : opacity)
  const inside = Array.from({ length: count }, (_, i): readonly Instruction[] => {
    const wide = soft ? blur * (1 - i / count) : 0, each = strength(i)
    return paths.map(({ path, filled, line }): Instruction => ({ kind: 'path', path, ...(filled ? { fill: { kind: 'solid', colour, opacity: each } } : {}), ...(wide + line > 0 && !(filled && wide === 0) ? { stroke: { colour, width: wide + line, join: 'round', opacity: each } } : {}) }))
  }).flat()
  return [{ kind: 'group', matrix: [1, 0, 0, 1, distance * cosine(angle), distance * sine(angle)], inside }]
}
