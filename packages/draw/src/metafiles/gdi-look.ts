import type { Matrix, Stroke } from '../model/drawing.ts'
import { acrossOf, downOf, same, sizeOf, then } from './affine.ts'
import type { Clip } from './collected.ts'
import { stockObject, type Brush, type FontLook, type Pen } from './gdi-objects.ts'

export type Pair = readonly [number, number]
export interface GdiLook {
  readonly world: Matrix; readonly mode: number; readonly from: Pair; readonly size: Pair; readonly to: Pair; readonly room: Pair
  readonly pen: Pen; readonly brush: Brush; readonly font: FontLook; readonly ink: string; readonly paper: string; readonly opaque: boolean
  readonly align: number; readonly evenOdd: boolean; readonly rule: number; readonly x: number; readonly y: number; readonly clip: Clip; readonly clockwise: boolean; readonly turns: boolean
}
const penAtStart: Pen = { kind: 'pen', colour: '#000000', width: 0, thin: true, dash: [], cap: 'butt', join: 'round' }
const fontAtStart: FontLook = { kind: 'font', family: 'Arial', height: -12, width: 0, angle: 0, bold: false, italic: false, underline: false, strike: false, charset: 0 }
export function firstLook(): GdiLook {
  const brush = stockObject(0)
  return {
    world: same, mode: 1, from: [0, 0], size: [1, 1], to: [0, 0], room: [1, 1], pen: penAtStart, brush: brush?.kind === 'brush' ? brush : { kind: 'brush', look: 'none' }, font: fontAtStart, ink: '#000000', paper: '#FFFFFF', opaque: true,
    align: 0, evenOdd: true, rule: 13, x: 0, y: 0, clip: [], clockwise: false, turns: false,
  }
}
const millimetres: ReadonlyMap<number, number> = new Map([[2, 0.1], [3, 0.01], [4, 0.254], [5, 0.0254], [6, 25.4 / 1440]])
export function windowOf({ mode, from, size, to, room }: GdiLook, perMillimetre: Pair): Matrix {
  const fixed = millimetres.get(mode)
  let across = 1, down = 1
  if (fixed !== undefined) { across = fixed * perMillimetre[0]; down = -fixed * perMillimetre[1] }
  else if (mode === 7 || mode === 8) {
    across = size[0] === 0 ? 1 : room[0] / size[0]
    down = size[1] === 0 ? 1 : room[1] / size[1]
    if (mode === 7) { const least = Math.min(Math.abs(across), Math.abs(down)); across = Math.sign(across) * least; down = Math.sign(down) * least }
  }
  return [across, 0, 0, down, to[0] - from[0] * across, to[1] - from[1] * down]
}
export function strokeOf({ colour, width, thin, dash, cap, join }: Pen, matrix: Matrix, dot: number): Stroke | undefined {
  if (colour === undefined) return undefined
  const wide = thin || width <= 0 ? dot : Math.max(dot * 0.5, width * sizeOf(matrix)), unit = thin ? dot : wide
  return { colour, width: wide, cap, join, ...(dash.length === 0 ? {} : { dash: dash.map((n) => n * unit) }) }
}
export function textMatrix(look: GdiLook, window: Matrix, perDot: Matrix, turn: Matrix): { readonly matrix: Matrix; readonly tall: number; readonly wide: number; readonly dotWide: number } {
  const [a, , , d] = window, upright: Matrix = [Math.abs(a), 0, 0, Math.abs(d), 0, 0], [wa, wb, wc, wd] = look.world, linear: Matrix = look.turns ? [wa, wb, wc, wd, 0, 0] : [acrossOf(look.world), 0, 0, downOf(look.world), 0, 0], [pa, pb, pc, pd] = perDot
  const all = then(then(then(turn, linear), upright), [pa, pb, pc, pd, 0, 0]), tall = downOf(all), wide = acrossOf(all)
  return { matrix: all, tall, wide, dotWide: tall }
}
