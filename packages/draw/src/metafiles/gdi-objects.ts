import type { Pixels } from '../pictures/pixels.ts'

export interface Pen { readonly kind: 'pen'; readonly colour: string | undefined; readonly width: number; readonly thin: boolean; readonly dash: readonly number[]; readonly cap: 'butt' | 'round' | 'square'; readonly join: 'miter' | 'round' | 'bevel' }
export type Brush = { readonly kind: 'brush'; readonly look: 'none' } | { readonly kind: 'brush'; readonly look: 'solid'; readonly colour: string } | { readonly kind: 'brush'; readonly look: 'hatch'; readonly name: string; readonly colour: string } | { readonly kind: 'brush'; readonly look: 'tiles'; readonly pixels: Pixels; readonly twoColours: boolean }
export interface FontLook { readonly kind: 'font'; readonly family: string; readonly height: number; readonly width: number; readonly angle: number; readonly bold: boolean; readonly italic: boolean; readonly underline: boolean; readonly strike: boolean; readonly charset: number }
export interface Region { readonly kind: 'region'; readonly boxes: readonly (readonly [number, number, number, number])[] }
export interface Colours { readonly kind: 'colours' }
export type GdiObject = Pen | Brush | FontLook | Region | Colours

const plainPen = (colour: string | undefined): Pen => ({ kind: 'pen', colour, width: 0, thin: true, dash: [], cap: 'round', join: 'round' })
const solid = (colour: string): Brush => ({ kind: 'brush', look: 'solid', colour })
const font = (family: string, height: number, bold = false): FontLook => ({ kind: 'font', family, height, width: 0, angle: 0, bold, italic: false, underline: false, strike: false, charset: 0 })
export function stockObject(number: number): GdiObject | undefined {
  switch (number) {
    case 0: return solid('#FFFFFF')
    case 1: return solid('#C0C0C0')
    case 2: return solid('#808080')
    case 3: return solid('#404040')
    case 4: return solid('#000000')
    case 5: return { kind: 'brush', look: 'none' }
    case 6: return plainPen('#FFFFFF')
    case 7: return plainPen('#000000')
    case 8: return plainPen(undefined)
    case 10: case 11: case 16: return font('Courier New', -13)
    case 12: case 17: return font('Microsoft Sans Serif', -11)
    case 13: case 14: return font('Arial', -13, true)
    case 15: return { kind: 'colours' }
    default: return undefined
  }
}
const hatches: readonly string[] = ['ltHorz', 'ltVert', 'dnDiag', 'upDiag', 'cross', 'diagCross']
export const hatchBrush = (number: number, colour: string): Brush => (number < hatches.length ? { kind: 'brush', look: 'hatch', name: hatches[number] ?? 'ltHorz', colour } : solid(colour))

const caps = ['round', 'square', 'butt'] as const, joins = ['round', 'bevel', 'miter'] as const
export function penOf(style: number, width: number, colour: string, own: readonly number[] = []): Pen {
  const line = style & 15, thin = (style & 0x10000) === 0 && width <= 1, flat = (style >> 8 & 15) === 2 || thin, cap = thin ? 'butt' : caps[style >> 8 & 15] ?? 'round'
  const dashes: ReadonlyMap<number, readonly number[]> = new Map(thin ? [[1, [18, 6]], [2, [3, 3]], [3, [9, 6, 3, 6]], [4, [9, 3, 3, 3, 3, 3]], [7, own.length > 0 ? own.map((n) => n * 3) : [3, 3]], [8, [1, 1]]] : [[1, flat ? [3, 1] : [2, 2]], [2, flat ? [1, 1] : [0, 2]], [3, flat ? [3, 1, 1, 1] : [2, 2, 0, 2]], [4, flat ? [3, 1, 1, 1, 1, 1] : [2, 2, 0, 2, 0, 2]], [7, own.map((n) => n / Math.max(1, width))]])
  return { kind: 'pen', colour: line === 5 ? undefined : colour, width, thin, dash: dashes.get(line) ?? [], cap, join: joins[style >> 12 & 15] ?? 'round' }
}
