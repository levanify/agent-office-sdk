import { child, elementsOf, textOf, type Element } from '@office/ooxml'
import { emuPerPoint, wholeOf } from '../model/tree.ts'
import type { PageShape } from '../model/measures.ts'
import type { Floating } from './strips.ts'

export interface FloatRoom { readonly page: readonly [number, number]; readonly margin: readonly [number, number]; readonly own: readonly [number, number] }
const share = (e: Element | undefined): number | undefined => { const found = e === undefined ? undefined : elementsOf(e).find((c) => /PctPos[HV]?offset/i.test(c.name)); return found === undefined ? undefined : (wholeOf(textOf(found)) ?? 0) / 100_000 }
export function seatAlong(position: Element | undefined, size: number, room: FloatRoom): number {
  const from = position?.attributes['relativeFrom'] ?? 'column', [start, end] = from === 'page' ? room.page : /^(column|paragraph|line|character)$/.test(from) ? room.own : /^(leftMargin|topMargin|insideMargin)$/.test(from) ? [room.page[0], room.margin[0]] as const : /^(rightMargin|bottomMargin|outsideMargin)$/.test(from) ? [room.margin[1], room.page[1]] as const : room.margin
  const align = child(position, 'wp:align'), offset = child(position, 'wp:posOffset'), part = share(position)
  if (align !== undefined) { const word = textOf(align); return word === 'center' ? (start + end - size) / 2 : word === 'right' || word === 'bottom' || word === 'outside' ? end - size : start }
  return part !== undefined ? start + (end - start) * part : start + (offset === undefined ? 0 : (wholeOf(textOf(offset)) ?? 0) / emuPerPoint)
}
const wrapOf = (anchor: Element): string => elementsOf(anchor).find((e) => e.name.startsWith('wp:wrap'))?.name ?? 'wp:wrapNone'
const followsText = (anchor: Element): boolean => /^(paragraph|line)$/.test(child(anchor, 'wp:positionV')?.attributes['relativeFrom'] ?? '')
export const limitsOfFloat = (anchor: Element): readonly string[] => (wrapOf(anchor) === 'wp:wrapNone' ? [] : !followsText(anchor) ? ['Text does not make room for a drawing with a fixed place on the page'] : wrapOf(anchor) === 'wp:wrapTopAndBottom' ? [] : ['Text beside a floating picture is placed by whole paragraphs, so its lines can break differently'])
export function bottomOnPage({ anchor, width, height }: Floating, shape: PageShape, own: readonly [number, number]): number {
  const top = seatAlong(child(anchor, 'wp:positionV'), height, { page: [0, shape.height], margin: [Math.abs(shape.top), shape.height - Math.abs(shape.bottom)], own }), wrap = wrapOf(anchor)
  return wrap === 'wp:wrapTopAndBottom' || (wrap !== 'wp:wrapNone' && width > (shape.width - shape.left - shape.right) * 0.6) ? top + height : 0
}
export interface FloatPlace { readonly side: 'left' | 'right'; readonly taken: number; readonly top: number; readonly bottom: number; readonly whole: boolean }
export function floatPlace({ anchor, width, height }: Floating, room: number): FloatPlace | undefined {
  const wrap = wrapOf(anchor), down = child(anchor, 'wp:positionV')
  if (wrap === 'wp:wrapNone' || !followsText(anchor)) return undefined
  const own: readonly [number, number] = [0, room], x = seatAlong(child(anchor, 'wp:positionH'), width, { page: own, margin: own, own }), top = seatAlong(down, height, { page: [0, 0], margin: [0, 0], own: [0, 0] }), gap = (name: string): number => (wholeOf(anchor.attributes[name]) ?? 0) / emuPerPoint
  if (x > room || x + width < 0 || top + height < 0) return undefined
  const side = x + width / 2 < room / 2 ? 'left' : 'right', taken = side === 'left' ? x + width + gap('distR') : room - x + gap('distL')
  return { side, taken: Math.max(0, taken), top, bottom: top + height + gap('distB'), whole: wrap === 'wp:wrapTopAndBottom' || taken > room - 72 }
}
