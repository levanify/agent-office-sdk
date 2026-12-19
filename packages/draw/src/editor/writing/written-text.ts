import type { Frame } from '../../model/drawing.ts'
import type { Spot } from '../states/writing.ts'

export interface Point { readonly page: number; readonly x: number; readonly y: number }
export interface CaretPicture extends Point { readonly height: number }
export interface PartFrame { readonly page: number; readonly frame: Frame }
export interface WrittenText {
  readonly textOf: (block: string) => string | undefined
  readonly beside: (block: string, by: 1 | -1) => string | undefined
  readonly ends: (block: string) => { readonly first: string; readonly last: string }
  readonly order: (a: string, b: string) => number
  readonly rightToLeft: (block: string) => boolean
  readonly caretOf: (spot: Spot) => CaretPicture | undefined
  readonly spotAt: (point: Point) => Spot | undefined
  readonly framesOf: (from: Spot, to: Spot) => readonly PartFrame[]
  readonly lineOf: (spot: Spot) => { readonly from: number; readonly to: number }
  readonly upright: (from: Spot, x: number, by: 1 | -1, how: 'line' | 'screen') => Spot | undefined
}
export const inOrder = (text: Pick<WrittenText, 'order'>, a: Spot, b: Spot): number => (a.block === b.block ? a.at - b.at : text.order(a.block, b.block))
export function stretchOf(text: Pick<WrittenText, 'order'>, { anchor, head }: { readonly anchor: Spot; readonly head: Spot }): { readonly from: Spot; readonly to: Spot } {
  return inOrder(text, anchor, head) <= 0 ? { from: anchor, to: head } : { from: head, to: anchor }
}
export function textBetween(text: Pick<WrittenText, 'textOf' | 'beside'>, from: Spot, to: Spot): string {
  if (from.block === to.block) return (text.textOf(from.block) ?? '').slice(from.at, to.at)
  const parts = [(text.textOf(from.block) ?? '').slice(from.at)]
  for (let block = text.beside(from.block, 1); block !== undefined; block = text.beside(block, 1)) {
    if (block === to.block) { parts.push((text.textOf(block) ?? '').slice(0, to.at)); break }
    parts.push(text.textOf(block) ?? '')
  }
  return parts.join('\n')
}
