import { shapesOn, type DeckReader } from '@office/deck'
import { child, childrenOf, elementsOf, type Element } from '@office/ooxml'

export interface SaidShape { readonly id: string; readonly name: string; readonly kind: string; readonly x: number; readonly y: number; readonly width: number; readonly height: number; readonly turn: number; readonly text: string }
const find = (from: Element, name: string): Element | undefined => { for (const e of elementsOf(from)) { const found = e.name === name ? e : e.name === 'p:sp' || e.name === 'p:pic' ? undefined : find(e, name); if (found !== undefined) return found } return undefined }
const all = (from: Element, name: string): readonly Element[] => elementsOf(from).flatMap((e) => (e.name === name ? [e] : all(e, name)))
const words = (from: Element): string => all(from, 'a:p').map((p) => elementsOf(p).map((r) => (r.name === 'a:br' ? '\v' : childrenOf(r, 'a:t').map((t) => t.children.filter((c) => typeof c === 'string').join('')).join(''))).join('')).join('\n')
export function shapesSaid(deck: DeckReader, slide: number): readonly SaidShape[] {
  const entry = deck.slides[slide - 1]
  return entry === undefined ? [] : shapesOn(deck.tree(entry.path)).map(({ id, name, kind, element }) => {
    const at = element.name === 'p:graphicFrame' ? child(element, 'p:xfrm') : find(element, 'a:xfrm'), points = (of: string, part: string): number => Math.round(Number(child(at, of)?.attributes[part] ?? 0) / 127) / 100
    return { id, name, kind, x: points('a:off', 'x'), y: points('a:off', 'y'), width: points('a:ext', 'cx'), height: points('a:ext', 'cy'), turn: Number(at?.attributes['rot'] ?? 0) / 60_000, text: words(element) }
  })
}
