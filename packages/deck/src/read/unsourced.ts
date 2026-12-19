import type { UserText } from '@office/core'
import { chartNumbers } from '@office/draw'
import { bodyIn } from '../model/shape-body.ts'
import { anchorOf } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { placeholderType } from '../model/inherit.ts'
import { placeholderOf, shapesOn, textBodyOf, type ShapeView } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { columnIds, rowIds, tableIn } from '../model/table-ids.ts'
import { paragraphsOf, runsOf } from '../model/text-body.ts'
import type { Element } from '@office/ooxml'

export interface Numbered { readonly at: UserText; readonly numbers: readonly string[] }
const numbers = (text: string): readonly RegExpMatchArray[] => [...text.matchAll(/(?<![\p{L}\p{N}.,_])[-\u2212+(]?\p{Sc}?\d[\d.,\u00a0\u202f']*(?:\s?(?:%|\p{Sc}|x\b|bps\b|bn\b|m\b|k\b))?(?![\p{L}\p{N}_])/gu)]
const isYear = (text: string): boolean => /^(19|20)\d\d$/.test(text), tidy = (text: string): string => text.trim().replace(/(?<![.,(])[.,(]+$/, '').replace(/^[(]/, '')
export const numbersIn = (text: string): readonly string[] => numbers(text).map(([found]) => tidy(found)).filter((n) => /\d/.test(n) && !isYear(n))
const typedIn = (body: Element | undefined): readonly string[] => paragraphsOf(body).flatMap((p) => numbersIn(runsOf(p).map((r) => (r.kind === 'field' ? ' ' : r.text)).join('')))
const automatic: ReadonlySet<string> = new Set(['dt', 'ftr', 'sldNum'])

function numbersOf(deck: DeckReader, slide: SlideEntry, shape: ShapeView): readonly Numbered[] {
  const holder = placeholderOf(shape.shown), table = tableIn(shape.shown), at = anchorOf({ slide, shape })
  if (holder !== undefined && automatic.has(placeholderType(holder))) return []
  if (shape.kind === 'chart') return deck.margin.links.some((l) => l.at === at) ? [] : [{ at, numbers: chartNumbers(deck, at) }]
  if (table === undefined) { const numbers = typedIn(textBodyOf(shape.shown)); return numbers.length === 0 ? [] : [{ at, numbers }] }
  return rowIds(table).flatMap((row) => columnIds(table).flatMap((column) => { const numbers = typedIn(bodyIn(shape, { row, column })); return numbers.length === 0 ? [] : [{ at: anchorOf({ slide, shape, cell: { row, column } }), numbers }] }))
}
export const isOn = (place: string) => ({ at }: Numbered): boolean => at === place || at.startsWith(`${place}/`)
export const numbersOn = (deck: DeckReader, slides: readonly SlideEntry[]): readonly Numbered[] => slides.flatMap((slide) => shapesOn(deck.tree(slide.path)).flatMap((shape) => numbersOf(deck, slide, shape)))
export function withoutSource(deck: DeckReader, slides: readonly SlideEntry[] = deck.slides): readonly Numbered[] {
  const cited = deck.margin.sources.map((s) => isOn(s.at))
  return numbersOn(deck, slides).filter((n) => !cited.some((covers) => covers(n)))
}
