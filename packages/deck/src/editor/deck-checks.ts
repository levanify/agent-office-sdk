import type { SeenLink } from '@office/draw/editor'
import type { DeckReader } from '../model/deck.ts'
import { surroundings } from '../model/inherit.ts'
import { shapesOn } from '../model/shapes.ts'
import type { SlideEntry } from '../model/slides.ts'
import { outlineTitle } from '../model/slide-title.ts'
import { bodyText } from '../model/text-body.ts'
import { wordsOf } from '../read/shape-words.ts'
import { withoutSource } from '../read/unsourced.ts'
import type { PageDrawings } from './page-drawings.ts'

export const findingKinds = ['text', 'link', 'source', 'outside'] as const
export type FindingKind = (typeof findingKinds)[number]
export interface Finding { readonly kind: FindingKind; readonly at: string; readonly slide: number; readonly title: string; readonly says: string }
export const short = (text: string, most = 60): string => { const line = text.replace(/\s+/g, ' ').trim(); return line.length > most ? `${line.slice(0, most - 1)}\u2026` : line }

export function* slideFindings(deck: DeckReader, pages: PageDrawings, links: readonly SeenLink[], only?: readonly string[]): Generator<undefined, readonly Finding[]> {
  const found: Finding[] = []
  for (const [i, entry] of deck.slides.entries()) if (only === undefined || only.includes(entry.id)) { found.push(...findingsOn(deck, pages, links, entry, i + 1)); yield }
  return found
}
function findingsOn(deck: DeckReader, pages: PageDrawings, links: readonly SeenLink[], entry: SlideEntry, slide: number): readonly Finding[] {
  const page = pages.page(deck, entry), out: Finding[] = [], { width, height } = deck.size, names = new Map(shapesOn(surroundings(deck, entry.path)?.slide).map((s) => [`${entry.id}/${s.id}`, s.name]))
  for (const spot of page?.spots ?? []) {
    const at = `${entry.id}/${spot.id}`, text = spot.drawn?.text, over = text?.layout.overflow ?? 0, { x, y, width: wide, height: high } = spot.position
    if (text !== undefined && over > 1 && bodyText(text.body).trim() !== '') out.push({ kind: 'text', at, slide, title: spot.name, says: `Its text is ${Math.ceil(over)} points too tall for the shape` })
    if (spot.groups.length === 0 && (x >= width || y >= height || x + wide <= 0 || y + high <= 0)) out.push({ kind: 'outside', at, slide, title: spot.name, says: 'Nobody sees it, because it is beside the slide' })
  }
  for (const link of links) if (link.at.startsWith(`${entry.id}/`) && (link.state === 'changed' || link.state === 'gone')) out.push({ kind: 'link', at: link.at.split('/t_')[0] ?? link.at, slide, title: names.get(link.at.split('/').slice(0, 2).join('/')) ?? 'A link', says: link.state === 'gone' ? `${link.address} is gone, so it keeps the last number` : `${link.address} has changed since` })
  const unsourced = new Map<string, readonly string[]>()
  for (const { at, numbers } of withoutSource(deck, [entry])) { const shape = at.split('/').slice(0, 2).join('/'); unsourced.set(shape, [...(unsourced.get(shape) ?? []), ...numbers]) }
  for (const [at, numbers] of unsourced) out.push({ kind: 'source', at, slide, title: names.get(at) ?? 'A shape', says: short(numbers.join(', ')) })
  return out
}
export interface Match { readonly at: string; readonly slide: number; readonly title: string; readonly says: string; readonly from: number; readonly count: number }
export function foundIn(deck: DeckReader, wanted: string, sameCase: boolean, whole: boolean): readonly Match[] {
  if (wanted === '') return []
  const look = (text: string): string => (sameCase ? text : text.toLowerCase()), find = look(wanted), out: Match[] = [], letter = /[\p{L}\p{N}_]/u
  const places = (text: string): readonly number[] => { const at: number[] = []; for (let i = look(text).indexOf(find); i >= 0; i = look(text).indexOf(find, i + find.length)) if (!whole || (!letter.test(text[i - 1] ?? ' ') && !letter.test(text[i + find.length] ?? ' '))) at.push(i); return at }
  deck.slides.forEach((entry, n) => {
    const title = outlineTitle(deck, entry)
    for (const shape of shapesOn(deck.tree(entry.path))) {
      if (shape.kind === 'chart' || shape.kind === 'group') continue
      const text = wordsOf(deck, entry, shape), at = places(text), [first] = at
      if (first !== undefined) out.push({ at: `${entry.id}/${shape.id}`, slide: n + 1, title: title === '' ? shape.name : short(title, 36), says: `${first > 18 ? '\u2026' : ''}${short(text.slice(Math.max(0, first - 18), first + 60))}`, from: first, count: at.length })
    }
  })
  return out
}
