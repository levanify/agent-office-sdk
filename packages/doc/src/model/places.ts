import { placeFrom, placesIn, type Gap, type Place } from '@office/core'
import type { BlockId } from './ids.ts'
import type { DocReader } from './doc.ts'
import { idOf } from './tree.ts'
import { readBlockId } from './ids.ts'

export function placeOfBlock(doc: DocReader, id: BlockId): Place {
  const story = doc.storyOf(id), above = (story?.pathTo(id) ?? []).flatMap((e) => idOf(e) ?? [])
  return placeFrom([...(story === undefined || story.path === doc.main || id === story.id ? [] : [story.id]), ...(above.length === 0 ? [id] : above)].join('/'))
}
export function holderOf(doc: DocReader, id: BlockId): BlockId {
  const story = doc.storyOf(id), above = story?.pathTo(id).at(-2)
  return (above === undefined ? undefined : idOf(above)) ?? story?.id ?? id
}
export const madePlace = (id: BlockId): Place => placeFrom(`made/${id}`)
export const gapPlace = (holder: BlockId, after: BlockId | null): Place => placeFrom(`gap/${holder}/${after ?? 'start'}`)
export const partPlace = (path: string): Place => placeFrom(`part/${path}`)
export const slotPlace = (path: string, key: string): Place => (key.startsWith('w:style/') ? stylePlace(key.slice(8)) : placeFrom(`part/${path}/${key}`))
export const stylePlace = (id: string): Place => placeFrom(`style/${id}`)
export const titlePlace = (): Place => placeFrom('title')
export const sectionPlace = (id: BlockId): Place => placeFrom(`section/${id}`)
export const linkPlace = (doc: DocReader, block: BlockId, id: string): Place => placeFrom(`${doc.placeOf(block)}/${id}`)

const within = (outer: readonly string[], inner: readonly string[]): boolean => outer.length <= inner.length && outer.every((p, i) => p === inner[i])
const holds = ([kind, id = '']: readonly string[], place: readonly string[]): boolean => kind === 'made' && place[0] !== 'gap' && place.includes(id)
function stands(outer: readonly string[], inner: readonly string[]): boolean {
  const own = readBlockId(outer[0]) === undefined || readBlockId(inner[0]) === undefined ? -1 : outer.findLastIndex((p) => readBlockId(p) !== undefined), at = own < 0 ? -1 : inner.indexOf(outer[own] ?? '')
  return own < 0 ? within(outer, inner) : at >= 0 && within(outer.slice(own), inner.slice(at))
}
function rooted(doc: DocReader, place: Place): readonly string[] {
  const [first = '', ...rest] = placesIn(place), id = readBlockId(first.split(':')[0])
  if (id === undefined) return [first, ...rest]
  return doc.blockAt(id) !== undefined || doc.storyOf(id)?.id === id ? [id, ...rest] : [...placesIn(placeOfBlock(doc, id)), ...rest]
}
export function overlapping(doc: DocReader, a: Place | Gap, b: Place): boolean {
  const there = rooted(doc, b)
  if (typeof a === 'string') { const here = rooted(doc, a); return stands(here, there) || stands(there, here) || holds(here, there) || holds(there, here) }
  const [from, to] = a, top = readBlockId(there[0]), at = top === undefined ? undefined : doc.blockAt(top)
  const edge = (p: string, otherwise: number): number | undefined => { const id = readBlockId(placesIn(placeFrom(p))[0]); return id === undefined ? otherwise : doc.blockAt(id) }
  const first = from === 'start' ? -1 : edge(from, -1), last = to === 'end' ? doc.blocks.length : edge(to, doc.blocks.length)
  return at !== undefined && first !== undefined && last !== undefined && at > first && at < last
}
