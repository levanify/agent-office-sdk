import { placeFrom, placesIn, type Place } from '@office/core'
import type { Element } from '@office/ooxml'
import { controlled, describe, locate, readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { readBlockId, type BlockId } from '../model/ids.ts'
import { linkPlace } from '../model/places.ts'
import { styleSaid } from './block-words.ts'

export interface Home { readonly id: BlockId; readonly element: Element }
const homeOf = (doc: DocReader, at: string | undefined): Home | undefined => {
  const spot = at === undefined ? undefined : readSpot(at), element = spot === undefined ? undefined : doc.find(spot.block)
  return spot === undefined || element === undefined ? undefined : { id: spot.block, element }
}
const inMargin = ({ margin }: DocReader, id: string | undefined): string | undefined => [...margin.links, ...margin.sources, ...margin.comments].find((x) => x.id === id)?.at
export function blockIn(doc: DocReader, place: Place): Home | undefined {
  const ids = placesIn(place), [first = '', second] = ids, link = ids.findLast((p) => p.startsWith('l_')), shown = link === undefined ? undefined : controlled(doc, link)
  if (shown !== undefined) return { id: shown.id, element: shown.paragraph }
  if (first === 'comments' || first === 'sources') return homeOf(doc, inMargin(doc, second))
  if (/^[lom]_/.test(first)) return homeOf(doc, inMargin(doc, first))
  const id = readBlockId(ids.findLast((p) => p.startsWith('k_'))), element = id === undefined ? undefined : doc.find(id)
  return id === undefined || element === undefined ? undefined : { id, element }
}
export function placeOf(doc: DocReader, address: string): Place | undefined {
  const spot = locate(doc, address)
  return spot === undefined ? undefined : spot.inside?.startsWith('l_') === true ? linkPlace(doc, spot.block, spot.inside) : doc.placeOf(spot.block)
}
export function shownAt(doc: DocReader, place: Place): string | undefined {
  const [first = '', ...rest] = placesIn(place), at = blockIn(doc, place)
  if (at !== undefined) {
    const said = at.element.name === 'w:body' ? 'the document' : describe(doc, at.id, at.element)
    return first !== 'gap' ? said : `the place ${rest.at(-1) === 'start' ? 'at the start of' : 'after'} ${said}`
  }
  if (first === 'title') return 'the title'
  if (first === 'style') return `the style ${styleSaid(doc.formatting.sheet.style(rest.join('/'))?.name ?? rest.join('/'))}`
  return first === 'part' ? 'the settings of the document' : undefined
}
export const placeAt = (doc: DocReader, id: string | undefined): Place | undefined => { const block = readBlockId(id); return block === undefined || doc.find(block) === undefined ? undefined : placeFrom(doc.placeOf(block)) }
