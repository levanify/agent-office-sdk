import { child, elementsOf, type Element } from '@office/ooxml'
import { controlled, footnotesIn, picturesOf, readSpot } from './address.ts'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import { idOf } from './tree.ts'

export function linkedStretch(doc: DocReader, paragraph: Element, link: string): { readonly from: number; readonly to: number } | undefined {
  const pieces = doc.inline(paragraph).pieces.filter((x) => x.control !== undefined && child(child(x.control, 'w:sdtPr'), 'w:tag')?.attributes['w:val'] === `office:${link}`), [first] = pieces, last = pieces.at(-1)
  return first === undefined || last === undefined ? undefined : { from: first.from, to: last.to }
}
function orderOf(doc: DocReader, id: BlockId): readonly number[] {
  const story = doc.storyOf(id), path = story?.pathTo(id) ?? [], body = doc.blockAt(id)
  if (story === undefined) return []
  if (body !== undefined) return [0, body]
  return [doc.stories.indexOf(story), ...path.map((e, i) => {
    const own = idOf(e), above = path[i - 1], note = own === undefined ? -1 : footnotesIn(doc).indexOf(own)
    return note >= 0 ? note : (i === 0 && own !== undefined ? doc.blockAt(own) : undefined) ?? elementsOf(above ?? story.container).indexOf(e)
  })]
}
export interface Seat { readonly id: BlockId; readonly element: Element; readonly paragraph: Element | undefined; readonly drawing: string | undefined; readonly words: { readonly from: number; readonly to: number } | undefined; readonly link: string | undefined }
export function seatOf(doc: DocReader, at: string): Seat | undefined {
  const spot = readSpot(at), link = spot?.inside?.startsWith('l_') === true ? spot.inside : undefined, home = spot === undefined || link === undefined ? undefined : controlled(doc, link, spot.block), id = home?.id ?? spot?.block, element = id === undefined ? undefined : doc.find(id)
  if (id === undefined || element === undefined) return undefined
  const isNote = element.name === 'w:footnote' || element.name === 'w:endnote', paragraph = element.name === 'w:p' ? element : isNote ? [...paragraphsIn(elementsOf(element))][0] : undefined
  return { id, element, paragraph, drawing: spot?.drawing, link, words: paragraph === undefined ? undefined : link === undefined ? spot?.words : linkedStretch(doc, paragraph, link) }
}
export function orderInDocument(doc: DocReader, at: string): readonly number[] | undefined {
  const seat = seatOf(doc, at)
  if (seat === undefined) return undefined
  const { id, paragraph, drawing, words } = seat, order = orderOf(doc, id)
  return drawing !== undefined ? [...order, picturesOf(doc).findIndex((p) => p.block === id && p.number === drawing)] : paragraph === undefined ? order : [...order, words?.from ?? 0]
}
