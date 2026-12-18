import type { UserText } from '@office/core'
import { besideNumber, type PlaceInFile, type WordsThere } from '@office/draw/editor'
import { child, elementsOf, type Element } from '@office/ooxml'
import { addressOf, controlled, describe, footnotesIn, picturesOf, readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'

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
function namesOf(doc: DocReader, id: BlockId, e: Element): readonly string[] {
  const [, table, cell] = /^(table \d+)(?: (row \d+|[A-Z]+\d+))?/.exec(describe(doc, id, e)) ?? [], story = doc.storyOf(id), [note] = story?.pathTo(id) ?? [], noteId = note === undefined ? undefined : idOf(note), own = e.name === 'w:p' ? ['text'] : []
  if (table !== undefined) return cell === undefined ? [table] : [table, cell]
  if (story === undefined || story.path === doc.main) return [describe(doc, id, e)]
  if (noteId !== undefined && (note?.name === 'w:footnote' || note?.name === 'w:endnote')) return [note.name === 'w:footnote' ? describe(doc, noteId, note) : 'endnote', ...own]
  return [story.container.name === 'w:hdr' ? 'header' : 'footer', ...own]
}
export function placeInDocument(doc: DocReader, at: UserText): PlaceInFile | undefined {
  const spot = readSpot(at), address = addressOf(doc, at), link = spot?.inside?.startsWith('l_') === true ? spot.inside : undefined, home = spot === undefined || link === undefined ? undefined : controlled(doc, link, spot.block), id = home?.id ?? spot?.block, e = id === undefined ? undefined : doc.find(id)
  if (address === undefined || id === undefined || e === undefined) return undefined
  const isNote = e.name === 'w:footnote' || e.name === 'w:endnote', p = e.name === 'w:p' ? e : isNote ? [...paragraphsIn(elementsOf(e))][0] : undefined, order = orderOf(doc, id), names = namesOf(doc, id, p ?? e)
  if (spot?.drawing !== undefined) return { order: [...order, picturesOf(doc).findIndex((p) => p.block === id && p.number === spot.drawing)], names: [address] }
  if (p === undefined) return { order, names }
  const { text } = doc.inline(p), marked = link === undefined ? spot?.words : linkedStretch(doc, p, link), words: WordsThere = { text, from: marked?.from ?? 0, to: marked?.to ?? 0 }
  return { order: [...order, words.from], names, words: names[0]?.startsWith('table ') === true ? undefined : link === undefined ? words : besideNumber(words) }
}
