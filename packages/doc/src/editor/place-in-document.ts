import type { UserText } from '@office/core'
import { besideNumber, type PlaceInFile, type WordsThere } from '@office/draw/editor'
import type { Element } from '@office/ooxml'
import { addressOf, describe } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { orderInDocument, seatOf } from '../model/file-order.ts'
import type { BlockId } from '../model/ids.ts'
import { idOf } from '../model/tree.ts'

function namesOf(doc: DocReader, id: BlockId, e: Element): readonly string[] {
  const current = describe(doc, id, e, true)
  const parts = current.match(/table \d+|row \d+|[A-Z]+\d+/g)
  if (current.startsWith('table ') && parts !== null && parts.length > 2) return parts
  const [, table, cell] = /^(table \d+)(?: (row \d+|[A-Z]+\d+))?/.exec(current) ?? [],
    story = doc.storyOf(id),
    [note] = story?.pathTo(id) ?? [],
    noteId = note === undefined ? undefined : idOf(note),
    own = e.name === 'w:p' ? ['text'] : []
  if (table !== undefined) return cell === undefined ? [table] : [table, cell]
  if (story === undefined || story.path === doc.main) return [describe(doc, id, e)]
  if (noteId !== undefined && (note?.name === 'w:footnote' || note?.name === 'w:endnote'))
    return [note.name === 'w:footnote' ? describe(doc, noteId, note) : 'endnote', ...own]
  return [story.container.name === 'w:hdr' ? 'header' : 'footer', ...own]
}
export function placeInDocument(doc: DocReader, at: UserText): PlaceInFile | undefined {
  const seat = seatOf(doc, at),
    address = addressOf(doc, at),
    order = orderInDocument(doc, at)
  if (address === undefined || seat === undefined || order === undefined) return undefined
  const { id, element, paragraph, drawing, link, words: marked } = seat,
    names = namesOf(doc, id, paragraph ?? element)
  if (drawing !== undefined) return { order, names: [address] }
  if (paragraph === undefined) return { order, names }
  const words: WordsThere = { text: doc.inline(paragraph).text, from: marked?.from ?? 0, to: marked?.to ?? 0 }
  return {
    order,
    names,
    words: names[0]?.startsWith('table ') === true ? undefined : link === undefined ? words : besideNumber(words),
  }
}
