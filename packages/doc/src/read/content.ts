import { isRefusal, type CellReply, type Refusal } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { describe, footnotesIn, picturesIn, picturesOf, type Picture } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, type Block } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { fieldName } from '../model/inline.ts'
import { idOf } from '../model/tree.ts'
import { kindOfBlock, pictureWords, tableRows, textInside, textOfBlock, wordsIn } from './block-words.ts'
import type { PageNumbers } from './outline.ts'
import { reachOf } from './reach.ts'

export interface TextEntry { readonly place: string; readonly text: string; readonly id: string; readonly kind: string }
export interface Content { readonly text: Iterable<TextEntry>; readonly cells?: readonly (readonly CellReply[])[]; readonly range?: string }
const typed = (value: string): CellReply => ({ state: 'typed', value })

type Count = (picture: Picture) => string
function counting(doc: DocReader): Count {
  const seen = { picture: 0, chart: 0 }, names = new Map<string, string>()
  for (const p of picturesOf(doc)) { const kind = p.chart ? 'chart' : 'picture'; names.set(`${p.block}/${p.number}`, `${kind} ${++seen[kind]}`) }
  return (p) => names.get(`${p.block}/${p.number}`) ?? `${p.block}/d${p.number}`
}
function pictureEntries(doc: DocReader, e: Element, count: Count): readonly TextEntry[] {
  return [...paragraphsIn([e])].flatMap((p) => { const id = idOf(p); return id === undefined ? [] : picturesIn(doc, p, id).map((x): TextEntry => ({ place: count(x), id: `${id}/d${x.number}`, kind: x.chart ? 'chart' : 'picture', text: pictureWords(doc, x) })) })
}
const entry = (doc: DocReader, place: string, id: BlockId, e: Element): TextEntry => ({ place, id, kind: kindOfBlock(doc, id, e), text: textOfBlock(doc, e) })
function* ofBlocks(doc: DocReader, blocks: readonly Block[]): Generator<TextEntry> {
  const count = counting(doc)
  for (const b of blocks) { const own = entry(doc, `${b.kind} ${b.number}`, b.id, b.element); if (wordsIn(own.text) !== '') yield own; yield* pictureEntries(doc, b.element, count) }
}
const noteEntry = (doc: DocReader, place: string, id: BlockId, e: Element): TextEntry => { const own = entry(doc, place, id, e); return { ...own, text: own.text.trimStart() } }
export function notesIn(doc: DocReader): readonly TextEntry[] {
  const feet = footnotesIn(doc), ends = doc.story(doc.related('endnotes') ?? '')?.blocks ?? []
  return [
    ...feet.flatMap((id, i) => { const note = doc.find(id); return note === undefined ? [] : [noteEntry(doc, `footnote ${i + 1}`, id, note)] }),
    ...ends.flatMap((note) => { const id = idOf(note); return id === undefined || note.attributes['w:type'] !== undefined || wordsIn(textInside(doc, note)) === '' ? [] : [noteEntry(doc, id, id, note)] }),
  ]
}
const total: ReadonlySet<string> = new Set(['NUMPAGES'])
export const countsPages = (doc: DocReader): boolean => doc.stories.some((s) => isEdge(s.container) && [...paragraphsIn(s.blocks)].some((p) => doc.holds(p).fields && doc.inline(p).pieces.some((x) => x.field !== undefined && total.has(fieldName(x.field.code)))))
function withTotal(doc: DocReader, block: Element, pages: PageNumbers | undefined): string {
  if (pages === undefined || block.name !== 'w:p' || !doc.holds(block).fields) return textOfBlock(doc, block)
  const { pieces } = doc.inline(block)
  return pieces.map((x, i) => (x.deleted !== undefined ? '' : x.field === undefined || !total.has(fieldName(x.field.code)) ? x.text : x.field.start === pieces[i - 1]?.field?.start ? '' : String(pages.count))).join('').replaceAll('\v', '\n')
}
const isEdge = (e: Element): boolean => e.name === 'w:hdr' || e.name === 'w:ftr'
export function edgesIn(doc: DocReader, pages?: PageNumbers): readonly TextEntry[] {
  return doc.stories.filter((s) => isEdge(s.container)).flatMap((s) => s.blocks.flatMap((b) => { const id = idOf(b), text = withTotal(doc, b, pages); return id === undefined || wordsIn(text) === '' ? [] : [{ place: id, id, kind: s.container.name === 'w:hdr' ? 'header' : 'footer', text }] }))
}
export function* everyEntry(doc: DocReader, pages?: PageNumbers): Generator<TextEntry> {
  yield* ofBlocks(doc, doc.blocks)
  yield* notesIn(doc)
  yield* edgesIn(doc, pages)
}

export function contentOf(doc: DocReader, place: string | undefined, pages?: PageNumbers): Content | Refusal<'invalid'> {
  if (place === undefined) return { text: everyEntry(doc, pages) }
  const at = reachOf(doc, place)
  if (isRefusal(at)) return at
  if (at.kind === 'blocks') return { text: ofBlocks(doc, at.blocks) }
  const { id, element } = at, address = describe(doc, id, element), story = doc.storyOf(id), own = (element.name === 'w:footnote' || element.name === 'w:endnote' ? noteEntry : entry)(doc, address, id, element), text = [story !== undefined && isEdge(story.container) ? { ...own, text: withTotal(doc, element, pages) } : own, ...pictureEntries(doc, element, counting(doc))]
  if (element.name === 'w:tbl') return { text, cells: tableRows(doc, element).map((row) => row.map(typed)), range: address }
  if (element.name !== 'w:tc') return { text }
  const inside = [...paragraphsIn(elementsOf(element))].flatMap((p) => { const own = idOf(p); return own === undefined ? [] : [entry(doc, describe(doc, own, p), own, p)] })
  return { text: inside.length > 1 ? [...text, ...inside] : text, cells: [[typed(textInside(doc, element))]], range: address }
}
