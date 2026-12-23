import { subjectInfo, type SortLanguage } from '../model/index-marks.ts'
import { publicationInfo } from '../model/publication.ts'
import { isRefusal, type PublicationEntry, type CellReply, type Refusal } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { describe, footnotesIn, picturesIn, picturesOf, type Picture } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { paragraphsIn, type Block } from '../model/flow.ts'
import type { BlockId } from '../model/ids.ts'
import { fieldName } from '../model/inline.ts'
import { fieldSeats } from '../model/field-results.ts'
import { fieldLocked, livePages, type LiveField } from '../model/page-fields.ts'
import { idOf } from '../model/tree.ts'
import { isSeparator } from '../model/what-is-drawn.ts'
import { kindOfBlock, pictureWords, tableRows, textInside, textOfBlock, wordsIn } from './block-words.ts'
import type { PageNumbers } from './outline.ts'
import { reachOf } from './reach.ts'

export interface TextEntry {
  readonly subjectMarks?: readonly { readonly levels: readonly string[]; readonly name: string }[]
  readonly subjectCollation?: SortLanguage
  readonly subjectEntry?: { readonly label: string; readonly destinations: readonly string[] }
  readonly publications?: readonly PublicationEntry[]
  readonly citations?: readonly string[]
  readonly place: string
  readonly text: string
  readonly id: string
  readonly kind: string
}
export interface Content {
  readonly text: Iterable<TextEntry>
  readonly cells?: readonly (readonly CellReply[])[]
  readonly range?: string
}
const typed = (value: string): CellReply => ({ state: 'typed', value })

type Count = (picture: Picture) => string
function counting(doc: DocReader): Count {
  const seen = { picture: 0, chart: 0 },
    names = new Map<string, string>()
  for (const p of picturesOf(doc)) {
    const kind = p.chart ? 'chart' : 'picture'
    names.set(`${p.block}/${p.number}`, `${kind} ${++seen[kind]}`)
  }
  return (p) => names.get(`${p.block}/${p.number}`) ?? `${p.block}/d${p.number}`
}
function pictureEntries(doc: DocReader, e: Element, count: Count, original: boolean): readonly TextEntry[] {
  return [...paragraphsIn([e])].flatMap((p) => {
    const id = idOf(p)
    return id === undefined
      ? []
      : picturesIn(doc, p, id).map((x): TextEntry => ({
          place: count(x),
          id: `${id}/d${x.number}`,
          kind: x.chart ? 'chart' : 'picture',
          text: pictureWords(doc, x, original),
        }))
  })
}
const entry = (doc: DocReader, place: string, id: BlockId, e: Element, live?: LiveField): TextEntry => ({
  place,
  id,
  kind: kindOfBlock(doc, id, e),
  text: textOfBlock(doc, e, live),
  ...(e.name === 'w:p' ? { ...publicationInfo(e), ...subjectInfo(e) } : {}),
})
function* ofBlocks(
  doc: DocReader,
  blocks: readonly Block[],
  original: boolean,
  live?: LiveField,
): Generator<TextEntry> {
  const count = counting(doc)
  for (const b of blocks) {
    const own = entry(doc, `${b.kind} ${b.number}`, b.id, b.element, live)
    if (wordsIn(own.text) !== '') yield own
    yield* pictureEntries(doc, b.element, count, original)
  }
}
const noteEntry = (doc: DocReader, place: string, id: BlockId, e: Element, live?: LiveField): TextEntry => {
  const own = entry(doc, place, id, e, live)
  return { ...own, text: own.text.trimStart() }
}
export function notesIn(doc: DocReader, live?: LiveField): readonly TextEntry[] {
  const feet = footnotesIn(doc),
    ends = doc.story(doc.related('endnotes') ?? '')?.blocks ?? []
  return [
    ...feet.flatMap((id, i) => {
      const note = doc.find(id)
      return note === undefined ? [] : [noteEntry(doc, `footnote ${i + 1}`, id, note, live)]
    }),
    ...ends.flatMap((note) => {
      const id = idOf(note)
      return id === undefined || isSeparator(note) || wordsIn(textInside(doc, note)) === ''
        ? []
        : [noteEntry(doc, id, id, note, live)]
    }),
  ]
}
const paged: ReadonlySet<string> = new Set(['NUMPAGES', 'PAGEREF'])
const bodyCounters: ReadonlySet<string> = new Set(['PAGE', 'SECTIONPAGES'])
export function countsPages(doc: DocReader): boolean {
  for (const story of doc.stories)
    for (const block of story.blocks) {
      if (!doc.holds(block).fields) continue
      for (const paragraph of paragraphsIn([block])) {
        if (!doc.holds(paragraph).fields) continue
        for (const field of fieldSeats(paragraph)) {
          if (fieldLocked(field)) continue
          const name = fieldName(field.code)
          if (paged.has(name) || (story.path === doc.main && bodyCounters.has(name))) return true
        }
      }
    }
  return false
}
const liveIn = (doc: DocReader, pages: PageNumbers | undefined): LiveField | undefined =>
  pages === undefined ? undefined : livePages(doc, pages.numberOf, pages.count, pages.countersAt)
const referredTo = (doc: DocReader): ReadonlySet<string | undefined> =>
  new Set(
    doc.sections.flatMap((s) =>
      elementsOf(s.properties).flatMap((e) =>
        e.name === 'w:headerReference' || e.name === 'w:footerReference'
          ? [doc.relation(doc.main, e.attributes['r:id'])?.target]
          : [],
      ),
    ),
  )
export function edgesIn(doc: DocReader, live?: LiveField): readonly TextEntry[] {
  const shown = referredTo(doc)
  return doc.stories
    .filter((s) => shown.has(s.path))
    .flatMap((s) =>
      s.blocks.flatMap((b) => {
        const id = idOf(b),
          text = textOfBlock(doc, b, live)
        return id === undefined || wordsIn(text) === ''
          ? []
          : [{ place: id, id, kind: s.container.name === 'w:hdr' ? 'header' : 'footer', text }]
      }),
    )
}
export function* everyEntry(doc: DocReader, pages?: PageNumbers, original = false): Generator<TextEntry> {
  const live = liveIn(doc, pages)
  yield* ofBlocks(doc, doc.blocks, original, live)
  yield* notesIn(doc, live)
  yield* edgesIn(doc, live)
}

export function contentOf(
  doc: DocReader,
  place: string | undefined,
  pages?: PageNumbers,
  original = false,
): Content | Refusal<'invalid'> {
  if (place === undefined) return { text: everyEntry(doc, pages, original) }
  const at = reachOf(doc, place),
    live = liveIn(doc, pages)
  if (isRefusal(at)) return at
  if (at.kind === 'blocks') return { text: ofBlocks(doc, at.blocks, original, live) }
  const { id, element } = at,
    address = describe(doc, id, element, !original),
    own = (element.name === 'w:footnote' || element.name === 'w:endnote' ? noteEntry : entry)(
      doc,
      address,
      id,
      element,
      live,
    ),
    text = [own, ...pictureEntries(doc, element, counting(doc), original)]
  if (element.name === 'w:tbl')
    return { text, cells: tableRows(doc, element, live).map((row) => row.map(typed)), range: address }
  if (element.name !== 'w:tc') return { text }
  const inside = [...paragraphsIn(elementsOf(element))].flatMap((p) => {
    const own = idOf(p)
    return own === undefined ? [] : [entry(doc, describe(doc, own, p, !original), own, p, live)]
  })
  return {
    text: inside.length > 1 ? [...text, ...inside] : text,
    cells: [[typed(textInside(doc, element, live))]],
    range: address,
  }
}
