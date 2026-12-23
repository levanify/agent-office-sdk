import { diagramDetails } from '../model/word-hierarchy.ts'
import { isRefusal, type Place, type Refusal, type Role } from '@office/core'
import type { SessionRead, SourceKind, TraceStep } from '@office/draw'
import { addressOf, readSpot } from '../model/address.ts'
import { cellLayout, type PagesForCells } from './cell-layout.ts'
import type { DocReader } from '../model/doc.ts'
import { lineNumbersOf, type LineNumbers } from '../model/line-numbers.ts'
import { sectionOf } from '../model/measures.ts'
import { taskOf, type Task } from '../model/list-task.ts'
import { scriptOf, textBackground } from '../model/run-format.ts'
import { drawingDetails } from '../model/word-drawing.ts'
import { pictureLayout } from '../model/picture-wrap.ts'
import { readBlockId } from '../model/ids.ts'
import { contentOf, type Content, type TextEntry } from './content.ts'
import { fieldsFor, type WordField } from '../model/word-fields.ts'
import { changes, readerFor } from './for-role.ts'
import { aboutFragment, fragmentsIn } from '../model/fragments.ts'
import { slotEntries } from '../model/template-slots.ts'
import { markOf } from './marks.ts'
import { outlineOf, type OutlineEntry, type PageNumbers } from './outline.ts'
import { placeAt, placeOf } from './places.ts'
import { proofread, type Proof, type ProofreadAsk } from './proofread.ts'
import { partOf, reachOf } from './reach.ts'
import { statistics, type Statistics, type StatisticsAsk } from './statistics.ts'
import { traceOf } from './trace.ts'

export interface ReadAsk extends Pick<SessionRead, 'historyDisplay'> {
  readonly what: 'outline' | 'content' | 'object' | 'comments' | 'trace'
  readonly place: string | undefined
  readonly after: string | undefined
  readonly limit: number
  readonly role: Role
  readonly only?: SourceKind | undefined
}
export interface ReadComment {
  readonly id: string
  readonly place: string
  readonly by: string
  readonly text: string
  readonly open: boolean
  readonly at?: string
  readonly replyTo?: string
}
export interface DocumentPart extends Partial<Omit<Content, 'text'>> {
  readonly proof?: Proof
  readonly statistics?: Statistics
  readonly text?: readonly TextEntry[]
  readonly objects?: readonly DocumentObject[]
  readonly outline?: readonly OutlineEntry[]
  readonly comments?: readonly ReadComment[]
  readonly sources?: readonly TraceStep[]
  readonly marks: ReadonlyMap<Place, string>
  readonly next?: string
}
interface FontRange {
  readonly from: number
  readonly to: number
  readonly font: string
  readonly size: number
  readonly bold: boolean
  readonly italic: boolean
  readonly colour?: string
  readonly strike?: boolean
  readonly raised?: 'super' | 'sub'
  readonly highlight?: string
}
interface DocumentObject extends TextEntry {
  readonly wordFields?: readonly WordField[]
  readonly fragment?: ReturnType<typeof aboutFragment>['fragment']
  readonly slot?: ReturnType<typeof slotEntries>[number]['slot']
  readonly diagram?: NonNullable<ReturnType<typeof diagramDetails>>
  readonly documentDrawing?: NonNullable<ReturnType<typeof drawingDetails>>
  readonly documentPicture?: NonNullable<ReturnType<typeof pictureLayout>>
  readonly documentCell?: NonNullable<ReturnType<typeof cellLayout>>
  readonly runs?: readonly FontRange[]
  readonly task?: Task
  readonly lineNumbers?: LineNumbers & { readonly suppressed: boolean }
}
function objectOf(
  doc: DocReader,
  entry: TextEntry,
  original: boolean,
  pagesFor: PagesForCells | undefined,
): DocumentObject {
  if (!original && entry.kind === 'picture') {
    const documentPicture = pictureLayout(doc, entry.id)
    if (documentPicture !== undefined) return { ...entry, documentPicture }
    const diagram = diagramDetails(doc, entry.id)
    if (diagram) return { ...entry, diagram }
    const documentDrawing = drawingDetails(doc, entry.id)
    return documentDrawing === undefined ? entry : { ...entry, documentDrawing }
  }
  const id = readBlockId(entry.id),
    index = id === undefined ? undefined : doc.blockAt(id)
  if (!original && id !== undefined && entry.kind === 'table cell') {
    const documentCell = cellLayout(doc, id, pagesFor)
    return documentCell === undefined ? entry : { ...entry, documentCell }
  }
  const block = index === undefined ? undefined : doc.blocks[index]
  if (block?.kind !== 'paragraph' || block.id !== entry.id) return entry
  const inline = doc.inline(block.element)
  if (inline.text.replaceAll('\v', '\n') !== entry.text) return entry
  const runs = inline.pieces.flatMap(({ deleted, from, to, run }) => {
    if (deleted !== undefined || from === to || run === undefined) return []
    const look = doc.formatting.run(run, block.element)
    const { font, size, bold, italic, colour } = look,
      highlight = textBackground(look),
      raised = scriptOf(look)
    return [
      {
        from,
        to,
        font,
        size,
        bold,
        italic,
        ...(colour === undefined ? {} : { colour }),
        ...(look.strike || look.doubleStrike ? { strike: true } : {}),
        ...(raised === undefined ? {} : { raised }),
        ...(highlight === undefined ? {} : { highlight }),
      },
    ]
  })
  const task = taskOf(block.element, entry.text)
  const rule = lineNumbersOf(sectionOf(doc, block.id)?.properties)
  return {
    ...entry,
    runs,
    ...(rule === undefined
      ? {}
      : { lineNumbers: { ...rule, suppressed: doc.formatting.paragraph(block.element).suppressLineNumbers } }),
    ...(task === undefined ? {} : { task }),
  }
}
interface Cut<T> {
  readonly items: readonly T[]
  readonly next: { readonly next?: string }
}
function cut<T>(all: Iterable<T>, { after, limit }: ReadAsk): Cut<T> {
  const from = after === undefined ? 0 : Number(after),
    end = from + limit,
    items: T[] = []
  let at = 0
  for (const item of all) {
    if (at >= end) return { items, next: { next: String(end) } }
    if (at >= from) items.push(item)
    at++
  }
  return { items, next: {} }
}
const marksOf = (doc: DocReader, places: readonly (Place | undefined)[]): ReadonlyMap<Place, string> =>
  new Map(
    places.flatMap((place) => {
      const mark = place === undefined ? undefined : markOf(doc, place)
      return place === undefined || mark === undefined ? [] : [[place, mark] as const]
    }),
  )
const blockOf = (doc: DocReader, id: string | undefined): Place | undefined => placeAt(doc, id?.split('/')[0])

export function read(
  full: DocReader,
  asked: ReadAsk | StatisticsAsk | ProofreadAsk,
  pages?: PageNumbers,
  pagesFor?: PagesForCells,
): DocumentPart | Refusal {
  if (asked.what === 'proofread') {
    const result = proofread(full, asked)
    return isRefusal(result) ? result : { proof: result, marks: new Map() }
  }
  const doc = readerFor(full, asked.role)
  if (asked.what === 'statistics') {
    const result = statistics(doc, asked)
    return isRefusal(result) ? result : { statistics: result, marks: new Map() }
  }
  const ask = { ...asked, place: partOf(doc, asked.place) }
  const original = ask.historyDisplay === '2026-12-19'
  switch (ask.what) {
    case 'outline': {
      const all = outlineOf(doc, ask.place, pages, original)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return {
        outline: items,
        marks: marksOf(
          doc,
          items.map((o) => blockOf(doc, o.id)),
        ),
        ...next,
      }
    }
    case 'object':
    case 'content': {
      if (ask.what === 'object' && ask.place === '@fragments' && !original && changes(ask.role)) {
        const { items, next } = cut(fragmentsIn(doc), ask)
        const listed = items.map((f) => ({ id: f.name, place: '@fragments', kind: 'fragment', ...aboutFragment(f) }))
        return { objects: listed, marks: new Map(), ...next }
      }
      if (ask.what === 'object' && ask.place === '@slots' && !original && changes(ask.role)) {
        const { items, next } = cut(slotEntries(doc), ask)
        return { objects: items, marks: new Map(), ...next }
      }
      const all = contentOf(doc, ask.place, pages, original)
      if (isRefusal(all)) return all
      const { items, next } = cut(all.text, ask),
        here = ask.place === undefined ? undefined : placeOf(doc, ask.place)
      const inspect = ask.what === 'object' && !original && changes(ask.role) ? fieldsFor(doc) : undefined
      const object = (entry: TextEntry): DocumentObject => {
        const shown = ask.place === undefined ? entry : objectOf(doc, entry, original, pagesFor)
        const id = inspect === undefined ? undefined : readBlockId(entry.id)
        const p = id === undefined ? undefined : doc.find(id)
        const fields = p === undefined || p.name !== 'w:p' ? undefined : inspect?.(p)
        return fields === undefined || fields.length === 0 ? shown : { ...shown, wordFields: fields.map((f) => f.info) }
      }
      return {
        ...(ask.what === 'object' ? { objects: items.map(object) } : { ...all, text: items }),
        marks: marksOf(doc, [here, ...items.map((t) => blockOf(doc, t.id))]),
        ...next,
      }
    }
    case 'comments': {
      const all = commentsOf(doc, ask)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return { comments: items, marks: new Map(), ...next }
    }
    case 'trace': {
      const all = traceOf(doc, ask.place, ask.only, original)
      if (isRefusal(all)) return all
      const { items, next } = cut(all, ask)
      return {
        sources: items,
        marks: marksOf(
          doc,
          items.map((s) => placeOf(doc, s.place)),
        ),
        ...next,
      }
    }
  }
}
function commentsOf(doc: DocReader, { role, place, historyDisplay }: ReadAsk): readonly ReadComment[] | Refusal {
  const only = place === undefined ? undefined : reachOf(doc, place)
  if (isRefusal(only)) return only
  if (role === 'viewer') return []
  const inside =
    only === undefined ? undefined : new Set<string>(only.kind === 'blocks' ? only.blocks.map((b) => b.id) : [only.id])
  const near = (at: string): boolean => {
    const block = readSpot(at)?.block
    return (
      inside === undefined ||
      (block !== undefined &&
        doc
          .placeOf(block)
          .split('/')
          .some((id) => inside.has(id)))
    )
  }
  return doc.margin.comments
    .filter((c) => near(c.at))
    .flatMap((c) => {
      const at = addressOf(doc, c.at, historyDisplay === '2026-12-19') ?? 'A place that was deleted'
      return [
        { id: c.id, place: at, by: c.byName, text: c.text, open: c.open, at: c.when },
        ...c.replies.map((r) => ({
          id: r.id,
          place: at,
          by: r.byName,
          text: r.text,
          open: c.open,
          at: r.when,
          replyTo: c.id,
        })),
      ]
    })
}
