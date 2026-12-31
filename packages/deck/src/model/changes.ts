import { Schema } from 'effect'
import {
  oneBy,
  Amount,
  ArtifactId,
  CommentId,
  KeptXml,
  UserText,
  listOf,
  record,
  refuse,
  type Refusal,
} from '@office/core'
import { withAttributes, child, elementsOf, withChild, without, type Element } from '@office/ooxml'
import { ChartStep, Link, LinkId, Source, SourceId, applyChartStep, whyNotChartStep } from '@office/draw'
import { order } from './order.data.ts'
import { cellPlace } from './cells.ts'
import type { Deck, DeckReader } from './deck.ts'
import { KeptBytes, ShapeId, SlideId, TableColumnId, TableRowId } from './ids.ts'
import { applyParagraph, hasParagraph } from './note-paragraphs.ts'
import { base64, fromBase64 } from './encoding.ts'
import { ownId } from './names.ts'
import { bytesPart, copyOfPart, keptXml, readKept, treePart, type Part } from './parts.ts'
import { putPiece, putSlidePiece, readPiece, readSlidePiece, shapePieces, slidePieces } from './pieces.ts'
import { kindOfRelation, readReference, referencesIn } from './relations.ts'
import { seatShapes, seatSlides, type ShapeSeating, type SlideSeating } from './seating.ts'
import { changeShape, shapeAt } from './shape-tree.ts'
import { Section, SlideEntry } from './slides.ts'
import { tableIn } from './table-ids.ts'

const Relations = listOf(
  record({ id: UserText, type: UserText, target: UserText, external: Schema.Boolean, referenced: Schema.Boolean }),
)
const CellAt = record({ row: TableRowId, column: TableColumnId })
const slideSeat = {
  after: Schema.Union([SlideId, Schema.Literals(['start', 'end'])]),
  before: Schema.optional(Schema.Union([SlideId, Schema.Literal('end')])),
} as const
const seat = {
  group: Schema.optional(ShapeId),
  after: Schema.optional(ShapeId),
  before: Schema.optional(Schema.Union([ShapeId, Schema.Literal('end')])),
} as const
export const DeckChange = oneBy('kind', [
  record({ kind: Schema.Literal('firstSlideNumber'), value: Schema.optional(UserText) }),
  record({ kind: Schema.Literal('title'), title: UserText }),
  record({
    kind: Schema.Literal('shapePiece'),
    slide: SlideId,
    shape: ShapeId,
    piece: Schema.Literals(shapePieces),
    cell: Schema.optional(CellAt),
    xml: KeptXml,
  }),
  record({ kind: Schema.Literal('slidePiece'), slide: SlideId, piece: Schema.Literals(slidePieces), xml: KeptXml }),
  record({ kind: Schema.Literal('addShape'), slide: SlideId, ...seat, xml: KeptXml }),
  record({ kind: Schema.Literal('removeShape'), slide: SlideId, shape: ShapeId }),
  record({ kind: Schema.Literal('moveShape'), slide: SlideId, shape: ShapeId, ...seat }),
  record({ kind: Schema.Literal('addSlide'), entry: SlideEntry, ...slideSeat }),
  record({ kind: Schema.Literal('removeSlide'), slide: SlideId }),
  record({ kind: Schema.Literal('moveSlide'), slide: SlideId, ...slideSeat }),
  record({
    kind: Schema.Literal('setSections'),
    sections: listOf(Section),
    slides: listOf(record({ slide: SlideId, section: Schema.optional(UserText) })),
  }),
  record({
    kind: Schema.Literal('relate'),
    path: UserText,
    relation: UserText,
    type: UserText,
    target: Schema.optional(UserText),
  }),
  record({
    kind: Schema.Literal('addPart'),
    path: UserText,
    type: UserText,
    relations: Relations,
    xml: Schema.optional(KeptXml),
    base64: Schema.optional(KeptBytes),
    from: Schema.optional(ArtifactId),
  }),
  record({
    kind: Schema.Literal('copyPart'),
    from: UserText,
    path: UserText,
    renamed: listOf(record({ from: UserText, to: UserText })),
  }),
  record({ kind: Schema.Literal('dropPart'), path: UserText }),
  record({ kind: Schema.Literal('link'), id: LinkId, link: Schema.optional(Link) }),
  record({ kind: Schema.Literal('source'), id: SourceId, source: Schema.optional(Source) }),
  record({ kind: Schema.Literal('commentPlace'), id: CommentId, at: UserText }),
  record({
    kind: Schema.Literal('presentationPiece'),
    piece: Schema.Literals(['p:sldMasterIdLst', 'p:sldSz', 'p:notesMasterIdLst', 'p:handoutMasterIdLst']),
    xml: Schema.optional(KeptXml),
  }),
  record({ kind: Schema.Literal('partXml'), path: UserText, xml: KeptXml }),
  record({
    kind: Schema.Literal('noteParagraph'),
    path: UserText,
    paragraph: UserText,
    after: Schema.optional(UserText),
    xml: Schema.optional(KeptXml),
  }),
  record({ kind: Schema.Literal('chart'), step: ChartStep }),
])
export type DeckChange = typeof DeckChange.Type
export const Stayed = Schema.Literals(['notes', 'books', 'hidden', 'cut off', 'pictures', 'comments'])
export type Stayed = typeof Stayed.Type
export const DeckChanges = record({
  changes: listOf(DeckChange),
  count: Schema.optional(Amount),
  stayed: Schema.optional(listOf(Stayed)),
})
export type DeckChanges = typeof DeckChanges.Type

const pathOf = (deck: DeckReader, slide: SlideId): string => {
  const entry = deck.slide(slide)
  if (entry === undefined) throw new Error('That slide is not in this deck')
  return entry.path
}
const slideTree = (deck: DeckReader, slide: SlideId): Element => {
  const tree = deck.tree(pathOf(deck, slide))
  if (tree === undefined) throw new Error('That slide has no content')
  return tree
}
const targetsOf = (part: Part): readonly string[] => [
  ...part.relations.filter((r) => !r.external && (part.content.kind === 'bytes' || !r.referenced)).map((r) => r.target),
  ...(part.content.kind === 'tree' ? referencesIn(part.content.tree).map((r) => r.target) : []),
]
function stillUsed(deck: DeckReader, leaving: ReadonlySet<string>): ReadonlySet<string> {
  const used = new Set<string>(),
    waiting = deck.paths.filter((p) => !leaving.has(p))
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = deck.part(path)
    if (part === undefined) continue
    for (const target of targetsOf(part))
      if (leaving.has(target) && !used.has(target)) {
        used.add(target)
        waiting.push(target)
      }
  }
  return used
}

type OneChange = Exclude<DeckChange, SlideSeating | ShapeSeating | { readonly kind: 'dropPart' }>
function applyOne(deck: Deck, change: OneChange): readonly DeckChange[] {
  switch (change.kind) {
    case 'title':
      return [{ kind: 'title', title: Schema.decodeUnknownSync(UserText)(deck.rename(change.title)) }]
    case 'shapePiece': {
      const path = pathOf(deck, change.slide),
        tree = slideTree(deck, change.slide),
        before = shapeAt(tree, change.shape)
      if (before === undefined) return []
      deck.putTree(
        path,
        changeShape(tree, change.shape, (e) => putPiece(e, change.piece, readKept(change.xml), change.cell)),
      )
      return [{ ...change, xml: keptXml(readPiece(before, change.piece, change.cell)) }]
    }
    case 'slidePiece': {
      const path = pathOf(deck, change.slide),
        tree = slideTree(deck, change.slide)
      deck.putTree(path, putSlidePiece(tree, change.piece, readKept(change.xml)))
      return [{ ...change, xml: keptXml(readSlidePiece(tree, change.piece)) }]
    }
    case 'setSections': {
      const named = new Map(change.slides.map((s) => [s.slide, s.section]))
      if (deck.sections.length === 0 && change.sections.length > 0 && named.size > 0) {
        let current = change.sections[0]?.id
        for (const entry of deck.slides) {
          if (named.has(entry.id)) current = named.get(entry.id)
          else named.set(entry.id, current)
        }
      }
      const before = deck.slides.filter((s) => named.has(s.id)).map((s) => ({ slide: s.id, section: s.section }))
      deck.putSlides(deck.slides.map((s) => (named.has(s.id) ? { ...s, section: named.get(s.id) } : s)))
      return [{ kind: 'setSections', sections: deck.putSections(change.sections), slides: before }]
    }
    case 'relate': {
      const part = deck.part(change.path)
      if (part === undefined) return []
      const before = part.relations.find((r) => r.id === change.relation)
      const relations =
        change.target === undefined
          ? part.relations.filter((r) => r !== before)
          : before === undefined
            ? [
                ...part.relations,
                { id: change.relation, type: change.type, target: change.target, external: false, referenced: false },
              ]
            : part.relations.map((r) => (r === before ? { ...r, target: change.target ?? r.target } : r))
      deck.putPart(change.path, { ...part, relations })
      return [
        { ...change, target: before === undefined ? undefined : Schema.decodeUnknownSync(UserText)(before.target) },
      ]
    }
    case 'addPart': {
      if (deck.part(change.path) !== undefined) return []
      const relations = change.relations
      const part =
        change.xml === undefined
          ? bytesPart(change.type, fromBase64(change.base64 ?? ''), relations)
          : treePart(change.type, readKept(change.xml), relations)
      deck.putPart(change.path, change.from === undefined ? part : { ...part, from: change.from })
      return [{ kind: 'dropPart', path: change.path }]
    }
    case 'copyPart': {
      const from = deck.settled(change.from)
      if (from === undefined || deck.part(change.path) !== undefined) return []
      const renamed = new Map<string, string>(change.renamed.map((r) => [r.from, r.to]))
      deck.putPart(change.path, copyOfPart(from, renamed))
      return [{ kind: 'dropPart', path: change.path }]
    }
    case 'link':
      return [{ kind: 'link', id: change.id, link: deck.margin.putLink(change.id, change.link) }]
    case 'source':
      return [{ kind: 'source', id: change.id, source: deck.margin.putSource(change.id, change.source) }]
    case 'commentPlace': {
      const comment = deck.margin.comments.find((c) => c.id === change.id)
      if (comment === undefined) return []
      deck.margin.putComment(change.id, { ...comment, at: change.at })
      return [{ ...change, at: comment.at }]
    }
    case 'chart':
      return [{ kind: 'chart', step: applyChartStep(deck, change.step) }]
    case 'noteParagraph': {
      const tree = deck.tree(change.path),
        done = tree === undefined ? undefined : applyParagraph(tree, change)
      if (done === undefined) return []
      deck.putTree(change.path, done.tree)
      return [done.back]
    }
    case 'firstSlideNumber': {
      const tree = deck.tree(deck.main)
      if (!tree) throw Error('This deck has no presentation')
      const previous = tree.attributes['firstSlideNum']
      deck.putTree(deck.main, withAttributes(tree, { firstSlideNum: change.value }))
      return [
        {
          kind: 'firstSlideNumber',
          ...(previous === undefined ? {} : { value: Schema.decodeUnknownSync(UserText)(previous) }),
        },
      ]
    }
    case 'presentationPiece': {
      const tree = deck.tree(deck.main)
      if (tree === undefined) throw new Error('This deck has no main part')
      const original = child(tree, change.piece)
      deck.putTree(
        deck.main,
        change.xml === undefined
          ? without(tree, change.piece)
          : withChild(tree, readKept(change.xml), order.presentation),
      )
      return [{ kind: change.kind, piece: change.piece, ...(original === undefined ? {} : { xml: keptXml(original) }) }]
    }
    case 'partXml': {
      const tree = deck.tree(change.path)
      if (tree === undefined) return []
      deck.putTree(change.path, readKept(change.xml))
      return [{ ...change, xml: keptXml(tree) }]
    }
  }
}
export function addingPart(path: string, part: Part): DeckChange {
  const relations = part.relations.map((r) => ({
    id: Schema.decodeUnknownSync(UserText)(r.id),
    type: Schema.decodeUnknownSync(UserText)(r.type),
    target: Schema.decodeUnknownSync(UserText)(r.target),
    external: r.external,
    referenced: r.referenced,
  }))
  const common = {
    kind: 'addPart',
    path: Schema.decodeUnknownSync(UserText)(path),
    type: Schema.decodeUnknownSync(UserText)(part.type),
    relations,
    ...(part.from === undefined ? {} : { from: part.from }),
  } as const
  return part.content.kind === 'bytes'
    ? { ...common, base64: Schema.decodeUnknownSync(KeptBytes)(base64(part.content.bytes)) }
    : { ...common, xml: keptXml(part.content.tree) }
}
type Run =
  | { readonly of: 'slides'; readonly seats: readonly SlideSeating[] }
  | { readonly of: 'shapes'; readonly slide: SlideId; readonly seats: readonly ShapeSeating[] }
  | { readonly of: 'one change'; readonly change: OneChange }
function runsOf(all: readonly DeckChange[]): readonly Run[] {
  const runs: Run[] = []
  for (const change of all) {
    if (change.kind === 'dropPart') continue
    const last = runs.at(-1)
    if (change.kind === 'addSlide' || change.kind === 'removeSlide' || change.kind === 'moveSlide') {
      const seats = last?.of === 'slides' ? last.seats : []
      runs.splice(seats.length === 0 ? runs.length : -1, 1, { of: 'slides', seats: [...seats, change] })
    } else if (change.kind === 'addShape' || change.kind === 'removeShape' || change.kind === 'moveShape') {
      const seats = last?.of === 'shapes' && last.slide === change.slide ? last.seats : []
      runs.splice(seats.length === 0 ? runs.length : -1, 1, {
        of: 'shapes',
        slide: change.slide,
        seats: [...seats, change],
      })
    } else runs.push({ of: 'one change', change })
  }
  return runs
}
export function applyChanges(deck: Deck, all: DeckChanges): DeckChanges {
  const back: DeckChange[] = []
  const leaving = new Set<string>(all.changes.flatMap((c) => (c.kind === 'dropPart' ? [c.path] : [])))
  for (const run of runsOf(all.changes))
    back.unshift(
      ...(run.of === 'slides'
        ? seatSlides(deck, run.seats)
        : run.of === 'shapes'
          ? seatShapes(deck, pathOf(deck, run.slide), run.slide, run.seats)
          : applyOne(deck, run.change)),
    )
  const used = leaving.size === 0 ? leaving : stillUsed(deck, leaving)
  for (const path of leaving) {
    const before = used.has(path) ? undefined : deck.putPart(path, undefined)
    if (before !== undefined) back.unshift(addingPart(path, before))
  }
  return { changes: back }
}

export function checkChanges(deck: DeckReader, all: DeckChanges): Refusal<'deleted'> | undefined {
  const newSlides = new Set<string>(),
    newShapes = new Set<string>(),
    newParagraphs = new Set<string>()
  for (const change of all.changes) {
    if (change.kind === 'copyPart' && deck.part(change.from) === undefined)
      return refuse('deleted', 'What should be copied is no longer there')
    if (change.kind === 'chart') {
      const why = whyNotChartStep(deck, change.step)
      if (why !== undefined) return refuse('deleted', why.message)
      continue
    }
    if (change.kind === 'noteParagraph') {
      const tree = deck.tree(change.path),
        needs =
          change.xml === undefined || change.after === undefined ? [change.paragraph] : [change.paragraph, change.after]
      if (tree === undefined || !needs.some((id) => id === 'start' || newParagraphs.has(id) || hasParagraph(tree, id)))
        return refuse('deleted', 'That paragraph of the notes is no longer there')
      newParagraphs.add(change.paragraph)
      continue
    }
    if (change.kind === 'addSlide') {
      newSlides.add(change.entry.id)
      continue
    }
    if (change.kind === 'addShape') {
      for (const id of idsIn(readKept(change.xml))) newShapes.add(id)
    }
    if (!('slide' in change)) continue
    if (newSlides.has(change.slide)) continue
    const entry = deck.slide(change.slide)
    if (entry === undefined) return refuse('deleted', 'That slide is no longer there')
    const shapes = [
      'shape' in change ? change.shape : undefined,
      change.kind === 'addShape' || change.kind === 'moveShape' ? change.group : undefined,
    ]
    for (const id of shapes) {
      if (id === undefined || newShapes.has(id)) continue
      const shape = shapeAt(deck.tree(entry.path), id)
      if (shape === undefined) return refuse('deleted', 'That shape is no longer there')
      if (change.kind === 'shapePiece' && change.cell !== undefined) {
        const table = tableIn(shape)
        if (table === undefined || cellPlace(table, change.cell) === undefined)
          return refuse('deleted', 'That cell is no longer there')
      }
    }
  }
  return undefined
}
const idsIn = (e: Element): readonly string[] => [e.attributes[ownId] ?? '', ...elementsOf(e).flatMap(idsIn)]

export const newParts = (changes: readonly DeckChange[]): readonly string[] =>
  changes.flatMap((c) => (c.kind === 'addPart' || c.kind === 'copyPart' ? [c.path] : []))
export const targetOf = (value: string | undefined): string | undefined => {
  const r = readReference(value)
  return r === undefined || r.external ? undefined : `${kindOfRelation(r.type)} ${r.target}`
}
