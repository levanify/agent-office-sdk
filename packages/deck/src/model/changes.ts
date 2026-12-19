import { z } from 'zod'
import { Amount, ArtifactId, KeptXml, UserText, listOf, placeFrom, record, refuse, some, type NonEmpty, type Refusal, type Touch } from '@office/core'
import { elementsOf, type Element } from '@office/ooxml'
import { ChartStep, Link, LinkId, Source, SourceId, applyChartStep, chartStepTouches, whyNotChartStep } from '@office/draw'
import { placeAt } from './address.ts'
import { cellPlace } from './cells.ts'
import type { Deck, DeckReader } from './deck.ts'
import { KeptBytes, ShapeId, SlideId, TableColumnId, TableRowId } from './ids.ts'
import { applyParagraph, hasParagraph, paragraphTouches } from './note-paragraphs.ts'
import { base64, fromBase64 } from './encoding.ts'
import { ownId } from './names.ts'
import { bytesPart, copyOfPart, keptXml, readKept, treePart, type Part } from './parts.ts'
import { putPiece, putSlidePiece, readPiece, readSlidePiece, shapePieces, slidePieces } from './pieces.ts'
import { kindOfRelation, readReference, referencesIn } from './relations.ts'
import { changeShape, everyShape, seatShape, seated, shapeAt } from './shape-tree.ts'
import { placeholderOf } from './shapes.ts'
import { Section, SlideEntry, slideBetween } from './slides.ts'
import { tableIn } from './table-ids.ts'

const Relations = listOf(record({ id: UserText, type: UserText, target: UserText, external: z.boolean(), referenced: z.boolean() }))
const CellAt = record({ row: TableRowId, column: TableColumnId })
const slideSeat = { after: z.union([SlideId, z.enum(['start', 'end'])]), before: z.union([SlideId, z.literal('end')]).optional() } as const
const seat = { group: ShapeId.optional(), after: ShapeId.optional(), before: z.union([ShapeId, z.literal('end')]).optional() } as const
export const DeckChange = z.discriminatedUnion('kind', [
  record({ kind: z.literal('title'), title: UserText }),
  record({ kind: z.literal('shapePiece'), slide: SlideId, shape: ShapeId, piece: z.enum(shapePieces), cell: CellAt.optional(), xml: KeptXml }),
  record({ kind: z.literal('slidePiece'), slide: SlideId, piece: z.enum(slidePieces), xml: KeptXml }),
  record({ kind: z.literal('addShape'), slide: SlideId, ...seat, xml: KeptXml }),
  record({ kind: z.literal('removeShape'), slide: SlideId, shape: ShapeId }),
  record({ kind: z.literal('moveShape'), slide: SlideId, shape: ShapeId, ...seat }),
  record({ kind: z.literal('addSlide'), entry: SlideEntry, ...slideSeat }),
  record({ kind: z.literal('removeSlide'), slide: SlideId }),
  record({ kind: z.literal('moveSlide'), slide: SlideId, ...slideSeat }),
  record({ kind: z.literal('setSections'), sections: listOf(Section), slides: listOf(record({ slide: SlideId, section: UserText.optional() })) }),
  record({ kind: z.literal('relate'), path: UserText, relation: UserText, type: UserText, target: UserText.optional() }),
  record({ kind: z.literal('addPart'), path: UserText, type: UserText, relations: Relations, xml: KeptXml.optional(), base64: KeptBytes.optional(), from: ArtifactId.optional() }),
  record({ kind: z.literal('copyPart'), from: UserText, path: UserText, renamed: listOf(record({ from: UserText, to: UserText })) }),
  record({ kind: z.literal('dropPart'), path: UserText }),
  record({ kind: z.literal('link'), id: LinkId, link: Link.optional() }),
  record({ kind: z.literal('source'), id: SourceId, source: Source.optional() }),
  record({ kind: z.literal('partXml'), path: UserText, xml: KeptXml }),
  record({ kind: z.literal('noteParagraph'), path: UserText, paragraph: UserText, after: UserText.optional(), xml: KeptXml.optional() }),
  record({ kind: z.literal('chart'), step: ChartStep }),
])
export type DeckChange = z.infer<typeof DeckChange>
export const Stayed = z.enum(['notes', 'books', 'hidden', 'cut off', 'pictures', 'comments'])
export type Stayed = z.infer<typeof Stayed>
export const DeckChanges = record({ changes: listOf(DeckChange), count: Amount.optional(), stayed: listOf(Stayed).optional() })
export type DeckChanges = z.infer<typeof DeckChanges>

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
const targetsOf = (part: Part): readonly string[] => [...part.relations.filter((r) => !r.external && (part.content.kind === 'bytes' || !r.referenced)).map((r) => r.target), ...(part.content.kind === 'tree' ? referencesIn(part.content.tree).map((r) => r.target) : [])]
function stillUsed(deck: DeckReader, leaving: ReadonlySet<string>): ReadonlySet<string> {
  const used = new Set<string>(), waiting = deck.paths.filter((p) => !leaving.has(p))
  for (let path = waiting.pop(); path !== undefined; path = waiting.pop()) {
    const part = deck.part(path)
    if (part === undefined) continue
    for (const target of targetsOf(part)) if (leaving.has(target) && !used.has(target)) { used.add(target); waiting.push(target) }
  }
  return used
}

function applyOne(deck: Deck, change: Exclude<DeckChange, { readonly kind: 'dropPart' }>): readonly DeckChange[] {
  switch (change.kind) {
    case 'title': return [{ kind: 'title', title: UserText.parse(deck.rename(change.title)) }]
    case 'shapePiece': {
      const path = pathOf(deck, change.slide), tree = slideTree(deck, change.slide), before = shapeAt(tree, change.shape)
      if (before === undefined) return []
      deck.putTree(path, changeShape(tree, change.shape, (e) => putPiece(e, change.piece, readKept(change.xml), change.cell)))
      return [{ ...change, xml: keptXml(readPiece(before, change.piece, change.cell)) }]
    }
    case 'slidePiece': {
      const path = pathOf(deck, change.slide), tree = slideTree(deck, change.slide)
      deck.putTree(path, putSlidePiece(tree, change.piece, readKept(change.xml)))
      return [{ ...change, xml: keptXml(readSlidePiece(tree, change.piece)) }]
    }
    case 'addShape': {
      const path = pathOf(deck, change.slide), shape = readKept(change.xml)
      deck.putTree(path, seatShape(slideTree(deck, change.slide), change, shape))
      return [{ kind: 'removeShape', slide: change.slide, shape: ShapeId.parse(shape.attributes[ownId]) }]
    }
    case 'removeShape': {
      const path = pathOf(deck, change.slide), tree = slideTree(deck, change.slide), found = seated(tree, change.shape)
      if (found === undefined) return []
      deck.putTree(path, changeShape(tree, change.shape, () => undefined))
      return [{ kind: 'addShape', slide: change.slide, ...found.seat, xml: keptXml(found.element) }]
    }
    case 'moveShape': {
      const path = pathOf(deck, change.slide), tree = slideTree(deck, change.slide), found = seated(tree, change.shape)
      if (found === undefined) return []
      deck.putTree(path, seatShape(changeShape(tree, change.shape, () => undefined), change, found.element))
      return [{ kind: 'moveShape', slide: change.slide, shape: change.shape, ...found.seat }]
    }
    case 'addSlide': deck.putSlides(slideBetween(deck.slides, change, change.entry)); return [{ kind: 'removeSlide', slide: change.entry.id }]
    case 'removeSlide': {
      const index = deck.slides.findIndex((s) => s.id === change.slide), entry = deck.slides[index]
      if (entry === undefined) return []
      deck.putPart(entry.path, deck.settled(entry.path))
      deck.putSlides(deck.slides.filter((s) => s.id !== change.slide))
      return [{ kind: 'addSlide', entry, after: deck.slides[index - 1]?.id ?? 'start' }]
    }
    case 'moveSlide': {
      const index = deck.slides.findIndex((s) => s.id === change.slide), entry = deck.slides[index], before = deck.slides[index - 1]?.id ?? 'start'
      if (entry === undefined) return []
      deck.putSlides(slideBetween(deck.slides.filter((s) => s.id !== change.slide), change, entry))
      return [{ kind: 'moveSlide', slide: change.slide, after: before }]
    }
    case 'setSections': {
      const named = new Map(change.slides.map((s) => [s.slide, s.section])), before = deck.slides.filter((s) => named.has(s.id)).map((s) => ({ slide: s.id, section: s.section }))
      deck.putSlides(deck.slides.map((s) => (named.has(s.id) ? { ...s, section: named.get(s.id) } : s)))
      return [{ kind: 'setSections', sections: deck.putSections(change.sections), slides: before }]
    }
    case 'relate': {
      const part = deck.part(change.path)
      if (part === undefined) return []
      const before = part.relations.find((r) => r.id === change.relation)
      const relations = change.target === undefined ? part.relations.filter((r) => r !== before)
        : before === undefined ? [...part.relations, { id: change.relation, type: change.type, target: change.target, external: false, referenced: false }]
        : part.relations.map((r) => (r === before ? { ...r, target: change.target ?? r.target } : r))
      deck.putPart(change.path, { ...part, relations })
      return [{ ...change, target: before === undefined ? undefined : UserText.parse(before.target) }]
    }
    case 'addPart': {
      if (deck.part(change.path) !== undefined) return []
      const relations = change.relations
      const part = change.xml === undefined ? bytesPart(change.type, fromBase64(change.base64 ?? ''), relations) : treePart(change.type, readKept(change.xml), relations)
      deck.putPart(change.path, change.from === undefined ? part : { ...part, from: change.from })
      return [{ kind: 'dropPart', path: change.path }]
    }
    case 'copyPart': {
      const from = deck.part(change.from)
      if (from === undefined || deck.part(change.path) !== undefined) return []
      const renamed = new Map<string, string>(change.renamed.map((r) => [r.from, r.to]))
      deck.putPart(change.path, copyOfPart(from, renamed))
      return [{ kind: 'dropPart', path: change.path }]
    }
    case 'link': return [{ kind: 'link', id: change.id, link: deck.margin.putLink(change.id, change.link) }]
    case 'source': return [{ kind: 'source', id: change.id, source: deck.margin.putSource(change.id, change.source) }]
    case 'chart': return [{ kind: 'chart', step: applyChartStep(deck, change.step) }]
    case 'noteParagraph': {
      const tree = deck.tree(change.path), done = tree === undefined ? undefined : applyParagraph(tree, change)
      if (done === undefined) return []
      deck.putTree(change.path, done.tree)
      return [done.back]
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
  const relations = part.relations.map((r) => ({ id: UserText.parse(r.id), type: UserText.parse(r.type), target: UserText.parse(r.target), external: r.external, referenced: r.referenced }))
  const common = { kind: 'addPart', path: UserText.parse(path), type: UserText.parse(part.type), relations, ...(part.from === undefined ? {} : { from: part.from }) } as const
  return part.content.kind === 'bytes' ? { ...common, base64: KeptBytes.parse(base64(part.content.bytes)) } : { ...common, xml: keptXml(part.content.tree) }
}
export function applyChanges(deck: Deck, all: DeckChanges): DeckChanges {
  const back: DeckChange[] = []
  const leaving = new Set<string>(all.changes.flatMap((c) => (c.kind === 'dropPart' ? [c.path] : [])))
  for (const change of all.changes) if (change.kind !== 'dropPart') back.unshift(...applyOne(deck, change))
  const used = leaving.size === 0 ? leaving : stillUsed(deck, leaving)
  for (const path of leaving) {
    const before = used.has(path) ? undefined : deck.putPart(path, undefined)
    if (before !== undefined) back.unshift(addingPart(path, before))
  }
  return { changes: back }
}

export function checkChanges(deck: DeckReader, all: DeckChanges): Refusal<'deleted'> | undefined {
  const newSlides = new Set<string>(), newShapes = new Set<string>(), newParagraphs = new Set<string>()
  for (const change of all.changes) {
    if (change.kind === 'copyPart' && deck.part(change.from) === undefined) return refuse('deleted', 'What should be copied is no longer there')
    if (change.kind === 'chart') { const why = whyNotChartStep(deck, change.step); if (why !== undefined) return refuse('deleted', why.message); continue }
    if (change.kind === 'noteParagraph') {
      const tree = deck.tree(change.path), needs = change.xml === undefined || change.after === undefined ? [change.paragraph] : [change.paragraph, change.after]
      if (tree === undefined || !needs.some((id) => id === 'start' || newParagraphs.has(id) || hasParagraph(tree, id))) return refuse('deleted', 'That paragraph of the notes is no longer there')
      newParagraphs.add(change.paragraph)
      continue
    }
    if (change.kind === 'addSlide') { newSlides.add(change.entry.id); continue }
    if (change.kind === 'addShape') { for (const id of idsIn(readKept(change.xml))) newShapes.add(id) }
    if (!('slide' in change)) continue
    if (newSlides.has(change.slide)) continue
    const entry = deck.slide(change.slide)
    if (entry === undefined) return refuse('deleted', 'That slide is no longer there')
    const shapes = ['shape' in change ? change.shape : undefined, change.kind === 'addShape' || change.kind === 'moveShape' ? change.group : undefined]
    for (const id of shapes) {
      if (id === undefined || newShapes.has(id)) continue
      const shape = shapeAt(deck.tree(entry.path), id)
      if (shape === undefined) return refuse('deleted', 'That shape is no longer there')
      if (change.kind === 'shapePiece' && change.cell !== undefined) {
        const table = tableIn(shape)
        if (table === undefined || cellPlace(table, change.cell) === undefined) return refuse('deleted', 'That cell is no longer there')
      }
    }
  }
  return undefined
}
const idsIn = (e: Element): readonly string[] => [e.attributes[ownId] ?? '', ...elementsOf(e).flatMap(idsIn)]

const isMedia = (type: string): boolean => /^(image|audio|video)\//.test(type)
const join = (...ids: readonly (string | undefined)[]) => placeFrom(ids.filter((id) => id !== undefined).join('/'))
const seatTouches = (at: readonly string[], { after, before }: { readonly after?: string | undefined; readonly before?: string | undefined }): readonly Touch[] => (before === undefined ? [] : [after, before].flatMap((id) => (id === undefined || id === 'start' || id === 'end' ? [] : [{ uses: join(...at, id, 'order'), what: 'format' as const }])))
const boxOf = (shape: Element): string | undefined => { const holder = placeholderOf(shape); return holder === undefined ? undefined : `${holder.attributes['type'] ?? 'obj'}-${holder.attributes['idx'] ?? '0'}` }
function familyOf(deck: DeckReader, slide: SlideId, shape: ShapeId): readonly ShapeId[] {
  const all = everyShape(deck.tree(deck.slide(slide)?.path ?? '')), whole = all.find((s) => s.id === shape)
  return [shape, ...all.filter((s) => whole !== undefined && s.groups.includes(whole.element)).map((s) => s.id)]
}
const leadsTo = (deck: DeckReader, after: Element, before: Element | undefined): readonly Touch[] => {
  const known = new Set(before === undefined ? [] : referencesIn(before).map((r) => r.target))
  return referencesIn(after).flatMap((r) => { const slide = r.external || known.has(r.target) || kindOfRelation(r.type) !== 'slide' ? undefined : deck.slides.find((s) => s.path === r.target); return slide === undefined ? [] : [{ uses: join(slide.id, 'shapes'), what: 'existence' as const }] })
}
function cellsGone(deck: DeckReader, { slide, shape, piece, xml }: Extract<DeckChange, { readonly kind: 'shapePiece' }>, before: Element | undefined): readonly Touch[] {
  const after = piece !== 'table' || before === undefined ? undefined : tableIn(putPiece(before, piece, readKept(xml))), { comments, links, sources } = deck.margin
  return after === undefined ? [] : [...comments, ...links, ...sources].flatMap(({ at }) => {
    const cell = at.startsWith(`${slide}/${shape}/`) ? placeAt(deck, at)?.cell : undefined
    return cell === undefined || cellPlace(after, cell) !== undefined ? [] : [{ writes: join(slide, shape, cell.row, cell.column), what: 'existence' as const }]
  })
}
const holdersOf = (deck: DeckReader, path: string) => deck.slides.flatMap((slide) => [
  ...(deck.related(slide.path, 'notesSlide') === path ? [join(slide.id, 'notes')] : []), ...everyShape(deck.tree(slide.path)).filter((s) => s.element.name !== 'p:grpSp' && referencesIn(s.element).some((r) => r.target === path)).map((s) => join(slide.id, s.id, 'chart')),
])
function touchesOfOne(deck: DeckReader, change: DeckChange): readonly Touch[] {
  switch (change.kind) {
    case 'title': return [{ writes: join('title'), what: 'content' }]
    case 'shapePiece': {
      const { piece, cell } = change, where = piece === 'all' ? join(change.slide, change.shape) : piece === 'cell' ? join(change.slide, change.shape, 'table', cell?.row, cell?.column) : join(change.slide, change.shape, piece)
      const shape = shapeAt(deck.tree(deck.slide(change.slide)?.path ?? ''), change.shape)
      return [{ writes: where, what: piece === 'position' || piece === 'look' ? 'format' : 'content' }, ...leadsTo(deck, readKept(change.xml), shape), ...cellsGone(deck, change, shape)]
    }
    case 'slidePiece': return [{ writes: join(change.slide, change.piece), what: 'format' }]
    case 'addShape': return [{ uses: join(change.slide, 'shapes'), what: 'existence' }, ...leadsTo(deck, readKept(change.xml), undefined), ...(change.group === undefined ? [] : [{ uses: join(change.slide, change.group), what: 'existence' as const }]), ...seatTouches([change.slide], change), ...[boxOf(readKept(change.xml))].flatMap((box) => (box === undefined ? [] : [{ writes: join(change.slide, 'box', box), what: 'meaning' as const }]))]
    case 'removeShape': return familyOf(deck, change.slide, change.shape).map((id) => ({ writes: join(change.slide, id), what: 'existence' }))
    case 'moveShape': return [{ writes: join(change.slide, change.shape, 'order'), what: 'format' }, ...(change.group === undefined ? [] : [{ uses: join(change.slide, change.group), what: 'existence' as const }]), ...seatTouches([change.slide], change)]
    case 'addSlide': return [{ writes: join(change.entry.id), what: 'existence' }, ...(change.entry.section === undefined ? [] : [{ uses: join('sections'), what: 'content' as const }]), ...seatTouches([], change)]
    case 'removeSlide': return [{ writes: join(change.slide), what: 'existence' }]
    case 'moveSlide': return [{ writes: join(change.slide, 'order'), what: 'format' }, ...seatTouches([], change)]
    case 'setSections': return [{ writes: join('sections'), what: 'content' }]
    case 'relate': return [{ writes: join('part', change.path), what: 'content' }, ...(change.target === undefined ? [] : [{ uses: join('part', change.target), what: 'existence' as const }])]
    case 'noteParagraph': return deck.slides.filter((s) => deck.related(s.path, 'notesSlide') === change.path).flatMap((s) => paragraphTouches(s.id, deck.tree(change.path), change))
    case 'partXml': return [{ writes: join('part', change.path), what: 'content' }]
    case 'chart': return []
    case 'link': case 'source': return [{ writes: join(change.id), what: 'content' }]
    case 'addPart': return isMedia(change.type) ? [] : [{ writes: join('part', change.path), what: 'existence' }, ...change.relations.filter((r) => !r.external).map((r): Touch => ({ uses: join('part', r.target), what: 'existence' }))]
    case 'copyPart': return [{ writes: join('part', change.path), what: 'existence' }, { uses: join('part', change.from), what: 'content' }, ...holdersOf(deck, change.from).map((place) => ({ uses: place, what: 'content' as const }))]
    case 'dropPart': return [{ writes: join('part', change.path), what: 'existence' }]
  }
}
function notesTouched(deck: DeckReader, all: DeckChanges): readonly Touch[] {
  return all.changes.flatMap((c): readonly Touch[] => {
    const path = c.kind === 'partXml' ? c.path : c.kind === 'relate' && kindOfRelation(c.type) === 'notesSlide' ? c.path : undefined
    const slide = path === undefined ? undefined : deck.slides.find((s) => s.path === path || deck.related(s.path, 'notesSlide') === path)
    return slide === undefined ? [] : [{ writes: join(slide.id, 'notes'), what: 'content' }]
  })
}
export function touchesOf(deck: DeckReader, all: DeckChanges): NonEmpty<Touch> {
  const touches = new Map([...all.changes.flatMap((c) => (c.kind === 'chart' ? chartStepTouches(deck, c.step) : touchesOfOne(deck, c))), ...notesTouched(deck, all)].map((t) => [JSON.stringify(t), t]))
  return some([...touches.values()]) ?? [{ uses: join('title'), what: 'existence' }]
}
export const newParts = (changes: readonly DeckChange[]): readonly string[] => changes.flatMap((c) => (c.kind === 'addPart' || c.kind === 'copyPart' ? [c.path] : []))
export const targetOf = (value: string | undefined): string | undefined => { const r = readReference(value); return r === undefined || r.external ? undefined : `${kindOfRelation(r.type)} ${r.target}` }
