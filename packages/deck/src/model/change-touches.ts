import { placeFrom, some, type NonEmpty, type Touch } from '@office/core'
import type { Element } from '@office/ooxml'
import { chartStepTouches } from '@office/draw'
import { placeAt } from './address.ts'
import { cellPlace } from './cells.ts'
import type { DeckReader } from './deck.ts'
import type { DeckChanges, DeckChange } from './changes.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { paragraphTouches } from './note-paragraphs.ts'
import { readKept } from './parts.ts'
import { putPiece } from './pieces.ts'
import { kindOfRelation, referencesIn } from './relations.ts'
import { everyShape, shapeAt } from './shape-tree.ts'
import { placeholderOf } from './shapes.ts'
import { tableIn } from './table-ids.ts'

const isMedia = (type: string): boolean => /^(image|audio|video)\//.test(type)
const join = (...ids: readonly (string | undefined)[]) => placeFrom(ids.filter((id) => id !== undefined).join('/'))
const seatTouches = (
  at: readonly string[],
  { after, before }: { readonly after?: string | undefined; readonly before?: string | undefined },
): readonly Touch[] =>
  before === undefined
    ? []
    : [after, before].flatMap((id) =>
        id === undefined || id === 'start' || id === 'end'
          ? []
          : [{ uses: join(...at, id, 'order'), what: 'format' as const }],
      )
const boxOf = (shape: Element): string | undefined => {
  const holder = placeholderOf(shape)
  return holder === undefined ? undefined : `${holder.attributes['type'] ?? 'obj'}-${holder.attributes['idx'] ?? '0'}`
}
function familyOf(deck: DeckReader, slide: SlideId, shape: ShapeId): readonly ShapeId[] {
  const all = everyShape(deck.tree(deck.slide(slide)?.path ?? '')),
    whole = all.find((s) => s.id === shape)
  return [shape, ...all.filter((s) => whole !== undefined && s.groups.includes(whole.element)).map((s) => s.id)]
}
const leadsTo = (deck: DeckReader, after: Element, before: Element | undefined): readonly Touch[] => {
  const known = new Set(before === undefined ? [] : referencesIn(before).map((r) => r.target))
  return referencesIn(after).flatMap((r) => {
    const slide =
      r.external || known.has(r.target) || kindOfRelation(r.type) !== 'slide'
        ? undefined
        : deck.slides.find((s) => s.path === r.target)
    return slide === undefined ? [] : [{ uses: join(slide.id, 'shapes'), what: 'existence' as const }]
  })
}
function cellsGone(
  deck: DeckReader,
  { slide, shape, piece, xml }: Extract<DeckChange, { readonly kind: 'shapePiece' }>,
  before: Element | undefined,
): readonly Touch[] {
  const after = piece !== 'table' || before === undefined ? undefined : tableIn(putPiece(before, piece, readKept(xml))),
    { comments, links, sources } = deck.margin
  return after === undefined
    ? []
    : [...comments, ...links, ...sources].flatMap(({ at }) => {
        const cell = at.startsWith(`${slide}/${shape}/`) ? placeAt(deck, at)?.cell : undefined
        return cell === undefined || cellPlace(after, cell) !== undefined
          ? []
          : [{ writes: join(slide, shape, cell.row, cell.column), what: 'existence' as const }]
      })
}
const holdersOf = (deck: DeckReader, path: string) =>
  deck.slides.flatMap((slide) => [
    ...(deck.related(slide.path, 'notesSlide') === path ? [join(slide.id, 'notes')] : []),
    ...everyShape(deck.tree(slide.path))
      .filter((s) => s.element.name !== 'p:grpSp' && referencesIn(s.element).some((r) => r.target === path))
      .map((s) => join(slide.id, s.id, 'chart')),
  ])
function touchesOfOne(deck: DeckReader, change: DeckChange): readonly Touch[] {
  switch (change.kind) {
    case 'title':
      return [{ writes: join('title'), what: 'content' }]
    case 'shapePiece': {
      const { piece, cell } = change,
        where =
          piece === 'all'
            ? join(change.slide, change.shape)
            : piece === 'cell'
              ? join(change.slide, change.shape, 'table', cell?.row, cell?.column)
              : join(change.slide, change.shape, piece)
      const shape = shapeAt(deck.tree(deck.slide(change.slide)?.path ?? ''), change.shape)
      return [
        { writes: where, what: piece === 'position' || piece === 'look' ? 'format' : 'content' },
        ...leadsTo(deck, readKept(change.xml), shape),
        ...cellsGone(deck, change, shape),
      ]
    }
    case 'slidePiece':
      return [{ writes: join(change.slide, change.piece), what: 'format' }]
    case 'addShape':
      return [
        { uses: join(change.slide, 'shapes'), what: 'existence' },
        ...leadsTo(deck, readKept(change.xml), undefined),
        ...(change.group === undefined ? [] : [{ uses: join(change.slide, change.group), what: 'existence' as const }]),
        ...seatTouches([change.slide], change),
        ...[boxOf(readKept(change.xml))].flatMap((box) =>
          box === undefined ? [] : [{ writes: join(change.slide, 'box', box), what: 'meaning' as const }],
        ),
      ]
    case 'removeShape':
      return familyOf(deck, change.slide, change.shape).map((id) => ({
        writes: join(change.slide, id),
        what: 'existence',
      }))
    case 'moveShape':
      return [
        { writes: join(change.slide, change.shape, 'order'), what: 'format' },
        ...(change.group === undefined ? [] : [{ uses: join(change.slide, change.group), what: 'existence' as const }]),
        ...seatTouches([change.slide], change),
      ]
    case 'addSlide':
      return [
        { writes: join(change.entry.id), what: 'existence' },
        ...(change.entry.section === undefined ? [] : [{ uses: join('sections'), what: 'content' as const }]),
        ...seatTouches([], change),
      ]
    case 'removeSlide':
      return [{ writes: join(change.slide), what: 'existence' }]
    case 'moveSlide':
      return [{ writes: join(change.slide, 'order'), what: 'format' }, ...seatTouches([], change)]
    case 'setSections':
      return [{ writes: join('sections'), what: 'content' }]
    case 'relate':
      return [
        { writes: join('part', change.path), what: 'content' },
        ...(change.target === undefined ? [] : [{ uses: join('part', change.target), what: 'existence' as const }]),
      ]
    case 'noteParagraph':
      return deck.slides
        .filter((s) => deck.related(s.path, 'notesSlide') === change.path)
        .flatMap((s) => paragraphTouches(s.id, deck.tree(change.path), change))
    case 'firstSlideNumber':
      return [{ writes: join('part', deck.main, 'firstSlideNum'), what: 'content' }]
    case 'presentationPiece':
      return [{ writes: join('part', deck.main, change.piece), what: 'content' }]
    case 'partXml':
      return [{ writes: join('part', change.path), what: 'content' }]
    case 'chart':
      return []
    case 'link':
    case 'source':
      return [{ writes: join(change.id), what: 'content' }]
    case 'commentPlace':
      return [{ writes: join('comments', change.id), what: 'content' }]
    case 'addPart':
      return isMedia(change.type)
        ? []
        : [
            { writes: join('part', change.path), what: 'existence' },
            ...change.relations
              .filter((r) => !r.external)
              .map((r): Touch => ({ uses: join('part', r.target), what: 'existence' })),
          ]
    case 'copyPart':
      return [
        { writes: join('part', change.path), what: 'existence' },
        { uses: join('part', change.from), what: 'content' },
        ...holdersOf(deck, change.from).map((place) => ({ uses: place, what: 'content' as const })),
      ]
    case 'dropPart':
      return [{ writes: join('part', change.path), what: 'existence' }]
  }
}
function notesTouched(deck: DeckReader, all: DeckChanges): readonly Touch[] {
  return all.changes.flatMap((c): readonly Touch[] => {
    const path =
      c.kind === 'partXml'
        ? c.path
        : c.kind === 'relate' && kindOfRelation(c.type) === 'notesSlide'
          ? c.path
          : undefined
    const slide =
      path === undefined
        ? undefined
        : deck.slides.find((s) => s.path === path || deck.related(s.path, 'notesSlide') === path)
    return slide === undefined ? [] : [{ writes: join(slide.id, 'notes'), what: 'content' }]
  })
}
export function touchesOf(deck: DeckReader, all: DeckChanges): NonEmpty<Touch> {
  const touches = new Map(
    [
      ...all.changes.flatMap((c) => (c.kind === 'chart' ? chartStepTouches(deck, c.step) : touchesOfOne(deck, c))),
      ...notesTouched(deck, all),
    ].map((t) => [JSON.stringify(t), t]),
  )
  return some([...touches.values()]) ?? [{ uses: join('title'), what: 'existence' }]
}
