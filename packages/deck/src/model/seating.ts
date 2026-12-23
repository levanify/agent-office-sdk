import type { Element } from '@office/ooxml'
import type { DeckChange } from './changes.ts'
import type { Deck } from './deck.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { keptXml, readKept } from './parts.ts'
import { changeShape, everyShape, idOfShape, seatShape, shapeAt } from './shape-tree.ts'
import { sectionAfter } from './sections.ts'
import { slideBetween } from './slides.ts'

export type SlideSeating = Extract<DeckChange, { readonly kind: 'addSlide' | 'removeSlide' | 'moveSlide' }>
export type ShapeSeating = Extract<DeckChange, { readonly kind: 'addShape' | 'removeShape' | 'moveShape' }>

interface SeatLeft<Id extends string> {
  readonly after: Id | undefined
  readonly before: Id | 'end'
}
function seatLeft<Id extends string>(siblings: readonly Id[], id: Id, left: ReadonlySet<Id>): SeatLeft<Id> {
  const at = siblings.indexOf(id)
  return { after: siblings[at - 1], before: siblings.slice(at + 1).find((next) => !left.has(next)) ?? 'end' }
}

export function seatSlides(deck: Deck, run: readonly SlideSeating[]): readonly DeckChange[] {
  const slides = deck.slides,
    ids = slides.map((s) => s.id),
    left = new Set(run.map((c) => (c.kind === 'addSlide' ? c.entry.id : c.slide)))
  for (const change of run) {
    const entry = change.kind === 'addSlide' ? change.entry : deck.slide(change.slide)
    if (entry === undefined) continue
    if (change.kind === 'removeSlide') deck.putPart(entry.path, deck.settled(entry.path))
    const others = deck.slides.filter((s) => s.id !== entry.id)
    if (change.kind === 'removeSlide') deck.putSlides(others)
    else {
      const section =
        change.kind === 'addSlide' && entry.section === undefined ? sectionAfter(deck, change.after) : entry.section
      deck.putSlides(slideBetween(others, change, section === entry.section ? entry : { ...entry, section }))
    }
  }
  return [
    ...slides
      .filter((s) => left.has(s.id))
      .map((entry): DeckChange => {
        const { after = 'start', before } = seatLeft(ids, entry.id, left)
        return deck.slide(entry.id) === undefined
          ? { kind: 'addSlide', entry, after, before }
          : { kind: 'moveSlide', slide: entry.id, after, before }
      }),
    ...deck.slides
      .filter((s) => left.has(s.id) && !ids.includes(s.id))
      .map((s): DeckChange => ({ kind: 'removeSlide', slide: s.id })),
  ]
}

export function seatShapes(
  deck: Deck,
  path: string,
  slide: SlideId,
  run: readonly ShapeSeating[],
): readonly DeckChange[] {
  const start = deck.tree(path)
  if (start === undefined) throw new Error('That slide has no content')
  const shapes = everyShape(start),
    left = new Set<ShapeId>(),
    gone = new Map<ShapeId, Element>()
  let tree = start
  for (const change of run) {
    const shape = change.kind === 'addShape' ? readKept(change.xml) : shapeAt(tree, change.shape),
      id = shape === undefined ? undefined : idOfShape(shape)
    if (shape === undefined || id === undefined) continue
    left.add(id)
    const others = changeShape(tree, id, () => undefined)
    tree = change.kind === 'removeShape' ? others : seatShape(others, change, shape)
    if (change.kind === 'removeShape') gone.set(id, shape)
    else gone.delete(id)
  }
  deck.putTree(path, tree)
  const known = new Set(shapes.map((s) => s.id)),
    siblings = Map.groupBy(shapes, (s) => s.seat.group)
  return [
    ...shapes
      .filter((s) => left.has(s.id))
      .map(({ id, seat: { group } }): DeckChange => {
        const seat = {
            group,
            ...seatLeft(
              (siblings.get(group) ?? []).map((s) => s.id),
              id,
              left,
            ),
          },
          element = gone.get(id)
        return element === undefined
          ? { kind: 'moveShape', slide, shape: id, ...seat }
          : { kind: 'addShape', slide, ...seat, xml: keptXml(element) }
      }),
    ...[...left]
      .filter((id) => !known.has(id) && !gone.has(id))
      .map((id): DeckChange => ({ kind: 'removeShape', slide, shape: id })),
  ]
}
