import type { DeckChange } from './changes.ts'
import type { DeckReader } from './deck.ts'
import type { ShapeId, SlideId } from './ids.ts'
import { readKept } from './parts.ts'
import { everyShape, idOfShape, treeWith } from './shape-tree.ts'

const root = 'root'
class Siblings<Id extends string> {
  readonly #lists = new Map<string, Id[]>()
  readonly put = (family: string, id: Id): void => {
    this.#lists.set(family, [...(this.#lists.get(family) ?? []), id])
  }
  readonly take = (id: Id): void => {
    for (const [family, list] of this.#lists)
      this.#lists.set(
        family,
        list.filter((x) => x !== id),
      )
  }
  readonly seat = (family: string, after: Id | undefined, id: Id): Id | 'end' | undefined => {
    const list = this.#lists.get(family) ?? [],
      spot = after === undefined ? 0 : list.indexOf(after) + 1
    if (after !== undefined && spot === 0) return undefined
    this.#lists.set(family, [...list.slice(0, spot), id, ...list.slice(spot)])
    return list[spot] ?? 'end'
  }
  last(family: string): Id | undefined {
    return this.#lists.get(family)?.at(-1)
  }
}

export function withNeighbours(deck: DeckReader, list: readonly DeckChange[]): readonly DeckChange[] {
  const slides = new Siblings<SlideId>(),
    shapes = new Map<SlideId, Siblings<ShapeId>>()
  for (const slide of deck.slides) slides.put(root, slide.id)
  const on = (slide: SlideId): Siblings<ShapeId> => {
    const known = shapes.get(slide) ?? new Siblings<ShapeId>()
    if (!shapes.has(slide))
      for (const s of everyShape(deck.tree(deck.slide(slide)?.path ?? ''))) known.put(s.seat.group ?? root, s.id)
    shapes.set(slide, known)
    return known
  }
  return list.map((change): DeckChange => {
    switch (change.kind) {
      case 'addShape': {
        const shape = readKept(change.xml),
          id = idOfShape(shape),
          here = on(change.slide)
        for (const s of everyShape(treeWith(shape))) if (s.seat.group !== undefined) here.put(s.seat.group, s.id)
        return id === undefined ? change : { ...change, before: here.seat(change.group ?? root, change.after, id) }
      }
      case 'moveShape': {
        const here = on(change.slide)
        here.take(change.shape)
        return { ...change, before: here.seat(change.group ?? root, change.after, change.shape) }
      }
      case 'removeShape':
        on(change.slide).take(change.shape)
        return change
      case 'addSlide':
      case 'moveSlide': {
        const id = change.kind === 'addSlide' ? change.entry.id : change.slide
        slides.take(id)
        const after = change.after === 'end' ? (slides.last(root) ?? 'start') : change.after
        return { ...change, after, before: slides.seat(root, after === 'start' ? undefined : after, id) }
      }
      case 'removeSlide':
        slides.take(change.slide)
        return change
      case 'title':
      case 'shapePiece':
      case 'slidePiece':
      case 'setSections':
      case 'relate':
      case 'addPart':
      case 'copyPart':
      case 'dropPart':
      case 'link':
      case 'source':
      case 'commentPlace':
      case 'firstSlideNumber':
      case 'presentationPiece':
      case 'partXml':
      case 'noteParagraph':
      case 'chart':
        return change
    }
  })
}
