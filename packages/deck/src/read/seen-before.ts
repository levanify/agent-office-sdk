import type { Recorded } from '@office/core'
import { element, type Element } from '@office/ooxml'
import { DeckChanges, type DeckChange } from '../model/changes.ts'
import type { DeckReader } from '../model/deck.ts'
import type { ShapeId, SlideId } from '../model/ids.ts'
import { readKept } from '../model/parts.ts'
import { putPiece } from '../model/pieces.ts'
import { everyShape, idOfShape, seated } from '../model/shape-tree.ts'
import { isWhollyShown, movedNumbers, showsAll } from '../model/shown-shapes.ts'

interface Standing { readonly element: Element; readonly groups: readonly Element[] }
const bySlide = (slide: string, shape: string): string => `${slide}/${shape}`
const alone = (shape: Element): Element => element('p:sld', {}, [element('p:cSld', {}, [element('p:spTree', {}, [shape])])])

export class ShapesSeen {
  readonly #deck: DeckReader
  readonly #back: readonly DeckChange[]
  readonly #gone = new Map<string, { readonly shape: Standing; readonly group: ShapeId | undefined }>()
  constructor(deck: DeckReader, { undo }: Pick<Recorded, 'undo'>) {
    this.#deck = deck
    this.#back = undo.flatMap((step) => { const read = DeckChanges.safeParse(step.recorded); return read.success ? read.data.changes : [] })
    for (const change of this.#back) if (change.kind === 'addShape') for (const s of everyShape(alone(readKept(change.xml)))) this.#gone.set(bySlide(change.slide, s.id), { shape: s, group: change.group })
  }
  #standing(slide: SlideId, shape: ShapeId): Standing | undefined {
    const here = seated(this.#tree(slide), shape), gone = here === undefined ? this.#gone.get(bySlide(slide, shape)) : undefined
    if (gone?.group === undefined) return here ?? gone?.shape
    const around = gone.group === shape ? undefined : this.#standing(slide, gone.group)
    return around === undefined ? undefined : { element: gone.shape.element, groups: [...around.groups, around.element, ...gone.shape.groups] }
  }
  readonly #tree = (slide: SlideId): Element | undefined => this.#deck.tree(this.#deck.slide(slide)?.path ?? '')
  isSeen(slide: SlideId, shape: ShapeId): boolean {
    const now = this.#standing(slide, shape), tree = this.#tree(slide)
    if (now === undefined || tree === undefined) return false
    const moved = movedNumbers(tree), was = this.#back.flatMap((c) => (c.kind === 'shapePiece' && c.slide === slide && c.shape === shape && c.piece !== 'cell' ? [putPiece(now.element, c.piece, readKept(c.xml))] : []))
    return [now.element, ...was].every((e) => isWhollyShown(e, now.groups, this.#deck.size, moved))
  }
  showsSlide(slide: SlideId): boolean { const tree = this.#tree(slide); return tree !== undefined && showsAll(tree, this.#deck.size) }
}
export function shapesNamed(change: DeckChange): readonly ShapeId[] {
  switch (change.kind) {
    case 'shapePiece': case 'removeShape': return [change.shape]
    case 'moveShape': return [change.shape, change.group, change.after].filter((id) => id !== undefined)
    case 'addShape': return [idOfShape(readKept(change.xml)), change.group, change.after].filter((id) => id !== undefined)
    case 'title': case 'slidePiece': case 'addSlide': case 'removeSlide': case 'moveSlide': case 'setSections': case 'relate': case 'addPart': case 'copyPart': case 'dropPart': case 'link': case 'source': case 'partXml': case 'noteParagraph': case 'chart': return []
  }
}
