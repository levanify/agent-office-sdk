import type { Frame } from '@office/draw'
import { pictureIn, type Cell } from '../model/cell.ts'
import type { ContentView } from './cell-content.ts'
import type { CellLook, CellLooks } from './cell-looks.ts'
import type { CellMedia } from './cell-media.ts'
import { drawCell, type CellPicture, type TextPlace } from './cell-text.ts'

interface Kept {
  readonly look: CellLook
  readonly frame: Frame
  readonly of: string
  readonly inset: number
  readonly hidden: boolean
  readonly zeros: boolean
  readonly picture: CellPicture
  readonly round: number
}
export class CellPictures {
  readonly #looks: CellLooks
  readonly #view: () => ContentView
  readonly #media: CellMedia
  readonly #kept = new WeakMap<Cell, Kept>()
  readonly #doubts = new Set<string>()
  #round = 0
  constructor(looks: CellLooks, media: CellMedia, view: () => ContentView) {
    this.#looks = looks
    this.#media = media
    this.#view = view
  }
  get doubts(): readonly string[] {
    return [...this.#doubts]
  }
  readonly changed = (): void => {
    this.#round++
  }
  readonly of = (
    cell: Cell,
    look: CellLook,
    frame: Frame,
    place: Pick<TextPlace, 'roomLeft' | 'roomRight' | 'of' | 'inset' | 'hidden'>,
  ): CellPicture => {
    const known = this.#kept.get(cell),
      view = this.#view()
    if (
      known !== undefined &&
      known.look === look &&
      known.of === place.of &&
      known.inset === place.inset &&
      known.hidden === place.hidden &&
      known.zeros === view.zeros &&
      same(known.frame, frame) &&
      (known.round === this.#round || !known.picture.reaches)
    )
      return known.picture
    const inside = pictureIn(cell),
      picture =
        (inside === undefined || place.hidden ? undefined : this.#media.drawn(inside.part, look, frame, place.of)) ??
        drawCell(cell, this.#looks, look, { ...place, frame, colour: undefined }, view)
    for (const doubt of picture.notExact) this.#doubts.add(doubt)
    this.#kept.set(cell, {
      look,
      frame,
      of: place.of,
      inset: place.inset,
      hidden: place.hidden,
      zeros: view.zeros,
      picture,
      round: this.#round,
    })
    return picture
  }
}
const same = (a: Frame, b: Frame): boolean =>
  a === b || (a.x === b.x && a.y === b.y && a.width === b.width && a.height === b.height)
