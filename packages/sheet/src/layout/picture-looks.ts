import { effectNotes, pictureLook, shadeOf, turned, type ChartTheme, type Frame, type Instruction, type Matrix } from '@office/draw'
import { attribute, child, everyElement, numberAt, readXml, shareAt, type Element } from '@office/ooxml'
import type { Drawing } from '../model/sheet-parts.ts'

type Picture = Extract<Instruction, { readonly kind: 'picture' }>
export interface PictureLookHere { readonly look: Pick<Picture, 'crop' | 'opacity' | 'recolour'>; readonly turn: number; readonly flipH: boolean; readonly flipV: boolean; readonly notes: readonly string[] }
const plain: Readonly<PictureLookHere> = { look: {}, turn: 0, flipH: false, flipV: false, notes: [] }
export function lookIn(holder: Element, theme: ChartTheme): PictureLookHere {
  const all = [...everyElement(holder)], blip = all.find((e) => e.name === 'a:blip'), cut = all.find((e) => e.name === 'a:srcRect'), look = all.find((e) => e.name === 'xdr:spPr'), placed = child(look, 'a:xfrm')
  const { recolour, opacity, notes } = pictureLook(blip, (ink) => shadeOf(ink, theme)), part = (name: string): number => shareAt(cut, name) ?? 0, crop = { left: part('l'), top: part('t'), right: part('r'), bottom: part('b') }
  return {
    look: { ...(Object.values(crop).some((n) => n !== 0) ? { crop } : {}), ...(opacity === 1 ? {} : { opacity }), ...(recolour.length === 0 ? {} : { recolour }) },
    turn: (numberAt(placed, 'rot') ?? 0) / 60_000, flipH: attribute(placed, 'flipH') === '1', flipV: attribute(placed, 'flipV') === '1',
    notes: [...notes, ...effectNotes(look)],
  }
}
export class PictureLooks {
  readonly #known = new WeakMap<Drawing, PictureLookHere>()
  readonly of = (drawing: Drawing, theme: () => ChartTheme): PictureLookHere => {
    const known = this.#known.get(drawing) ?? (drawing.kept === undefined ? plain : lookIn(readXml(drawing.kept), theme()))
    this.#known.set(drawing, known)
    return known
  }
}
export function drawnPicture(media: string, frame: Frame, { look, turn, flipH, flipV }: PictureLookHere, of: string): Instruction {
  if (turn === 0 && !flipH && !flipV) return { kind: 'picture', media, frame, ...look, of }
  const { x, y, width, height } = frame, middleX = x + width / 2, middleY = y + height / 2, quarter = Math.floor(((turn % 360) + 405) / 90) % 2 === 1, wide = quarter ? height : width, high = quarter ? width : height, [a, b, c, d] = turned(turn, 0, 0), across = flipH ? -1 : 1, down = flipV ? -1 : 1, matrix: Matrix = [a * across, b * across, c * down, d * down, middleX, middleY]
  return { kind: 'group', matrix, inside: [{ kind: 'picture', media, frame: { x: -wide / 2, y: -high / 2, width: wide, height: high }, ...look }], of }
}
