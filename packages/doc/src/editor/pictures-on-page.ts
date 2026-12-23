import { pictureWrap } from '../model/picture-wrap.ts'
import { isRefusal } from '@office/core'
import { elementsOf, everyElement, type Element } from '@office/ooxml'
import type { PageDrawn } from '../layout/things-on-page.ts'
import { locate, picturesIn } from '../model/address.ts'
import { readBlockId } from '../model/ids.ts'
import type { DocReader } from '../model/doc.ts'
import { drawingSeat, turnedBy } from '../model/drawing-place.ts'
import { cropOf, drawingAt, noCrop, type Crop } from '../model/picture-tree.ts'
import type { LaidPages } from './page-source.ts'

export type PictureHere = PageDrawn
export interface PictureFacts {
  readonly address: string
  readonly number: string
  readonly picture: boolean
  readonly width: number
  readonly height: number
  readonly crop: Crop
  readonly description: string
  readonly floats: boolean
  readonly turns: boolean
  readonly locked: boolean
  readonly rotation: number
  readonly mirrored: boolean
  readonly wrap: ReturnType<typeof pictureWrap>
  readonly fixed: boolean
}
export function pictureFacts(doc: DocReader, address: string): PictureFacts | undefined {
  const at = locate(doc, address) === undefined ? undefined : drawingAt(doc, address)
  if (at === undefined || isRefusal(at)) return undefined
  const seat = drawingSeat(at.drawing),
    { rotation, flipH } = turnedBy(at.drawing, {}),
    named = elementsOf(elementsOf(at.drawing)[0] ?? at.drawing).find((e) => e.name === 'wp:docPr')
  return {
    address,
    number: at.number,
    picture: at.picture !== undefined,
    width: at.box.width,
    height: at.box.height,
    crop: (at.picture === undefined ? undefined : cropOf(at.picture)) ?? noCrop,
    description: named?.attributes['descr'] ?? '',
    floats: seat.floats,
    turns: seat.turns && !seat.locked.turn,
    locked: seat.locked.size,
    rotation,
    mirrored: flipH,
    wrap: pictureWrap(at.drawing),
    fixed: seat.locked.place,
  }
}
export const picturesOnPage = (laid: LaidPages, page: number): readonly PictureHere[] => laid.drawingsOn(page)
const holds = (node: Element, drawing: Element): boolean => {
  for (const e of everyElement(node)) if (e === drawing) return true
  return false
}
export function isChart(doc: DocReader, address: string): boolean {
  const [block = '', number = ''] = address.split('/d'),
    id = readBlockId(block),
    p = id === undefined ? undefined : doc.find(id)
  return p !== undefined && id !== undefined && picturesIn(doc, p, id).some((x) => x.chart && x.number === number)
}
export function pictureSpot(
  doc: DocReader,
  address: string,
): { readonly block: string; readonly at: number } | undefined {
  const [block = '', number = ''] = address.split('/d'),
    id = readBlockId(block),
    p = id === undefined ? undefined : doc.find(id),
    drawing =
      p === undefined || id === undefined ? undefined : picturesIn(doc, p, id).find((x) => x.number === number)?.drawing
  const piece =
    p === undefined || drawing === undefined
      ? undefined
      : doc.inline(p).pieces.find((x) => x.kind === 'object' && holds(x.node, drawing))
  return piece === undefined ? undefined : { block, at: piece.from }
}
