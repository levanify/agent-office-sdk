import { drawPlainShape, partOf, placedIn, transformIn, type Frame, type Instruction } from '@office/draw'
import { child, elementsOf, type Element } from '@office/ooxml'
import { emuPerPoint, wholeOf } from '../model/tree.ts'
import { flowing } from '../model/flow.ts'
import { drawStrips } from './draw-strips.ts'
import type { LayoutWork } from './layout-work.ts'
import { pictureAt, themeOf } from './picture.ts'
import { placedDown } from './strips.ts'

const inset = (e: Element | undefined, name: string, otherwise: number): number => (wholeOf(e?.attributes[name]) ?? otherwise * emuPerPoint) / emuPerPoint
export const drawShape = (shape: Element, frame: Frame, work: LayoutWork, note: (text: string) => void): readonly Instruction[] =>
  drawPlainShape(shape, placedIn(transformIn(shape), frame), { theme: themeOf(work), note, words: (e, inside, on) => words(e, inside, on, work), picture: (e, at) => pictureAt(e, at, work, note) })
function words(shape: Element, frame: Frame, on: string | undefined, work: LayoutWork): readonly Instruction[] {
  const content = child(child(shape, 'wps:txbx'), 'w:txbxContent'), body = partOf(shape, 'bodyPr')
  if (content === undefined) return []
  const left = inset(body, 'lIns', 7.2), right = inset(body, 'rIns', 7.2), top = inset(body, 'tIns', 3.6), bottom = inset(body, 'bIns', 3.6), stack = work.stack([...flowing(elementsOf(content))], Math.max(10, frame.width - left - right), { ...work, on: on ?? work.on }), { placed, height } = placedDown(stack.strips)
  const free = frame.height - top - bottom - height, anchor = body?.attributes['anchor'], down = anchor === 'ctr' ? free / 2 : anchor === 'b' ? free : 0
  return drawStrips(placed, frame.x + left, frame.y + top + down)
}
