import { drawPlainShape, partOf, placedIn, transformIn, type Frame, type Instruction } from '@office/draw'
import { child, elementsOf, type Element } from '@office/ooxml'
import { emuPerPoint, wholeOf, firstElement } from '../model/tree.ts'
import { flowing } from '../model/flow.ts'
import { drawStrips } from './draw-strips.ts'
import type { LayoutWork } from './layout-work.ts'
import { pictureAt, themeOf } from './picture.ts'
import { placedDown } from './strips.ts'

const inset = (e: Element | undefined, name: string, otherwise: number): number =>
  (wholeOf(e?.attributes[name]) ?? otherwise * emuPerPoint) / emuPerPoint
export const drawShape = (
  shape: Element,
  frame: Frame,
  work: LayoutWork,
  note: (text: string) => void,
): readonly Instruction[] =>
  drawPlainShape(shape, placedIn(transformIn(shape), frame), {
    theme: themeOf(work),
    note,
    words: (e, inside, on) => words(e, inside, on, work),
    picture: (e, at) => pictureAt(e, at, work, note),
  })
function words(shape: Element, frame: Frame, on: string | undefined, work: LayoutWork): readonly Instruction[] {
  const content = child(child(shape, 'wps:txbx'), 'w:txbxContent'),
    body = partOf(shape, 'bodyPr')
  if (content === undefined) return []
  const left = inset(body, 'lIns', 7.2),
    right = inset(body, 'rIns', 7.2),
    top = inset(body, 'tIns', 3.6),
    bottom = inset(body, 'bIns', 3.6),
    stack = work.stack([...flowing(elementsOf(content))], Math.max(10, frame.width - left - right), {
      ...work,
      on: on ?? work.on,
    }),
    { placed, height } = placedDown(stack.strips)
  const free = frame.height - top - bottom - height,
    anchor = body?.attributes['anchor'],
    down = anchor === 'ctr' ? free / 2 : anchor === 'b' ? free : 0
  const drawn = drawStrips(placed, frame.x + left, frame.y + top + down)
  const [paragraph, more] = elementsOf(content)
  if (!paragraph || more || paragraph.name !== 'w:p') return drawn
  const runs = elementsOf(paragraph).filter((e) => e.name !== 'w:pPr')
  const run = runs[0]
  if (runs.length !== 1 || run?.name !== 'w:r' || !child(run, 'w:t')) return drawn
  const rgb = child(child(firstElement(child(run, 'w:rPr'), 'w14:textFill'), 'w14:solidFill'), 'w14:srgbClr')
  const colour = rgb?.attributes['w14:val']
  if (colour === undefined || !/^[0-9a-fA-F]{6}$/.test(colour)) return drawn
  const alpha = wholeOf(child(rgb, 'w14:alpha')?.attributes['w14:val'])
  if (alpha === undefined || alpha < 0 || alpha > 100000) return drawn
  const paint = (item: Instruction): Instruction =>
    item.kind === 'glyphs'
      ? { ...item, colour: '#' + colour, opacity: alpha / 100000 }
      : item.kind === 'group'
        ? { ...item, inside: item.inside.map(paint) }
        : item
  return drawn.map(paint)
}
