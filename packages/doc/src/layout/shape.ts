import { dashLengths, geometryIn, isHiddenObject, rectangle, shadeOf, type Frame, type Instruction, type Stroke } from '@office/draw'
import { child, elementsOf, type Element } from '@office/ooxml'
import { emuPerPoint, wholeOf } from '../model/tree.ts'
import { flowing } from '../model/flow.ts'
import { drawStrips } from './draw-strips.ts'
import type { LayoutWork } from './layout-work.ts'
import { pictureIn, themeOf, turnedIn } from './picture.ts'
import { placedDown } from './strips.ts'

const pointsOf = (e: Element | undefined, name: string, otherwise = 0): number => (wholeOf(e?.attributes[name]) ?? otherwise * emuPerPoint) / emuPerPoint
const fillIn = (look: Element | undefined): Element | undefined => (look === undefined ? undefined : elementsOf(look).find((e) => /^a:(no|solid|grad|patt|blip)Fill$/.test(e.name)))
function colourOf(look: Element | undefined, usual: Element | undefined, work: LayoutWork, note: (text: string) => void): { readonly colour: string; readonly opacity: number } | undefined {
  const fill = fillIn(look), theme = themeOf(work)
  if (fill?.name === 'a:noFill') return undefined
  if (fill === undefined) return usual === undefined || (wholeOf(usual.attributes['idx']) ?? 0) === 0 ? undefined : shadeOf(usual, theme)
  if (fill.name === 'a:solidFill') return shadeOf(fill, theme)
  note('A shape with a gradient, pattern or picture fill is drawn in one colour')
  return shadeOf(child(child(fill, 'a:gsLst'), 'a:gs') ?? child(fill, 'a:fgClr'), theme)
}
export function drawShape(shape: Element, frame: Frame, work: LayoutWork, note: (text: string) => void): readonly Instruction[] {
  if (shape.name === 'pic:pic') return pictureIn(shape, frame, work, note)
  if (shape.name === 'wpg:wgp' || shape.name === 'wpg:grpSp' || shape.name === 'wpc:wpc') return group(shape, frame, work, note)
  if (shape.name !== 'wps:wsp') { note('A part of a drawing group is not drawn'); return [] }
  const look = child(shape, 'wps:spPr'), usual = child(shape, 'wps:style'), xfrm = child(look, 'a:xfrm'), { width, height } = frame, geometry = geometryIn(look, width, height)
  if (geometry === undefined) note('A shape of an unknown kind is drawn as a rectangle')
  const fill = colourOf(look, child(usual, 'a:fillRef'), work, note), line = child(look, 'a:ln'), ink = colourOf(line, child(usual, 'a:lnRef'), work, note)
  const thick = pointsOf(line, 'w', 0.75), dash = dashLengths(child(line, 'a:prstDash')?.attributes['val'] ?? 'solid', thick), stroke: Stroke | undefined = ink === undefined ? undefined : { colour: ink.colour, width: thick, opacity: ink.opacity, ...(dash === undefined ? {} : { dash }) }
  const inside = (geometry?.paths ?? [{ path: rectangle(0, 0, width, height), fill: 'norm', stroke: true }]).map((p): Instruction => ({ kind: 'path', path: p.path, ...(fill === undefined || p.fill === 'none' ? {} : { fill: { kind: 'solid', ...fill } }), ...(stroke === undefined || !p.stroke ? {} : { stroke }) }))
  return [turnedIn(xfrm, frame, [...inside, ...words(shape, geometry?.textFrame ?? { x: 0, y: 0, width, height }, fill?.colour, work)])]
}
function words(shape: Element, frame: Frame, on: string | undefined, work: LayoutWork): readonly Instruction[] {
  const content = child(child(shape, 'wps:txbx'), 'w:txbxContent'), body = child(shape, 'wps:bodyPr')
  if (content === undefined) return []
  const left = pointsOf(body, 'lIns', 7.2), right = pointsOf(body, 'rIns', 7.2), top = pointsOf(body, 'tIns', 3.6), bottom = pointsOf(body, 'bIns', 3.6), stack = work.stack([...flowing(elementsOf(content))], Math.max(10, frame.width - left - right), { ...work, on: on ?? work.on }), { placed, height } = placedDown(stack.strips)
  const free = frame.height - top - bottom - height, anchor = body?.attributes['anchor'], down = anchor === 'ctr' ? free / 2 : anchor === 'b' ? free : 0
  return drawStrips(placed, frame.x + left, frame.y + top + down)
}
function group(shape: Element, frame: Frame, work: LayoutWork, note: (text: string) => void): readonly Instruction[] {
  const xfrm = child(child(shape, 'wpg:grpSpPr'), 'a:xfrm'), from = child(xfrm, 'a:chOff'), size = child(xfrm, 'a:chExt'), across = frame.width / Math.max(0.01, pointsOf(size, 'cx', frame.width)), down = frame.height / Math.max(0.01, pointsOf(size, 'cy', frame.height))
  const inside = elementsOf(shape).filter((e) => /^(wps:wsp|wpg:wgp|wpg:grpSp|pic:pic)$/.test(e.name) && !isHiddenObject(e)).flatMap((e) => {
    const own = child(child(e, e.name === 'pic:pic' ? 'pic:spPr' : e.name === 'wps:wsp' ? 'wps:spPr' : 'wpg:grpSpPr'), 'a:xfrm'), at = child(own, 'a:off'), box = child(own, 'a:ext')
    return drawShape(e, { x: (pointsOf(at, 'x') - pointsOf(from, 'x')) * across, y: (pointsOf(at, 'y') - pointsOf(from, 'y')) * down, width: pointsOf(box, 'cx') * across, height: pointsOf(box, 'cy') * down }, work, note)
  })
  return [turnedIn(xfrm, frame, inside)]
}
