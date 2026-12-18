import { canDraw, drawText, effectNotes, layoutText, pictureLook, plainParagraph, rectangle, shadeOf, turned, type ChartTheme, type Frame, type Instruction, type Matrix } from '@office/draw'
import { child, type Element } from '@office/ooxml'
import { cropOf } from '../model/picture-tree.ts'
import { firstElement, wholeOf } from '../model/tree.ts'
import { fontsOf, type LayoutWork } from './layout-work.ts'

export function turnedIn(xfrm: Element | undefined, { x, y, width, height }: Frame, inside: readonly Instruction[]): Instruction {
  const degrees = (wholeOf(xfrm?.attributes['rot']) ?? 0) / 60_000, across = xfrm?.attributes['flipH'] === '1' ? -1 : 1, down = xfrm?.attributes['flipV'] === '1' ? -1 : 1, [c, s, , , e, f] = turned(degrees, x + width / 2, y + height / 2)
  const left = x + (across < 0 ? width : 0), top = y + (down < 0 ? height : 0), matrix: Matrix = [c * across, s * across, -s * down, c * down, c * left - s * top + e, s * left + c * top + f]
  return { kind: 'group', matrix, inside }
}
export function emptyFrame(label: string, frame: Frame, work: LayoutWork): readonly Instruction[] {
  const path = rectangle(frame.x, frame.y, frame.width, frame.height), words = plainParagraph([{ text: label, font: { family: 'Arial', bold: false, italic: false }, size: 9, colour: '#595959' }], { align: 'center' })
  return [{ kind: 'path', path, fill: { kind: 'solid', colour: '#F5F5F5' }, stroke: { colour: '#BFBFBF', width: 0.75 } }, { kind: 'clip', path, inside: drawText(layoutText([words], { frame, wrap: true, anchor: 'middle' }, fontsOf(work))) }]
}

export function pictureIn(inside: Element, frame: Frame, work: LayoutWork, note: (text: string) => void): readonly Instruction[] {
  const blip = firstElement(inside, 'a:blip'), relation = work.doc.relation(work.path, blip?.attributes['r:embed']), media = relation === undefined || relation.external ? undefined : work.doc.media(relation.target)
  if (relation === undefined || media === undefined) { note('A picture that is kept outside this file is not drawn'); return emptyFrame('Picture', frame, work) }
  if (!canDraw(media.bytes)) { note('A picture of an unknown kind is not drawn, and a frame stands in its place'); return emptyFrame('Picture', frame, work) }
  const crop = cropOf(inside)
  if (crop === undefined) { note('How a picture is cropped cannot be read, so a frame stands in its place'); return emptyFrame('Picture', frame, work) }
  const { recolour, opacity, notes } = pictureLook(blip, (holder) => shadeOf(holder, themeOf(work))), look = { ...(recolour.length === 0 ? {} : { recolour }), ...(opacity === 1 ? {} : { opacity }) }
  for (const text of [...notes, ...effectNotes(child(inside, 'pic:spPr'))]) note(text)
  return [turnedIn(child(child(inside, 'pic:spPr'), 'a:xfrm'), frame, [{ kind: 'picture', media: relation.target, frame: { x: 0, y: 0, width: frame.width, height: frame.height }, crop, ...look }])]
}
export const themeOf = ({ doc: { formatting } }: LayoutWork): ChartTheme => { const { theme } = formatting.sheet; return { colours: theme.colours, heading: theme.major.latin === '' ? 'Calibri Light' : theme.major.latin, body: theme.minor.latin === '' ? 'Calibri' : theme.minor.latin } }
