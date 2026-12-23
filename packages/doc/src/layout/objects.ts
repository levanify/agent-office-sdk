import { structuredEquation } from '../model/equations.ts'
import { paintEquation } from './equation-paint.ts'
import { hierarchyPaint } from './hierarchy-paint.ts'
import {
  canDraw,
  drawChart,
  isHiddenObject,
  oldPictureLook,
  openToDraw,
  chartGraphicNames,
  type Frame,
  type Instruction,
} from '@office/draw'
import { child, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import { turnedBy } from '../model/drawing-place.ts'
import { standing } from '../model/picture-drawing.ts'
import { isUnseenMath } from '../model/what-is-drawn.ts'
import { chartIn, emuPerPoint, firstElement, lengthOf, wholeOf } from '../model/tree.ts'
import { fontsOf, type LayoutWork } from './layout-work.ts'
import { limitsOfFloat } from './float-place.ts'
import { emptyFrame, pictureIn, themeOf } from './picture.ts'
import { drawShape } from './shape.ts'
import type { DrawingName, Floating } from './strips.ts'

export interface InlineObject {
  readonly width: number
  readonly height: number
  readonly draw: (x: number, y: number) => readonly Instruction[]
  readonly notExact: readonly string[]
  readonly text?: string
  readonly name?: DrawingName | undefined
  readonly spill?: Spill
}
export interface Spill {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
const frameAt =
  (inside: (frame: Frame) => readonly Instruction[], width: number, height: number) =>
  (x: number, y: number): readonly Instruction[] =>
    inside({ x, y, width, height })
const nothing: Readonly<InlineObject> = { width: 0, height: 0, draw: () => [], notExact: [] }

const standIn = (label: string, why: string, width: number, height: number, work: LayoutWork): InlineObject => ({
  width,
  height,
  draw: frameAt((frame) => emptyFrame(label, frame, work), width, height),
  notExact: [why],
})

const drawingOf = (node: Element): Element | undefined =>
  node.name === 'w:drawing'
    ? node
    : node.name === 'w:object'
      ? child(node, 'w:drawing')
      : node.name === 'mc:AlternateContent'
        ? (firstElement(child(node, 'mc:Choice'), 'w:drawing') ?? firstElement(child(node, 'mc:Fallback'), 'w:drawing'))
        : undefined
const mathWords = (e: Element, isHidden: (run: Element) => boolean): string =>
  e.name === 'm:t'
    ? textOf(e)
    : isUnseenMath(e) || (e.name === 'm:r' && isHidden(e))
      ? ''
      : elementsOf(e)
          .map((c) => mathWords(c, isHidden))
          .join('')
export const isUnseen = (node: Element): boolean => {
  const drawing = drawingOf(node)
  return isHiddenObject(drawing ?? node)
}
export function inlineObject(node: Element, work: LayoutWork, isHidden: (run: Element) => boolean): InlineObject {
  if (node.name.startsWith('m:')) {
    const value = structuredEquation(node, isHidden)
    if (value) return paintEquation(value.formula, value.mathStyle, work)
    const text = mathWords(node, isHidden)
    return { ...nothing, text: text === '' ? ' ' : text, notExact: ['An equation is drawn as a line of plain text'] }
  }
  const drawing = drawingOf(node)
  return drawing === undefined
    ? oldDrawing(node, work)
    : spilling(drawing, { ...drawn(elementsOf(drawing)[0], work), name: nameOf(drawing) })
}
function spilling(drawing: Element, object: InlineObject): InlineObject {
  const e = child(elementsOf(drawing)[0], 'wp:effectExtent'),
    side = (name: string): number => Math.max(0, (wholeOf(e?.attributes[name]) ?? 0) / emuPerPoint),
    { width, height } = object,
    [wide, tall] = standing(width, height, turnedBy(drawing, {}).rotation),
    across = (wide - width) / 2,
    down = (tall - height) / 2
  const spill: Spill = {
      left: side('l') + across,
      top: side('t') + down,
      right: side('r') + across,
      bottom: side('b') + down,
    },
    { left, top, right, bottom } = spill
  return left === 0 && top === 0 && right === 0 && bottom === 0
    ? object
    : {
        ...object,
        spill,
        width: width + left + right,
        height: height + top + bottom,
        draw: (x, y) => object.draw(x + left, y + top),
      }
}
function nameOf(drawing: Element): DrawingName | undefined {
  const number = firstElement(drawing, 'wp:docPr')?.attributes['id']
  return number === undefined ? undefined : { number, chart: chartIn(drawing) !== undefined }
}
export function drawn(frame: Element | undefined, work: LayoutWork): InlineObject {
  const extent = child(frame, 'wp:extent'),
    width = (wholeOf(extent?.attributes['cx']) ?? 0) / emuPerPoint,
    height = (wholeOf(extent?.attributes['cy']) ?? 0) / emuPerPoint,
    data = firstElement(frame, 'a:graphicData'),
    inside = data === undefined ? undefined : elementsOf(data)[0]
  if (data === undefined || (inside !== undefined && isHiddenObject(inside))) return { ...nothing, width, height }
  if (inside?.name === 'dgm:relIds') {
    const painted = hierarchyPaint(inside, width, height, work)
    if (painted) return painted
  }
  if (inside?.name === 'pic:pic') return picture(inside, width, height, work)
  if (inside !== undefined && chartGraphicNames.has(inside.name)) return chart(inside, width, height, work)
  if (inside?.name === 'wps:wsp' || inside?.name === 'wpg:wgp' || inside?.name === 'wpc:wpc') {
    const notes: string[] = [],
      instructions = drawShape(inside, { x: 0, y: 0, width, height }, work, (text) => {
        notes.push(text)
      })
    return {
      width,
      height,
      draw: (x, y) => [{ kind: 'group', matrix: [1, 0, 0, 1, x, y], inside: instructions }],
      notExact: notes,
    }
  }
  const uri = data.attributes['uri'] ?? '',
    { label, what } = uri.endsWith('/chart')
      ? { label: 'Chart', what: 'chart' }
      : uri.endsWith('/diagram')
        ? { label: 'Diagram', what: 'diagram' }
        : { label: 'Drawing', what: 'drawing of a newer kind' }
  return standIn(label, `A ${what} is not drawn, and a frame stands in its place`, width, height, work)
}
function picture(inside: Element, width: number, height: number, work: LayoutWork): InlineObject {
  const notExact: string[] = [],
    instructions = pictureIn(inside, { x: 0, y: 0, width, height }, work, (text) => {
      notExact.push(text)
    })
  return {
    width,
    height,
    notExact,
    draw: (x, y) => [{ kind: 'group', matrix: [1, 0, 0, 1, x, y], inside: instructions }],
  }
}
function chart(inside: Element, width: number, height: number, work: LayoutWork): InlineObject {
  const relation = work.doc.relation(work.path, inside.attributes['r:id']),
    xml = relation === undefined ? undefined : work.doc.chart(relation.target),
    found = xml === undefined ? undefined : openToDraw(xml),
    opened = found?.opened
  if (opened === undefined || opened.kind === 'kept')
    return standIn(
      'Chart',
      `A chart is not drawn, and a frame stands in its place${opened === undefined ? '' : `. ${opened.why}`}`,
      width,
      height,
      work,
    )
  const { instructions, notExact } = drawChart(
    opened.chart,
    { x: 0, y: 0, width, height },
    fontsOf(work),
    themeOf(work),
  )
  return {
    width,
    height,
    notExact: [...notExact, ...(found?.notes ?? [])],
    draw: (x, y) => [{ kind: 'group', matrix: [1, 0, 0, 1, x, y], inside: instructions }],
  }
}
function oldDrawing(node: Element, work: LayoutWork): InlineObject {
  const shape = [...everyElement(node)].find(
      (e) => /^v:(shape|rect|group|oval|roundrect|line)$/.test(e.name) && !isHiddenObject(e),
    ),
    style = new Map(
      (shape?.attributes['style'] ?? '').split(';').map((s) => {
        const [name = '', value = ''] = s.split(':')
        return [name.trim(), value.trim()] as const
      }),
    )
  const width = lengthOf(style.get('width'), 1) ?? 0,
    height = lengthOf(style.get('height'), 1) ?? 0,
    image = firstElement(shape, 'v:imagedata'),
    relation = work.doc.relation(work.path, image?.attributes['r:id']),
    media = relation === undefined || relation.external ? undefined : work.doc.media(relation.target)
  if (width <= 0 || height <= 0 || shape === undefined)
    return { ...nothing, notExact: ['An old drawing without a size is not drawn'] }
  if (relation !== undefined && image !== undefined && canDraw(media?.bytes)) {
    const { recolour, crop } = oldPictureLook(image),
      look = { ...(recolour.length === 0 ? {} : { recolour }), ...(crop === undefined ? {} : { crop }) }
    return {
      width,
      height,
      notExact: [],
      draw: frameAt((frame) => [{ kind: 'picture', media: relation.target, frame, ...look }], width, height),
    }
  }
  if (style.get('position') === 'absolute') return { ...nothing, notExact: ['An old floating drawing is not drawn'] }
  return standIn(
    node.name === 'w:object' ? 'Embedded object' : 'Drawing',
    'A drawing of an old kind is not drawn, and a frame stands in its place',
    width,
    height,
    work,
  )
}
export interface FoundFloat {
  readonly value: Floating
  readonly notExact: readonly string[]
}
export function floatingIn(node: Element, work: LayoutWork): FoundFloat | undefined {
  const drawing = drawingOf(node),
    anchor = child(drawing, 'wp:anchor')
  if (drawing === undefined || anchor === undefined) return undefined
  const { width, height, draw, notExact } = drawn(anchor, work)
  return {
    value: { name: nameOf(drawing), anchor, width, height, behind: anchor.attributes['behindDoc'] === '1', draw },
    notExact: [...notExact, ...limitsOfFloat(anchor)],
  }
}
