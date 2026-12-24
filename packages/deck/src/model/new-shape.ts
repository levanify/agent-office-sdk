import { chartAround, chartChoice, chartGraphic, chartPartKind, insteadOfChart, type AroundChart } from '@office/draw'
import { child, element, isElement, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { ShapeId } from './ids.ts'
import { ownId } from './names.ts'
import { readReference, referenceTo } from './relations.ts'
import { shownChoice } from './shape-tree.ts'
import { chartReference } from './shapes.ts'
import { plain, withPosition, type ShapePosition } from './position.ts'

export interface ShapeStart {
  readonly id: ShapeId
  readonly number: number
  readonly name: string
  readonly description: string | undefined
  readonly position: ShapePosition
}
const about = (start: ShapeStart): Element =>
  element('p:cNvPr', { id: start.number, name: start.name, descr: start.description })
const preset = (name: string): Element => element('a:prstGeom', { prst: name }, [element('a:avLst')])
const themed = (val: string, shade?: number): Element =>
  element('a:schemeClr', { val }, shade === undefined ? [] : [element('a:shade', { val: shade })])
const style = (line: number, fill: number, font: string): Element =>
  element('p:style', {}, [
    element('a:lnRef', { idx: line }, [themed('accent1', line === 2 ? 50_000 : undefined)]),
    element('a:fillRef', { idx: fill }, [themed('accent1')]),
    element('a:effectRef', { idx: 0 }, [themed('accent1')]),
    element('a:fontRef', { idx: 'minor' }, [themed(font)]),
  ])
const place = (position: ShapePosition): Element => withPosition(undefined, 'a:xfrm', position)

export function newTextBox(start: ShapeStart): Element {
  return element('p:sp', { [ownId]: start.id }, [
    element('p:nvSpPr', {}, [about(start), element('p:cNvSpPr', { txBox: '1' }), element('p:nvPr')]),
    element('p:spPr', {}, [place(start.position), preset('rect'), element('a:noFill')]),
    element('p:txBody', {}, [
      element('a:bodyPr', { wrap: 'square', rtlCol: '0' }, [element('a:spAutoFit')]),
      element('a:lstStyle'),
      element('a:p', {}, [element('a:endParaRPr', { lang: 'en-US' })]),
    ]),
  ])
}
export function newPresetShape(start: ShapeStart, name: string): Element {
  return element('p:sp', { [ownId]: start.id }, [
    element('p:nvSpPr', {}, [about(start), element('p:cNvSpPr'), element('p:nvPr')]),
    element('p:spPr', {}, [place(start.position), preset(name)]),
    style(2, 1, 'lt1'),
    element('p:txBody', {}, [
      element('a:bodyPr', { rtlCol: '0', anchor: 'ctr' }),
      element('a:lstStyle'),
      element('a:p', {}, [element('a:pPr', { algn: 'ctr' }), element('a:endParaRPr', { lang: 'en-US' })]),
    ]),
  ])
}
export function newLine(start: ShapeStart, name: string): Element {
  return element('p:cxnSp', { [ownId]: start.id }, [
    element('p:nvCxnSpPr', {}, [about(start), element('p:cNvCxnSpPr'), element('p:nvPr')]),
    element('p:spPr', {}, [place(start.position), preset(name)]),
    style(1, 0, 'tx1'),
  ])
}
export function newPicture(start: ShapeStart, fill: Element): Element {
  return element('p:pic', { [ownId]: start.id }, [
    element('p:nvPicPr', {}, [
      about(start),
      element('p:cNvPicPr', {}, [element('a:picLocks', { noChangeAspect: '1' })]),
      element('p:nvPr'),
    ]),
    fill,
    element('p:spPr', {}, [place(start.position), preset('rect')]),
  ])
}
export function newTableFrame(start: ShapeStart, table: Element): Element {
  return element('p:graphicFrame', { [ownId]: start.id }, [
    element('p:nvGraphicFramePr', {}, [
      about(start),
      element('p:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { noGrp: '1' })]),
      element('p:nvPr'),
    ]),
    withPosition(undefined, 'p:xfrm', start.position),
    element('a:graphic', {}, [
      element('a:graphicData', { uri: 'http://schemas.openxmlformats.org/drawingml/2006/table' }, [table]),
    ]),
  ])
}
export function newChartFrame(start: ShapeStart, chart: Element, placeholder?: Element): Element {
  return element('p:graphicFrame', { [ownId]: start.id }, [
    element('p:nvGraphicFramePr', {}, [
      about(start),
      element('p:cNvGraphicFramePr', {}, [element('a:graphicFrameLocks', { noGrp: '1' })]),
      element('p:nvPr', {}, placeholder === undefined ? [] : [placeholder]),
    ]),
    withPosition(undefined, 'p:xfrm', start.position),
    element('a:graphic', {}, [
      element('a:graphicData', { uri: 'http://schemas.openxmlformats.org/drawingml/2006/chart' }, [chart]),
    ]),
  ])
}
function insteadOf(frame: Element): Element {
  const old = child(child(frame, 'p:nvGraphicFramePr'), 'p:cNvPr'),
    transform = child(frame, 'p:xfrm')
  return element('p:sp', {}, [
    element('p:nvSpPr', {}, [...(old === undefined ? [] : [old]), element('p:cNvSpPr'), element('p:nvPr')]),
    element('p:spPr', {}, [
      ...(transform === undefined ? [] : [{ ...transform, name: 'a:xfrm' }]),
      preset('rect'),
      element('a:solidFill', {}, [element('a:srgbClr', { val: 'FFFFFF' })]),
      element('a:ln', {}, [element('a:solidFill', {}, [element('a:srgbClr', { val: 'BFBFBF' })])]),
    ]),
    element('p:txBody', {}, [
      element('a:bodyPr', { anchor: 'ctr' }),
      element('a:lstStyle'),
      element('a:p', {}, [
        element('a:r', {}, [
          element('a:rPr', { lang: 'en-US', sz: 1200 }, [
            element('a:solidFill', {}, [element('a:srgbClr', { val: '404040' })]),
          ]),
          element('a:t', {}, [insteadOfChart]),
        ]),
      ]),
    ]),
  ])
}
export function aroundIn(shape: Element, content: string): AroundChart | undefined {
  const frame = shownChoice(shape) ?? shape,
    graphic = child(child(frame, 'a:graphic'), 'a:graphicData'),
    reference = readReference(chartReference(frame))
  return graphic === undefined || reference === undefined
    ? undefined
    : { relation: reference.type, content, graphic, shell: frame === shape ? undefined : shape }
}
export function framedFor(shape: Element, chart: Element, path: string, around?: AroundChart): Element {
  const frame = shownChoice(shape) ?? shape,
    { relation, needs } = chartPartKind(chart),
    current = child(shape, 'mc:Choice')?.attributes['Requires']
  if (chartReference(frame) === referenceTo(relation, path) && current === needs?.prefix) return shape
  const graphic = element('a:graphic', {}, [chartGraphic(chart, referenceTo(relation, path))]),
    id = shape.attributes[ownId]
  const next = withAttributes(
    withChildren(
      frame,
      frame.children.map((c) => (isElement(c) && c.name === 'a:graphic' ? graphic : c)),
    ),
    { [ownId]: undefined },
  )
  const own = id === undefined ? {} : { [ownId]: id }
  return around === undefined
    ? chartChoice(chart, next, insteadOf(next), own)
    : withAttributes(chartAround(next, around, referenceTo(around.relation, path)), own)
}
export function newGroup(start: Omit<ShapeStart, 'description'>, inside: readonly Element[]): Element {
  return element('p:grpSp', { [ownId]: start.id }, [
    element('p:nvGrpSpPr', {}, [
      about({ ...start, description: undefined }),
      element('p:cNvGrpSpPr'),
      element('p:nvPr'),
    ]),
    element('p:grpSpPr', {}, [withPosition(undefined, 'a:xfrm', plain(start.position), start.position)]),
    ...inside,
  ])
}
