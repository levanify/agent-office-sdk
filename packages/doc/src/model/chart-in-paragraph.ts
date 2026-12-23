import { chartChoice, chartGraphic, insteadOfChart, type ChartSeat } from '@office/draw'
import { element, elementsOf, isElement, mapElements, withChildren, type Element, type Node } from '@office/ooxml'
import { readBlockId } from './ids.ts'
import { namespaces } from './parts.ts'
import { emu } from './picture-drawing.ts'
import { keptXml, readKept } from './steps.ts'
import type { Seat } from './targets.ts'

const chartNames = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
export interface Standing {
  readonly seat: Seat
  readonly paragraph: Element
}
export const keptStanding = ({ seat, paragraph }: Standing) =>
  keptXml(element('seat', { inside: seat.inside, after: seat.after ?? undefined }, [paragraph]))
export function standingIn(seat: ChartSeat): Standing | undefined {
  const kept = seat.kept === undefined ? undefined : readKept(seat.kept),
    inside = readBlockId(kept?.attributes['inside']),
    [paragraph] = kept === undefined ? [] : elementsOf(kept)
  return inside === undefined || paragraph === undefined
    ? undefined
    : { seat: { inside, after: readBlockId(kept?.attributes['after']) ?? null }, paragraph }
}
interface Inline {
  readonly number: string
  readonly name: string
  readonly width: number
  readonly height: number
  readonly relation: string
}
export function inlineChart({ number, name, width, height, relation }: Inline): Element {
  return element('w:r', {}, [
    element('w:drawing', {}, [
      element('wp:inline', { distT: 0, distB: 0, distL: 0, distR: 0 }, [
        element('wp:extent', { cx: emu(width), cy: emu(height) }),
        element('wp:effectExtent', { l: 0, t: 0, r: 0, b: 0 }),
        element('wp:docPr', { id: number, name }),
        element('wp:cNvGraphicFramePr'),
        element('a:graphic', { 'xmlns:a': namespaces.a }, [
          element('a:graphicData', { uri: chartNames }, [
            element('c:chart', { 'xmlns:c': chartNames, 'r:id': relation }),
          ]),
        ]),
      ]),
    ]),
  ])
}

export function withDrawing(e: Element, drawing: Element, next: Element | undefined): Element {
  return withChildren(
    e,
    e.children.flatMap((c): readonly Node[] => {
      if (!isElement(c)) return [c]
      const whole =
        c === drawing ||
        (c.name === 'mc:AlternateContent' &&
          elementsOf(c).some((branch) => branch.name === 'mc:Choice' && branch.children.includes(drawing)))
      return whole ? (next === undefined ? [] : [next]) : [withDrawing(c, drawing, next)]
    }),
  )
}
export const holdingChart = (paragraph: Element, drawing: Element, chart: Element, relation: string): Element =>
  withDrawing(
    paragraph,
    drawing,
    chartChoice(
      chart,
      mapElements(drawing, (e) => (e.name === 'a:graphicData' ? chartGraphic(chart, relation) : e)),
      element('w:t', {}, [insteadOfChart]),
    ),
  )
