import { Schema } from 'effect'
import { taking, isRefusal, refuse, type Refusal } from '@office/core'
import { geometryIn, matrixOf } from '@office/draw'
import { at, child, element, withChild, without, type Element } from '@office/ooxml'
import { anchorOf } from './address.ts'
import type { DeckReader } from './deck.ts'
import { toPoints, toUnits } from './ids.ts'
import { lookOf, surroundings } from './inherit.ts'
import { between, endsOf, ownPosition, positioned } from './moving.ts'
import { onSlide, withinGroups, type ShapePosition } from './position.ts'
import { numberOfShape } from './shape-tree.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { At, shapeAtAddress } from './targets.ts'

const port = Schema.optional(
  Schema.NullOr(
    taking({
      target: At.annotate({ description: 'A shape on the same slide, by name or stable address' }),
      site: Schema.Natural.annotate({ description: 'Index in the target’s connectionSites' }),
    }),
  ),
)
export const ConnectorPorts = taking({ start: port, end: port }).annotate({
  description: 'Attach either end to a shape. Omit to keep, null to detach in place.',
})
type Ports = typeof ConnectorPorts.Type
type Point = readonly [number, number]
type EndName = 'a:stCxn' | 'a:endCxn'
interface Site {
  readonly index: number
  readonly x: number
  readonly y: number
}
export function connectionSites(shape: ShapeView, frame: ShapePosition): readonly Site[] {
  if (shape.kind !== 'shape' && shape.kind !== 'text' && shape.kind !== 'picture') return []
  const [a, b, c, d, e, f] = matrixOf(frame)
  const geometry = geometryIn(lookOf(shape.shown), frame.width, frame.height)
  return (geometry?.connections ?? [])
    .map(({ x, y }, index) => ({
      index,
      x: toPoints(toUnits(a * x + c * y + e)),
      y: toPoints(toUnits(b * x + d * y + f)),
    }))
    .filter((site) => Number.isFinite(site.x) && Number.isFinite(site.y))
}
export function endpoints(slide: SlideEntry, shapes: readonly ShapeView[], line: Element, frame: ShapePosition) {
  const [start, end] = endsOf(frame)
  function endpoint(name: EndName, [x, y]: Point) {
    const point = { x: toPoints(toUnits(x)), y: toPoints(toUnits(y)) }
    const binding = at(line, 'p:nvCxnSpPr', 'p:cNvCxnSpPr', name)
    if (binding === undefined) return point
    const site = Number(binding.attributes['idx'])
    const shape = shapes.find((candidate) => numberOfShape(candidate.element) === binding.attributes['id'])
    if (shape === undefined || !Number.isSafeInteger(site) || site < 0) return point
    return { ...point, site, target: anchorOf({ slide, shape }) }
  }
  return { start: endpoint('a:stCxn', start), end: endpoint('a:endCxn', end) }
}

export function connectLine(
  deck: DeckReader,
  slide: SlideEntry,
  line: Element,
  frame: ShapePosition,
  groups: readonly Element[],
  ports: Ports,
): Element | Refusal<'invalid'> {
  const about = child(line, 'p:nvCxnSpPr'),
    settings = child(about, 'p:cNvCxnSpPr')
  const preset = at(line, 'p:spPr', 'a:prstGeom')?.attributes['prst'] ?? ''
  if (
    about === undefined ||
    settings === undefined ||
    !/^(line|straightConnector1|(?:bent|curved)Connector[2-5])$/.test(preset)
  )
    return refuse('invalid', 'Attach only straight, bent or curved connectors')
  if (ports.start === undefined && ports.end === undefined) return refuse('invalid', 'Choose a start or end port')
  const around = surroundings(deck, slide.path)
  const [start, end] = endsOf(frame)
  let next = settings
  function attach(name: EndName, port: Ports['start'], point: Point): Point | Refusal<'invalid'> {
    if (port === undefined) return point
    if (port === null) {
      next = without(next, name)
      return point
    }
    const target = shapeAtAddress(deck, port.target)
    if (isRefusal(target)) return target
    if (target.slide.id !== slide.id || target.found.cell !== undefined || target.found.mark !== undefined)
      return refuse('invalid', 'Choose a shape on the same slide')
    const { shape } = target
    const position = around === undefined ? undefined : ownPosition(around, shape.shown)
    const site =
      position === undefined
        ? undefined
        : connectionSites(shape, onSlide(position, shape.groups)).find((item) => item.index === port.site)
    const id = numberOfShape(shape.element)
    if (
      site === undefined ||
      id === '' ||
      shapesOn(around?.slide).filter((candidate) => numberOfShape(candidate.element) === id).length !== 1
    )
      return refuse('invalid', 'Choose a connection site on an unambiguous target')
    next = withChild(next, element(name, { id, idx: port.site }), ['a:cxnSpLocks', 'a:stCxn', 'a:endCxn', 'a:extLst'])
    return [site.x, site.y]
  }
  const a = attach('a:stCxn', ports.start, start)
  if (isRefusal(a)) return a
  const b = attach('a:endCxn', ports.end, end)
  if (isRefusal(b)) return b
  const updated = withChild(about, next, ['p:cNvPr', 'p:cNvCxnSpPr', 'p:nvPr'])
  const tied = withChild(line, updated, ['p:nvCxnSpPr', 'p:spPr', 'p:style', 'p:extLst'])
  return positioned(tied, withinGroups(between(a, b, frame.rotation), groups))
}
