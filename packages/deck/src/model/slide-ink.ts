import { matrixOf } from '@office/draw'
import { child, element, elementsOf, numberAt, type Element } from '@office/ooxml'
import type { DeckReader } from './deck.ts'
import { toUnits, toPoints, type ShapeId } from './ids.ts'
import { ownId } from './names.ts'
import { plain, onSlide, readTransform, transformOf, withPosition } from './position.ts'
import type { ShapeView } from './shapes.ts'

interface Point {
  readonly x: number
  readonly y: number
}
export type Stroke = readonly Point[]
export const maxInkPoints = 4096
export const maxInkStrokes = 256
function span(values: readonly number[], limit: number) {
  const min = Math.min(...values),
    max = Math.max(...values)
  return { offset: Math.min(limit - 1, min), size: Math.max(1, max - min) }
}
export function inkShape(
  deck: DeckReader,
  id: ShapeId,
  number: number,
  name: string,
  strokes: readonly Stroke[],
): Element | undefined {
  if (strokes.reduce((sum, line) => sum + line.length, 0) > maxInkPoints) return undefined
  const width = toUnits(deck.size.width),
    height = toUnits(deck.size.height)
  const lines = strokes.map((line) => line.map(({ x, y }) => ({ x: Math.round(x * width), y: Math.round(y * height) })))
  for (const line of lines) {
    const [first] = line
    if (first === undefined || line.every((p) => p.x === first.x && p.y === first.y)) return undefined
  }
  const all = lines.flat()
  const across = span(
      all.map((p) => p.x),
      width,
    ),
    down = span(
      all.map((p) => p.y),
      height,
    )
  const box = plain({
    x: toPoints(across.offset),
    y: toPoints(down.offset),
    width: toPoints(across.size),
    height: toPoints(down.size),
  })
  const paths = lines.map((line) =>
    element(
      'a:path',
      { w: across.size, h: down.size, fill: 'none' },
      line.map((p, i) =>
        element(i === 0 ? 'a:moveTo' : 'a:lnTo', {}, [
          element('a:pt', { x: p.x - across.offset, y: p.y - down.offset }),
        ]),
      ),
    ),
  )
  return element('p:sp', { [ownId]: id }, [
    element('p:nvSpPr', {}, [element('p:cNvPr', { id: number, name }), element('p:cNvSpPr'), element('p:nvPr')]),
    element('p:spPr', {}, [
      withPosition(undefined, 'a:xfrm', box),
      element('a:custGeom', {}, [element('a:avLst'), element('a:pathLst', {}, paths)]),
      element('a:noFill'),
      element('a:ln', { w: Math.round(height * 0.006), cap: 'rnd' }, [
        element('a:solidFill', {}, [element('a:srgbClr', { val: 'ED3535' })]),
        element('a:round'),
      ]),
    ]),
  ])
}
const fraction = (at: number, extent: number) => Math.round((at / extent) * 1000000) / 1000000
export function inkOf(deck: DeckReader, shape: ShapeView): readonly Stroke[] | undefined {
  if (shape.kind !== 'shape') return undefined
  const geometry = child(child(shape.shown, 'p:spPr'), 'a:custGeom')
  const list = child(geometry, 'a:pathLst')
  if (!list) return undefined
  const paths = elementsOf(list)
  if (paths.length === 0 || paths.length > maxInkStrokes) return undefined
  const frame = onSlide(readTransform(transformOf(shape.shown)), shape.groups)
  if (frame.width <= 0 || frame.height <= 0 || deck.size.width <= 0 || deck.size.height <= 0) return undefined
  const [a, b, c, d, e, f] = matrixOf(frame)
  const strokes: Stroke[] = []
  let count = 0
  for (const path of paths) {
    const width = numberAt(path, 'w'),
      height = numberAt(path, 'h')
    if (
      path.name !== 'a:path' ||
      path.attributes['fill'] !== 'none' ||
      ['false', '0'].includes(path.attributes['stroke'] ?? '') ||
      width === undefined ||
      height === undefined ||
      width <= 0 ||
      height <= 0
    )
      return undefined
    const steps = elementsOf(path)
    count += steps.length
    if (steps.length < 2 || count > maxInkPoints) return undefined
    const points: Point[] = []
    for (const step of steps) {
      if (step.name !== (points.length === 0 ? 'a:moveTo' : 'a:lnTo')) return undefined
      const pt = child(step, 'a:pt'),
        left = numberAt(pt, 'x'),
        top = numberAt(pt, 'y')
      if (left === undefined || top === undefined) return undefined
      const x = (left * frame.width) / width,
        y = (top * frame.height) / height
      points.push({ x: fraction(a * x + c * y + e, deck.size.width), y: fraction(b * x + d * y + f, deck.size.height) })
    }
    strokes.push(points)
  }
  return strokes
}
