import { geometryIn, matrixOf } from '@office/draw'
import { child, element, elementsOf, withChild, type Element } from '@office/ooxml'
import { toUnits } from './ids.ts'
import { lookOf } from './inherit.ts'
import { order } from './order.data.ts'
import { contoursOf, same, vertex, type Contour, type Vertex } from './path-contours.ts'
import { replaced } from './pieces.ts'
import { plain, readTransform, transformOf, withPosition } from './position.ts'
import { placeholderOf, textBodyOf, type ShapeView } from './shapes.ts'
import { bodyText } from './text-body.ts'
export function shapePath(shape: ShapeView) {
  if (
    shape.kind !== 'shape' ||
    shape.groups.length > 0 ||
    placeholderOf(shape.shown) !== undefined ||
    bodyText(textBodyOf(shape.shown)) !== ''
  )
    return undefined
  const frame = readTransform(transformOf(shape.shown))
  if (frame.width <= 0 || frame.height <= 0) return undefined
  const look = lookOf(shape.shown)
  if (!child(look, 'a:custGeom') && !child(look, 'a:prstGeom')) return undefined
  const custom = child(look, 'a:custGeom')
  if (
    custom &&
    elementsOf(custom).some(
      (e) => ['a:gdLst', 'a:ahLst', 'a:cxnLst', 'a:avLst'].includes(e.name) && elementsOf(e).length > 0,
    )
  )
    return undefined
  const geometry = geometryIn(look, frame.width, frame.height)
  const outline = geometry?.paths[0]
  if (
    !geometry ||
    geometry.paths.length !== 1 ||
    !outline ||
    outline.fill !== 'norm' ||
    !outline.path.endsWith('Z') ||
    outline.path.length > 16000
  )
    return undefined
  const [a, b, c, d, e, f] = matrixOf(frame)
  const rings: Vertex[][] = []
  for (const loop of outline.path.slice(0, -1).split('Z')) {
    if (!/^M-?[\d.]+ -?[\d.]+(?:L-?[\d.]+ -?[\d.]+){2,}$/.test(loop)) return undefined
    const ring = loop
      .slice(1)
      .split('L')
      .map((pair) => {
        const [x = 0, y = 0] = pair.split(' ').map(Number)
        return vertex(a * x + c * y + e, b * x + d * y + f)
      })
    const first = ring[0],
      last = ring.at(-1)
    if (first && last && same(first, last)) ring.pop()
    rings.push(ring)
  }
  const contours = contoursOf(rings)
  return contours ? { contours } : undefined
}
export type ShapePath = NonNullable<ReturnType<typeof shapePath>>
export function extent(contours: readonly Contour[]) {
  const all = contours.flatMap((c) => c.vertices)
  const xs = all.map((p) => p.x),
    ys = all.map((p) => p.y)
  const x = Math.min(...xs),
    y = Math.min(...ys)
  return plain({ x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y })
}
export function withShapePath(shape: Element, contours: readonly Contour[]) {
  const box = extent(contours)
  const commands = contours.flatMap((c) => [
    ...c.vertices.map(({ x, y }, index) =>
      element(index === 0 ? 'a:moveTo' : 'a:lnTo', {}, [
        element('a:pt', { x: toUnits(x) - toUnits(box.x), y: toUnits(y) - toUnits(box.y) }),
      ]),
    ),
    element('a:close'),
  ])
  const geom = element('a:custGeom', {}, [
    element('a:avLst'),
    element('a:gdLst'),
    element('a:ahLst'),
    element('a:cxnLst'),
    element('a:rect', { l: 'l', t: 't', r: 'r', b: 'b' }),
    element('a:pathLst', {}, [
      element(
        'a:path',
        { w: toUnits(box.x + box.width) - toUnits(box.x), h: toUnits(box.y + box.height) - toUnits(box.y) },
        commands,
      ),
    ]),
  ])
  const look = child(shape, 'p:spPr') ?? element('p:spPr')
  const changed = replaced(
    look,
    ['a:xfrm', 'a:prstGeom', 'a:custGeom'],
    [withPosition(undefined, 'a:xfrm', box), geom],
    order.shapeLook,
  )
  return withChild(shape, changed, order.shape)
}
