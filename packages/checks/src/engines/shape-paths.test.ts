import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, child, checkPackage, elementsOf, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const blank = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
const a = 'Slide 1/Left'
const b = 'Slide 1/Right'
const input = { edit: 'setShapePath' as const, operands: [a, b] }
const position = { x: 10, y: 20, width: 100, height: 80, rotation: 0, flipH: false, flipV: false }
const shape = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Left',
  kind: 'rect',
  position,
  look: { fill: '#551122' },
} as const
const second = { ...shape, name: 'Right', position: { ...position, x: 60, y: 40 } }
const op = { edit: 'setShapePath' as const, shape: a, contour: 0, vertex: 0 }
const point = (x: number, y: number) => ({ x, y })
type Point = ReturnType<typeof point>
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.create>
function native(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const slide = pack.xml(pack.paths.find((path) => /^ppt\/slides\/[^/]+\.xml$/.test(path)) ?? '')
  if (!slide) throw new Error('Expected one slide')
  return [...everyElement(slide)]
    .filter((item) => item.name === 'p:sp')
    .map((item) => {
      const properties = child(item, 'p:spPr')
      const path = at(properties, 'a:custGeom', 'a:pathLst', 'a:path')
      if (!path) throw new Error('Expected native custom geometry')
      const origin = at(properties, 'a:xfrm', 'a:off')
      const rings: Point[][] = []
      for (const step of elementsOf(path)) {
        if (step.name === 'a:moveTo') rings.push([])
        if (step.name === 'a:close') continue
        const vertex = child(step, 'a:pt')
        const coord = (axis: string) => (Number(attribute(vertex, axis)) + Number(attribute(origin, axis))) / 12700
        rings.at(-1)?.push(point(coord('x'), coord('y')))
      }
      return rings
    })
}
function area(ring: readonly Point[]) {
  return (
    ring.reduce((sum, value, index) => {
      const next = ring[(index + 1) % ring.length]
      if (!next) throw new Error('No next vertex')
      return sum + value.x * next.y - next.x * value.y
    }, 0) / 2
  )
}
function contains(rings: readonly (readonly Point[])[], x: number, y: number) {
  let crossings = 0
  for (const ring of rings)
    for (const [i, from] of ring.entries()) {
      const to = ring[(i + 1) % ring.length]
      if (to && from.y > y !== to.y > y && x < from.x + ((y - from.y) * (to.x - from.x)) / (to.y - from.y)) crossings++
    }
  return crossings % 2 === 1
}
const inspect = (show: Show) => done(show.read({ what: 'object', place: a })).objects?.[0]
it('D04 D08 computes all five path combinations and independently measures the exported closed regions [cap:SL-27] [cap:CMD-DECK-SET-SHAPE-PATH]', () => {
  for (const [operation, areas, inside] of [
    ['union', [13000], [true, true, true]],
    ['intersect', [3000], [false, true, false]],
    ['subtract', [5000], [true, false, false]],
    ['combine', [10000], [true, false, true]],
    ['fragment', [3000, 5000, 5000], [true, true, true]],
  ] as const) {
    const host = new TryDeck()
    const show = decks.create('Regions', { context: host.context })
    try {
      done(show.edit([blank, shape, second]))
      const before = done(show.save()),
        id = inspect(show)?.id
      expect(show.edit([{ ...input, operation }])).not.toHaveProperty('refused')
      const paths = native(show)
      expect(paths.map((rings) => rings.map(area).reduce((x, y) => x + y, 0)).sort((x, y) => x - y)).toEqual(areas)
      expect([30, 80, 130].map((x) => paths.some((path) => contains(path, x, 60)))).toEqual(inside)
      expect(inspect(show)).toMatchObject({ id, shapePaint: { fill: { colour: '#551122' } } })
      const after = done(show.save())
      done(show.undo())
      expect(done(show.save())).toEqual(before)
      done(show.redo())
      expect(done(show.save())).toEqual(after)
      expect(native(show)).toEqual(paths)
    } finally {
      show.dispose()
    }
  }
})
it('D04 D08 cuts a hole of opposite winding then moves, inserts and removes vertices after reimport [cap:SL-27] [cap:SL-27-EXT] [cap:CMD-DECK-SET-SHAPE-PATH]', () => {
  const host = new TryDeck()
  const show = decks.create('Frame', { context: host.context })
  try {
    done(show.edit([blank, shape, { ...second, position: { ...position, x: 30, y: 40, width: 50, height: 40 } }]))
    expect(show.edit([{ ...input, operation: 'subtract' }])).not.toHaveProperty('refused')
    expect(native(show)[0]?.map(area)).toEqual([8000, -2000])
    const expected = { shapePath: { contours: [{ hole: false }, { hole: true }] } }
    expect(inspect(show)).toMatchObject(expected)
    expect(done(show.read({ what: 'content', place: a }))).toMatchObject({ text: [expected] })
    const copy = done(decks.importOffice(done(show.exportOffice()).bytes, 'Frame.pptx', { context: host.context }))
    try {
      const before = native(copy)
      const first = before[0]?.[0]?.[0],
        next = before[0]?.[0]?.[1]
      if (!first || !next) throw new Error('Missing edge')
      const midpoint = point((first.x + next.x) / 2, (first.y + next.y) / 2)
      done(copy.edit([{ ...op, operation: 'insert', point: midpoint }]))
      expect(native(copy)[0]?.[0]).toHaveLength(5)
      const moved = point(midpoint.x + 3, midpoint.y + 5)
      done(copy.edit([{ ...op, operation: 'move', vertex: 1, point: moved }]))
      expect(native(copy)[0]?.[0]?.[1]).toEqual(moved)
      expect(native(copy)[0]?.[1]).toEqual(before[0]?.[1])
      done(copy.edit([{ ...op, operation: 'remove', vertex: 1 }]))
      expect(native(copy)).toEqual(before)
      done(copy.undo())
      expect(native(copy)[0]?.[0]?.[1]).toEqual(moved)
      done(copy.redo())
      expect(native(copy)).toEqual(before)
    } finally {
      copy.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D04 D08 handles oblique intersections, shared edges, disjoint islands and three operands [cap:SL-27] [cap:CMD-DECK-SET-SHAPE-PATH]', () => {
  const host = new TryDeck()
  const show = decks.create('Edges', { context: host.context })
  const create = {
    edit: 'setShapePath',
    operation: 'create',
    slide: 'Slide 1',
    name: 'Left',
    vertices: [point(0, 0), point(0, 100), point(100, 0)],
  } as const
  try {
    done(show.edit([blank, { ...second, position: { ...position, x: 50, y: 0, height: 100 } }]))
    expect(show.edit([{ ...create, vertices: [...create.vertices] }])).not.toHaveProperty('refused')
    done(show.edit([{ ...input, operation: 'intersect' }]))
    expect(native(show)[0]?.map(area)).toEqual([1250])
    done(show.undo())
    done(show.undo())
    const extra = { ...shape, name: 'Far', position: { ...position, x: 400 } }
    done(show.edit([{ ...shape, position: { ...position, x: 150, y: 0, height: 100 } }, extra]))
    done(show.edit([{ ...input, operands: [a, b, 'Slide 1/Far'], operation: 'union' }]))
    expect(
      native(show)[0]
        ?.map(area)
        .sort((x, y) => x - y),
    ).toEqual([8000, 20000])
  } finally {
    show.dispose()
  }
})
it('D08 refuses empty intersections, invalid or crossing vertices, curves and conflicting shape updates [cap:SL-27] [cap:SL-27-EXT] [cap:CMD-DECK-SET-SHAPE-PATH]', () => {
  const file = new TryDeck()
  file.does(
    blank,
    shape,
    second,
    { ...shape, name: 'Far', position: { ...position, x: 500 } },
    { ...second, kind: 'ellipse', name: 'Oval' },
    { ...shape, text: 'Keep me', name: 'Words' },
  )
  const before = file.save()
  const union = { ...input, operation: 'union' }
  expect(file.tries({ ...union, operands: [a, 'Slide 1/Oval'] })).toHaveProperty('refused', 'unsupported')
  expect(file.tries({ ...union, operands: [a, 'Slide 1/Words'] })).toHaveProperty('refused', 'unsupported')
  for (const invalid of [
    { ...union, operands: [a, a] },
    { ...input, operation: 'intersect', operands: [a, 'Slide 1/Far'] },
    { ...op, operation: 'remove', vertex: 10 },
    { ...op, operation: 'move', point: point(110, 20) },
    {
      edit: 'setShapePath',
      operation: 'create',
      slide: 'Slide 1',
      vertices: [point(0, 0), point(100, 100), point(100, 0), point(0, 100)],
    },
  ])
    expect(file.tries(invalid)).toHaveProperty('refused', 'invalid')
  expect(file.save()).toEqual(before)
  expect(bothOrders(before, [union], [{ edit: 'setPosition', shapes: [b], moveX: 2 }])).toMatchObject({ clash: true })
  expect(bothOrders(before, [union], [{ edit: 'setPosition', shapes: [a], moveY: 1 }])).toMatchObject({ clash: true })
})
