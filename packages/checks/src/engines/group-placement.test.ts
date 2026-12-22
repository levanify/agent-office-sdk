import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, checkPackage, elementsOf, OfficePackage, type Element } from '@office/ooxml'
import { expect, it } from 'vitest'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

const a = 'Slide 1/First',
  b = 'Slide 1/Second',
  c = 'Slide 1/Third',
  inner = 'Slide 1/Group 4',
  outer = 'Slide 1/Group 5'
const initialGroup = { edit: 'groupShapes' as const, group: true, shapes: [a, b] }
const arrange = { edit: 'arrangeShapes' as const, distribute: 'across' as const, shapes: [a, b, c] }
function file() {
  const start = new TryDeck()
  const add = (name: string, x: number, width: number) => ({
    edit: 'addShape',
    kind: 'rect',
    name,
    slide: 'Slide 1',
    position: { x, y: 30, width, height: 20 },
  })
  start.does(
    { edit: 'addSlide', layout: 'Blank', where: 'end' },
    add('First', 10, 30),
    add('Second', 70, 50),
    add('Third', 170, 80),
  )
  return start
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
type Show = ReturnType<typeof decks.open>
const inspect = (show: Show, place: string) => done(show.read({ what: 'object', place })).objects?.[0]
const id = (show: Show, place: string) => {
  const key = inspect(show, place)?.id
  if (key === undefined) throw new Error('Missing identity')
  return key
}
function root(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((name) => /^ppt\/slides\/[^/]+\.xml$/.test(name)) ?? ''
  const tree = pack.xml(path)
  if (!tree) throw new Error('Missing slide')
  return at(tree, 'p:cSld', 'p:spTree')
}
function layers(tree: Element | undefined): readonly string[] {
  if (tree === undefined) return []
  return elementsOf(tree).flatMap((item) => {
    if (item.name !== 'p:sp' && item.name !== 'p:grpSp') return []
    const group = item.name === 'p:grpSp'
    const name = attribute(at(item, group ? 'p:nvGrpSpPr' : 'p:nvSpPr', 'p:cNvPr'), 'name')
    return [group ? name + '(' + layers(item).join(',') + ')' : (name ?? '')]
  })
}
it('D08 nests two transformed groups, flattens each without moving the children and reopens the slide [cap:SL-23] [cap:CMD-DECK-GROUP-SHAPES]', () => {
  const start = file()
  const show = decks.open(start.save(), { context: start.context })
  try {
    const first = id(show, a),
      second = id(show, b),
      third = id(show, c)
    done(
      show.edit([
        initialGroup,
        { edit: 'groupShapes', group: true, shapes: [inner, c] },
        { edit: 'setPosition', shapes: [outer], flipH: true, rotation: 90 },
      ]),
    )
    const parent = id(show, outer),
      child = id(show, inner)
    expect(layers(root(show))).toEqual(['Group 5(Group 4(First,Second),Third)'])
    const frame = { x: 115, y: 135, width: 30, height: 20, rotation: 90, flipH: true, flipV: false }
    expect(inspect(show, first)).toMatchObject({ shapePlacement: { groups: [parent, child], frame, depth: 0 } })
    expect(inspect(show, inner)).toMatchObject({
      shapePlacement: { groups: [parent], depth: 0, members: [first, second] },
    })
    expect(done(show.read({ what: 'content', place: outer })).text?.[0]).toMatchObject({
      shapePlacement: { groups: [], members: [child, third] },
    })
    const split = (name: string) => done(show.edit([{ edit: 'groupShapes', group: false, shapes: [name] }]))
    split(outer)
    expect(inspect(show, a)).toMatchObject({ shapePlacement: { groups: [child], frame } })
    split(inner)
    expect(inspect(show, a)).toMatchObject({ shapePlacement: { groups: [], frame } })
    expect(inspect(show, b)).toMatchObject({
      shapePlacement: { groups: [], frame: { x: 105, y: 65, rotation: 90, flipH: true } },
    })
    expect(inspect(show, c)).toMatchObject({
      shapePlacement: { groups: [], frame: { x: 90, y: -50, rotation: 90, flipH: true } },
    })
    expect(layers(root(show))).toEqual(['First', 'Second', 'Third'])
    done(show.undo())
    expect(inspect(show, a)).toMatchObject({ shapePlacement: { groups: [child], frame } })
    done(show.redo())
    const reopened = done(
      decks.importOffice(done(show.exportOffice()).bytes, 'Nested.pptx', { context: start.context }),
    )
    try {
      expect(inspect(reopened, a)).toMatchObject({ shapePlacement: { groups: [], frame } })
    } finally {
      reopened.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 distributes unequal widths and keeps relative order for a noncontiguous pair [cap:SL-24] [cap:CMD-DECK-ARRANGE-SHAPES]', () => {
  const start = file()
  const show = decks.open(start.save(), { context: start.context })
  try {
    done(show.edit([arrange, { edit: 'arrangeShapes', shapes: [c, a], order: 'front' }]))
    expect(layers(root(show))).toEqual(['Second', 'First', 'Third'])
    expect(inspect(show, a)).toMatchObject({ shapePlacement: { depth: 1, frame: { x: 10, width: 30 } } })
    expect(inspect(show, b)).toMatchObject({ shapePlacement: { depth: 0, frame: { x: 80, width: 50 } } })
    expect(inspect(show, c)).toMatchObject({ shapePlacement: { depth: 2, frame: { x: 170, width: 80 } } })
    expect(inspect(show, b)).not.toHaveProperty('shapePlacement.members')
    done(show.undo())
    expect(inspect(show, b)).toMatchObject({ shapePlacement: { depth: 1, frame: { x: 70 } } })
    done(show.redo())
    const copy = decks.open(done(show.save()), { context: start.context })
    try {
      expect(inspect(copy, b)).toMatchObject({ shapePlacement: { depth: 0, frame: { x: 80 } } })
      done(copy.edit([{ ...arrange, to: 'slide', align: 'middle' }]))
      expect(inspect(copy, a)).toMatchObject({ shapePlacement: { frame: { x: 200, y: 260 } } })
      expect(inspect(copy, b)).toMatchObject({ shapePlacement: { frame: { x: 430, y: 260 } } })
      expect(inspect(copy, c)).toMatchObject({ shapePlacement: { frame: { x: 680, y: 260 } } })
    } finally {
      copy.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 refuses a mixed parent selection, undersized spacing and concurrent deletion of group or distribution inputs [cap:SL-23] [cap:SL-24]', () => {
  const start = file()
  for (const action of [initialGroup, arrange]) {
    expect(bothOrders(start.save(), [action], [{ edit: 'deleteShapes', shapes: [b] }])).toMatchObject({ clash: true })
  }
  const show = decks.open(start.save(), { context: start.context })
  try {
    done(show.edit([initialGroup]))
    const before = done(show.save())
    expect(show.edit([{ ...initialGroup, shapes: [a, c] }])).toHaveProperty('refused', 'invalid')
    expect(show.edit([{ ...arrange, shapes: [a, b] }])).toHaveProperty('refused', 'invalid')
    expect(done(show.save())).toEqual(before)
  } finally {
    show.dispose()
  }
})
