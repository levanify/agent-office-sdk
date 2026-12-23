import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { at, attribute, checkPackage, everyElement, OfficePackage } from '@office/ooxml'
import { expect, it } from 'vitest'
import { bothOrders } from '../decks/two-authors.ts'

const left = 'Slide 1/Start'
const right = 'Slide 1/Finish'
const arrow = 'Slide 1/Route'
const blank = { edit: 'addSlide', layout: 'Blank', where: 'end' } as const
const position = { x: 20, y: 30, width: 80, height: 40, rotation: 0, flipH: false, flipV: false }
const rectangle = { edit: 'addShape', slide: 'Slide 1', kind: 'rect', name: 'Start', position } as const
const line = { ...rectangle, kind: 'bentConnector3', name: 'Route' } as const
const ports = { start: { target: left, site: 3 }, end: { target: right, site: 1 } }
const bound = { ...line, connectorPorts: ports }
const retie = { edit: 'setPosition' as const, shapes: [arrow], connectorPorts: ports }
function host() {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-22T11:00:00.000Z',
      author: 'local',
      ids: { next: () => 'local' + ++next },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
function initial() {
  const show = decks.create('Flow', host())
  done(show.edit([blank, rectangle, { ...rectangle, name: 'Finish', position: { ...position, x: 300, y: 90 } }]))
  return show
}
type Show = ReturnType<typeof initial>
const object = (show: Show, place: string) => done(show.read({ what: 'object', place })).objects?.[0]
function anchor(show: Show, place: string) {
  const id = object(show, place)?.id
  if (id === undefined) throw new Error('Missing shape identity')
  return id
}
function sheet(show: Show) {
  const pack = OfficePackage.open(done(show.exportOffice()).bytes)
  expect(checkPackage(pack)).toEqual([])
  const path = pack.paths.find((item) => /^ppt\/slides\/[^/]+\.xml$/.test(item)) ?? ''
  const tree = pack.xml(path)
  if (!tree) throw new Error('Missing slide')
  const all = [...everyElement(tree)]
  const byName = (name: string) =>
    attribute(
      all.find((node) => node.name === 'p:cNvPr' && node.attributes['name'] === name),
      'id',
    )
  const pathNode = all.find((item) => item.name === 'p:cxnSp')
  return { byName, properties: at(pathNode, 'p:nvCxnSpPr', 'p:cNvCxnSpPr'), box: at(pathNode, 'p:spPr', 'a:xfrm') }
}
it('D08 attaches two native ports, follows translated and turned shapes and reopens the presentation [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]', () => {
  const show = initial()
  try {
    expect(show.edit([bound])).not.toHaveProperty('refused')
    const start = anchor(show, left),
      end = anchor(show, right)
    expect(object(show, left)).toMatchObject({
      connectionSites: [
        { index: 0, x: 60, y: 30 },
        { index: 1, x: 20, y: 50 },
        { index: 2, x: 60, y: 70 },
        { index: 3, x: 100, y: 50 },
      ],
    })
    expect(object(show, arrow)).toMatchObject({
      connector: { start: { x: 100, y: 50, target: start, site: 3 }, end: { x: 300, y: 110, target: end, site: 1 } },
    })
    done(
      show.edit([
        { edit: 'setPosition', shapes: [left], moveX: 40, moveY: 10, width: 120 },
        { edit: 'setPosition', shapes: [right], rotation: 90, flipH: true },
      ]),
    )
    const moved = { start: { x: 180, y: 60, target: start, site: 3 }, end: { x: 340, y: 150, target: end, site: 1 } }
    expect(done(show.read({ what: 'content', place: arrow })).text).toMatchObject([{ connector: moved }])
    const { properties, box, byName } = sheet(show)
    expect(at(properties, 'a:stCxn')?.attributes).toMatchObject({ id: byName('Start'), idx: '3' })
    expect(at(properties, 'a:endCxn')?.attributes).toMatchObject({ id: byName('Finish'), idx: '1' })
    expect(at(box, 'a:off')?.attributes).toMatchObject({ x: '2286000', y: '762000' })
    expect(at(box, 'a:ext')?.attributes).toMatchObject({ cx: '2032000', cy: '1143000' })
    const copy = decks.open(done(show.save()), host())
    try {
      expect(object(copy, arrow)).toMatchObject({ connector: moved })
    } finally {
      copy.dispose()
    }
    const reopened = done(decks.importOffice(done(show.exportOffice()).bytes, 'Flow.pptx', host()))
    try {
      expect(object(reopened, arrow)).toMatchObject({
        connector: {
          start: { ...moved.start, target: anchor(reopened, left) },
          end: { ...moved.end, target: anchor(reopened, right) },
        },
      })
      done(reopened.edit([{ edit: 'setPosition', shapes: [right], moveY: -20 }]))
      expect(object(reopened, arrow)).toMatchObject({ connector: { end: { x: 340, y: 130 } } })
    } finally {
      reopened.dispose()
    }
  } finally {
    show.dispose()
  }
})
it('D08 attaches a curved line by anchor, releases either end and keeps history and copies independent [cap:SL-22] [cap:CMD-DECK-SET-POSITION]', () => {
  const show = initial()
  try {
    done(show.edit([{ ...line, kind: 'curvedConnector3' }]))
    expect(show.edit([retie])).not.toHaveProperty('refused')
    const tied = object(show, arrow)
    const id = anchor(show, left)
    const change = { ...retie, connectorPorts: { start: null, end: { target: id, site: 0 } } }
    done(show.edit([change]))
    const single = { start: { x: 100, y: 50 }, end: { x: 60, y: 30, target: id, site: 0 } }
    expect(object(show, arrow)).toHaveProperty('connector', single)
    expect(at(sheet(show).properties, 'a:stCxn')).toBeUndefined()
    done(show.undo())
    expect(object(show, arrow)).toEqual(tied)
    done(show.redo())
    expect(object(show, arrow)).toHaveProperty('connector', single)
    done(show.edit([blank, { edit: 'copyShapes', shapes: [left, arrow], to: 'Slide 2', moveX: 10, moveY: 10 }]))
    const copyId = anchor(show, 'Slide 2/Start')
    expect(copyId).not.toBe(id)
    done(show.edit([{ edit: 'deleteShapes', shapes: [left] }]))
    expect(object(show, arrow)).toHaveProperty('connector', { start: single.start, end: { x: 60, y: 30 } })
    expect(object(show, 'Slide 2/Route')).toHaveProperty('connector', {
      start: { x: 110, y: 60 },
      end: { x: 70, y: 40, target: copyId, site: 0 },
    })
  } finally {
    show.dispose()
  }
})
it('D08 refuses invalid ports atomically and permits one port on a straight line [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]', () => {
  const show = initial()
  try {
    done(show.edit([line, blank, { ...rectangle, slide: 'Slide 2' }]))
    const before = done(show.save())
    for (const start of [
      { target: left, site: 4 },
      { target: left, site: -1 },
      { target: arrow, site: 0 },
      { target: 'Slide 1', site: 0 },
      { target: 'Slide 2/Start', site: 1 },
      { target: 'Slide 1/Unknown', site: 0 },
    ]) {
      const connectorPorts = { ...ports, start }
      for (const edit of [
        { ...bound, connectorPorts },
        { ...retie, connectorPorts },
      ])
        expect(show.edit([edit])).toHaveProperty('refused', 'invalid')
    }
    for (const edit of [
      { ...rectangle, connectorPorts: ports },
      { ...retie, moveY: 1 },
      { ...retie, shapes: [left] },
      { ...retie, shapes: [arrow, left] },
      { ...retie, connectorPorts: {} },
      { ...bound, connectorPorts: { start: null } },
    ])
      expect(show.edit([edit])).toHaveProperty('refused', 'invalid')
    expect(done(show.save())).toEqual(before)
    const single = { ...line, kind: 'line' as const, name: 'Partial', connectorPorts: { end: ports.end } }
    expect(show.edit([single])).not.toHaveProperty('refused')
    expect(object(show, 'Slide 1/Partial')).toHaveProperty('connector', {
      start: { x: 20, y: 30 },
      end: { x: 300, y: 110, target: anchor(show, right), site: 1 },
    })
  } finally {
    show.dispose()
  }
})
it('D08 conflicts with moving or deleting a new target but commutes with independent text [cap:SL-22] [cap:CMD-DECK-ADD-SHAPE] [cap:CMD-DECK-SET-POSITION]', () => {
  const show = initial()
  try {
    done(show.edit([line]))
    const snapshot = done(show.save())
    for (const attachment of [{ ...bound, name: 'Other' }, retie]) {
      const move = bothOrders(snapshot, [attachment], [{ edit: 'setPosition', shapes: [left], moveX: 15 }])
      expect(move).toMatchObject({ clash: true })
      expect(bothOrders(snapshot, [attachment], [{ edit: 'deleteShapes', shapes: [left] }])).toMatchObject({
        clash: true,
      })
      expect(bothOrders(snapshot, [attachment], [{ edit: 'setText', at: left, text: 'Go' }])).toMatchObject({
        clash: false,
        same: true,
      })
    }
  } finally {
    show.dispose()
  }
})
