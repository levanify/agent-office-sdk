import { expect, it } from 'vitest'
import { isRefusal, type Refusal } from '@office/core'
import { decks } from '@office/deck'
import { OfficePackage } from '@office/ooxml'
import { TryDeck } from '../decks/try-deck.ts'
import { bothOrders } from '../decks/two-authors.ts'

function done<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const left = 'Slide 1/Start',
  right = 'Slide 1/Finish',
  arrow = 'Slide 1/Route',
  group = 'Slide 1/Group 3'
const shape = {
  edit: 'addShape',
  slide: 'Slide 1',
  name: 'Start',
  kind: 'rect',
  position: { x: 20, y: 30, width: 80, height: 40 },
}
const line = { ...shape, name: 'Route', kind: 'straightConnector1' }
const ports = { start: { target: left, site: 3 }, end: { target: right, site: 1 } }
function board() {
  const file = new TryDeck()
  file.does(
    { edit: 'addSlide', where: 'end', layout: 'Blank' },
    shape,
    { ...shape, name: 'Finish', position: { ...shape.position, x: 300, y: 90 } },
    { edit: 'groupShapes', shapes: [left, right], group: true },
  )
  file.does(line)
  return file
}
it('D08 binds an endpoint in a flipped group and detects stale moves of the containing group [cap:SL-22]', () => {
  const file = board()
  const move = { edit: 'setPosition', shapes: [group], flipH: true, rotation: 90 }
  const attach = { edit: 'setPosition' as const, shapes: [arrow], connectorPorts: ports }
  expect(bothOrders(file.save(), [move], [attach])).toMatchObject({ clash: true })
  file.does(move)
  const show = decks.open(file.save(), { context: file.context })
  try {
    done(show.edit([attach]))
    const see = () => done(show.read({ what: 'object', place: arrow })).objects
    expect(see()).toMatchObject([
      { connector: { start: { x: 230, y: 180, site: 3 }, end: { x: 170, y: -20, site: 1 } } },
    ])
    done(show.edit([{ edit: 'setPosition', shapes: [group], moveY: 40 }]))
    expect(see()).toMatchObject([
      { connector: { start: { x: 230, y: 220, site: 3 }, end: { x: 170, y: 20, site: 1 } } },
    ])
  } finally {
    show.dispose()
  }
})
it('D08 honors movement and size locks when connecting an imported line [cap:SL-22]', () => {
  const file = board()
  const show = decks.open(file.save(), { context: file.context })
  try {
    const pack = OfficePackage.open(done(show.exportOffice()).bytes)
    const path = pack.paths.find((name) => /^ppt\/slides\/[^/]+\.xml$/.test(name)) ?? ''
    const xml = pack.text(path) ?? ''
    expect(xml).toContain('<p:cNvCxnSpPr/>')
    for (const key of ['noMove', 'noResize']) {
      const locked = xml.replace('<p:cNvCxnSpPr/>', '<p:cNvCxnSpPr><a:cxnSpLocks ' + key + '="1"/></p:cNvCxnSpPr>')
      pack.setBytes(path, new TextEncoder().encode(locked))
      const imported = done(decks.importOffice(pack.save(), 'Protected.pptx', { context: file.context }))
      try {
        const before = done(imported.save())
        expect(imported.edit([{ edit: 'setPosition', shapes: [arrow], connectorPorts: ports }])).toHaveProperty(
          'refused',
          'not_allowed',
        )
        expect(done(imported.save())).toEqual(before)
      } finally {
        imported.dispose()
      }
    }
  } finally {
    show.dispose()
  }
})
