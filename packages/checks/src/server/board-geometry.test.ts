import { viewport } from '@office/board'
import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, good, idIn, joins, listIn, makePlace, openOffice } from './test-office.ts'

it('T13 returns stable local transforms and ancestor-clipped world paint to a Board viewer [cap:BO-02]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const team = await company(office, 'layout')
    const { boss, shared } = team
    const reader = await agentOf(await joins(office, team, 'viewer', 'viewer'), true)
    const id = idIn(await boss.do('create', { type: 'board', title: 'Nested', in: shared }))
    const outer = { edit: 'addFrame', label: 'Outer', x: 500, y: -100, width: 200, height: 100, clip: true }
    await boss.edit(id, [
      outer,
      { ...outer, label: 'Middle', x: 650, y: -80, clip: false },
      { ...outer, label: 'Detail', x: 640, y: -60 },
      { ...outer, label: 'Hidden', x: 720, y: -20 },
    ])
    const ids = listIn(await reader.read(id, { what: 'object' }), 'objects', z.object({ id: z.string() })).map(
      (item) => item.id,
    )
    const [root, middle, child, hidden] = ids
    if (root === undefined || middle === undefined || child === undefined || hidden === undefined)
      throw Error('Missing test frames')
    await boss.edit(id, [
      { edit: 'reparentFrame', id: middle, parent: root },
      { edit: 'reparentFrame', id: child, parent: middle },
      { edit: 'reparentFrame', id: hidden, parent: child },
    ])
    await boss.edit(id, [{ edit: 'moveFrame', id: root, x: -20, y: 10 }])
    const detail = {
      id: child,
      frame: {
        parent: middle,
        x: 120,
        y: 50,
        width: 200,
        height: 100,
        local: { x: -10, y: 20 },
        paint: { left: 120, right: 180, top: 50, bottom: 110 },
      },
    }
    const clipped = { id: hidden, frame: { parent: child, x: 200, y: 90, local: { x: 80, y: 40 }, paint: null } }
    const visible = [
      {
        id: root,
        frame: { parent: null, local: { x: -20, y: 10 }, paint: { left: -20, right: 180, top: 10, bottom: 110 } },
      },
      {
        id: middle,
        frame: { parent: root, local: { x: 150, y: 20 }, paint: { left: 130, right: 180, top: 30, bottom: 110 } },
      },
      detail,
    ]
    expect(await reader.read(id, { what: 'object' })).toMatchObject({ revision: 3, objects: [...visible, clipped] })
    for (const item of [...visible, clipped])
      expect(await reader.read(id, { what: 'object', place: item.id })).toMatchObject({ revision: 3, objects: [item] })
    const view = good(viewport({ center: { x: 100, y: 0 }, width: 800, height: 600, zoom: 1 }))
    expect(await reader.read(id, view.request)).toMatchObject({ revision: 3, objects: visible })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120_000)
