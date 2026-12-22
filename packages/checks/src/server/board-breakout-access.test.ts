import { boardFrames } from '@office/server'
import { expect, it, vi } from 'vitest'
import { z } from 'zod'
import { company, emailOf, idIn, joins, makePlace, openOffice } from './test-office.ts'
const action = 'board.breakout'
const watch = { action, step: 'inspect' }
const label = 'Review'
it('P03 A09 races room joins and honors locks, hidden frames and expiry without affecting standalone Board rights [cap:BO-36]', async () => {
  const place = await makePlace()
  const office = openOffice(place, {
    types: [boardFrames({ layout: true, allow: (name) => name === 'hideFrame' || name === 'lockFrame' })],
  })
  try {
    const team = await company(office, 'round'),
      { boss, shared } = team
    const writer = await joins(office, team, 'editor', 'editor')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Group', in: shared }))
    const room = idIn(await boss.do('create', { type: 'board', title: 'Room', in: shared }))
    await boss.edit(room, [{ edit: 'addFrame', x: 0, y: 0, width: 280, height: 90, label, clip: true }])
    const first = z.array(z.object({ id: z.string() })).parse((await boss.read(room, { what: 'object' }))['objects'])[0]
    if (!first) throw Error('No frame')
    const group = { id: room, revision: 1, frames: [first.id], members: [emailOf(team, 'editor')] }
    const start = { action, step: 'start', revision: 0, groups: [group] }
    const open = await boss.do('session', { id, command: start })
    const session = idIn(open, 'session')
    const join = { id, command: { action, step: 'join', sequence: 1, session, revision: 0, room } }
    const results = await Promise.all([
      writer.send('session', { ...join, changeId: writer.changeId() }),
      writer.send('session', { ...join, changeId: writer.changeId() }),
    ])
    expect(results.filter((r) => 'refused' in r)).toMatchObject([{ refused: 'changed_since' }])
    expect(results.filter((r) => !('refused' in r))).toHaveLength(1)
    const edit = [{ edit: 'renameFrame', id: first.id, label: 'Decision' }]
    const options = { boardRoom: { id, session, sequence: 2 }, exactRevision: true }
    await boss.edit(room, [{ edit: 'lockFrame', id: first.id, locked: true }])
    expect(await writer.tryEdit(room, edit, options)).toHaveProperty('refused', 'locked')
    expect(await writer.do('session', { id, command: watch })).toMatchObject({
      screen: { current: { frames: [{ id: first.id, locked: true }] } },
    })
    await boss.edit(room, [{ edit: 'lockFrame', id: first.id, locked: false }])
    await boss.edit(room, [{ edit: 'hideFrame', id: first.id, hidden: true }])
    expect(await writer.tryEdit(room, edit, options)).toHaveProperty('refused', 'not_allowed')
    expect(await writer.send('session', { id, command: watch, changeId: writer.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    await boss.edit(room, [{ edit: 'hideFrame', id: first.id, hidden: false }])
    const show = await writer.do('session', { id, command: watch })
    expect(show).toMatchObject({ screen: { current: { revision: 5, frames: [{ label }] } } })
    vi.useFakeTimers({ toFake: ['Date'] })
    try {
      vi.setSystemTime(Date.parse(idIn(open, 'expires')) + 1)
      expect(await writer.tryEdit(room, edit, options)).toHaveProperty('refused', 'not_allowed')
      expect(await writer.send('session', { id, command: watch, changeId: writer.changeId() })).toHaveProperty(
        'refused',
        'not_allowed',
      )
    } finally {
      vi.useRealTimers()
    }
    expect(await writer.lines(room)).toEqual([label])
    expect(await writer.edit(room, edit)).toHaveProperty('revision', 6)
    expect(await boss.lines(room)).toEqual(['Decision'])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
