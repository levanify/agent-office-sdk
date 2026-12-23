import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { company, emailOf, idIn, joins, makePlace, openOffice } from './test-office.ts'
const action = 'board.breakout'
const parent = { edit: 'addFrame', label: 'Review', width: 340, height: 240, x: 0, y: 0, clip: true }
const first = z.array(z.object({ id: z.string() }))
it('A09 P03 returns a nested main Board selection without admitting nested room content [cap:BO-36]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const team = await company(office, 'rooms'),
      { boss, shared } = team
    const author = await joins(office, team, 'writer', 'editor')
    const board = async (title: string) => {
      const id = idIn(await boss.do('create', { type: 'board', title, in: shared }))
      await boss.edit(id, [parent, { ...parent, label: 'Decision', x: 20, y: 20, width: 100, height: 70 }])
      const [outer, inner] = first.parse((await boss.read(id, { what: 'object' }))['objects'])
      if (!outer || !inner) throw Error('Missing nested frames')
      await boss.edit(id, [{ edit: 'reparentFrame', id: inner.id, parent: outer.id }])
      return { id, outer: outer.id, inner: inner.id }
    }
    const main = await board('Agenda'),
      room = await board('Discussion')
    const id = main.id
    const group = { id: room.id, revision: 2, members: [emailOf(team, 'writer')] }
    const start = { action, step: 'start', revision: 2 }
    expect(
      await boss.send('session', {
        id,
        command: { ...start, groups: [{ ...group, frames: [room.inner] }] },
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused', 'invalid')
    const result = await boss.do('session', { id, command: { ...start, groups: [{ ...group, frames: [room.outer] }] } })
    const session = idIn(result, 'session')
    const command = { action, step: 'join', session, sequence: 1, room: room.id, mainFrame: main.inner, revision: 2 }
    const entered = await author.send('session', { id, command, changeId: author.changeId() })
    expect(entered).not.toHaveProperty('refused')
    expect(entered).toMatchObject({
      sequence: 2,
      screen: { mainFrame: main.inner, current: { id: room.id, frames: [{ id: room.outer }] } },
    })
    expect(JSON.stringify(entered)).not.toContain(room.inner)
    const exit = await author.do('session', { id, command: { action, step: 'leave', session, sequence: 2 } })
    expect(exit).toMatchObject({ sequence: 3, screen: { mainFrame: main.inner } })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
