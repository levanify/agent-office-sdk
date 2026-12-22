import { boardFrames, Contract } from '@office/server'
import { expect, it } from 'vitest'
import { z } from 'zod'
import { agentOf, company, emailOf, good, idIn, joins, makePlace, openOffice } from './test-office.ts'
const action = 'board.breakout'
const inspect = { action, step: 'inspect' }
const frame = { edit: 'addFrame', label: 'Shared task', x: 20, y: 20, width: 160, height: 90, clip: true }
const first = z.array(z.object({ id: z.string() }))
it('T13 A02 advertises the Board breakout session and room edit only for installed Boards [cap:BO-36]', () => {
  const contract = new Contract()
  for (const types of [new Set(['document']), new Set(['board']), new Set(['board', 'records'])]) {
    expect(JSON.stringify(contract.inputOf('session', types)).includes(action)).toBe(types.has('board'))
    expect(JSON.stringify(contract.inputOf('edit', types)).includes('boardRoom')).toBe(types.has('board'))
  }
})
it('P03 T06 keeps room assignments separate from access and checks deleted rooms, removed members and disconnected agents on retries [cap:BO-36]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const team = await company(office, 'plans'),
      { boss, shared } = team
    const author = await joins(office, team, 'writer', 'editor'),
      peer = await joins(office, team, 'other', 'editor'),
      agent = await agentOf(author)
    const writer = emailOf(team, 'writer'),
      other = emailOf(team, 'other')
    const id = idIn(await boss.do('create', { type: 'board', title: 'Main', in: shared }))
    const room = async (title: string) => {
      const space = good(await office.settings.addWorkspace(boss.key, title, 'UTC')).id
      const child = idIn(await boss.do('create', { type: 'board', title, in: space }))
      await boss.edit(child, [
        { ...frame, label: title + ' goal' },
        { ...frame, label: 'Outside room selection', x: 270 },
      ])
      const [chosen, extra] = first.parse((await boss.read(child, { what: 'object' }))['objects'])
      if (!chosen || !extra) throw Error('Room frames missing')
      const share = async (to: string) =>
        good(await boss.approve(await boss.do('share', { id: space, change: { kind: 'give', to, role: 'editor' } })))
      return {
        space,
        child,
        chosen,
        extra,
        share,
        assign: (member: string) => ({ id: child, revision: 1, frames: [chosen.id], members: [member] }),
      }
    }
    const one = await room('East'),
      two = await room('West')
    const groups = [one.assign(writer), two.assign(other)]
    const start = { action, step: 'start', revision: 0, groups }
    expect(await boss.send('session', { id, command: start, changeId: boss.changeId() })).toMatchObject({
      refused: 'not_allowed',
    })
    expect(await author.send('fetch', { id: one.child, what: 'object' })).toHaveProperty('refused')
    await one.share(writer)
    await two.share(other)
    expect(await author.send('session', { id, command: start, changeId: author.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const open = await boss.do('session', { id, command: start }),
      session = idIn(open, 'session')
    const join = { action, step: 'join', room: one.child, sequence: 1, revision: 0, session }
    const west = await peer.do('session', { id, command: inspect })
    expect(JSON.stringify(west)).not.toContain(one.child)
    expect(await peer.send('session', { id, command: join, changeId: peer.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const entry = { id, command: join, changeId: author.changeId() }
    const entered = good(await author.send('session', entry))
    expect(entered).toMatchObject({
      sequence: 2,
      screen: { current: { id: one.child, frames: [{ id: one.chosen.id, label: 'East goal' }] } },
    })
    for (const secret of [two.child, 'West', 'Outside room selection', writer, other])
      expect(JSON.stringify(entered)).not.toContain(secret)
    const edit = { edit: 'renameFrame', id: one.chosen.id, label: 'Done' }
    const details = { boardRoom: { id, session, sequence: 2 }, exactRevision: true }
    expect(await author.tryEdit(one.child, [{ ...edit, id: one.extra.id }], details)).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(await agent.tryEdit(one.child, [edit], details)).toHaveProperty('refused')
    const agentJoin = { ...entry, changeId: agent.changeId() }
    expect(await agent.send('session', agentJoin)).toHaveProperty('sequence', 2)
    good(await office.settings.signOut(agent.key))
    expect(await agent.send('session', agentJoin)).toHaveProperty('refused')
    const changeId = author.changeId()
    const applied = await author.edit(one.child, [edit], { ...details, changeId })
    expect(applied).toHaveProperty('revision', 2)
    good(await boss.approve(await boss.do('share', { id: one.space, change: { kind: 'remove', from: writer } })))
    expect(JSON.stringify(await author.send('session', entry))).not.toContain('Done')
    expect(await author.send('session', entry)).toHaveProperty('refused')
    expect(await author.tryEdit(one.child, [edit], { ...details, changeId })).toHaveProperty('refused')
    expect(await author.do('session', { id, command: { action, step: 'leave', session, sequence: 2 } })).toMatchObject({
      sequence: 3,
      screen: { groups: [] },
    })
    const joined = { id, command: { ...join, room: two.child }, changeId: peer.changeId() }
    good(await peer.send('session', joined))
    good(await boss.approve(await boss.do('delete', { id: two.child })))
    expect(await peer.send('session', joined)).toHaveProperty('refused')
    expect(await peer.do('session', { id, command: { action, step: 'leave', session, sequence: 2 } })).toHaveProperty(
      'sequence',
      3,
    )
    expect(await boss.lines(one.child)).toEqual(['Done', 'Outside room selection'])
    expect(await boss.lines(id)).toEqual([])
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
