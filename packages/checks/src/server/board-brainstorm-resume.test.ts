import { boardFrames } from '@office/server'
import { expect, it } from 'vitest'
import { agentOf, company, good, idIn, makePlace, openOffice } from './test-office.ts'
const action = 'board.brainstorm'
const start = { action, step: 'start', scope: 'board', revision: 0 }
const edits = [{ edit: 'addFrame', label: 'Unreleased', width: 180, height: 120, x: 0, y: 0, clip: true }]
it('A09 P03 resumes a private Board batch after a page reload on its original sign-in and keeps the earliest reveal time [cap:BO-33]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const { boss, shared } = await company(office, 'board')
    const id = idIn(await boss.do('create', { type: 'board', in: shared, title: 'In progress' }))
    const revealAt = new Date(Date.now() + 180000).toISOString()
    const session = idIn(await boss.do('session', { id, command: { ...start, revealAt } }), 'session')
    await boss.do('session', { id, command: { action, session, step: 'set', sequence: 1, revision: 0, edits } })
    const after = boss.on(office)
    const retry = await after.send('session', { id, command: start, changeId: after.changeId() })
    expect(retry).not.toHaveProperty('refused')
    expect(retry).toMatchObject({ session, sequence: 2, screen: { edits, revealAt } })
    expect(
      await after.tryEdit(id, edits, { exactRevision: true, boardReveal: { session, scope: 'board', sequence: 2 } }),
    ).toHaveProperty('refused', 'not_allowed')
    await after.do('session', { id, command: { action, session, step: 'close', sequence: 2, revision: 0 } })
    const fresh = await after.do('session', { id, command: start })
    expect(fresh['session']).not.toBe(session)
    expect(fresh).toMatchObject({ screen: { edits: [] } })
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
it('P03 T06 dismisses a pending Board reveal on agent disconnect and refuses a deleted Board [cap:BO-33]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const { boss, shared } = await company(office, 'work'),
      agent = await agentOf(boss)
    const id = idIn(await boss.do('create', { type: 'board', in: shared, title: 'Plan' }))
    const session = idIn(await agent.do('session', { id, command: start }), 'session')
    await agent.do('session', { id, command: { action, session, step: 'set', sequence: 1, revision: 0, edits } })
    const release = await agent.edit(id, edits, {
      exactRevision: true,
      boardReveal: { session, scope: 'board', sequence: 2 },
    })
    expect(release).toHaveProperty('approvalUrl')
    good(await office.settings.signOut(agent.key))
    expect(await boss.approve(release)).toHaveProperty('refused')
    expect(await boss.lines(id)).toEqual([])
    const local = idIn(await boss.do('session', { id, command: start }), 'session')
    good(await boss.approve(await boss.do('delete', { id })))
    expect(
      await boss.send('session', {
        id,
        command: { action, session: local, step: 'inspect' },
        changeId: boss.changeId(),
      }),
    ).toHaveProperty('refused')
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
