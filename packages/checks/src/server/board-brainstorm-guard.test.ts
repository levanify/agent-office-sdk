import { boardFrames, Contract } from '@office/server'
import { expect, it, vi } from 'vitest'
import { agentOf, company, emailOf, good, idIn, joins, makePlace, openOffice } from './test-office.ts'

const action = 'board.brainstorm'
const start = { action, step: 'start', revision: 0, scope: 'board' }
const edits = [{ edit: 'addFrame', label: 'Unshared idea', x: 20, y: 30, width: 240, height: 130, clip: true }]
it('T13 A02 publishes private Board sessions and reveal fields only when the provider is installed [cap:BO-33]', () => {
  const contract = new Contract()
  for (const types of [new Set(['document']), new Set(['board']), new Set(['board', 'records'])]) {
    expect(JSON.stringify(contract.inputOf('session', types)).includes(action)).toBe(types.has('board'))
    expect(JSON.stringify(contract.inputOf('edit', types)).includes('boardReveal')).toBe(types.has('board'))
  }
})
it('P03 T06 isolates pending Board notes from agents, previews and other contributors and rejects early, expired and withdrawn reveal requests [cap:BO-33]', async () => {
  const place = await makePlace(),
    office = openOffice(place, { types: [boardFrames()] })
  try {
    const team = await company(office, 'studio'),
      { boss, shared } = team
    const author = await joins(office, team, 'writer', 'editor'),
      peer = await agentOf(author)
    const id = idIn(await boss.do('create', { type: 'board', title: 'Ideas', in: shared }))
    const open = await author.send('session', {
      id,
      command: { ...start, revealAt: new Date(Date.now() + 120000).toISOString() },
      changeId: author.changeId(),
    })
    expect(open).toMatchObject({ status: 'active', sequence: 1 })
    const session = idIn(good(open), 'session')
    const inspect = { action, step: 'inspect', session }
    const submit = {
      id,
      command: { action, step: 'set', revision: 0, session, sequence: 1, edits },
      changeId: author.changeId(),
    }
    const result = good(await author.send('session', submit))
    expect(result).toMatchObject({ sequence: 2, screen: { edits } })
    expect(await author.send('session', submit)).toMatchObject({ sequence: 2, screen: { edits } })
    for (const other of [peer, boss]) {
      expect(await other.send('session', { id, command: inspect, changeId: other.changeId() })).toMatchObject({
        refused: 'not_allowed',
      })
      for (const what of ['object', 'outline', 'content', 'history']) {
        expect(JSON.stringify(await other.read(id, { what }))).not.toContain('Unshared idea')
      }
    }
    const release = { exactRevision: true, boardReveal: { session, sequence: 2, scope: 'board' } }
    expect(await author.tryEdit(id, edits, release)).toMatchObject({ refused: 'not_allowed' })
    vi.useFakeTimers({ toFake: ['Date'] })
    try {
      vi.setSystemTime(Date.parse(idIn(result, 'expires')) + 1)
      expect(await author.send('session', submit)).toHaveProperty('refused')
      expect(await author.tryEdit(id, edits, release)).toMatchObject({ refused: 'not_allowed' })
    } finally {
      vi.useRealTimers()
    }
    const again = await author.do('session', { id, command: start })
    const current = idIn(again, 'session')
    await author.do('session', { id, command: { ...submit.command, session: current } })
    good(
      await boss.approve(
        await boss.do('share', { id: shared, change: { kind: 'remove', from: emailOf(team, 'writer') } }),
      ),
    )
    expect(
      await author.send('session', { id, command: { ...inspect, session: current }, changeId: author.changeId() }),
    ).toMatchObject({ refused: 'not_found' })
    expect(
      await author.tryEdit(id, edits, {
        exactRevision: true,
        boardReveal: { ...release.boardReveal, session: current },
      }),
    ).toHaveProperty('refused')
    expect((await boss.read(id))['revision']).toBe(0)
  } finally {
    await office.close()
    await place.drop()
  }
}, 120000)
