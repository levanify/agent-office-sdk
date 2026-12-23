import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { goesLive } from './live-person.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn } from './test-office.ts'

const limit = (...allowed: readonly string[]) => ({
  edit: 'protectSheet',
  sheet: 'Sheet1',
  on: true,
  allowed,
  editable: 'Sheet1!B1:B300',
})
const join = (selection: string, baseRevision: number) => ({ action: 'join', selection, baseRevision })
it('S18 E01 limits agent selection to allowed cell classes without consuming a move on refusal [cap:SH-63] [cap:SH-70] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, origin, acme } = files
    const id = await sheetWith(boss, 'Policy', [[1, 2]], acme.shared)
    const agent = await agentOf(mia),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    await boss.edit(id, [limit('selectUnlockedCells')])
    const denied = await http.send('session', { id, command: join('Sheet1!A1', 2), changeId: http.changeId() })
    expect(isRefusal(denied) ? denied.refused : denied['status']).toBe('not_allowed')
    const session = idIn(await mcp.do('session', { id, command: join('Sheet1!B1', 2) }), 'session')
    const move = (selection: string) => ({ action: 'select', session, selection, baseRevision: 2, sequence: 1 })
    for (const rectangle of ['Sheet1!A1:B1', 'Sheet1!A1:B300']) {
      expect(await mcp.send('session', { id, command: move(rectangle), changeId: mcp.changeId() })).toHaveProperty(
        'refused',
        'not_allowed',
      )
      expect(await http.do('session', { id, command: { action: 'observe', session } })).toMatchObject({
        selection: 'Sheet1!B1',
        sequence: 1,
      })
    }
    expect(await http.do('session', { id, command: move('Sheet1!B1:B300') })).toMatchObject({
      selection: 'Sheet1!B1:B300',
      sequence: 2,
    })
  } finally {
    await files.close()
  }
}, 120000)
it('S18 E01 removes a shared selection when protection changes and waits for an explicit move after undo [cap:SH-63] [cap:SH-70] [cap:ACTION-SESSION]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, office, acme } = files
    const id = await sheetWith(boss, 'Protect', [[1, 2]], acme.shared)
    const agent = await agentOf(mia)
    const live = goesLive(office, boss, id, 1)
    try {
      await live.next('welcome')
      const send = (command: object) => agent.send('session', { id, command, changeId: agent.changeId() })
      const session = idIn(good(await send(join('Sheet1!B1', 1))), 'session')
      const connected = (await live.next('people')).people.find((p) => p.place !== undefined)
      expect(connected?.name).toContain('mia')
      const locked = await boss.edit(id, [limit('selectLockedCells')])
      const observe = () => send({ action: 'observe', session })
      const after = good(await observe())
      expect(after['selection'] ?? 'cleared').toBe('cleared')
      expect(after).toMatchObject({ sequence: 1, revision: 2 })
      const cleared = (await live.next('people')).people.find((p) => p.connection === connected?.connection)
      expect(cleared?.name).toContain('mia')
      expect(cleared).not.toHaveProperty('place')
      const move = (selection: string, sequence: number, baseRevision: number) =>
        send({ action: 'select', session, selection, baseRevision, sequence })
      expect(await move('Sheet1!B1', 1, 2)).toHaveProperty('refused', 'not_allowed')
      expect(await move('Sheet1!A1', 1, 2)).toMatchObject({ sequence: 2, selection: 'Sheet1!A1' })
      const all = await boss.edit(id, [limit()])
      expect(await observe()).not.toHaveProperty('selection')
      expect(await move('Sheet1!A1', 2, 3)).toHaveProperty('refused', 'not_allowed')
      good(await boss.send('undo', { of: [idIn(all, 'change')], changeId: boss.changeId() }))
      expect(good(await observe())).not.toHaveProperty('selection')
      expect(await move('Sheet1!A1', 2, 4)).toMatchObject({ sequence: 3, selection: 'Sheet1!A1' })
      expect(locked).toHaveProperty('revision', 2)
    } finally {
      live.leave()
    }
  } finally {
    await files.close()
  }
}, 120000)
