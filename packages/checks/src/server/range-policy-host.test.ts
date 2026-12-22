import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, joins, numberIn, type Caller } from './test-office.ts'

const personOf = async (who: Caller) => good(await who.office.settings.me(who.key)).person.id
const policy = (grants: readonly string[] | null) => ({ edit: 'rangePolicy', range: 'Sheet1!B1', grants })
const write = (at: string, n: number) => ({ edit: 'setCells', at: 'Sheet1!' + at, values: [[n]] })
async function grant(boss: Caller, id: string, writer: Caller) {
  const proposed = policy([await personOf(writer)])
  const result = await boss.tryEdit(id, [proposed])
  expect(isRefusal(result) ? result.refused : 'restricted').toBe('restricted')
  return idIn(good(result), 'change')
}
it('P10 S18 binds a human owner and current organization members on the server and protects exact undo [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office } = files
    const id = await sheetWith(boss, 'Policy', [[6, 7]], acme.shared)
    const other = await company(office, 'other')
    const ownerAgent = await agentOf(boss)
    expect(await boss.tryEdit(id, [policy([await personOf(other.boss)])])).toHaveProperty('refused', 'not_allowed')
    expect(await mia.tryEdit(id, [policy([])])).toHaveProperty('refused', 'not_allowed')
    const change = await grant(boss, id, mia)
    expect(await ownerAgent.send('undo', { of: [change], changeId: ownerAgent.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    expect(await ownerAgent.tryEdit(id, [policy(null)])).toHaveProperty('refused', 'not_allowed')
    expect(await boss.tryEdit(id, [write('B1', 8)])).toHaveProperty('refused', 'not_allowed')
    expect(numberIn(await boss.read(id, { what: 'outline' }))).toBe(2)
    const undone = await boss.do('undo', { of: [change] })
    await boss.do('undo', { of: [idIn(undone, 'change')] })
    expect(await boss.tryEdit(id, [write('B1', 9)])).toHaveProperty('refused', 'not_allowed')
    await mia.edit(id, [write('B1', 11)])
    expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[6, 11]])
    await boss.edit(id, [policy(null)])
    await boss.edit(id, [write('B1', 12)])
    expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[6, 12]])
  } finally {
    await files.close()
  }
}, 120000)
it('P10 S18 applies range membership to ordinary HTTP and MCP writes and refuses mixed changes after revocation [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, office, origin } = files
    const peer = await joins(office, acme, 'peer', 'editor')
    const writer = await agentOf(mia)
    const other = await agentOf(peer)
    const transports = [(who: Caller) => overHttp(who, origin).caller, (who: Caller) => overMcp(who, origin)]
    for (const connect of transports) {
      const id = await sheetWith(boss, 'Input', [[1, 2]], acme.shared)
      await grant(boss, id, mia)
      const active = connect(writer)
      const limited = connect(other)
      expect(await limited.tryEdit(id, [write('A1', 4), write('B1', 5)])).toHaveProperty('refused', 'not_allowed')
      expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[1, 2]])
      const change = await active.edit(id, [write('B1', 3)])
      await limited.edit(id, [write('A1', 4)])
      expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[4, 3]])
      await boss.edit(id, [policy([await personOf(peer)])])
      expect(await active.tryEdit(id, [write('B1', 7)])).toHaveProperty('refused', 'not_allowed')
      expect(await active.send('undo', { of: [idIn(change, 'change')], changeId: active.changeId() })).toHaveProperty(
        'refused',
        'not_allowed',
      )
      expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[4, 3]])
      await limited.edit(id, [write('B1', 9)])
      expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[4, 9]])
    }
  } finally {
    await files.close()
  }
}, 120000)
