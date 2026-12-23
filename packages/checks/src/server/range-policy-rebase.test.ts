import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, numberIn, type Caller } from './test-office.ts'

const write = (at: string, value: number) => ({ edit: 'setCells', at: 'Sheet1!' + at, values: [[value]] })
async function propose(who: Caller, id: string, value: number) {
  const read = await who.read(id, { place: 'Sheet1!B1' })
  return {
    id,
    baseRevision: numberIn(read),
    request: idIn(read, 'request'),
    seen: [idIn(read, 'seen')],
    changeId: who.changeId(),
    edits: [write('B1', value)],
  }
}

it('P10 T03 T21 rechecks the range on rebase and preserves an acknowledged retry without a second write [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, origin, office } = files
    const id = await sheetWith(boss, 'Proposal', [[1, 2]], acme.shared)
    const grants = [good(await office.settings.me(mia.key)).person.id]
    const rule = { edit: 'rangePolicy', range: 'Sheet1!B1', grants }
    await boss.edit(id, [rule])
    const actor = await agentOf(mia),
      http = overHttp(actor, origin).caller,
      mcp = overMcp(actor, origin)
    const writeB = await propose(http, id, 3)
    await boss.edit(id, [write('A1', 10)])
    const saved = await mcp.send('edit', writeB)
    expect(saved).toMatchObject({ status: 'done', revision: 4 })
    const change = idIn(good(saved), 'change')
    expect(await boss.send('undo', { of: [change], changeId: boss.changeId() })).toHaveProperty(
      'refused',
      'not_allowed',
    )
    const stale = await propose(mcp, id, 4)
    await boss.edit(id, [{ ...rule, grants: [] }])
    expect(await http.send('edit', stale)).toHaveProperty('refused', 'not_allowed')
    expect(await http.send('edit', writeB)).toMatchObject({ status: 'done', change })
    expect(numberIn(await boss.read(id))).toBe(5)
    expect(await cellsIn(boss, id, 'Sheet1!A1:B1')).toEqual([[10, 3]])
  } finally {
    await files.close()
  }
}, 120000)
