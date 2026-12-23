import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, good, idIn, numberIn, type Caller } from './test-office.ts'

const write = (value: number) => ({ edit: 'setCells', at: 'Sheet1!B1', values: [[value]] })
const member = async (who: Caller) => good(await who.office.settings.me(who.key)).person.id
const policy = (grants: readonly string[] | null) => ({ edit: 'rangePolicy', range: 'Sheet1!B1', grants })
const revision = async (who: Caller, id: string) => numberIn(await who.read(id, { what: 'outline' }))
const restore = async (who: Caller, id: string, to: number) =>
  who.send('restore', { id, revision: to, baseRevision: await revision(who, id), changeId: who.changeId() })

it('P10 E07 restores a grant only for a person acting as owner and applies the restored rule to the next edit [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Access history', [[1, 2]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    await boss.edit(id, [policy(null)])
    const agent = await agentOf(boss)
    expect(await restore(mia, id, 2)).toHaveProperty('refused', 'not_allowed')
    expect(await restore(agent, id, 2)).toHaveProperty('refused', 'not_allowed')
    expect(await revision(boss, id)).toBe(3)
    const saved = await restore(boss, id, 2)
    expect(isRefusal(saved) ? saved.refused : saved['status']).toBe('done')
    expect(await boss.tryEdit(id, [write(3)])).toHaveProperty('refused', 'not_allowed')
    await mia.edit(id, [write(4)])
    expect(await restore(boss, id, 2)).toHaveProperty('refused', 'not_allowed')
    expect(await cellsIn(boss, id, 'Sheet1!B1')).toEqual([[4]])
    await mia.do('restore', { id, revision: 4, baseRevision: 5 })
    expect(await cellsIn(boss, id, 'Sheet1!B1')).toEqual([[2]])
    const removed = await restore(boss, id, 1)
    expect(isRefusal(removed) ? removed.refused : removed['status']).toBe('done')
    expect(
      await agent.send('undo', { of: [idIn(good(removed), 'change')], changeId: agent.changeId() }),
    ).toHaveProperty('refused', 'not_allowed')
    await boss.edit(id, [write(9)])
    expect(await cellsIn(mia, id, 'Sheet1!B1')).toEqual([[9]])
  } finally {
    await files.close()
  }
}, 120000)

async function longRestore(total: number) {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(boss, 'Long restore', [[1, 2]], acme.shared)
    await boss.edit(id, [policy([await member(mia)])])
    for (let from = 0; from < total; from += 100) {
      await mia.edit(
        id,
        Array.from({ length: Math.min(100, total - from) }, (_, at) => write(3 + from + at)),
      )
    }
    const before = await revision(mia, id)
    expect(await restore(boss, id, 2)).toHaveProperty('refused', 'not_allowed')
    expect(await revision(mia, id)).toBe(before)
    expect(await cellsIn(mia, id, 'Sheet1!B1')).toEqual([[total + 2]])
    const input = { id, revision: 2, baseRevision: before, changeId: mia.changeId() }
    const saved = await mia.send('restore', input)
    expect(isRefusal(saved) ? saved.refused : saved['status']).toBe('done')
    expect(await mia.send('restore', input)).toMatchObject({
      change: idIn(good(saved), 'change'),
      revision: before + 1,
    })
    expect(await revision(mia, id)).toBe(before + 1)
    expect(await cellsIn(mia, id, 'Sheet1!B1')).toEqual([[2]])
    expect(await boss.tryEdit(id, [write(9)])).toHaveProperty('refused', 'not_allowed')
    return await revision(mia, id)
  } finally {
    await files.close()
  }
}
it('P10 E07 validates a restricted version restore across 1000 inverse edits and reuses the receipt [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  expect(await longRestore(1000)).toBe(13)
}, 120000)
it('P10 E07 validates a restricted version restore across 1001 inverse edits and reuses the receipt [cap:SH-71] [cap:CMD-SPREADSHEET-RANGE-POLICY]', async () => {
  expect(await longRestore(1001)).toBe(14)
}, 120000)
