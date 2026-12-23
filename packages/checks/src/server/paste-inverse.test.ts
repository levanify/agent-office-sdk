import { expect, it } from 'vitest'
import { isRefusal } from '@office/core'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { agentOf, good, idIn, numberIn } from './test-office.ts'

async function undoAfterProtection(what: 'values' | 'formats') {
  const files = await openFiles()
  try {
    const { boss, acme, mia } = files
    const id = await sheetWith(boss, 'Projection', [[3, 7]], acme.shared)
    const from = 'Sheet1!A1',
      to = 'Sheet1!B1'
    await boss.edit(id, [{ edit: 'setStyle', range: from, numberFormat: '0.00' }])
    const writer = await agentOf(mia)
    const done = good(await writer.tryEdit(id, [{ edit: 'copyCells', from, to, what }]))
    await boss.edit(id, [{ edit: 'protectSheet', sheet: 'Sheet1', on: true, allowed: [] }])
    const read = () => boss.read(id, { place: to })
    const before = await read()
    expect(before).toMatchObject({ cells: [[what === 'values' ? { value: 3 } : { value: 7, shown: '7.00' }]] })
    const reply = await writer.send('undo', { of: [idIn(done, 'change')], changeId: writer.changeId() })
    const after = await read()
    return [
      isRefusal(reply) ? reply.refused : 'applied',
      numberIn(before) === numberIn(after),
      before['cells'],
      after['cells'],
    ]
  } finally {
    await files.close()
  }
}
it('S19 S18 refuses an earlier paste inverse once the destination becomes locked [cap:SH-07]', async () => {
  const [outcome, unchanged, before, after] = await undoAfterProtection('values')
  expect(outcome).toBe('not_allowed')
  expect(unchanged).toBe(true)
  expect(after).toEqual(before)
}, 120000)
it('S19 S18 refuses an earlier format inverse once formatting permission is revoked [cap:SH-07]', async () => {
  const [outcome, unchanged, before, after] = await undoAfterProtection('formats')
  expect(outcome).toBe('not_allowed')
  expect(unchanged).toBe(true)
  expect(after).toEqual(before)
}, 120000)
