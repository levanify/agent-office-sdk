import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, good, idIn, numberIn, type Caller } from './test-office.ts'

const edits = [
  { edit: 'insertRows', before: 'Sheet1!2', as: 'services', values: [['Services', 12, '=B{services}*2']] },
  { edit: 'insertRows', before: 'Sheet1!3', as: 'fees', values: [['Fees', 7, '=B{fees}*3']] },
  { edit: 'setStyle', range: 'Sheet1!C{services}', numberFormat: '0.00' },
  { edit: 'setStyle', range: 'Sheet1!C{fees}', numberFormat: '0.00' },
  { edit: 'addSheet', name: 'Totals', as: 'summary' },
  { edit: 'setCells', at: '{summary}!A1', values: [['Items', 2]] },
]
async function check(who: Caller, id: string): Promise<void> {
  expect(await cellsIn(who, id, 'Sheet1!A1:C5')).toEqual([
    ['Item', 'Amount', 'Total'],
    ['Services', 12, 24],
    ['Middle', 1, null],
    ['Fees', 7, 21],
    ['End', 2, null],
  ])
  expect(await who.read(id, { place: 'Sheet1!C2' })).toMatchObject({ cells: [[{ formula: '=B2*2', shown: '24.00' }]] })
  expect(await who.read(id, { place: 'Sheet1!C4' })).toMatchObject({ cells: [[{ formula: '=B4*3', shown: '21.00' }]] })
  expect(await cellsIn(who, id, 'Totals!A1:B1')).toEqual([['Items', 2]])
}

it('T02 reuses both inserted rows and a new sheet in one agent batch [cap:ACTION-EDIT]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme, origin } = files
    const agent = await agentOf(mia)
    for (const [index, who] of [agent, overHttp(agent, origin).caller, overMcp(agent, origin)].entries()) {
      const id = await sheetWith(
        boss,
        'Orders ' + index,
        [
          ['Item', 'Amount', 'Total'],
          ['Middle', 1],
          ['End', 2],
        ],
        acme.shared,
      )
      const read = await who.read(id, { place: 'Sheet1!A1:C3' })
      const revision = numberIn(read) + 1
      const input = {
        id,
        baseRevision: numberIn(read),
        request: idIn(read, 'request'),
        seen: [idIn(read, 'seen')],
        changeId: who.changeId(),
        edits,
      }
      const saved = good(await who.send('edit', input))
      expect(saved).toMatchObject({ status: 'done', revision })
      expect(good(await who.send('edit', input))).toMatchObject({ status: 'done', revision })
      await check(boss, id)
      const bad = await who.tryEdit(id, [
        { edit: 'setCells', at: 'Sheet1!A1', values: [['discard']] },
        { edit: 'setStyle', range: 'Sheet1!C{unknown}', numberFormat: '0.0' },
      ])
      expect(isRefusal(bad)).toBe(true)
      expect(numberIn(await boss.read(id))).toBe(revision)
      await check(boss, id)
      await check(boss, await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared))
    }
  } finally {
    await files.close()
  }
}, 120000)
