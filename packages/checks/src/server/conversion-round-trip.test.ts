import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=BIN2OCT(A1)', '=BIN2HEX(A1)', '=BIN2DEC(A1)', '=OCT2BIN(A1)', '=OCT2HEX(A1)', '=OCT2DEC(A1)', '=HEX2BIN(A1)', '=HEX2OCT(A1)', '=HEX2DEC(A1)', '=DEC2BIN(A1)', '=DEC2OCT(A1)', '=DEC2HEX(A1)', '=BASE(A1,2)', '=DECIMAL(A1,2)'] as const
const converted = ['2', '2', 2, '1000', '8', 8, '10000', '20', 16, '1010', '12', 'A', '1010', 2] as const
const original = ['1', '1', 1, '1', '1', 1, '1', '1', 1, '1', '1', '1', '1', 1] as const
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N05 recalculates engineering conversions after XLSX re-import and undo [cap:FN-BIN2OCT] [cap:FN-BIN2HEX] [cap:FN-BIN2DEC] [cap:FN-OCT2BIN] [cap:FN-OCT2HEX] [cap:FN-OCT2DEC] [cap:FN-HEX2BIN] [cap:FN-HEX2OCT] [cap:FN-HEX2DEC] [cap:FN-DEC2BIN] [cap:FN-DEC2OCT] [cap:FN-DEC2HEX] [cap:FN-BASE] [cap:FN-DECIMAL]', () => {
  const host = { context: shelfContext }, book = workbooks.create('Digits', host)
  accepted(accepted(book.range('Sheet1!A1:O1')).set([[1, ...formulas]]))
  const copy = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Digits.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:O1')).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[10]]))
  expect(read()).toEqual(converted)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  expect(read()).toEqual(converted)
  book.dispose()
  copy.dispose()
})

it('N05 T16 updates engineering conversions through both agent transports and retries once [cap:FN-BIN2OCT] [cap:FN-BIN2HEX] [cap:FN-BIN2DEC] [cap:FN-OCT2BIN] [cap:FN-OCT2HEX] [cap:FN-OCT2DEC] [cap:FN-HEX2BIN] [cap:FN-HEX2OCT] [cap:FN-HEX2DEC] [cap:FN-DEC2BIN] [cap:FN-DEC2OCT] [cap:FN-DEC2HEX] [cap:FN-BASE] [cap:FN-DECIMAL]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Conversions', [[1]], acme.shared)
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:O1')).toEqual([original])
    const look = await mcp.do('fetch', { id, what: 'outline' })
    const input = { id, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }] }
    const result = await mcp.do('edit', input)
    const change = idIn(result, 'change')
    expect(await http.do('edit', input)).toMatchObject({ change, revision: result['revision'] })
    expect(await cellsIn(http, id, 'Sheet1!B1:O1')).toEqual([converted])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, id, 'Sheet1!B1:O1')).toEqual([original])
  } finally { await close() }
}, 120_000)
