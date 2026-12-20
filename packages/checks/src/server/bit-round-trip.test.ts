import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=BITAND(A1,2)', '=BITOR(A1,2)', '=BITXOR(A1,2)', '=BITLSHIFT(A1,2)', '=BITRSHIFT(A1,2)'] as const
const converted = [2, 10, 8, 40, 2] as const
const original = [0, 3, 3, 4, 0] as const
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N05 recalculates bitwise results after XLSX re-import and undo [cap:FN-BITAND] [cap:FN-BITOR] [cap:FN-BITXOR] [cap:FN-BITLSHIFT] [cap:FN-BITRSHIFT]', () => {
  const host = { context: shelfContext }, book = workbooks.create('Words', host)
  accepted(accepted(book.range('Sheet1!A1:F1')).set([[1, ...formulas]]))
  const copy = accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Words.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:F1')).read()).cells[0]?.map((cell) => cell.value)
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

it('N05 T16 updates bitwise results through both agent transports and retries once [cap:FN-BITAND] [cap:FN-BITOR] [cap:FN-BITXOR] [cap:FN-BITLSHIFT] [cap:FN-BITRSHIFT]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Word operations', [[1]], acme.shared)
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:F1')).toEqual([original])
    const look = await mcp.do('fetch', { id, what: 'outline' })
    const input = { id, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }] }
    const result = await mcp.do('edit', input)
    const change = idIn(result, 'change')
    expect(await http.do('edit', input)).toMatchObject({ change, revision: result['revision'] })
    expect(await cellsIn(http, id, 'Sheet1!B1:F1')).toEqual([converted])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, id, 'Sheet1!B1:F1')).toEqual([original])
  } finally { await close() }
}, 120_000)
