import { OfficePackage } from '@office/ooxml'
import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=COMBIN(A1,2)', '=COMBINA(A1,2)'] as const
const converted = [45, 55] as const
const original = [6, 10] as const
function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

it('N05 recalculates selection results after XLSX re-import and undo [cap:FN-COMBIN] [cap:FN-COMBINA]', () => {
  const host = { context: shelfContext }, book = workbooks.create('Selections', host)
  accepted(accepted(book.range('Sheet1!A1:C1')).set([[4, ...formulas]]))
  const bytes = accepted(book.exportOffice()).bytes
  const sheet = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  expect(sheet).toContain('>COMBIN(A1,2)</f><v>6</v>')
  expect(sheet).toContain('>_xlfn.COMBINA(A1,2)</f><v>10</v>')
  const copy = accepted(workbooks.importOffice(bytes, 'Selections.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:C1')).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[10]]))
  expect(read()).toEqual(converted)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  expect(read()).toEqual(converted)
  expect(accepted(accepted(book.range('Sheet1!A1')).read()).cells[0]?.[0]?.value).toBe(4)
  book.dispose()
  copy.dispose()
})

it('N05 T16 updates selection results through both agent transports and retries once [cap:FN-COMBIN] [cap:FN-COMBINA]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Selections', [[4]], acme.shared)
    for (const name of ['COMBIN', 'COMBINA']) {
      const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.' + name }
      expect(await mcp.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed', name: 'setCells' }] })
    }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:C1')).toEqual([original])
    const look = await mcp.do('fetch', { id, what: 'outline' })
    const input = { id, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }] }
    const result = await mcp.do('edit', input)
    const change = idIn(result, 'change')
    expect(await http.do('edit', input)).toMatchObject({ change, revision: result['revision'] })
    expect(await cellsIn(http, id, 'Sheet1!B1:C1')).toEqual([converted])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, id, 'Sheet1!B1:C1')).toEqual([original])
  } finally { await close() }
}, 120_000)
