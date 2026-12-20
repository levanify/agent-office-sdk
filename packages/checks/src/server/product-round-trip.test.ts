import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=FACT(A1)', '=FACTDOUBLE(A1)', '=PERMUT(A1,2)', '=PERMUTATIONA(A1,2)'] as const
const original = [24, 8, 12, 16] as const
const updated = [120, 15, 20, 25] as const
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('N05 recalculates factorials and ordered choices on XLSX reopen [cap:FN-FACT] [cap:FN-FACTDOUBLE] [cap:FN-PERMUT] [cap:FN-PERMUTATIONA]', () => {
  const host = { context: shelfContext }, source = workbooks.create('Orders', host)
  accepted(accepted(source.range('Sheet1!A1:E1')).set([[4, ...formulas]]))
  const bytes = accepted(source.exportOffice()).bytes
  const sheet = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  for (const [index, formula] of formulas.entries()) {
    const spelling = formula.startsWith('=PERMUTATIONA') ? '_xlfn.' : ''
    expect(sheet).toContain('>' + spelling + formula.slice(1) + '</f><v>' + String(original[index]) + '</v>')
  }
  const copy = accepted(workbooks.importOffice(bytes, 'Orders.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:E1')).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[5]]))
  expect(read()).toEqual(updated)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  expect(read()).toEqual(updated)
  expect(accepted(accepted(source.range('Sheet1!A1')).read()).cells[0]?.[0]?.value).toBe(4)
  source.dispose()
  copy.dispose()
})

it('N05 T16 discovers and edits ordered choices in independent copies [cap:FN-FACT] [cap:FN-FACTDOUBLE] [cap:FN-PERMUT] [cap:FN-PERMUTATIONA]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Orders', [[4]], acme.shared)
    const reader = overHttp(await agentOf(boss, true), origin).caller
    for (const name of ['FACT', 'FACTDOUBLE', 'PERMUT', 'PERMUTATIONA']) {
      const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.' + name }
      expect(await reader.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
      expect(await mcp.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed' }] })
    }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const look = await mcp.do('fetch', { id: copy, what: 'outline' })
    const input = { id: copy, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }] }
    const change = idIn(await mcp.do('edit', input), 'change')
    expect(await http.do('edit', input)).toMatchObject({ change })
    expect(await cellsIn(http, copy, 'Sheet1!B1:E1')).toEqual([updated])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:E1')).toEqual([original])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, copy, 'Sheet1!B1:E1')).toEqual([original])
  } finally { await close() }
}, 120_000)
