import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=DEGREES(ACOS(A1))', '=DEGREES(ASIN(A1))', '=DEGREES(ATAN(A1))', '=DEGREES(ACOT(A1))', '=DEGREES(ATAN2(A1,1))'] as const
const original = [0, 90, 45, 45, 45] as const
const updated = [180, -90, -45, 135, 135] as const
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('N05 recalculates angles on XLSX reopen [cap:FN-ACOS] [cap:FN-ASIN] [cap:FN-ACOT] [cap:FN-ATAN] [cap:FN-ATAN2]', () => {
  const host = { context: shelfContext }, source = workbooks.create('Directions', host)
  accepted(accepted(source.range('Sheet1!A1:F1')).set([[1, ...formulas]]))
  const bytes = accepted(source.exportOffice()).bytes
  const sheet = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  for (const formula of formulas) expect(sheet).toContain('>' + formula.slice(1).replace('ACOT(', '_xlfn.ACOT(') + '</f>')
  const copy = accepted(workbooks.importOffice(bytes, 'Directions.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:F1')).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[-1]]))
  expect(read()).toEqual(updated)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  expect(read()).toEqual(updated)
  expect(accepted(accepted(source.range('Sheet1!A1')).read()).cells[0]?.[0]?.value).toBe(1)
  source.dispose()
  copy.dispose()
})

it('N05 T16 deduplicates concurrent angle edits in an independent copy [cap:FN-ACOS] [cap:FN-ASIN] [cap:FN-ACOT] [cap:FN-ATAN] [cap:FN-ATAN2]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Directions', [[1]], acme.shared)
    const reader = overHttp(await agentOf(boss, true), origin).caller
    for (const name of ['ACOS', 'ASIN', 'ACOT', 'ATAN', 'ATAN2']) {
      const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.' + name }
      expect(await reader.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
      expect(await mcp.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed' }] })
    }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const look = await mcp.do('fetch', { id: copy, what: 'outline' })
    const input = { id: copy, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[-1]] }] }
    const [first, retry] = await Promise.all([mcp.do('edit', input), http.do('edit', input)])
    const change = idIn(first, 'change')
    expect(retry).toMatchObject({ change, revision: first['revision'] })
    expect(await cellsIn(http, copy, 'Sheet1!B1:F1')).toEqual([updated])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:F1')).toEqual([original])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, copy, 'Sheet1!B1:F1')).toEqual([original])
  } finally { await close() }
}, 120_000)
