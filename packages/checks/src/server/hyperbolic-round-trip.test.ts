import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

const formulas = ['=ROUND(SINH(A1),8)', '=ROUND(COSH(A1),8)', '=ROUND(TANH(A1),8)', '=ROUND(COTH(A1),8)', '=ROUND(CSCH(A1),8)', '=ROUND(SECH(A1),8)', '=ROUND(ASINH(A1),8)', '=ROUND(ACOSH(A1+1),8)', '=ROUND(ATANH(A1),8)', '=ROUND(ACOTH(A1+1),8)'] as const
const original = [0.52109531, 1.12762597, 0.46211716, 2.16395341, 1.91903475, 0.88681888, 0.48121183, 0.96242365, 0.54930614, 0.80471896] as const
const updated = [0.25261232, 1.0314131, 0.24491866, 4.08298817, 3.95863516, 0.96954363, 0.24746646, 0.69314718, 0.25541281, 1.09861229] as const
function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

it('N05 recalculates hyperbolic results on XLSX reopen [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', () => {
  const host = { context: shelfContext }, source = workbooks.create('Hyperbolic', host)
  accepted(accepted(source.range('Sheet1!A1:K1')).set([[0.5, ...formulas]]))
  const bytes = accepted(source.exportOffice()).bytes
  const sheet = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  for (const formula of formulas) expect(sheet).toContain('>' + formula.slice(1).replace(/(ACOTH|COTH|CSCH|SECH)\(/, '_xlfn.$1(') + '</f>')
  const copy = accepted(workbooks.importOffice(bytes, 'Hyperbolic.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:K1')).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[0.25]]))
  expect(read()).toEqual(updated)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  expect(read()).toEqual(updated)
  expect(accepted(accepted(source.range('Sheet1!A1')).read()).cells[0]?.[0]?.value).toBe(0.5)
  source.dispose()
  copy.dispose()
})

it('N05 T16 deduplicates concurrent hyperbolic edits in an independent copy [cap:FN-SINH] [cap:FN-COSH] [cap:FN-TANH] [cap:FN-COTH] [cap:FN-CSCH] [cap:FN-SECH] [cap:FN-ASINH] [cap:FN-ACOSH] [cap:FN-ATANH] [cap:FN-ACOTH]', async () => {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss), http = overHttp(agent, origin).caller, mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Hyperbolic', [[0.5]], acme.shared)
    const reader = overHttp(await agentOf(boss, true), origin).caller
    for (const name of ['SINH', 'COSH', 'TANH', 'COTH', 'CSCH', 'SECH', 'ASINH', 'ACOSH', 'ATANH', 'ACOTH']) {
      const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.' + name }
      expect(await reader.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
      expect(await mcp.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed' }] })
    }
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const look = await mcp.do('fetch', { id: copy, what: 'outline' })
    const input = { id: copy, baseRevision: look['revision'], changeId: mcp.changeId(), request: idIn(look, 'request'), seen: [idIn(look, 'seen')], edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[0.25]] }] }
    const [first, retry] = await Promise.all([mcp.do('edit', input), http.do('edit', input)])
    const change = idIn(first, 'change')
    expect(retry).toMatchObject({ change, revision: first['revision'] })
    expect(await cellsIn(http, copy, 'Sheet1!B1:K1')).toEqual([updated])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:K1')).toEqual([original])
    await http.do('undo', { of: [change] })
    expect(await cellsIn(mcp, copy, 'Sheet1!B1:K1')).toEqual([original])
  } finally { await close() }
}, 120_000)
