import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { overHttp } from './over-http.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, idIn } from './test-office.ts'

interface FormulaRow {
  readonly formulas: readonly string[]
  readonly names: readonly string[]
  readonly original: readonly number[]
  readonly updated: readonly number[]
  readonly end: string
  readonly prefixed?: RegExp
  readonly beside?: { readonly at: string; readonly values: readonly (readonly (string | number)[])[] }
}

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

export function checkNumericReopen({ formulas, original, updated, end, prefixed, beside }: FormulaRow) {
  const host = { context: shelfContext },
    source = workbooks.create('Calculations', host)
  if (beside !== undefined) accepted(accepted(source.range(beside.at)).set(beside.values.map((row) => [...row])))
  accepted(accepted(source.range('Sheet1!A1:' + end)).set([[0.5, ...formulas]]))
  const bytes = accepted(source.exportOffice()).bytes
  const sheet = OfficePackage.open(bytes).text('xl/worksheets/sheet1.xml')
  for (const formula of formulas) {
    const body = formula.slice(1)
    expect(sheet).toContain('>' + (prefixed ? body.replace(prefixed, '_xlfn.$1(') : body) + '</f>')
  }
  const copy = accepted(workbooks.importOffice(bytes, 'Calculations.xlsx', host))
  const read = () => accepted(accepted(copy.range('Sheet1!B1:' + end)).read()).cells[0]?.map((cell) => cell.value)
  expect(read()).toEqual(original)
  accepted(accepted(copy.range('Sheet1!A1')).set([[0.25]]))
  expect(read()).toEqual(updated)
  accepted(copy.undo())
  expect(read()).toEqual(original)
  accepted(copy.redo())
  const redone = read()
  expect(accepted(accepted(source.range('Sheet1!A1')).read()).cells[0]?.[0]?.value).toBe(0.5)
  source.dispose()
  copy.dispose()
  return redone
}

export async function checkNumericRetry({ names, formulas, original, updated, end, beside }: FormulaRow) {
  const { close, boss, acme, origin } = await openFiles()
  try {
    const agent = await agentOf(boss),
      http = overHttp(agent, origin).caller,
      mcp = overMcp(agent, origin)
    const id = await sheetWith(boss, 'Calculations', [[0.5]], acme.shared)
    const reader = overHttp(await agentOf(boss, true), origin).caller
    for (const name of names) {
      const detail = { id, what: 'capabilities', place: 'spreadsheet.formula.' + name }
      expect(await reader.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'denied' }] })
      expect(await mcp.do('fetch', detail)).toMatchObject({ operations: [{ permission: 'allowed' }] })
    }
    if (beside !== undefined)
      await http.edit(id, [
        { edit: 'setCells', at: beside.at.replace(/:.*$/, ''), values: beside.values.map((row) => [...row]) },
      ])
    await http.edit(id, [{ edit: 'setCells', at: 'Sheet1!B1', values: [[...formulas]] }])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const look = await mcp.do('fetch', { id: copy, what: 'outline' })
    const input = {
      id: copy,
      baseRevision: look['revision'],
      changeId: mcp.changeId(),
      request: idIn(look, 'request'),
      seen: [idIn(look, 'seen')],
      edits: [{ edit: 'setCells', at: 'Sheet1!A1', values: [[0.25]] }],
    }
    const [first, retry] = await Promise.all([mcp.do('edit', input), http.do('edit', input)])
    const change = idIn(first, 'change')
    expect(retry).toMatchObject({ change, revision: first['revision'] })
    expect(await cellsIn(http, copy, 'Sheet1!B1:' + end)).toEqual([updated])
    expect(await cellsIn(mcp, id, 'Sheet1!B1:' + end)).toEqual([original])
    await http.do('undo', { of: [change] })
    return await cellsIn(mcp, copy, 'Sheet1!B1:' + end)
  } finally {
    await close()
  }
}
