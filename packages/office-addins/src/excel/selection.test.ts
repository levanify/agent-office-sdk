import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function fixture() {
  const calls: string[] = []
  const range = {
    address: "'A B'!B2:D3", rowCount: 2, columnCount: 3, rowIndex: 1, columnIndex: 1,
    worksheet: { id: 'stable', name: 'A B', load() {}, charts: { add() {
      calls.push('insert')
      return { name: 'Chart 1', chartType: 'ColumnClustered', load() {} }
    } } },
    values: [[0, false, ''], ['=label', '#DIV/0!', 45000]], text: [['0', 'FALSE', ''], ['=label', '#DIV/0!', '3/15/23']],
    formulas: [[0, false, ''], ['=label', '=1/0', '=45000']], valueTypes: [['Integer', 'Boolean', 'Empty'], ['String', 'Error', 'Double']],
    numberFormat: [['General', 'General', 'General'], ['General', 'General', 'm/d/yy']], load(fields: string) { calls.push(fields) },
    getRow: (i: number) => ({ rowHidden: i === 1, load() {} }), getColumn: (i: number) => ({ columnHidden: i === 2, load() {} }),
  }
  const host = { host: 'Excel', platform: 'PC' }
  const office = { onReady: async () => host, context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string, version: string) => name === 'ExcelApi' && version === '1.2' },
  } }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => { calls.push('sync') } }
  const excel: ExcelRuntime = { run: async (fn) => fn(context) }
  return { host, office, excel, context, range, calls, connect: async () => accepted(await openExcel(office, excel)) }
}

test('H03 preserves formulas, literals, visibility and date serials outside the host request [cap:XL01]', async () => {
  const f = fixture(), pane = await f.connect(), preview = accepted(await pane.read())
  f.range.values.length = 0
  expect(preview).toMatchObject({
    sheetId: 'stable', dateSystem: 'unknown', hiddenRows: [false, true], hiddenColumns: [false, false, true],
    rows: [[{ kind: 'number', value: 0 }, { kind: 'boolean', value: false }, { kind: 'empty', value: null }],
      [{ kind: 'text', value: '=label', formula: undefined }, { kind: 'error', value: '#DIV/0!', formula: '=1/0' },
        { value: 45000, formula: '=45000', text: '3/15/23', format: 'm/d/yy' }]],
  })
  expect(Object.isFrozen(preview.rows[0]?.[0])).toBe(true)
  expect(f.calls.filter((call) => call === 'sync')).toHaveLength(2)
})

test('H03 refuses unavailable hosts, oversized ranges and incomplete matrices [cap:XL01]', async () => {
  const f = fixture()
  f.host.host = 'PowerPoint'
  expect(await openExcel(f.office, f.excel)).toMatchObject({ refused: 'unsupported' })
  f.host.host = 'Excel'
  f.office.context.requirements.isSetSupported = () => false
  expect(await openExcel(f.office, f.excel)).toMatchObject({ refused: 'unsupported' })
  expect(f.calls).toEqual([])
  const g = fixture(), pane = await g.connect()
  g.range.rowCount = 5000
  expect(await pane.read()).toMatchObject({ refused: 'unsupported' })
  expect(g.calls.join()).not.toContain('values')
  g.range.rowCount = 2
  g.range.values.pop()
  expect(await pane.read()).toMatchObject({ refused: 'invalid' })
  g.context.workbook.getSelectedRange = () => { throw new Error('private host detail') }
  expect(JSON.stringify(await pane.read())).not.toContain('private host detail')
})

test('H01 rejects another pane, changed sources, revoked edits and repeated insertion [cap:XL01]', async () => {
  const f = fixture(), pane = await f.connect(), other = await f.connect()
  const old = accepted(await pane.read())
  expect(await other.insert(old)).toMatchObject({ refused: 'changed_since' })
  f.range.worksheet.id = 'copy'
  expect(await pane.insert(old)).toMatchObject({ refused: 'changed_since' })
  const next = accepted(await pane.read())
  f.office.context.document.mode = 'readOnly'
  expect(await pane.insert(next)).toMatchObject({ refused: 'not_allowed' })
  f.office.context.document.mode = 'readWrite'
  const preview = accepted(await pane.read())
  const responses = await Promise.all([pane.insert(preview), pane.insert(preview)])
  expect(responses).toMatchObject([{ name: 'Chart 1' }, { refused: 'changed_since' }])
  expect(f.calls.filter((call) => call === 'insert')).toHaveLength(1)
})

test('H03 refuses an older preview that finishes after a newer request [cap:XL01]', async () => {
  const f = fixture(), pane = await f.connect(), first = Promise.withResolvers<void>()
  let pending = true
  f.context.sync = async () => {
    if (!pending) return
    pending = false
    await first.promise
  }
  const old = pane.read(), current = accepted(await pane.read())
  first.resolve()
  expect(await old).toMatchObject({ refused: 'changed_since' })
  expect(await pane.insert(current)).toMatchObject({ name: 'Chart 1' })
})
