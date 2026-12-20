import { isRefusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

test('L01 explains source fields, dates and hidden formulas without retaining host state [cap:HOST-2204] [cap:HOST-2217] [cap:HOST-2225]', async () => {
  const values = [['Name', 'Start', 'Rate', 'Total'], ['A', 45000, 0.3, 0], ['B', 45000, 0.3, 0]]
  const range = {
    address: 'Sales!A1:D3', worksheet: { id: 'source', name: 'Sales', load() {} }, rowIndex: 0, columnIndex: 0, rowCount: 3, columnCount: 4,
    load() {}, getRow: (r: number) => ({ rowHidden: r === 2, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values, formulas: [values[0], values[1], ['B', 45000, '=3/10', 0]],
    text: values.map((row) => row.map(String)),
    valueTypes: values.map((row) => row.map((cell) => typeof cell === 'number' ? 'Double' : 'String')),
    numberFormat: [['General', 'General', 'General', 'General'], ['General', 'm/d/yy', '0%', '0 "days"'], ['General', 'dd mmm yyyy', '0.00%', '0 "days"']],
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook: { getSelectedRange: () => range }, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    requirements: { isSetSupported: (name: string, v: string) => name === 'ExcelApi' && v === '1.2' }, document: { mode: 'readOnly' },
  } }
  const pane = await openExcel(office, runtime)
  if (isRefusal(pane)) throw new Error(pane.message)
  const selection = await pane.read()
  values.splice(0)
  expect(selection).toMatchObject({
    dateSystem: 'unknown', hiddenRows: [false, false, true],
    fields: [
      { heading: 'Name', possibleKey: true, unit: 'text', formulas: 0 },
      { heading: 'Start', possibleKey: false, unit: 'date', formulas: 0 },
      { heading: 'Rate', possibleKey: false, unit: 'percent', formulas: 1 },
      { heading: 'Total', possibleKey: false, unit: 'number', formulas: 0 },
    ],
  })
  if (isRefusal(selection)) throw new Error(selection.message)
  expect(Object.isFrozen(selection.fields[0])).toBe(true)
  expect(selection.rows[2]?.[2]).toMatchObject({ formula: '=3/10', value: 0.3 })
  expect(await pane.insert(selection)).toMatchObject({ refused: 'not_allowed' })
})
