import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime, type NativeType } from '../public.ts'

function accepted<T>(input: T | Refusal): T {
  if (isRefusal(input)) throw new Error(input.message)
  return input
}

async function chartHost() {
  const rows: (string | number)[][] = [['X', 'Y'], [1, -1], [1, 2]]
  const created: string[] = []
  const reply = { override: '', blank: false }
  const range = {
    address: 'Market!A1:B3', worksheet: { id: 'table', name: 'Market', load() {}, charts: {
      add(kind: string, data: unknown) {
        if (data !== range) throw new Error('Unexpected source')
        created.push(kind)
        return { chartType: reply.override === '' ? kind : reply.override, name: reply.blank ? '  ' : 'Object ' + String(created.length), load() {} }
      },
    } }, rowIndex: 0, columnIndex: 0, rowCount: 3, get columnCount() { return rows[0]?.length ?? 0 },
    load() {}, getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    get values() { return rows }, get formulas() { return rows },
    get text() { return rows.map((row) => row.map(String)) },
    get valueTypes() { return rows.map((row) => row.map((cell) => typeof cell === 'number' ? 'Double' : 'String')) },
    get numberFormat() { return rows.map((row) => row.map(() => 'General')) },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook: { getSelectedRange: () => range }, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    requirements: { isSetSupported: (name: string, v: string) => name === 'ExcelApi' && v === '1.2' }, document: { mode: 'readWrite' },
  } }
  const pane = accepted(await openExcel(office, runtime))
  return { pane, rows, created, reply }
}

test('H01 verifies native type after creating a line on negative data [cap:HOST-2214] [cap:HOST-2238]', async () => {
  const { pane, created, reply } = await chartHost()
  expect(await pane.insert(accepted(await pane.read()), 'Line')).toMatchObject({ name: 'Object 1', chartType: 'Line' })
  expect(await pane.insert(accepted(await pane.read()), 'ColumnStacked')).toMatchObject({ chartType: 'ColumnStacked' })
  expect(await pane.insert(accepted(await pane.read()), 'BarStacked100')).toMatchObject({ chartType: 'BarStacked100' })
  reply.override = 'Area'
  expect(await pane.insert(accepted(await pane.read()), 'Line')).toMatchObject({ refused: 'locked' })
  expect(created).toEqual(['Line', 'ColumnStacked', 'BarStacked100', 'Line'])
})

test('H15 keeps equal X values and refuses incomplete bubble roles [cap:HOST-2241]', async () => {
  const { pane, rows, created } = await chartHost()
  expect(await pane.insert(accepted(await pane.read()), 'XYScatter')).toMatchObject({ chartType: 'XYScatter' })
  expect(await pane.insert(accepted(await pane.read()), 'Bubble')).toMatchObject({ refused: 'invalid' })
  rows[0]?.push('Size')
  rows[1]?.push(1)
  rows[2]?.push(4)
  expect(await pane.insert(accepted(await pane.read()), 'Bubble')).toMatchObject({ chartType: 'Bubble' })
  rows[2] = [1, 2, 0]
  expect(await pane.insert(accepted(await pane.read()), 'Bubble')).toMatchObject({ refused: 'invalid' })
  expect(await pane.insert(accepted(await pane.read()), 'Pie')).toMatchObject({ refused: 'invalid' })
  expect(created).toEqual(['XYScatter', 'Bubble'])
})

test('H01 reports uncertain native creation for blank chart names without retry [cap:HOST-2214] [cap:HOST-2238] [cap:HOST-2241]', async () => {
  const { pane, created, reply } = await chartHost()
  reply.blank = true
  const requested: readonly NativeType[] = ['Line', 'ColumnStacked100', 'XYScatter']
  const results = []
  for (const type of requested) {
    results.push(await pane.insert(accepted(await pane.read()), type))
  }
  expect(created).toEqual(requested)
  expect(results).toMatchObject([{ refused: 'locked' }, { refused: 'locked' }, { refused: 'locked' }])
})
