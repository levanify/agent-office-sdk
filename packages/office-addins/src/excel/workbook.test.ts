import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function workbook() {
  const settings = new Map<string, string>(), bindings = new Set<string>()
  const source = { instance: 'original', chart: 'sales', binding: 'lines', key: 'SKU', values: ['Total'] }
  const rows: (string | number)[][] = [['SKU', 'Total'], ['AA', 20], ['BB', 30]]
  const sheet = { id: 'sheet1', name: 'Sales', load() {} }
  const range = {
    get address() { return sheet.name + '!A1:B' + rows.length }, get rowCount() { return rows.length },
    columnCount: 2, rowIndex: 0, columnIndex: 0, worksheet: sheet,
    get values() { return rows }, get formulas() { return rows },
    get valueTypes() { return rows.map((row) => row.map((x) => typeof x === 'string' ? 'String' : 'Double')) },
    get text() { return rows.map((row) => row.map(String)) },
    get numberFormat() { return rows.map(() => ['General', 'General']) }, load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const document = { mode: 'readWrite' }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document, requirements: { isSetSupported: (name: string, v: string) => name === 'ExcelApi' && ['1.2', '1.4'].includes(v) },
  } }
  const host = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !settings.has(key), value: settings.get(key), load() {}, delete() { settings.delete(key) } }),
      add(key: string, value: string) { settings.set(key, value) },
    },
    bindings: {
      getItemOrNullObject: (id: string) => ({
        isNullObject: !bindings.has(id), id, type: 'Range', getRange: () => range, load() {}, delete() { bindings.delete(id) },
      }),
      add(target: unknown, kind: string, id: string) {
        if (target !== range || kind !== 'Range' || bindings.has(id)) throw new Error('Invalid host binding')
        bindings.add(id)
      },
    },
  }
  const excel: ExcelRuntime = { run: async (fn) => fn({ workbook: host, sync: async () => {} }) }
  const connect = async () => accepted(await openExcel(office, excel))
  return { connect, settings, bindings, sheet, rows, source, document, host }
}

test('L02 follows renamed and growing sources by binding across reopen [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  expect(pane).toMatchObject({ canBind: true })
  const first = accepted(await pane.bind(accepted(await pane.read()), f.source))
  expect(first.keys).toEqual(['AA', 'BB'])
  const saved = [...f.settings.values()].join()
  expect(saved).not.toContain('AA')
  expect(saved).not.toContain('Sales!')
  f.sheet.name = 'Results'
  f.rows.push(['CC', 42])
  for (const row of f.rows) row.reverse()
  const reopened = await f.connect()
  const mapped = accepted(await reopened.reopen('original', 'lines'))
  expect(mapped).toMatchObject({ snapshot: { address: 'Results!A1:B4' }, keys: ['AA', 'BB', 'CC'], keyColumn: 1, valueColumns: [0] })
  expect(mapped.definition).toEqual(first.definition)
  f.bindings.clear()
  expect(await reopened.reopen('original', 'lines')).toMatchObject({ refused: 'deleted' })
  expect([...f.settings.values()].join()).toBe(saved)
})

test('S09 requires fresh identity for Save As and duplicated sheets [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  const first = accepted(await pane.bind(accepted(await pane.read()), f.source))
  expect(await pane.reopen('copy', 'lines')).toMatchObject({ refused: 'changed_since' })
  f.sheet.id = 'sheet2'
  expect(await pane.reopen('original', 'lines')).toMatchObject({ refused: 'changed_since' })
  const clone = accepted(await pane.copy(accepted(await pane.read()), first.definition, { instance: 'copy', chart: 'second', binding: 'local' }))
  expect(clone.definition).toMatchObject({ instance: 'copy', chart: 'second', sheet: 'sheet2', binding: 'local', values: ['Total'] })
  expect(f.settings.size).toBe(2)
  expect(await pane.copy(accepted(await pane.read()), first.definition, { instance: 'copy', chart: 'sales', binding: 'third' })).toMatchObject({ refused: 'invalid' })
})

test('L01 rejects ambiguous keys, header drift and competing definitions without overwriting [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  const bind = async () => pane.bind(accepted(await pane.read()), f.source)
  const first = accepted(await bind())
  expect(await bind()).toEqual(first)
  const saved = [...f.settings]
  expect(await pane.bind(accepted(await pane.read()), { ...f.source, chart: 'other' })).toMatchObject({ refused: 'changed_since' })
  f.rows.push(['AA', 99])
  expect(await pane.reopen('original', 'lines')).toMatchObject({ refused: 'invalid' })
  f.rows.pop()
  f.rows[0] = ['SKU', 'Units']
  expect(await pane.reopen('original', 'lines')).toMatchObject({ refused: 'changed_since' })
  expect([...f.settings]).toEqual(saved)
  for (const key of f.settings.keys()) f.settings.set(key, '{"schema":99}')
  expect(await pane.reopen('original', 'lines')).toMatchObject({ refused: 'unsupported' })
})

test('L01 restores the same mapping on redo and refuses stale undo [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  const first = accepted(await pane.bind(accepted(await pane.read()), f.source))
  expect(await pane.detach({ ...first.definition, chart: 'other' })).toMatchObject({ refused: 'changed_since' })
  expect(f.bindings.size).toBe(1)
  const inverse = accepted(await pane.detach(first.definition))
  expect([f.bindings.size, f.settings.size]).toEqual([0, 0])
  expect(await pane.bind(accepted(await pane.read()), inverse)).toEqual(first)
  f.document.mode = 'readOnly'
  expect(await pane.detach(first.definition)).toMatchObject({ refused: 'not_allowed' })
  expect(f.bindings.size).toBe(1)
})

test('L01 leaves a partial binding for explicit repair after a settings failure [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  f.host.settings.add = () => { throw new Error('lost connection') }
  const bind = async () => pane.bind(accepted(await pane.read()), f.source)
  expect(await bind()).toMatchObject({ refused: 'locked' })
  expect(await bind()).toMatchObject({ refused: 'changed_since' })
  expect([f.bindings.size, f.settings.size]).toEqual([1, 0])
})

test('S09 prevents redo on a duplicate with matching headers and values [cap:XL02]', async () => {
  const f = workbook(), pane = await f.connect()
  const first = accepted(await pane.bind(accepted(await pane.read()), f.source))
  const inverse = accepted(await pane.detach(first.definition))
  f.sheet.id = 'duplicate'
  expect(await pane.bind(accepted(await pane.read()), inverse)).toMatchObject({ refused: 'changed_since' })
  expect(f.bindings.size).toBe(0)
})
