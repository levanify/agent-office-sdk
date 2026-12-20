import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function workbook(event: string) {
  const writes: string[] = []
  const settings = new Map<string, string>(), bindings = new Set<string>()
  const source = { instance: 'original', chart: 'sales', binding: 'lines', key: 'SKU', values: ['Total'] }
  const competing = JSON.stringify({ ...source, schema: 1, revision: 1, sheet: 'sheet1', chart: 'other' })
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
      add(key: string, value: string) {
        writes.push('settings')
        if (event !== 'lost') settings.set(key, event === 'replaced' ? competing : value)
      },
    },
    bindings: {
      getItemOrNullObject: (id: string) => ({
        isNullObject: !bindings.has(id), id, type: 'Range', getRange: () => {
          if (event === 'withdraw') document.mode = 'readOnly'
          return event === 'redirect' ? { ...range, worksheet: { ...sheet, id: 'copy' } } : range
        }, load() {}, delete() { bindings.delete(id) },
      }),
      add(target: unknown, kind: string, id: string) {
        if (target !== range || kind !== 'Range' || bindings.has(id)) throw new Error('Invalid host binding')
        writes.push('bind')
        if (event !== 'missing') bindings.add(id)
        if (event === 'conflict') settings.set(id, competing)
      },
    },
  }
  const excel: ExcelRuntime = { run: async (fn) => fn({ workbook: host, sync: async () => {} }) }
  const connect = async () => accepted(await openExcel(office, excel))
  return { connect, settings, bindings, competing, source, writes }
}

test('L01 refuses a missing or redirected reservation and permission loss before saving [cap:XL02]', async () => {
  for (const event of ['redirect', 'missing', 'withdraw']) {
    const f = workbook(event), pane = await f.connect()
    expect(await pane.bind(accepted(await pane.read()), f.source)).toMatchObject({ refused: event === 'withdraw' ? 'not_allowed' : 'changed_since' })
    expect(f.writes).toEqual(['bind'])
    expect(f.settings.size).toBe(0)
    expect(f.bindings.size).toBe(event === 'missing' ? 0 : 1)
  }
})

test('L02 preserves a competing definition on an approved bind and replays the same refusal [cap:XL02] [cap:EXCEL-BINDRANGE]', async () => {
  const f = workbook('conflict'), pane = await f.connect()
  const provider = { expires: 10, current: () => ({
    tenant: 'org', principal: 'owner', selection: 'cells', instance: 'original', revision: 1, now: 2, connected: true, permitted: true, editor: true,
  }) }
  const grant = accepted(pane.approveEdit(accepted(await pane.read()), provider, { operation: 'excel.bindRange', request: 'one', source: f.source }))
  const run = () => grant.invoke('excel.bindRange', 'one')
  const result = await run()
  expect(result).toMatchObject({ refused: 'changed_since' })
  expect(await run()).toEqual(result)
  expect(JSON.stringify(result)).not.toMatch(/AA|BB|other/)
  expect(f.writes).toEqual(['bind'])
  expect([...f.settings.values()]).toEqual([f.competing])
  expect(await (await f.connect()).reopen('original', 'lines')).toMatchObject({ definition: { chart: 'other' } })
})

test('L02 confirms a settings write before returning a mapping and keeps completed retries idempotent [cap:XL02]', async () => {
  for (const event of ['lost', 'replaced', 'normal']) {
    const f = workbook(event), pane = await f.connect(), preview = accepted(await pane.read())
    const result = await pane.bind(preview, f.source)
    if (event === 'normal') {
      expect(accepted(result).keys).toEqual(['AA', 'BB'])
      expect(await pane.bind(preview, f.source)).toEqual(result)
      expect(await (await f.connect()).reopen('original', 'lines')).toEqual(result)
    } else {
      expect(result).toMatchObject({ refused: 'changed_since' })
      expect([...f.settings.values()]).toEqual(event === 'lost' ? [] : [f.competing])
      expect(await pane.bind(preview, f.source)).toMatchObject({ refused: 'changed_since' })
    }
    expect(f.writes).toEqual(['bind', 'settings'])
    expect(f.bindings.size).toBe(1)
  }
})
