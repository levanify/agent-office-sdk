import { isRefusal, type Refusal } from '@office/core'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function tableHost() {
  const state = { supported: true, matches: 1, syncs: 0, lookups: 0, reads: 0, writes: 0 }
  const rows = [['Key', 'Count'], ['First', 2], ['Filtered', 900], ['Last', 5]]
  const worksheet = { id: 'sheet', name: 'Sales', load() {}, charts: { add(chartType: string, source: unknown) {
    if (source !== full) throw new Error('Expected the whole table')
    state.writes++
    return { name: 'Plot', chartType, load() {} }
  } } }
  const full = {
    get address() { return 'Sales!B2:C' + String(rows.length + 1) }, rowIndex: 1, columnIndex: 1, get rowCount() { return rows.length }, columnCount: 2,
    worksheet, load() {},
    getRow: (row: number) => ({ rowHidden: row === 2, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    get values() { state.reads++; return rows }, get formulas() { return rows.map((row, i) => i === 1 ? ['First', '=1+1'] : row) },
    get text() { return rows.map((row) => row.map(String)) },
    get valueTypes() { return rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')) },
    get numberFormat() { return rows.map(() => ['General', '0']) },
  }
  const table = { id: 'stable', name: 'Pipeline', showHeaders: true, showTotals: false, getRange: () => full }
  const cell = {
    address: 'Sales!C3', rowIndex: 2, columnIndex: 2, rowCount: 1, columnCount: 1, worksheet, load() {},
    getRow: full.getRow, getColumn: full.getColumn, values: [[2]], formulas: [['=1+1']], text: [['2']], valueTypes: [['Double']], numberFormat: [['0']],
    getTables(contained: boolean) {
      state.lookups++
      return { items: contained ? [] : Array.from({ length: state.matches }, () => table), load() {} }
    },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook: { getSelectedRange: () => cell }, sync: async () => { state.syncs++ } }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (_name: string, version: string) => state.supported || version === '1.2' },
  } }
  return { office, runtime, state, table, rows }
}

test('L01 reads an Excel table only on request and revalidates its identity before insertion [cap:HOST-2217]', async () => {
  const { office, runtime, state, rows, table } = tableHost(), pane = accepted(await openExcel(office, runtime))
  expect(accepted(await pane.read()).address).toBe('Sales!C3')
  expect(state.lookups).toBe(0)
  expect(pane).toMatchObject({ canReadTable: true })
  state.syncs = 0
  const original = accepted(await pane.readTable())
  expect(state.syncs).toBe(3)
  expect(original).toMatchObject({ table: { id: 'stable', name: 'Pipeline' }, address: 'Sales!B2:C5', hiddenRows: [false, false, true, false] })
  expect(original.rows[1]?.[1]?.formula).toBe('=1+1')
  expect(Object.isFrozen(original.table)).toBe(true)
  const provider = { expires: 5, current: () => ({ tenant: 'T', principal: 'owner', instance: 'book', selection: 'range', revision: 2, editor: true, now: 1, permitted: true, connected: true }) }
  const lease = accepted(pane.approveRead(original, provider, { inspect: true, columns: [] }))
  expect(await lease.invoke('excel.inspectSelection')).toEqual(original)
  const source = { instance: 'book', chart: 'sales', binding: 'table', key: 'Key', values: ['Count'] }
  expect(await pane.bind(original, source)).toMatchObject({ refused: 'unsupported' })
  expect(pane.approveEdit(original, provider, { operation: 'excel.bindRange', request: 'create', source })).toMatchObject({ refused: 'unsupported' })
  expect(await pane.project(original, {}, () => '')).toMatchObject({ refused: 'unsupported' })
  table.id = 'replacement'
  expect(await lease.invoke('excel.inspectSelection')).toMatchObject({ refused: 'changed_since' })
  expect(await pane.insert(original)).toMatchObject({ refused: 'changed_since' })
  expect(state.writes).toBe(0)
  table.id = 'stable'
  table.name = 'Renamed'
  rows.push(['Added', 3])
  const latest = accepted(await pane.readTable())
  expect(latest).toMatchObject({ address: 'Sales!B2:C6', table: { id: 'stable', name: 'Renamed' } })
  expect(accepted(pane.compose(latest, { recipe: 'CP04', category: 'Key', measure: 'Count' })).points.map((p) => p.key)).toEqual(['Last', 'Added', 'First'])
  expect(await pane.insert(latest, 'Line')).toEqual({ name: 'Plot', chartType: 'Line' })
  expect(state.writes).toBe(1)
})

test('L01 refuses ambiguous or unsupported Excel tables before loading values [cap:HOST-2217]', async () => {
  const { office, runtime, state, rows, table } = tableHost()
  state.supported = false
  const older = accepted(await openExcel(office, runtime))
  expect(older).toMatchObject({ canReadTable: false })
  expect(await older.readTable()).toMatchObject({ refused: 'unsupported' })
  expect(state.lookups).toBe(0)
  state.supported = true
  const pane = accepted(await openExcel(office, runtime))
  for (const count of [0, 2]) {
    state.matches = count
    expect(await pane.readTable()).toMatchObject({ refused: 'invalid' })
  }
  state.matches = 1
  table.showTotals = true
  expect(await pane.readTable()).toMatchObject({ refused: 'unsupported' })
  table.showTotals = false
  table.showHeaders = false
  expect(await pane.readTable()).toMatchObject({ refused: 'unsupported' })
  table.showHeaders = true
  table.id = ''
  expect(await pane.readTable()).toMatchObject({ refused: 'invalid' })
  table.id = 'stable'
  rows.length = 5001
  expect(await pane.readTable()).toMatchObject({ refused: 'unsupported' })
  expect(state.reads).toBe(0)
  expect(state.writes).toBe(0)
})

test('H14 switches from one selected cell to a whole structured Excel table in the built pane [cap:HOST-2217]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'table-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + tableHost.toString() + ')();window.Office=f.office;window.Excel=f.runtime;' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    const cell = page.getByRole('button', { name: 'Read selection' }), table = page.getByRole('button', { name: 'Read whole table' })
    await cell.click()
    await page.getByText('Sales!C3').waitFor()
    expect(await table.count()).toBe(1)
    await table.click()
    await page.getByText(/Pipeline.*Sales!B2:C5/).waitFor()
    await page.getByLabel('Chart preview').selectOption('CP04')
    expect(await page.locator('#plot').innerText()).toContain('Last · 5')
    expect(await page.locator('#plot').innerText()).not.toContain('Filtered')
    await cell.click()
    await page.getByText('Sales!C3').waitFor()
    expect(await page.locator('body').innerText()).not.toContain('Pipeline')
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
