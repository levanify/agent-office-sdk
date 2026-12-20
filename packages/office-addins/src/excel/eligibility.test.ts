import { isRefusal, type Refusal } from '@office/core'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import { nativeCharts, openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function hostFixture() {
  const rows: (string | number)[][] = [['X', 'Y'], [2, 5], [3, 4]]
  const writes: string[] = []
  const host = { reads: 0, available: true }
  const charts = { add(chartType: string) { writes.push(chartType); return { name: 'Chart', chartType, load() {} } } }
  const range = {
    address: 'Data!A1:B3', rowIndex: 0, columnIndex: 0, rowCount: 3, get columnCount() { return rows[0]?.length ?? 0 },
    get worksheet() { return { id: 'tab', name: 'Data', load() {}, ...host.available ? { charts } : {} } }, load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values: rows, formulas: rows,
    get text() { return rows.map((row) => row.map(String)) },
    get valueTypes() { return rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')) },
    get numberFormat() { return rows.map((row) => row.map(() => 'General')) },
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const context = { workbook: { getSelectedRange() { host.reads++; return range } }, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn(context) }
  return { office, runtime, rows, writes, host }
}

test('H01 checks every registered Excel chart before granting insertion without consuming the source [cap:HOST-2214]', async () => {
  const { office, runtime, rows, writes, host } = hostFixture(), pane = accepted(await openExcel(office, runtime))
  const pair = accepted(await pane.read())
  expect(typeof pane.checkInsert).toBe('function')
  expect(pane.checkInsert(pair, 'unknown')).toMatchObject({ refused: 'unsupported' })
  const provider = { expires: 9, current: () => ({ tenant: 'T', principal: 'p', instance: 'file', selection: 'range', editor: true, permitted: true, connected: true, now: 1, revision: 1 }) }
  const request = { operation: 'excel.insertChart', request: 'item', type: 'Bubble' }
  expect(pane.approveEdit(pair, provider, request)).toMatchObject({ refused: 'invalid' })
  expect(await pane.insert(pair, 'Bubble')).toMatchObject({ refused: 'invalid' })
  expect(pane.checkInsert(pair, 'XYScatter')).toBeUndefined()
  expect(host.reads).toBe(1)
  expect(writes).toEqual([])
  expect(await pane.insert(pair, 'XYScatter')).toMatchObject({ chartType: 'XYScatter' })
  expect(pane.checkInsert(pair, 'XYScatter')).toMatchObject({ refused: 'changed_since' })
  const valid = accepted(await pane.read())
  for (const name of Object.keys(nativeCharts)) {
    if (name !== 'Bubble') expect(pane.checkInsert(valid, name)).toBeUndefined()
  }
  rows[0]?.push('Size')
  rows[1]?.push(8)
  rows[2]?.push(6)
  const triple = accepted(await pane.read())
  expect(pane.checkInsert(triple, 'Bubble')).toBeUndefined()
  expect(pane.checkInsert(triple, 'XYScatter')).toMatchObject({ refused: 'invalid' })
  expect(pane.checkInsert(triple, 'Pie')).toMatchObject({ refused: 'invalid' })
  rows[1] = ['A', 'B', 'C']
  rows[2] = ['D', 'E', 'F']
  const text = accepted(await pane.read())
  for (const name of Object.keys(nativeCharts)) expect(pane.checkInsert(text, name)).toMatchObject({ refused: 'invalid' })
  rows[1] = [1, 2, 3]
  rows[2] = [4, 5, 6]
  host.available = false
  expect(pane.checkInsert(accepted(await pane.read()), 'Line')).toMatchObject({ refused: 'unsupported' })
  host.available = true
  const current = accepted(await pane.read())
  office.context.document.mode = 'readOnly'
  expect(pane.checkInsert(current, 'Line')).toMatchObject({ refused: 'not_allowed' })
  expect(await pane.insert(current, 'Line')).toMatchObject({ refused: 'not_allowed' })
  expect(writes).toEqual(['XYScatter'])
})

test('H01 shows why a native Excel choice is disabled in the built pane [cap:HOST-2214]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'choices-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 640 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + hostFixture.toString() + ')();window.Office=f.office;window.Excel=f.runtime;window.addEventListener("addsize",()=>{f.rows[0].push("Size");f.rows[1].push(4);f.rows[2].push(8)})' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    const read = page.getByRole('button', { name: 'Read selection' })
    await read.click()
    await page.getByText('Data!A1:B3').waitFor()
    const picker = page.getByLabel('Worksheet chart type')
    await picker.selectOption('Bubble')
    const insert = page.getByRole('button', { name: 'Insert bubble chart' })
    expect(await insert.isDisabled()).toBe(true)
    expect(await page.locator('body').innerText()).toContain('size columns')
    await page.evaluate(() => window.dispatchEvent(new Event('addsize')))
    await read.click()
    await page.getByText('Data!A1:B3').waitFor()
    expect(await picker.inputValue()).toBe('Bubble')
    expect(await insert.isEnabled()).toBe(true)
    await insert.click()
    await page.getByText('Inserted Chart in this worksheet.').waitFor()
    await picker.selectOption('Line')
    expect(await page.getByRole('button', { name: 'Insert line chart' }).isDisabled()).toBe(true)
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
