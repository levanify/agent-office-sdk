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

function windowFixture() {
  const rows = [
    ['Intro', 'Name', 'First', 'Second', 'Hidden', 'Third'],
    ['FY', 'Count', 2, 5, 100, 3],
    ['FY', 'Extra', 3, 4, 5, 6],
    ['FY', 'Private', 9, 8, 7, 6],
  ]
  const range = {
    address: 'Data!C5:H8', rowIndex: 4, columnIndex: 2, rowCount: 4, columnCount: 6,
    worksheet: { id: 'tab', name: 'Data', load() {} }, load() {},
    getRow: (row: number) => ({ rowHidden: row === 3, load() {} }), getColumn: (col: number) => ({ columnHidden: col === 4, load() {} }),
    values: rows, formulas: [rows[0], ['FY', 'Count', '=1+1', 5, 100, 3], rows[2], rows[3]],
    text: rows.map((row) => row.map((v) => v === 2 ? '2.00' : String(v))),
    valueTypes: rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: rows.map((row) => row.map((v) => v === 2 ? '0.00' : 'General')),
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  const host = { reads: 0 }
  const context = { workbook: { getSelectedRange() { host.reads++; return range } }, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn(context) }
  return { office, runtime, host }
}

test('L01 crops and transposes the reviewed Excel cells without widening worksheet access [cap:HOST-2204]', async () => {
  const { office, runtime, host } = windowFixture(), pane = accepted(await openExcel(office, runtime))
  const snapshot = accepted(await pane.read())
  expect(typeof pane.previewWindow).toBe('function')
  const region = { top: 0, left: 1, height: 4, width: 5, transpose: true }
  const view = accepted(pane.previewWindow(snapshot, region))
  expect(view.hiddenRows).toEqual([false, false, false, true, false])
  expect(view.hiddenColumns).toEqual([false, false, false, true])
  expect(view.fields.map((f) => f.heading)).toEqual(['Name', 'Count', 'Extra', 'Private'])
  expect(view.fields[1]).toMatchObject({ unit: 'number', formulas: 1 })
  expect(view.rows[1]?.[1]).toMatchObject({ value: 2, kind: 'number', text: '2.00', format: '0.00', formula: '=1+1' })
  expect(Object.isFrozen(view.rows[1])).toBe(true)
  expect(view).not.toHaveProperty('sheetId')
  const roles = { recipe: 'CP04', category: 'Name', measure: 'Count' }
  expect(accepted(pane.compose(snapshot, roles, region)).points.map((p) => p.key)).toEqual(['Second', 'Third', 'First'])
  expect(pane.compose(snapshot, { ...roles, measure: 'Private' }, region)).toMatchObject({ refused: 'invalid' })
  for (const invalid of [{ width: 6 }, { height: 5 }, { left: -1 }, { top: 0.5 }, { width: 1 }, { extra: 0 }]) {
    expect(pane.previewWindow(snapshot, { ...region, ...invalid })).toMatchObject({ refused: 'invalid' })
    expect(pane.compose(snapshot, roles, { ...region, ...invalid })).toMatchObject({ refused: 'invalid' })
  }
  expect(snapshot.rows[0]?.[0]?.value).toBe('Intro')
  expect(host.reads).toBe(1)
  accepted(await pane.read())
  expect(pane.previewWindow(snapshot, region)).toMatchObject({ refused: 'changed_since' })
})

test('H14 changes local Pareto source orientation and clears a chart outside the approved region [cap:HOST-2204]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'orientation-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 640 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + windowFixture.toString() + ')();window.Office=f.office;window.Excel=f.runtime;' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('Data!C5:H8').waitFor()
    const flip = page.getByLabel('Transpose preview')
    expect(await flip.count()).toBe(1)
    await page.getByLabel('Chart preview').selectOption('CP04')
    await page.getByLabel('First column').fill('2')
    await page.getByLabel('Column count').fill('5')
    await flip.check()
    const chart = page.locator('#plot')
    expect(await chart.innerText()).toContain('First · 2.00 · 100%')
    expect(await chart.innerText()).not.toContain('Hidden')
    expect(await page.getByLabel('Measure', { exact: true }).locator('option').allTextContents()).toEqual(['Name', 'Count', 'Extra'])
    await page.getByLabel('Measure', { exact: true }).selectOption('Extra')
    expect(await chart.innerText()).toContain('Third · 6')
    await page.getByLabel('Column count').fill('6')
    expect(await chart.locator('svg').count()).toBe(0)
    expect(await chart.innerText()).toContain('inside the selection')
    await page.getByRole('button', { name: 'Reset preview range' }).click()
    expect(await flip.isChecked()).toBe(false)
    expect(await page.getByLabel('First column').inputValue()).toBe('1')
    expect(await page.getByRole('button', { name: 'Insert column chart' }).isDisabled()).toBe(true)
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
