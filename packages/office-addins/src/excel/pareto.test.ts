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

function fixture() {
  const rows = [['Issue', 'Count'], ['A', 2], ['B', 5], ['C', 3], ['Private', 1000]]
  const range = {
    address: 'Report!A1:B5', rowIndex: 0, columnIndex: 0, rowCount: 5, columnCount: 2,
    worksheet: { id: 'tab', name: 'Report', load() {} }, load() {},
    getRow: (row: number) => ({ rowHidden: row === 4, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values: rows, formulas: rows, get text() { return rows.map((row) => row.map(String)) },
    valueTypes: rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: rows.map(() => ['General', '#,##0']),
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn(context) }
  return { office, runtime, rows }
}

test('H02 ranks a visible Pareto measure with stable ties and keeps the original selection intact [cap:HOST-2243]', async () => {
  const { office, runtime, rows } = fixture()
  const pane = accepted(await openExcel(office, runtime))
  expect(pane).toMatchObject({ recipes: ['CP04'] })
  const selection = accepted(await pane.read())
  const input = { recipe: 'CP04', category: 'Issue', measure: 'Count', threshold: 0.8 }
  const plan = accepted(pane.compose(selection, input))
  expect(plan.points.map((p) => [p.key, p.amount, p.cumulative])).toEqual([['B', 5, 0.5], ['C', 3, 0.8], ['A', 2, 1]])
  expect(plan.points[0]?.format).toBe('#,##0')
  expect(plan.definition).toEqual(input)
  expect(pane.compose(selection, { ...input, threshold: 1.01 })).toMatchObject({ refused: 'invalid' })
  expect(rows[1]).toEqual(['A', 2])
  rows[1] = ['A', 5]
  const updated = accepted(await pane.read())
  expect(pane.compose(selection, input)).toMatchObject({ refused: 'changed_since' })
  expect(accepted(pane.compose(updated, JSON.stringify(plan.definition))).points.map((point) => point.key)).toEqual(['A', 'B', 'C'])
  rows[1] = ['B', 1]
  expect(pane.compose(accepted(await pane.read()), input)).toMatchObject({ refused: 'invalid' })
  rows[1] = ['A', -1]
  expect(pane.compose(accepted(await pane.read()), input)).toMatchObject({ refused: 'invalid' })
  rows[1] = ['A', 0]
  rows[2] = ['B', 0]
  rows[3] = ['C', 0]
  expect(pane.compose(accepted(await pane.read()), input)).toMatchObject({ refused: 'invalid' })
})

test('H14 draws the Pareto line, visible bar labels and optional threshold in the built pane [cap:HOST-2243]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'pareto-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + fixture.toString() + ')();window.Office=f.office;window.Excel=f.runtime;' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('Report!A1:B5').waitFor()
    expect(await page.getByRole('option', { name: 'Pareto' }).count()).toBe(1)
    await page.getByLabel('Chart preview').selectOption('CP04')
    await page.getByLabel('Threshold (%)').fill('80')
    const graph = page.getByRole('img', { name: 'Pareto preview' })
    expect(await graph.locator('rect').count()).toBe(3)
    expect(await graph.locator('polyline').count()).toBe(1)
    expect(await graph.locator('line[aria-label="Threshold 80%"]').count()).toBe(1)
    expect(await page.locator('#plot').innerText()).toContain('B · 5 · 50%')
    expect(await page.locator('#plot').innerText()).not.toContain('Private')
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})

test('H02 reopens a serialized Pareto recipe and refuses invalid definitions at the host boundary [cap:HOST-2243]', async () => {
  const { office, runtime } = fixture()
  const pane = accepted(await openExcel(office, runtime)), selection = accepted(await pane.read())
  const source = { recipe: 'CP04', category: 'Issue', measure: 'Count' }
  const plan = accepted(pane.compose(selection, source))
  expect(pane.compose(selection, JSON.stringify(plan.definition))).toEqual(plan)
  for (const invalid of ['{', ' '.repeat(4097) + JSON.stringify(source), JSON.stringify({ ...source, access: true })]) {
    expect(pane.compose(selection, invalid)).toMatchObject({ refused: 'invalid' })
  }
})
