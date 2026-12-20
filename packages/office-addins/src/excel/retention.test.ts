import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import type { ExcelRuntime } from '../public.ts'

function fixture() {
  const rows = [['Issue', 'Original', 'New'], ['A', 2, 3], ['B', 5, 4], ['C', 3, 5]]
  const range = {
    address: 'Report!A1:C4', rowIndex: 0, columnIndex: 0, rowCount: 4, columnCount: 3,
    worksheet: { id: 'tab', name: 'Report', load() {} }, load() {},
    getRow: (row: number) => ({ rowHidden: row === 5, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values: rows, formulas: rows, get text() { return rows.map((row) => row.map(String)) },
    valueTypes: rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: rows.map(() => ['General', '#,##0', '#,##0']),
  }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readOnly' }, requirements: { isSetSupported: () => true },
  } }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => {} }
  const runtime: ExcelRuntime = { run: async (fn) => fn(context) }
  return { office, runtime, rows, range }
}

test('H07 preserves a ranked highlight by key on refresh but clears it on sheet replacement [cap:HOST-2243] [cap:XL04]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'pareto-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + fixture.toString() + ')();window.Office=f.office;window.Excel=f.runtime;window.addEventListener("grow",()=>{f.rows[1][2]=12});window.addEventListener("duplicate",()=>{f.range.worksheet.id="duplicate"});' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('Report!A1:C4').waitFor()
    await page.getByLabel('Chart preview').selectOption('CP04')
    const measure = page.getByRole('combobox', { name: 'Measure', exact: true })
    await measure.selectOption('New')
    const bars = page.getByRole('img', { name: 'Pareto preview' }).locator('rect')
    expect(await bars.first().getAttribute('aria-label')).toBe('C')
    await bars.last().press('Enter')
    await page.getByLabel('Mark color').fill('#987654')
    await page.getByRole('button', { name: 'Apply style' }).click()
    expect(await bars.last().getAttribute('fill')).toBe('#987654')
    const refresh = async (event: string) => {
      await page.evaluate((name) => window.dispatchEvent(new Event(name)), event)
      await page.getByRole('button', { name: 'Read selection' }).click()
      await page.getByText('Report!A1:C4').waitFor()
    }
    await refresh('grow')
    expect(await measure.inputValue()).toBe('New')
    expect(await bars.first().getAttribute('aria-label')).toBe('A')
    expect(await bars.first().getAttribute('fill')).toBe('#987654')
    await bars.first().press('Enter')
    await page.getByRole('button', { name: 'Undo style' }).click()
    expect(await bars.first().getAttribute('fill')).not.toBe('#987654')
    await page.getByRole('button', { name: 'Redo style' }).click()
    expect(await bars.first().getAttribute('fill')).toBe('#987654')
    await refresh('duplicate')
    await measure.selectOption('New')
    expect(await bars.first().getAttribute('aria-label')).toBe('A')
    expect(await bars.first().getAttribute('fill')).not.toBe('#987654')
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
