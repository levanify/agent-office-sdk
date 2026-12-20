import { mkdtemp, readFile, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'

function simulatedOffice() {
  const chart = { name: 'Chart 7', chartType: 'ColumnClustered', load() {} }
  const range = {
    address: 'Sales!A1:B2', rowCount: 2, columnCount: 2, rowIndex: 0, columnIndex: 0,
    worksheet: { id: 'sheet7', name: 'Sales', load() {}, charts: { add(type: string, source: unknown) {
      if (source !== range || type !== chart.chartType) throw new Error('Wrong source or chart')
      return chart
    } } },
    values: [['Item', 'Total'], ['Books', 42]], text: [['Item', 'Total'], ['Books', '$42']],
    formulas: [['Item', 'Total'], ['Books', '=6*7']], valueTypes: [['String', 'String'], ['String', 'Double']],
    numberFormat: [['General', 'General'], ['General', '$0']], load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const context = { workbook: { getSelectedRange: () => range }, sync: () => Promise.resolve() }
  Object.assign(window, {
    Office: { onReady: () => Promise.resolve({ host: 'Excel', platform: 'Mac' }), context: {
      document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string, version: string) => name === 'ExcelApi' && version === '1.2' },
    } },
    Excel: { run: (action: (host: typeof context) => unknown) => action(context) },
  })
}

test('H01 opens the Excel manifest and inserts a chart from a local preview [cap:XL01]', async () => {
  const root = join(import.meta.dirname, '../..')
  expect(await readdir(root)).toContain('excel.xml')
  const manifest = await readFile(join(root, 'excel.xml'), 'utf8')
  expect(manifest).toContain('<Host Name="Workbook"')
  expect(manifest).toContain('<Permissions>ReadWriteDocument</Permissions>')
  const url = /<SourceLocation DefaultValue="([^"]+)"/.exec(manifest)?.[1]
  if (url !== 'https://localhost:4630/index.html') throw new Error('Expected isolated development pane')
  const outDir = await mkdtemp(join(tmpdir(), 'excel-pane-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root, configFile: false, logLevel: 'error', build: { outDir } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    const unexpected: string[] = []
    await page.route('**/*', async (route) => {
      const request = route.request().url()
      if (request === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: '(' + simulatedOffice.toString() + ')()' })
      if (request.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(request).pathname) })
      unexpected.push(request)
      return route.abort()
    })
    await page.goto(url)
    const insert = page.getByRole('button', { name: 'Insert column chart' })
    expect(await insert.isDisabled()).toBe(true)
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('$42', { exact: true }).waitFor()
    expect(await page.locator('body').innerText()).toContain('Sales!A1:B2')
    await insert.press('Enter')
    await page.getByText(/Chart 7/).waitFor()
    expect(await insert.isDisabled()).toBe(true)
    expect(unexpected).toEqual([])
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
