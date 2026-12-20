import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium, type Page } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'

function fixture(host: string) {
  const values = [['Driver', 'Price', 'Volume'], ['A', 30, -5], ['B', -15, 0]]
  const range = {
    address: 'Bridge!A1:C3', rowCount: 3, columnCount: 3, rowIndex: 0, columnIndex: 0, load() {},
    worksheet: { id: 'sheet1', name: 'Bridge', load() {} },
    values, text: values.map((row) => row.map(String)), formulas: values,
    valueTypes: values.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: values.map((row) => row.map(() => 'General')),
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '256' }] }),
    getSelectedShapes: () => ({ load() {}, items: [{ id: '42', type: 'GeometricShape', name: 'Sales' }] }),
  }
  const context = { workbook: { getSelectedRange: () => range }, presentation, sync: async () => {} }
  Object.assign(window, {
    Office: { onReady: async () => ({ host, platform: 'PC' }), context: {
      document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string) => name === host + 'Api' },
    } },
    [host]: { run: (fn: (request: typeof context) => unknown) => fn(context) },
  })
}

async function pane(host: string, check: (page: Page) => Promise<void>) {
  const root = join(import.meta.dirname, '../..')
  const outDir = await mkdtemp(join(tmpdir(), 'office-pane-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root, configFile: false, logLevel: 'error', build: { outDir } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: '(' + fixture.toString() + ')(' + JSON.stringify(host) + ')' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await check(page)
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
}

test('H02 previews the signed bridge from the active worksheet [cap:XL03]', async () => {
  await pane('Excel', async (page) => {
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('Bridge!A1:C3').waitFor()
    expect(await page.getByRole('combobox', { name: 'Chart preview' }).count()).toBe(1)
    await page.getByLabel('Chart preview').selectOption('bridge')
    await page.getByLabel('Anchor').fill('100')
    await page.getByText('100 → 110', { exact: true }).waitFor()
    expect(await page.getByRole('img', { name: 'Bridge preview' }).count()).toBe(1)
  })
})

test('D12 inspects a shape in the separate PowerPoint companion [cap:XL06]', async () => {
  await pane('PowerPoint', async (page) => {
    expect(await page.getByRole('button', { name: 'Inspect selection' }).count()).toBe(1)
    await page.getByRole('button', { name: 'Inspect selection' }).click()
    await page.getByText(/Sales/).waitFor()
    expect(await page.locator('body').innerText()).toContain('256')
    const manifest = await readFile(join(import.meta.dirname, '../../powerpoint.xml'), 'utf8')
    expect(manifest).toContain('<Host Name="Presentation"')
    expect(manifest).toContain('https://localhost:4630/index.html')
  })
})
