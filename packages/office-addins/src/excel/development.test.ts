import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium, type Page } from 'playwright-core'
import { build } from 'vite'
import { afterAll, beforeAll, expect, test } from 'vitest'

const root = join(import.meta.dirname, '../..')
let outDir = ''

function syntheticExcel() {
  const values = [['Region', 'Total', 'Private'], ['East', 30, 811], ['West', -5, 822]]
  const range = {
    address: 'Report!A1:C3', rowCount: 3, columnCount: 3, rowIndex: 0, columnIndex: 0, load() {},
    worksheet: { id: 'report', name: 'Report', load() {} },
    values, text: values.map((row) => row.map(String)), formulas: [['Region', 'Total', 'Private'], ['East', '=15*2', 811], ['West', -5, 822]],
    valueTypes: values.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: values.map((row) => row.map(() => 'General')),
    getRow: (r: number) => ({ rowHidden: r === 2, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => {} }
  Object.assign(window, {
    Office: { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
      document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string) => name === 'ExcelApi' },
    } },
    Excel: { run: (fn: (request: typeof context) => unknown) => fn(context) },
  })
}

async function bundle() {
  await build({ root, logLevel: 'error', build: { outDir, emptyOutDir: true } })
}
beforeAll(async () => {
  outDir = await mkdtemp(join(tmpdir(), 'office-development-'))
  await bundle()
})
afterAll(async () => {
  if (outDir !== '') await rm(outDir, { recursive: true, force: true })
})

async function review(check: (page: Page) => Promise<void>) {
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    const sent: string[] = []
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: '(' + syntheticExcel.toString() + ')()' })
      if (url.startsWith('https://localhost:4630/') && route.request().method() === 'GET') return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      sent.push(url)
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await page.getByRole('button', { name: 'Read selection' }).click()
    await page.getByText('Report!A1:C3').waitFor()
    await check(page)
    expect(sent).toEqual([])
  } finally {
    await browser.close()
  }
}

test('H07 edits and restores a selected mark without changing the worksheet [cap:XL04]', async () => {
  await review(async (page) => {
    await page.getByLabel('Chart preview').selectOption('bridge')
    const mark = page.getByRole('button', { name: 'East · Total' })
    expect(await mark.count()).toBe(1)
    await mark.press('Enter')
    await page.getByLabel('Mark label').fill('Upside')
    await page.getByLabel('Mark color').fill('#654321')
    await page.getByRole('button', { name: 'Apply style' }).click()
    const changed = page.getByRole('button', { name: 'Upside' })
    expect(await changed.getAttribute('fill')).toBe('#654321')
    await page.getByRole('button', { name: 'Undo style' }).click()
    expect(await mark.count()).toBe(1)
    await page.getByRole('button', { name: 'Redo style' }).click()
    await changed.click({ force: true })
    await page.getByRole('button', { name: 'Reset style' }).click()
    expect(await mark.count()).toBe(1)
    expect(await page.getByRole('cell', { name: '30', exact: true }).count()).toBe(1)
  })
})

test('L01 reveals only chosen visible fields before publication and refuses a disconnected deck [cap:XL05]', async () => {
  await review(async (page) => {
    const review = page.getByRole('button', { name: 'Preview publication' })
    expect(await review.count()).toBe(1)
    await page.getByRole('checkbox', { name: 'Region' }).check()
    await page.getByRole('checkbox', { name: 'Total' }).check()
    await review.click()
    const payload = await page.getByRole('region', { name: 'Publication data' }).innerText()
    expect(payload).toContain('East')
    expect(payload).toContain('30')
    expect(payload).toContain('General')
    expect(payload).not.toMatch(/West|Private|811|822|15\*2/)
    expect(await page.getByRole('button', { name: 'Publish', exact: true }).isDisabled()).toBe(true)
    expect(await page.locator('body').innerText()).toContain('No authorized deck')
  })
})

test('V01 builds both isolated development manifests without stale assets [cap:XL07]', async () => {
  expect(await readdir(outDir)).toEqual(expect.arrayContaining(['excel.xml', 'powerpoint.xml', 'index.html']))
  const ids = new Set<string>()
  const hosts: readonly (readonly [string, string])[] = [['excel.xml', 'Workbook'], ['powerpoint.xml', 'Presentation']]
  for (const [file, host] of hosts) {
    const xml = await readFile(join(outDir, file), 'utf8')
    expect(xml).toBe(await readFile(join(root, file), 'utf8'))
    expect(xml).toContain('<Host Name="' + host + '"')
    expect(xml).toContain('<Permissions>ReadWriteDocument</Permissions>')
    expect(xml).toContain('https://localhost:4630/index.html')
    const id = /<Id>([^<]+)<\/Id>/.exec(xml)?.[1]
    if (id === undefined || id === '') throw new Error('Missing add-in ID')
    ids.add(id)
  }
  expect(ids.size).toBe(2)
  await writeFile(join(outDir, 'old.html'), 'old pane')
  await bundle()
  expect(await readdir(outDir)).not.toContain('old.html')
})

test('V01 clears mark and publication data when the development pane closes [cap:XL04] [cap:XL05] [cap:XL07]', async () => {
  await review(async (page) => {
    await page.getByLabel('Chart preview').selectOption('bridge')
    await page.getByRole('button', { name: 'East · Total' }).press('Enter')
    await page.getByRole('checkbox', { name: 'Region' }).check()
    await page.getByRole('button', { name: 'Preview publication' }).click()
    expect(await page.getByRole('region', { name: 'Publication data' }).innerText()).toContain('East')
    await page.evaluate(() => window.dispatchEvent(new PageTransitionEvent('pagehide', { persisted: true })))
    expect(await page.locator('main').innerHTML()).not.toContain('East')
    expect(await page.getByRole('button').count()).toBe(0)
  })
})
