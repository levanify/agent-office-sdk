import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium, type Page } from 'playwright-core'
import { build } from 'vite'
import { afterAll, beforeAll, expect, test } from 'vitest'

const root = join(import.meta.dirname, '../..')
let outDir = ''

function syntheticExcel() {
  const values = [['Region', 'Start', 'Finish'], ['East', 2, 5], ['West', 3, 7]]
  const range = {
    address: 'Report!A1:C3', rowCount: 3, columnCount: 3, rowIndex: 0, columnIndex: 0, load() {},
    worksheet: { id: 'report', name: 'Report', load() {} },
    values, get text() { return values.map((row) => row.map(String)) }, formulas: values,
    valueTypes: values.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')),
    numberFormat: values.map((row) => row.map(() => 'General')),
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const context = { workbook: { getSelectedRange: () => range }, sync: async () => {} }
  Object.assign(window, {
    rows: values, Office: { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
      document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string) => name === 'ExcelApi' },
    } },
    Excel: { run: (fn: (request: typeof context) => unknown) => fn(context) },
  })
}

beforeAll(async () => {
  outDir = await mkdtemp(join(tmpdir(), 'mark-refresh-'))
  await build({ root, logLevel: 'error', build: { outDir, emptyOutDir: true } })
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

async function refresh(page: Page, rows: readonly (readonly (string | number)[])[]) {
  await page.evaluate((data) => {
    if (!('rows' in window) || !Array.isArray(window.rows)) throw new Error('No fixture')
    window.rows.splice(0, window.rows.length, ...data)
  }, rows)
  await page.getByRole('button', { name: 'Read selection' }).click()
  await page.getByText('Report!A1:C3').waitFor()
}

async function style(page: Page, name: string) {
  await page.getByRole('button', { name, exact: true }).press('Enter')
  await page.getByLabel('Mark label').fill('Revised')
  await page.getByLabel('Mark color').fill('#183abc')
  await page.getByRole('button', { name: 'Apply style' }).click()
}

const original = [['Region', 'Start', 'Finish'], ['East', 2, 5], ['West', 3, 7]]

test('H07 follows reordered series and drops deleted mark history on bridge and percentage Mekko refresh [cap:XL04]', async () => {
  await review(async (page) => {
    const revised = page.getByRole('button', { name: 'Revised' })
    for (const kind of ['bridge', 'reverse', 'percent']) {
      await page.getByLabel('Chart preview').selectOption(kind)
      await style(page, 'East · Finish')
      await refresh(page, [['Region', 'Finish', 'Start'], ['West', 6, 1], ['East', 9, 2]])
      expect(await revised.count()).toBe(1)
      expect(await revised.getAttribute('data-value')).toBe('9')
      expect(await revised.getAttribute('fill')).toBe('#183abc')
      await revised.press('Enter')
      await page.getByRole('button', { name: 'Undo style' }).click()
      expect(await page.getByRole('button', { name: 'East · Finish' }).count()).toBe(1)
      await refresh(page, original)
      await page.getByRole('button', { name: 'East · Finish' }).press('Enter')
      await page.getByRole('button', { name: 'Redo style' }).click()
      expect(await revised.count()).toBe(1)
      await refresh(page, [['Region', 'Start', 'Finish'], ['North', 2, 4], ['West', 3, 7]])
      await refresh(page, original)
      expect(await revised.count()).toBe(0)
      await page.getByRole('button', { name: 'East · Finish' }).press('Enter')
      expect(await page.getByRole('button', { name: 'Undo style' }).isDisabled()).toBe(true)
    }
  })
})

test('H07 keeps tasks and weighted segments through edits but separates different width and date roles [cap:XL04]', async () => {
  await review(async (page) => {
    const revised = page.getByRole('button', { name: 'Revised' })
    for (const kind of ['gantt', 'units']) {
      await page.getByLabel('Chart preview').selectOption(kind)
      await style(page, kind === 'gantt' ? 'East' : 'East · Finish')
      await refresh(page, [['Region', 'Start', 'Finish'], ['West', 3, 7], ['East', 3, 9]])
      expect(await revised.count()).toBe(1)
      expect(await revised.getAttribute('data-value')).toBe(kind === 'gantt' ? '6' : '9')
      await refresh(page, [['Region', 'Other', 'Finish'], ['East', 2, 5], ['West', 3, 7]])
      expect(await revised.count()).toBe(0)
      await refresh(page, original)
      expect(await revised.count()).toBe(0)
    }
  })
})

test('H07 clears a bridge override on ambiguous or replaced source keys [cap:XL04]', async () => {
  await review(async (page) => {
    await page.getByLabel('Chart preview').selectOption('bridge')
    for (const rows of [
      [['Region', 'Start', 'Finish'], ['East', 2, 5], ['East', 3, 7]],
      [['Project', 'Start', 'Finish'], ['East', 2, 5], ['West', 3, 7]],
    ]) {
      await style(page, 'East · Finish')
      await refresh(page, rows)
      expect(await page.getByRole('button', { name: 'Revised' }).count()).toBe(0)
      await refresh(page, original)
      expect(await page.getByRole('button', { name: 'Revised' }).count()).toBe(0)
    }
  })
})

test('H07 keeps the form aligned with undo and reset before a one-field change [cap:XL04]', async () => {
  await review(async (page) => {
    await page.getByLabel('Chart preview').selectOption('bridge')
    const label = page.getByLabel('Mark label'), color = page.getByLabel('Mark color')
    const mark = page.getByRole('button', { name: 'East · Finish' })
    const undo = page.getByRole('button', { name: 'Undo style' }), redo = page.getByRole('button', { name: 'Redo style' })
    const apply = page.getByRole('button', { name: 'Apply style' })
    const initial = await mark.getAttribute('fill')
    await style(page, 'East · Finish')
    await color.fill('orange')
    await apply.click()
    expect(await page.getByText(/six-digit hex color/).count()).toBe(1)
    expect(await page.getByRole('button', { name: 'Revised' }).getAttribute('fill')).toBe('#183abc')
    await undo.click()
    expect(await label.inputValue()).toBe('East · Finish')
    expect(await color.inputValue()).toBe(initial)
    expect(await page.getByText(/six-digit hex color/).count()).toBe(0)
    await redo.click()
    expect(await label.inputValue()).toBe('Revised')
    expect(await color.inputValue()).toBe('#183abc')
    await page.getByRole('button', { name: 'Reset style' }).click()
    expect(await label.inputValue()).toBe('East · Finish')
    expect(await color.inputValue()).toBe(initial)
    await undo.click()
    await undo.click()
    await color.fill('#987654')
    await apply.click()
    expect(await mark.count()).toBe(1)
    expect(await mark.getAttribute('fill')).toBe('#987654')
    expect(await redo.isDisabled()).toBe(true)
  })
})

test('H07 zooms a narrow pane by keyboard and keeps scroll and edits through redraw and fit [cap:XL04]', async () => {
  await review(async (page) => {
    const zoom = page.getByRole('group', { name: 'Chart zoom' })
    const kind = page.getByLabel('Chart preview')
    expect(await zoom.count()).toBe(0)
    await kind.selectOption('bridge')
    expect(await zoom.count()).toBe(1)
    const more = zoom.getByRole('button', { name: 'Zoom in' }), less = zoom.getByRole('button', { name: 'Zoom out' })
    const fit = zoom.getByRole('button', { name: 'Fit chart' })
    const canvas = page.getByRole('region', { name: 'Chart canvas' })
    const graph = canvas.getByRole('img'), mark = page.getByRole('button', { name: 'West · Finish' })
    const size = async () => graph.evaluate((item) => {
      const box = item.getBoundingClientRect()
      return { width: box.width, height: box.height }
    })
    const pan = async () => canvas.evaluate((element) => element.scrollLeft)
    const width = async () => mark.evaluate((item) => item.getBoundingClientRect().width)
    const initial = await size(), original = await width()
    expect(await less.isDisabled()).toBe(true)
    await more.press('Enter')
    expect(await zoom.innerText()).toContain('150%')
    expect((await size()).width).toBeCloseTo(initial.width * 1.5, 0)
    expect((await size()).height).toBeCloseTo(initial.height * 1.5, 0)
    await less.click()
    expect(await size()).toEqual(initial)
    for (let i = 0; i < 6; i++) await more.click()
    expect(await more.isDisabled()).toBe(true)
    expect(await zoom.innerText()).toContain('400%')
    expect(await width()).toBeCloseTo(original * 4, 0)
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)).toBe(true)
    await mark.press('Enter')
    const left = await pan()
    expect(left).toBeGreaterThan(0)
    await page.getByLabel('Mark color').fill('#653411')
    await page.getByRole('button', { name: 'Apply style' }).click()
    expect(await pan()).toBe(left)
    expect(await mark.getAttribute('fill')).toBe('#653411')
    await fit.click()
    expect(await size()).toEqual(initial)
    expect(await pan()).toBe(0)
    expect(await mark.getAttribute('fill')).toBe('#653411')
    await page.getByRole('button', { name: 'Undo style' }).click()
    expect(await mark.getAttribute('fill')).not.toBe('#653411')
    await more.click()
    await kind.selectOption('CP04')
    expect(await zoom.innerText()).toContain('100%')
    expect(await graph.locator('polyline').count()).toBe(1)
    await more.click()
    expect(await graph.locator('polyline').count()).toBe(1)
    await kind.selectOption('')
    expect(await zoom.count()).toBe(0)
  })
})

test('H07 keeps one active mark through inspector edits and returns keyboard focus on Escape [cap:XL04]', async () => {
  await review(async (page) => {
    await page.getByLabel('Chart preview').selectOption('bridge')
    await page.getByRole('button', { name: 'Zoom in' }).click()
    const active = page.getByRole('button', { pressed: true })
    const first = page.getByRole('button', { name: 'East · Finish' })
    const label = page.getByLabel('Mark label')
    await first.click()
    expect(await active.count()).toBe(1)
    expect(await active.getAttribute('aria-label')).toBe('East · Finish')
    expect(await active.evaluate((mark) => getComputedStyle(mark).stroke)).not.toBe('none')
    await style(page, 'West · Finish')
    expect(await active.count()).toBe(1)
    expect(await active.getAttribute('aria-label')).toBe('Revised')
    expect(await page.getByRole('group', { name: /West · Finish.*Value 7/ }).count()).toBe(1)
    await page.getByRole('button', { name: 'Undo style' }).click()
    expect(await active.getAttribute('aria-label')).toBe('West · Finish')
    await page.getByRole('button', { name: 'Redo style' }).click()
    await label.fill('Unsaved draft')
    await label.press('Escape')
    const renamed = page.getByRole('button', { name: 'Revised' })
    expect(await renamed.evaluate((node) => node === document.activeElement)).toBe(true)
    expect(await active.count()).toBe(0)
    expect(await label.isVisible()).toBe(false)
    await renamed.press('Space')
    expect(await label.inputValue()).toBe('Revised')
    await page.getByRole('button', { name: 'Undo style' }).click()
    expect(await active.getAttribute('aria-label')).toBe('West · Finish')
    await page.getByLabel('Chart preview').selectOption('gantt')
    expect(await active.count()).toBe(0)
    expect(await label.isVisible()).toBe(false)
  })
})
