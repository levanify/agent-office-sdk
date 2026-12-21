import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium, type Page } from 'playwright-core'
import { build } from 'vite'
import { afterAll, beforeAll, expect, test } from 'vitest'
import type { ExcelRuntime, PowerPointRuntime } from '../public.ts'

const png = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
let outDir = ''

function fixture() {
  const links: { readonly id: string }[] = [], writes: string[] = []
  const shape = { id: '42', name: 'Plot', type: 'GeometricShape', load() {}, fill: { setImage(data: string) { writes.push(data) } } }
  const presentation = {
    bindings: {
      items: links, load() {}, getItem: () => ({ getShape: () => shape }),
      add(_shape: unknown, _type: string, id: string) { links.push({ id }); writes.push(id) },
    },
    getSelectedSlides: () => ({ items: [{ id: '256', setSelectedShapes() {} }], load() {} }),
    getSelectedShapes: () => ({ items: [shape], load() {} }),
  }
  let pause = false
  const gate = Promise.withResolvers<void>()
  const sync = async () => {
    if (pause) {
      document.body.dataset['waiting'] = 'true'
      await gate.promise
    }
  }
  const runtime: PowerPointRuntime = { run: async (perform) => {
    try {
      return await perform({ presentation, sync })
    } finally {
      document.body.dataset['writes'] = JSON.stringify(writes)
      delete document.body.dataset['waiting']
    }
  } }
  const values = [['Role', 'Sales'], ['East', 42]]
  const range = {
    address: 'Results!A1:B2', rowCount: 2, columnCount: 2, rowIndex: 0, columnIndex: 0, load() {},
    worksheet: { id: 'tab', name: 'Results', load() {}, charts: { add(chartType: string) {
      writes.push(chartType)
      return { chartType, name: 'Chart', load() {} }
    } } },
    values, formulas: values, text: values.map((row) => row.map(String)), valueTypes: [['String', 'String'], ['String', 'Double']],
    numberFormat: values.map(() => ['General', 'General']), getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const excel: ExcelRuntime = { run: (perform) => runtime.run(async () => perform({ workbook: { getSelectedRange: () => range }, sync })) }
  const office = { onReady: async () => ({ host: 'PowerPoint', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  return { office, runtime, excel, pause() { pause = true }, resume() { pause = false; gate.resolve() } }
}

beforeAll(async () => {
  outDir = await mkdtemp(join(tmpdir(), 'pending-slide-'))
  await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
})
afterAll(async () => {
  if (outDir !== '') await rm(outDir, { recursive: true, force: true })
})

async function review(check: (page: Page) => Promise<void>, excel = false) {
  const browser = await chromium.launch({ channel: 'chrome' })
  const outside: string[] = []
  try {
    const page = await browser.newPage({ viewport: { width: 320, height: 640 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript',
        body: 'const f = (' + fixture.toString() + ')();window.Office=f.office;window.PowerPoint=f.runtime;' +
          (excel ? 'window.Excel=f.excel;window.Office.onReady=async()=>({host:"Excel",platform:"PC"});' : '') +
          'window.addEventListener("pause",f.pause);window.addEventListener("resume",f.resume);' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      outside.push(url)
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    if (excel) {
      await page.getByRole('button', { name: 'Read selection' }).click()
      await page.getByText('Results!A1:B2').waitFor()
    } else {
      await page.getByRole('button', { name: 'Inspect selection' }).click()
      await page.getByText(/Slide 256.*Plot/).waitFor()
      await page.getByLabel('Binding name').fill('sales')
    }
    await check(page)
    expect(outside).toEqual([])
  } finally {
    await browser.close()
  }
}

async function delay(page: Page, action: string) {
  await page.evaluate(() => window.dispatchEvent(new Event('pause')))
  await page.getByRole('button', { name: action }).click()
  await page.locator('body[data-waiting]').waitFor()
}

async function resume(page: Page) {
  await page.evaluate(() => window.dispatchEvent(new Event('resume')))
  await page.locator('body[data-waiting]').waitFor({ state: 'detached' })
}

test('L07 locks pending PowerPoint inputs and sends exactly the chosen local PNG after a confirmed bind [cap:XL06]', async () => {
  await review(async (page) => {
    const name = page.getByLabel('Binding name'), file = page.getByLabel('Local PNG')
    await delay(page, 'Bind inspected shape')
    expect(await name.isDisabled()).toBe(true)
    expect(await file.isDisabled()).toBe(true)
    expect(await page.getByRole('status').innerText()).toMatch(/Binding/)
    await resume(page)
    await page.getByText('Bound Plot to sales').waitFor()
    const choose = (bytes: string) => file.setInputFiles({ name: 'local.png', mimeType: 'image/png', buffer: Buffer.from(bytes, 'base64') })
    await choose('AA==')
    await page.getByRole('button', { name: 'Replace image fill' }).click()
    await page.getByText(/Choose a bound shape and a PNG/).waitFor()
    expect(await file.isEnabled()).toBe(true)
    await choose(png)
    await page.getByRole('button', { name: 'Replace image fill' }).click()
    await page.getByText('Updated Plot').waitFor()
    expect(await page.locator('body').getAttribute('data-writes')).toEqual(JSON.stringify(['AgentOffice.sales', png]))
  })
})

test('L07 stops a pending PowerPoint binding or image replacement on pane closure [cap:XL06]', async () => {
  for (const bind of [true, false]) {
    await review(async (page) => {
      if (!bind) {
        await page.getByRole('button', { name: 'Bind inspected shape' }).click()
        await page.getByText('Bound Plot to sales').waitFor()
        await page.getByLabel('Local PNG').setInputFiles({ name: 'local.png', mimeType: 'image/png', buffer: Buffer.from(png, 'base64') })
      }
      await delay(page, bind ? 'Bind inspected shape' : 'Replace image fill')
      await page.evaluate(() => window.dispatchEvent(new PageTransitionEvent('pagehide', { persisted: true })))
      await resume(page)
      expect(await page.locator('body').getAttribute('data-writes')).toEqual(JSON.stringify(bind ? [] : ['AgentOffice.sales']))
      expect(await page.locator('main').innerHTML()).not.toContain('Plot')
    })
  }
})

test('H01 leaves Excel unchanged when the pane closes while validating a chart insertion [cap:XL01]', async () => {
  await review(async (page) => {
    await delay(page, 'Insert column chart')
    await page.evaluate(() => window.dispatchEvent(new PageTransitionEvent('pagehide', { persisted: true })))
    await resume(page)
    expect(await page.locator('body').getAttribute('data-writes')).toEqual('[]')
    expect(await page.locator('main').innerHTML()).not.toContain('East')
  }, true)
})
