import { isRefusal, type Refusal } from '@office/core'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function names() {
  const requests: string[] = []
  const state = { reads: 0, writes: 0, syncs: 0, changed: false, supported: true }
  const rows = [['Item', 'Amount'], ['First', 7], ['Second', 5]]
  const sheet = { id: 'tab', name: "O'Brien", load() {}, charts: { add(chartType: string, range: unknown) {
    if (range !== source) throw new Error('Wrong range')
    state.writes++
    return { name: 'Sales', chartType, load() {} }
  } } }
  const source = {
    isNullObject: false, worksheet: sheet, address: "'O''Brien'!C4:D6", rowIndex: 3, columnIndex: 2, rowCount: 3, columnCount: 2,
    get values() { state.reads++; return rows }, formulas: rows, text: rows.map((row) => row.map(String)),
    valueTypes: [['String', 'String'], ['String', 'Double'], ['String', 'Double']],
    numberFormat: rows.map(() => ['General', '0']), load() {},
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const item = { name: 'Revenue_Q1', type: 'Range', scope: 'Workbook', visible: true, isNullObject: false,
    formula: "='O''Brien'!$C$4:$D$6", load() {}, getRangeOrNullObject: () => source }
  const workbook = {
    getSelectedRange: () => ({
      worksheet: { ...sheet, id: 'tab' }, address: "'O''Brien'!A1", rowIndex: 0, columnIndex: 0, rowCount: 1, columnCount: 1,
      values: [[0]], formulas: [[0]], valueTypes: [['Double']], numberFormat: [['General']], text: [['0']], load() {},
      getRow: source.getRow, getColumn: source.getColumn,
    }),
    names: { getItemOrNullObject: (name: string) => { requests.push(name); return item } },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {
    state.syncs++
    if (state.changed && state.syncs % 3 === 0) item.formula = "='O''Brien'!$C$4:$D$7"
  } }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (_name: string, v: string) => state.supported || v === '1.2' },
  } }
  return { office, runtime, state, requests, item, source }
}

test('L01 resolves one visible name on the active Excel sheet and rechecks it on insertion [cap:HOST-2217]', async () => {
  const { office, runtime, state, requests, item } = names()
  const pane = accepted(await openExcel(office, runtime))
  expect(pane).toMatchObject({ canReadName: true })
  const first = accepted(await pane.readName('Revenue_Q1'))
  expect(first).toMatchObject({ address: "'O''Brien'!C4:D6", definedName: 'Revenue_Q1', sheetId: 'tab' })
  expect(first.rows[1]?.[1]?.value).toBe(7)
  expect(state.syncs).toBe(3)
  expect(requests).toEqual(['Revenue_Q1'])
  expect(JSON.stringify(first)).not.toContain('$C$4')
  const provider = { expires: 3, current: () => ({ tenant: 'T', principal: 'reader', instance: 'book', selection: 'tab', permitted: true, connected: true, now: 1, revision: 1 }) }
  const lease = accepted(pane.approveRead(first, provider, { inspect: true, columns: [] }))
  expect(await lease.invoke('excel.inspectSelection')).toEqual(first)
  state.changed = true
  expect(await pane.insert(first, 'Line')).toMatchObject({ refused: 'changed_since' })
  expect(state.writes).toBe(0)
  state.changed = false
  item.formula = "='O''Brien'!$C$4:$D$6"
  const current = accepted(await pane.readName('Revenue_Q1'))
  expect(await pane.insert(current, 'Line')).toEqual({ name: 'Sales', chartType: 'Line' })
  expect(state.writes).toBe(1)
  expect(new Set(requests)).toEqual(new Set(['Revenue_Q1']))
})

test('L01 rejects ambiguous Excel names before reading private cells [cap:HOST-2217]', async () => {
  const f = names(), pane = accepted(await openExcel(f.office, f.runtime))
  expect(typeof pane.readName).toBe('function')
  for (const name of ['=SUM(A1)', 'Tab!Local', 'A'.repeat(256), '', '[File]Name']) {
    expect(await pane.readName(name)).toMatchObject({ refused: 'invalid' })
  }
  expect(f.requests).toEqual([])
  const parameters = { ...f.item }
  for (const extra of [
    { type: 'Double' }, { scope: 'Worksheet' }, { visible: false }, { name: 'Other' }, { isNullObject: true },
    { formula: '=Other!$C$4:$D$6' }, { formula: '=SUM(C4:D6)' }, { formula: "='O''Brien'!$C$4,$D$6" },
    { formula: "='[Other]O''Brien'!$C$4:$D$6" }, { formula: "='O''Brien'!C4:D6" }, { formula: "='O''Brien'!$E$4:$F$6" },
  ]) {
    Object.assign(f.item, parameters, extra)
    expect(isRefusal(await pane.readName('Revenue_Q1'))).toBe(true)
  }
  Object.assign(f.item, parameters)
  f.source.isNullObject = true
  expect(isRefusal(await pane.readName('Revenue_Q1'))).toBe(true)
  f.source.isNullObject = false
  f.source.worksheet.id = 'other'
  expect(isRefusal(await pane.readName('Revenue_Q1'))).toBe(true)
  expect(f.state.reads).toBe(0)
  f.state.supported = false
  const older = accepted(await openExcel(f.office, f.runtime))
  expect(await older.readName('Revenue_Q1')).toMatchObject({ refused: 'unsupported' })
})

test('H14 reads an explicitly named Excel rectangle from the built pane [cap:HOST-2217]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'named-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 600 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript', body: 'const f = (' + names.toString() + ')();window.Office=f.office;window.Excel=f.runtime;' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    await page.getByRole('button', { name: 'Read selection' }).waitFor()
    const named = page.getByRole('button', { name: 'Read named range' })
    expect(await named.count()).toBe(1)
    const field = page.getByLabel('Workbook name', { exact: true })
    await field.fill('Revenue_Q1')
    await named.click()
    await page.getByText(/Revenue_Q1.*C4:D6/).waitFor()
    await field.fill('=SUM(A1)')
    await named.click()
    await page.getByText(/valid workbook name/).waitFor()
    expect(await page.locator('#preview').innerText()).toBe('')
    expect(await page.getByRole('button', { name: 'Insert column chart' }).isDisabled()).toBe(true)
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
