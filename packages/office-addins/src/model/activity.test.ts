import { isRefusal, type Refusal } from '@office/core'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import { openExcel, openPowerPoint, type ExcelRuntime, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function office(host: string) {
  return { onReady: async () => ({ host, platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
}

function workbook() {
  const source = { schema: 1, revision: 1, instance: 'book', sheet: 'tab', chart: 'chart', binding: 'source', key: 'Key', values: ['Amount'] }
  const rows = [['Key', 'Amount'], ['Private', 47]]
  const host = { removed: 0, writes: 0, delay: async () => {} }
  const range = {
    worksheet: { name: 'Sheet', id: 'tab', load() {}, charts: { add(chartType: string) { host.writes++; return { chartType, name: 'Private', load() {} } } } },
    address: 'Sheet!A1:B2', rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2, load() {},
    values: rows, formulas: rows, text: rows.map((row) => row.map(String)), numberFormat: rows.map(() => ['General', 'General']),
    valueTypes: [['String', 'String'], ['String', 'Double']],
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const book = {
    getSelectedRange: () => range,
    settings: { getItemOrNullObject: () => ({ isNullObject: false, value: JSON.stringify(source), load() {}, delete() {} }), add() {} },
    bindings: { getItemOrNullObject: () => ({
      isNullObject: false, type: 'Range', getRange: () => range, load() {}, delete() {},
      onDataChanged: { add: () => ({ context: {}, remove() { host.removed++ } }) },
    }), add() {} },
  }
  const runtime: ExcelRuntime = {
    run: async (perform) => perform({
      workbook: book, sync: host.delay, runtime: { enableEvents: true, load() {} },
      application: { calculationMode: 'Automatic', calculationState: 'Done', load() {} },
    }),
    resume: async (_, release) => release({ sync: async () => {} }),
  }
  return { runtime, source, host }
}

function provider() {
  const current = { tenant: 'tenant', principal: 'owner', revision: 1, instance: 'book', selection: 'source', now: 1, editor: true, connected: true, permitted: true }
  return { current: () => current, expires: 10 }
}

test('P03 revokes all Excel pane approvals including a pending write, review and connected watch [cap:XL05]', async () => {
  const { runtime, source, host } = workbook()
  const pane = accepted(await openExcel(office('Excel'), runtime)), other = accepted(await openExcel(office('Excel'), runtime))
  expect(pane.agent).toBeDefined()
  const session = pane.agent, access = provider()
  expect(session.activity()).toEqual([])
  const read = accepted(pane.approveBindings(access, ['source']))
  const unaffected = accepted(other.approveBindings(access, ['source']))
  const grant = accepted(pane.approveReconcile(access, source))
  const closed = Promise.withResolvers<void>()
  await grant.watch({ until: () => () => closed.resolve() }, () => {})
  const review = accepted(await pane.reviewGroup({ ...access, allows: () => true, commit: async () => { throw new Error('Unexpected commit') } }, {
    operation: 'excel.revert', request: 'undo', previous: 'prior', revision: 3, tenant: 'tenant', group: 'group', deck: 'deck', source,
    targets: [{ slide: 'slide', object: 'shape', kind: 'chart' }],
  }))
  const expected = { instance: 'book', sheet: 'tab', id: 'source', name: 'Private', kind: 'Line', title: 'Private' }
  const chart = accepted(pane.approveChart({ ...access, inspect: () => undefined }, { operation: 'excel.adoptChart', request: 'adopt', expected }))
  const snapshot = accepted(await pane.read())
  const create = accepted(pane.approveEdit(snapshot, access, { operation: 'excel.insertChart', request: 'insert', type: 'Line' }))
  const wait = Promise.withResolvers<void>()
  host.delay = () => wait.promise
  const incoming = read.invoke('excel.listBindings'), pending = create.invoke('excel.insertChart', 'insert')
  session.revokeAll()
  wait.resolve()
  expect(await incoming).toMatchObject({ refused: 'host_unavailable' })
  expect(await pending).toMatchObject({ refused: 'host_unavailable' })
  expect(isRefusal(review.approve())).toBe(true)
  expect([read, chart, grant, create].flatMap((item) => item.discover())).toEqual([])
  await closed.promise
  await grant.close()
  expect(host.removed).toBe(1)
  expect(host.writes).toBe(0)
  expect(unaffected.discover()).toEqual(['excel.listBindings'])
  expect(session.activity().at(-1)).toEqual({ operation: 'session', outcome: 'revoked' })
  expect(JSON.stringify(session.activity())).not.toMatch(/Private|tenant|owner|source|Amount|47/)
  expect(accepted(pane.approveBindings(access, ['source'])).discover()).toEqual(['excel.listBindings'])
  expect(read.discover()).toEqual([])
})

test('P04 reports one PowerPoint edit per request and keeps the last hundred safe outcomes [cap:XL06]', async () => {
  const shape = { id: '1', name: 'Secret', type: 'GeometricShape', load() {}, fill: { setImage() {} } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '2', setSelectedShapes() {} }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
  }
  const runtime: PowerPointRuntime = { run: async (perform) => perform({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(office('PowerPoint'), runtime))
  expect(pane.agent).toBeDefined()
  const access = provider(), snapshot = accepted(await pane.inspect())
  const edit = accepted(pane.approveEdit(snapshot, access, { operation: 'powerpoint.select', request: 'confidential' }))
  const run = () => edit.invoke('powerpoint.select', 'confidential')
  const [first, second] = await Promise.all([run(), run()])
  expect(accepted(first)).toEqual(second)
  const log = pane.agent.activity()
  expect(log).toEqual([{ operation: 'powerpoint.select', outcome: 'approved' }, { operation: 'powerpoint.select', outcome: 'edited' }])
  expect(Object.isFrozen(log[0])).toBe(true)
  const read = accepted(pane.approveRead(snapshot, access))
  await read.invoke('never-log-this')
  for (let i = 0; i < 103; i++) accepted(await read.invoke('powerpoint.inspect'))
  const activity = pane.agent.activity()
  expect(activity).toHaveLength(100)
  expect(activity.at(-1)).toEqual({ operation: 'powerpoint.inspect', outcome: 'read' })
  expect(log).toHaveLength(2)
  expect(JSON.stringify(activity)).not.toMatch(/Secret|owner|confidential|never-log-this/)
  pane.agent.revokeAll()
  expect(edit.status()).toBe('closed')
  expect(read.discover()).toEqual([])
})

test('P03 shows a local agent activity panel in both built panes and clears it on page closure [cap:XL05] [cap:XL06]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'agent-activity-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    for (const host of ['Excel', 'PowerPoint']) {
      const page = await browser.newPage()
      await page.route('**/*', async (route) => {
        const url = route.request().url()
        if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript',
          body: 'window.Office=(' + office.toString() + ')(' + JSON.stringify(host) + ');window.' + host + '={run:async()=>{throw new Error("No reads")}};' })
        if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
        return route.abort()
      })
      await page.goto('https://localhost:4630/index.html')
      await page.getByText(new RegExp(host + ' · PC')).waitFor()
      const activity = page.getByText('Agent activity', { exact: true })
      expect(await activity.count()).toBe(1)
      await activity.click()
      expect(await page.getByRole('button', { name: 'Revoke approvals' }).isDisabled()).toBe(true)
      expect(await page.locator('body').innerText()).toContain('No agent activity in this pane.')
      await page.evaluate(() => window.dispatchEvent(new Event('pagehide')))
      expect(await activity.count()).toBe(0)
      await page.close()
    }
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
