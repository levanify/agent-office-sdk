import { isRefusal, type Refusal } from '@office/core'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { chromium } from 'playwright-core'
import { build } from 'vite'
import { expect, test } from 'vitest'
import { openPowerPoint, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function presentationHost() {
  const state = { id: '42', kind: 'GeometricShape', delay: async () => {}, writes: 0 }
  const document = { mode: 'readWrite' }
  const office = { onReady: async () => ({ host: 'PowerPoint', platform: 'PC' }), context: {
    document, requirements: { isSetSupported: () => true },
  } }
  const runtime: PowerPointRuntime = { run: async (perform) => {
    const shape = { id: state.id, type: state.kind, name: 'Plot ' + state.id, load() {}, fill: { setImage() { state.writes++ } } }
    const presentation = {
      getSelectedSlides: () => ({ load() {}, items: [{ id: '256', setSelectedShapes() { state.writes++ } }] }),
      getSelectedShapes: () => ({ load() {}, items: [shape] }),
      bindings: { items: [], load() {}, getItem: () => ({ getShape: () => shape }), add() { state.writes++ } },
    }
    return perform({ presentation, sync: state.delay })
  } }
  return { office, runtime, state, document }
}

const provider = () => ({ expires: 2, current: () => ({ tenant: 'T', principal: 'owner', instance: 'file', selection: 'shape', revision: 2, editor: true, now: 1, permitted: true, connected: true }) })

test('D12 discards PowerPoint inspections that finish after a later request [cap:POWERPOINT-INSPECT]', async () => {
  const { office, runtime, state } = presentationHost()
  const pane = accepted(await openPowerPoint(office, runtime)), other = accepted(await openPowerPoint(office, runtime))
  const alternative = accepted(await other.inspect())
  const wait = Promise.withResolvers<void>()
  state.delay = () => wait.promise
  const first = pane.inspect()
  state.delay = async () => {}
  state.id = '44'
  const latest = accepted(await pane.inspect())
  wait.resolve()
  expect(await first).toMatchObject({ refused: 'changed_since' })
  expect(accepted(pane.approveRead(latest, provider())).discover()).toEqual(['powerpoint.inspect'])
  expect(accepted(other.approveRead(alternative, provider())).discover()).toEqual(['powerpoint.inspect'])
  const delayed = Promise.withResolvers<void>()
  state.delay = () => delayed.promise
  const older = pane.inspect()
  state.delay = async () => { throw new Error('Unavailable') }
  expect(await pane.inspect()).toMatchObject({ refused: 'locked' })
  delayed.resolve()
  expect(await older).toMatchObject({ refused: 'changed_since' })
  expect(pane.approveRead(latest, provider())).toMatchObject({ refused: 'changed_since' })
})

test('D12 retires a previous PowerPoint review during a pending read and binding repair [cap:POWERPOINT-INSPECT]', async () => {
  const { office, runtime, state } = presentationHost()
  const pane = accepted(await openPowerPoint(office, runtime)), snapshot = accepted(await pane.inspect())
  const read = accepted(pane.approveRead(snapshot, provider()))
  const request = { operation: 'powerpoint.repair', request: 'one', binding: 'chart' }
  const edit = accepted(pane.approveEdit(snapshot, provider(), request))
  const wait = Promise.withResolvers<void>()
  state.delay = () => wait.promise
  const result = read.invoke('powerpoint.inspect'), binding = edit.invoke(request.operation, request.request)
  const next = pane.inspect()
  const during = pane.approveRead(snapshot, provider())
  const attempted = pane.approveEdit(snapshot, provider(), request)
  wait.resolve()
  const [view, write, fresh] = await Promise.all([result, binding, next])
  expect(during).toMatchObject({ refused: 'changed_since' })
  expect(isRefusal(attempted)).toBe(true)
  expect(isRefusal(view)).toBe(true)
  expect(isRefusal(write)).toBe(true)
  expect(state.writes).toBe(0)
  expect(read.discover()).toEqual([])
  expect(accepted(pane.approveRead(accepted(fresh), provider())).discover()).toEqual(['powerpoint.inspect'])
})

test('D12 clears the PowerPoint pane while inspecting and only offers edits on one editable shape [cap:POWERPOINT-INSPECT]', async () => {
  const outDir = await mkdtemp(join(tmpdir(), 'inspection-'))
  const browser = await chromium.launch({ channel: 'chrome' })
  try {
    await build({ root: join(import.meta.dirname, '../..'), logLevel: 'error', build: { outDir, emptyOutDir: true } })
    const page = await browser.newPage({ viewport: { width: 320, height: 640 } })
    await page.route('**/*', async (route) => {
      const url = route.request().url()
      if (url === 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js') return route.fulfill({ contentType: 'application/javascript',
        body: 'const f = (' + presentationHost.toString() + ')();window.Office=f.office;window.PowerPoint=f.runtime;' +
          'window.addEventListener("delay",()=>{f.state.delay=()=>new Promise(resolve=>window.addEventListener("resume",resolve,{once:true}))});' +
          'window.addEventListener("readonly",()=>{f.state.delay=async()=>{};f.document.mode="readOnly";f.state.kind="GeometricShape"});' +
          'window.addEventListener("line",()=>{f.state.kind="Line"});window.addEventListener("fail",()=>{f.state.delay=async()=>{throw new Error("Unavailable")}});' })
      if (url.startsWith('https://localhost:4630/')) return route.fulfill({ path: join(outDir, new URL(url).pathname) })
      return route.abort()
    })
    await page.goto('https://localhost:4630/index.html')
    const inspect = page.getByRole('button', { name: 'Inspect selection' })
    const bind = page.getByRole('button', { name: 'Bind inspected shape' })
    const refresh = page.getByRole('button', { name: 'Replace image fill' })
    const change = async (event: string) => page.evaluate((name) => window.dispatchEvent(new Event(name)), event)
    const status = page.getByRole('status')
    expect(await bind.isDisabled()).toBe(true)
    await inspect.click()
    await page.getByText(/Plot 42/).waitFor()
    expect(await refresh.isEnabled()).toBe(true)
    await change('line')
    await change('delay')
    await inspect.click()
    expect(await status.innerText()).not.toContain('Plot 42')
    expect(await bind.isDisabled()).toBe(true)
    expect(await refresh.isDisabled()).toBe(true)
    await change('resume')
    await page.getByText(/Plot 42.*Line/).waitFor()
    expect(await bind.isDisabled()).toBe(true)
    await change('readonly')
    await inspect.click()
    await page.getByText(/Plot 42.*GeometricShape/).waitFor()
    expect(await refresh.isDisabled()).toBe(true)
    await change('fail')
    await inspect.click()
    await page.getByText(/Check the presentation/).waitFor()
    expect(await bind.isDisabled()).toBe(true)
  } finally {
    await browser.close()
    await rm(outDir, { recursive: true, force: true })
  }
})
