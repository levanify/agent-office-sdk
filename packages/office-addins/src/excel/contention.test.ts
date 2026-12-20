import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

const key = 'AgentOffice.Chart.growth'
const other = JSON.stringify({ version: 1, current: null, pending: 'coauthor' })
const png = () => 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='

function shared() {
  const settings = new Map<string, string>()
  const drawings = new Map<string, ReturnType<typeof image>>()
  const state = { mode: 'readWrite', reveal: 'normal', beforeDelete: false, dropWrite: false, replace: 'never' }
  let count = 0
  function image() {
    const id = String(++count)
    return {
      name: id, id, type: 'Image', isNullObject: false, visible: true, left: 0, top: 0, width: 0, height: 0,
      fill: { setSolidColor() {} }, delete() { drawings.delete(id) },
      load() {
        if (state.beforeDelete && !this.visible) settings.delete(key)
      },
      set(properties: object) {
        if ('visible' in properties && properties.visible === true) {
          if (state.reveal === 'interrupt') throw new Error('Interrupted reveal')
          if (state.reveal === 'replace') settings.set(key, other)
        }
        Object.assign(this, properties)
      },
    }
  }
  const shapes = {
    addImage() {
      const item = image()
      drawings.set(item.id, item)
      return item
    },
    addGroup: image, addGeometricShape: image,
    getItemOrNullObject: (id: string) => drawings.get(id) ?? { ...image(), isNullObject: true },
  }
  const values = [['Step', 'Change'], ['Sales', 1]]
  const range = {
    worksheet: { id: 'sheet', name: 'Sheet', shapes, load() {} }, address: 'Sheet!A1:B2',
    rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2, load() {},
    values, formulas: values, text: [['Step', 'Change'], ['Sales', '1']], valueTypes: [['String', 'String'], ['String', 'Integer']],
    numberFormat: [['General', 'General'], ['General', 'General']],
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const workbook = {
    getSelectedRange: () => range, settings: {
      getItemOrNullObject: (name: string) => ({
        isNullObject: !settings.has(name), value: settings.get(name), delete() {},
        load() { if (state.dropWrite) state.mode = 'readOnly' },
      }),
      add(name: string, text: string) {
        settings.set(name, text)
        if (state.replace === 'recovery') settings.set(name, other)
        const newest = drawings.get(String(count))
        if (!newest) return
        if (state.replace === 'staging' && !newest.visible || state.replace === 'completion' && newest.visible) settings.set(name, other)
      },
    },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { get mode() { return state.mode } }, requirements: { isSetSupported: () => true },
  } }
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 0, strategy: 'image', bounds: { left: 10, top: 20, width: 100, height: 200 } }
  return { open: async () => accepted(await openExcel(office, runtime)), request, settings, state, drawings }
}

test('H09 keeps a competing projection reservation and rechecks permission before the first settings write [cap:HOST-2228]', async () => {
  for (const event of ['competing', 'permission', 'unrelated']) {
    const f = shared(), pane = await f.open()
    const result = await pane.project(accepted(await pane.read()), f.request, () => {
      if (event === 'permission') f.state.dropWrite = true
      else f.settings.set(event === 'unrelated' ? key + '2' : key, other)
      return png()
    })
    if (event === 'unrelated') {
      expect(accepted(result).revision).toBe(1)
      expect(f.settings.get(key + '2')).toBe(other)
    } else {
      expect(result).toMatchObject({ refused: event === 'permission' ? 'not_allowed' : 'changed_since' })
      expect(f.drawings.size).toBe(0)
      expect(f.settings.get(key)).toBe(event === 'permission' ? undefined : other)
    }
  }
})

test('H09 preserves the old drawing and another settings change during reveal [cap:HOST-2228]', async () => {
  const f = shared(), a = await f.open(), b = await f.open()
  const first = accepted(await a.project(accepted(await a.read()), f.request, png))
  const next = { ...f.request, expected: 1, request: 'second' }
  f.state.reveal = 'replace'
  expect(await b.project(accepted(await b.read()), next, png)).toMatchObject({ refused: 'changed_since' })
  expect(f.settings.get(key)).toBe(other)
  expect(f.drawings.get(first.object)?.visible).toBe(true)
})

test('H09 keeps a staged drawing when its reservation disappears during recovery [cap:HOST-2228]', async () => {
  const f = shared(), pane = await f.open()
  const first = accepted(await pane.project(accepted(await pane.read()), f.request, png))
  const next = { ...f.request, expected: 1, request: 'second' }
  f.state.reveal = 'interrupt'
  expect(await pane.project(accepted(await pane.read()), next, png)).toMatchObject({ refused: 'locked' })
  f.state.beforeDelete = true
  const reopened = await f.open()
  expect(await reopened.restore('growth', 'second')).toMatchObject({ refused: 'locked' })
  expect(f.drawings.size).toBe(2)
  expect(f.drawings.get(first.object)?.visible).toBe(true)
  expect(f.settings.has(key)).toBe(false)
})

test('H09 keeps a candidate hidden when another pane takes the staging record [cap:HOST-2228]', async () => {
  const f = shared(), pane = await f.open()
  f.state.replace = 'staging'
  expect(await pane.project(accepted(await pane.read()), f.request, png)).toMatchObject({ refused: 'changed_since' })
  expect([...f.drawings.values()].map((shape) => shape.visible)).toEqual([false])
  expect(f.settings.get(key)).toBe(other)
})

test('H09 withholds a completion receipt when the saved journal was replaced [cap:HOST-2228]', async () => {
  const f = shared(), pane = await f.open()
  f.state.replace = 'completion'
  expect(await pane.project(accepted(await pane.read()), f.request, png)).toMatchObject({ refused: 'changed_since' })
  expect(f.settings.get(key)).toBe(other)
  expect(await (await f.open()).stored('growth')).toMatchObject({ refused: 'deleted' })
})

test('H09 withholds a recovery receipt if the final settings write no longer matches [cap:HOST-2228]', async () => {
  const f = shared(), pane = await f.open()
  const first = accepted(await pane.project(accepted(await pane.read()), f.request, png))
  f.state.reveal = 'interrupt'
  const next = { ...f.request, expected: 1, request: 'second' }
  expect(await pane.project(accepted(await pane.read()), next, png)).toMatchObject({ refused: 'locked' })
  f.state.replace = 'recovery'
  expect(await (await f.open()).restore('growth', 'second')).toMatchObject({ refused: 'changed_since' })
  expect(f.drawings.size).toBe(1)
  expect(f.drawings.get(first.object)?.visible).toBe(true)
  expect(f.settings.get(key)).toBe(other)
})
