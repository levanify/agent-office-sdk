import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

function worksheet() {
  const saved = new Map<string, string>()
  const rows: (string | number)[][] = [['Step', 'Price', 'Volume'], ['A', 30, -5], ['B', -15, 0]]
  const drawings = new Map<string, ReturnType<typeof shape>>()
  let sequence = 0
  const fault = { stop: false }
  function shape(type: string, children: readonly string[] = []) {
    const id = 'shape' + String(++sequence)
    return {
      id, name: id, type, children, left: 0, top: 0, width: 0, height: 0, isNullObject: false, load() {},
      fill: { setSolidColor() {} },
      set(properties: object) { Object.assign(this, properties) },
      delete() { drawings.delete(id) },
    }
  }
  function add(type: string, children?: readonly string[]) {
    const item = shape(type, children)
    drawings.set(item.id, item)
    return item
  }
  const user = add('Image')
  const shapes = {
    addImage(source: string) {
      if (!source.startsWith('iVBOR')) throw new Error('Expected PNG')
      return add('Image')
    },
    addGeometricShape: () => add('GeometricShape'),
    addGroup(items: readonly { readonly id: string }[]) {
      const ids = items.map((item) => item.id)
      for (const id of ids) drawings.delete(id)
      return add('Group', ids)
    },
    getItemOrNullObject(key: string) {
      return drawings.get(key) ?? [...drawings.values()].find((entry) => entry.name === key) ?? { ...shape('Image'), isNullObject: true }
    },
  }
  const range = {
    worksheet: { id: 'sales', name: 'Sales', shapes, load() {} },
    address: 'Sales!A1:C3', rowIndex: 0, columnIndex: 0, rowCount: 3, columnCount: 3, load() {},
    get values() { return rows }, get formulas() { return rows }, get text() { return rows.map((row) => row.map(String)) },
    get valueTypes() { return rows.map((row) => row.map((v) => typeof v === 'number' ? 'Double' : 'String')) },
    get numberFormat() { return rows.map((row) => row.map(() => 'General')) },
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const workbook = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !saved.has(key), value: saved.get(key), load() {}, delete() { saved.delete(key) } }),
      add(key: string, value: string) {
        if (fault.stop && drawings.size === 3) throw new Error('Lost connection after staging')
        saved.set(key, value)
      },
    },
  }
  const runtime: ExcelRuntime = { run: async (action) => action({ workbook, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (name: string) => name === 'ExcelApi' },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  const image = () => 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  const bounds = { left: 200, top: 100, width: 300, height: 150 }
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 100, strategy: 'image', bounds }
  return { open, rows, drawings, user, fault, request, image, saved }
}

test('H02 opens a stored signed bridge and restores its last complete image after interruption [cap:HOST-2216] [cap:HOST-2228] [cap:HOST-2239]', async () => {
  const f = worksheet(), pane = await f.open()
  expect(pane).toMatchObject({ projections: ['image', 'group'] })
  const first = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
  expect(first.plot.summary).toBe('100 → 110')
  expect(f.drawings.get(first.object)).toMatchObject(f.request.bounds)
  f.rows[2] = ['B', -10, 0]
  f.fault.stop = true
  const next = { ...f.request, request: 'second', expected: 1 }
  expect(await pane.project(accepted(await pane.read()), next, f.image)).toMatchObject({ refused: 'locked' })
  expect(f.drawings.has(first.object)).toBe(true)
  const reopened = await f.open()
  expect(await reopened.stored('growth')).toMatchObject({ revision: 1, plot: { summary: '100 → 110' }, interrupted: true })
  f.fault.stop = false
  expect(await reopened.restore('growth', 'second')).toMatchObject({ revision: 1, interrupted: false })
  const current = accepted(await reopened.read())
  const replaced = accepted(await reopened.project(current, next, f.image))
  expect(replaced.plot.summary).toBe('100 → 115')
  expect(await reopened.project(current, next, f.image)).toEqual(replaced)
  expect(f.drawings.has(first.object)).toBe(false)
  expect(f.drawings.get(f.user.id)).toBe(f.user)
})

test('H02 groups independent Mekko marks and preserves the model on reopen [cap:HOST-2215] [cap:HOST-2240]', async () => {
  const f = worksheet(), pane = await f.open()
  expect(pane).toMatchObject({ projections: ['image', 'group'] })
  f.rows.splice(0, 3, ['Label', 'Width', 'Value'], ['A', 2, 5], ['B', 3, 10])
  const request = { ...f.request, kind: 'units', strategy: 'group' }
  const result = accepted(await pane.project(accepted(await pane.read()), request, f.image))
  expect(f.drawings.get(result.object)).toMatchObject({ type: 'Group', children: [expect.any(String), expect.any(String)] })
  expect(f.drawings.get(f.user.id)).toBe(f.user)
  expect(await (await f.open()).stored('growth')).toMatchObject({ plot: { summary: 'Weighted mean 8' } })
  f.rows.splice(0, 3, ['Label', 'A', 'B'], ['X', 30, 10], ['Y', 10, 50])
  const updated = { ...request, request: 'percent', expected: 1, kind: 'percent' }
  accepted(await pane.project(accepted(await pane.read()), updated, f.image))
  const { plot } = accepted(await (await f.open()).stored('growth'))
  const areas = plot.marks.map((mark) => mark.height * mark.width)
  expect(areas[0]).toBeCloseTo(0.3)
  expect(areas[2]).toBeCloseTo(0.1)
})

test('H03 retains a milestone and task when the selection later changes [cap:HOST-2242]', async () => {
  const f = worksheet(), pane = await f.open()
  expect(pane).toMatchObject({ projections: ['image', 'group'] })
  f.rows.splice(0, 3, ['Task', 'Start', 'End'], ['Design', 45000, 45010], ['Launch', 45010, 45010])
  accepted(await pane.project(accepted(await pane.read()), { ...f.request, kind: 'gantt' }, f.image))
  f.rows.splice(0)
  const stored = accepted(await (await f.open()).stored('growth'))
  expect(stored.plot.marks).toMatchObject([{ label: 'Design', value: 10 }, { label: 'Launch', milestone: true }])
})
