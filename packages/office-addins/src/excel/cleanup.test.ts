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
  const fault = { removal: 'normal', mode: 'readWrite' }
  function shape(type: string, children: readonly string[] = []) {
    const id = 'shape' + String(++sequence)
    return {
      id, name: id, type, children, visible: true, left: 0, top: 0, width: 0, height: 0, isNullObject: false, load() {},
      fill: { setSolidColor() {} },
      set(properties: object) { Object.assign(this, properties) },
      delete() {
        if (fault.removal === 'before') throw new Error('Delete failed')
        drawings.delete(id)
        if (fault.removal === 'after') throw new Error('Acknowledgement lost')
      },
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
        saved.set(key, value)
      },
    },
  }
  const runtime: ExcelRuntime = { run: async (action) => action({ workbook, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'Mac' }), context: {
    document: { get mode() { return fault.mode } }, requirements: { isSetSupported: (name: string) => name === 'ExcelApi' },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  const image = () => 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  const bounds = { left: 200, top: 100, width: 300, height: 150 }
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 100, strategy: 'image', bounds }
  return { open, rows, drawings, user, fault, request, image, saved }
}

test('H09 completes interrupted cleanup without losing the replacement or deleting another drawing [cap:HOST-2228]', async () => {
  for (const failure of ['before', 'after']) {
    const f = worksheet(), pane = await f.open()
    const first = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
    const request = { ...f.request, request: 'second', expected: 1 }
    f.rows[2] = ['B', -10, 0]
    f.fault.removal = failure
    expect(await pane.project(accepted(await pane.read()), request, f.image)).toMatchObject({ refused: 'locked' })
    f.fault.removal = 'normal'
    const next = await f.open()
    const latest = accepted(await next.stored('growth'))
    expect(latest).toMatchObject({ revision: 2, interrupted: true, plot: { summary: '100 → 115' } })
    expect(f.drawings.get(latest.object)?.visible).toBe(true)
    expect(await next.restore('growth', 'first')).toMatchObject({ refused: 'changed_since' })
    f.fault.mode = 'readOnly'
    expect(await next.restore('growth', 'second')).toMatchObject({ refused: 'not_allowed' })
    f.fault.mode = 'readWrite'
    const previous = f.drawings.get(first.object)
    expect(previous !== undefined).toBe(failure === 'before')
    if (previous) {
      previous.left += 30
      expect(await next.restore('growth', 'second')).toMatchObject({ refused: 'changed_since' })
      expect(f.drawings.get(first.object)).toBe(previous)
      previous.left -= 30
    }
    const recovered = accepted(await next.restore('growth', 'second'))
    expect(recovered).toEqual({ ...latest, interrupted: false })
    expect(await next.project(accepted(await next.read()), request, f.image)).toEqual(recovered)
    expect([...f.drawings.keys()]).toEqual([f.user.id, latest.object])
  }
})
