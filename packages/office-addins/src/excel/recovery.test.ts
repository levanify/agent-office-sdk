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
  const fault = { reveal: 'normal' }
  function shape(type: string, children: readonly string[] = []) {
    const id = 'shape' + String(++sequence)
    return {
      id, name: id, type, children, visible: true, left: 0, top: 0, width: 0, height: 0, isNullObject: false, load() {},
      fill: { setSolidColor() {} },
      set(properties: object) {
        const showing = 'visible' in properties && properties.visible === true
        if (showing && fault.reveal === 'before') throw new Error('Interrupted before reveal')
        Object.assign(this, properties)
        if (showing && fault.reveal === 'after') throw new Error('Interrupted acknowledgement')
      },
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

test('H09 recovers the last visible projection after a lost reveal acknowledgement [cap:HOST-2228]', async () => {
  for (const failure of ['before', 'after']) {
    const f = worksheet(), pane = await f.open()
    const prior = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
    const request = { ...f.request, expected: 1, request: 'next' }
    f.rows[1] = ['A', 100, -10]
    f.fault.reveal = failure
    expect(await pane.project(accepted(await pane.read()), request, f.image)).toMatchObject({ refused: 'locked' })
    const reopened = await f.open()
    expect(await reopened.stored('growth')).toMatchObject({ revision: 1, object: prior.object, interrupted: true })
    const staged = [...f.drawings.values()].find((item) => item !== f.user && item.id !== prior.object)
    if (!staged) throw new Error('Expected a staged image')
    expect(staged.visible).toBe(failure === 'after')
    staged.left += 20
    expect(await reopened.restore('growth', 'next')).toMatchObject({ refused: 'changed_since' })
    expect(f.drawings.has(staged.id)).toBe(true)
    staged.left -= 20
    expect(await reopened.restore('growth', 'next')).toEqual(prior)
    expect(f.drawings.has(staged.id)).toBe(false)
    expect(f.drawings.get(prior.object)?.visible).toBe(true)
    f.fault.reveal = 'normal'
    const next = accepted(await reopened.project(accepted(await reopened.read()), request, f.image))
    expect(next.revision).toBe(2)
    expect([...f.drawings.keys()]).toEqual([f.user.id, next.object])
  }
})
