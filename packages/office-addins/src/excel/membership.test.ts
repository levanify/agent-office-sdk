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
  const fault = { reveal: false, swap: false, expose: true, broken: '', retire: '' }
  const groups = new Map<string, { readonly id: string; readonly type: string }[]>()
  let loads = 0
  function shape(type: string) {
    const id = 'shape' + String(++sequence)
    return {
      id, name: id, type, visible: true, left: 0, top: 0, width: 0, height: 0, isNullObject: false, load() {},
      fill: { setSolidColor() {} },
      get group() {
        if (!fault.expose || type !== 'Group') return undefined
        return { shapes: {
          load() { loads++ },
          get items() { return groups.get(id) ?? [] },
        } }
      },
      set(properties: object) {
        if (fault.reveal && 'visible' in properties && properties.visible === true) throw new Error('Lost reveal')
        if (fault.retire !== '' && 'visible' in properties && properties.visible === true) {
          groups.get(fault.retire)?.push({ id: 'foreign', type: 'GeometricShape' })
        }
        Object.assign(this, properties)
      },
      delete() { drawings.delete(id) },
    }
  }
  function add(type: string) {
    const item = shape(type)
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
      const group = add('Group')
      const members = ids.map((id) => ({ id, type: 'GeometricShape' }))
      if (fault.swap) members[0] = { id: 'foreign', type: 'GeometricShape' }
      if (fault.broken === 'member' && items[0] && members[0]) {
        Object.assign(items[0], { id: 42 })
        Object.assign(members[0], { id: 42 })
      }
      if (fault.broken === 'group') Object.assign(group, { id: 42 })
      groups.set(group.id, members)
      return group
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
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 100, strategy: 'group', bounds }
  function members(id: string) {
    const result = groups.get(id)
    if (!result) throw new Error('Missing group')
    return result
  }
  return { open, drawings, user, fault, request, image, members, saved, loads: () => loads }
}

test('H02 reopens a reordered shape group and refuses replaced or missing members before writing [cap:HOST-2215]', async () => {
  const f = worksheet(), pane = await f.open()
  const initial = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
  const members = f.members(initial.object)
  members.reverse()
  const reopened = await f.open()
  const fresh = accepted(await reopened.stored('growth'))
  const original = [...members]
  for (const changed of [
    [...original.slice(1), { id: 'foreign', type: 'GeometricShape' }],
    original.slice(1), [...original, { id: 'extra', type: 'GeometricShape' }],
    original.map((member) => ({ ...member, type: 'Image' })),
    original.map(() => ({ id: original[0]?.id ?? '', type: 'GeometricShape' })),
  ]) {
    members.splice(0, members.length, ...changed)
    expect(await reopened.stored('growth')).toMatchObject({ refused: 'changed_since' })
    const next = { ...f.request, request: 'second', expected: 1 }
    expect(await reopened.project(accepted(await reopened.read()), next, f.image)).toMatchObject({ refused: 'changed_since' })
    expect([...f.drawings.keys()]).toEqual([f.user.id, initial.object])
  }
  members.splice(0, members.length, ...original)
  expect(fresh).toMatchObject({ membership: 'verified', revision: 1 })
  expect(await reopened.stored('growth')).toEqual(initial)
  expect(f.loads()).toBeGreaterThan(0)
  f.fault.expose = false
  expect(await reopened.stored('growth')).toMatchObject({ refused: 'changed_since' })
})

test('H02 refuses a foreign group member during staging and distinguishes unverified older adapters [cap:HOST-2215]', async () => {
  const f = worksheet(), pane = await f.open()
  f.fault.swap = true
  expect(await pane.project(accepted(await pane.read()), f.request, f.image)).toMatchObject({ refused: 'locked' })
  expect([...f.drawings.values()].filter((item) => item.visible)).toEqual([f.user])
  const narrow = worksheet(), old = await narrow.open()
  narrow.fault.expose = false
  expect(await old.project(accepted(await old.read()), narrow.request, narrow.image)).toMatchObject({ membership: 'unverified' })
  narrow.fault.expose = true
  expect(await old.stored('growth')).toMatchObject({ refused: 'changed_since' })
})

test('H09 protects an edited staged group while recovering the prior drawing [cap:HOST-2215] [cap:HOST-2228]', async () => {
  const f = worksheet(), pane = await f.open()
  const first = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
  f.fault.reveal = true
  const next = { ...f.request, expected: 1, request: 'second' }
  expect(await pane.project(accepted(await pane.read()), next, f.image)).toMatchObject({ refused: 'locked' })
  const staged = [...f.drawings.values()].find((item) => !item.visible)
  if (!staged) throw new Error('No hidden chart')
  const children = f.members(staged.id)
  children.push({ id: 'foreign', type: 'GeometricShape' })
  const reopened = await f.open()
  expect(await reopened.restore('growth', 'second')).toMatchObject({ refused: 'changed_since' })
  expect(f.drawings.has(staged.id)).toBe(true)
  children.pop()
  expect(await reopened.restore('growth', 'second')).toEqual(first)
  expect([...f.drawings.keys()]).toEqual([f.user.id, first.object])
})

test('H02 rejects non-string IDs shared by the created and enumerated marks before revealing a group [cap:HOST-2215]', async () => {
  for (const broken of ['member', 'group']) {
    const f = worksheet(), pane = await f.open()
    f.fault.broken = broken
    expect(await pane.project(accepted(await pane.read()), f.request, f.image)).toMatchObject({ refused: 'locked' })
    expect([...f.drawings.values()].filter((item) => item.visible)).toEqual([f.user])
    expect([...f.saved.values()].join('')).not.toContain('"staged"')
    expect(await (await f.open()).stored('growth')).toMatchObject({ refused: 'deleted' })
  }
})

test('H09 retains a prior group changed by a user during reveal and resumes retirement after repair [cap:HOST-2215] [cap:HOST-2228]', async () => {
  const f = worksheet(), pane = await f.open()
  const first = accepted(await pane.project(accepted(await pane.read()), f.request, f.image))
  f.fault.retire = first.object
  const next = { ...f.request, expected: 1, request: 'second' }
  expect(await pane.project(accepted(await pane.read()), next, f.image)).toMatchObject({ refused: 'changed_since' })
  expect(f.drawings.get(first.object)?.visible).toBe(true)
  const reopened = await f.open()
  const latest = accepted(await reopened.stored('growth'))
  expect(latest).toMatchObject({ revision: 2, interrupted: true, membership: 'verified' })
  expect(await reopened.restore('growth', 'second')).toMatchObject({ refused: 'changed_since' })
  f.members(first.object).pop()
  expect(await reopened.restore('growth', 'second')).toMatchObject({ ...latest, interrupted: false })
  expect([...f.drawings.keys()]).toEqual([f.user.id, latest.object])
})
