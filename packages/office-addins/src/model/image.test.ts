import { isRefusal, type Refusal } from '@office/core'
import { crc32, deflateSync } from 'node:zlib'
import { expect, test } from 'vitest'
import { openExcel, openPowerPoint, type ExcelRuntime, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function images() {
  const chunk = (name: string, data = Buffer.alloc(0)) => {
    const block = Buffer.alloc(12 + data.length)
    block.writeUInt32BE(data.length)
    block.write(name, 4, 'ascii')
    data.copy(block, 8)
    block.writeUInt32BE(crc32(block.subarray(4, -4)), block.length - 4)
    return block
  }
  const header = (size: number) => {
    const fields = Buffer.alloc(13)
    fields.writeUInt32BE(size)
    fields.writeUInt32BE(size, 4)
    fields[8] = 8
    fields[9] = 6
    return chunk('IHDR', fields)
  }
  const start = Buffer.from('89504e470d0a1a0a', 'hex'), head = header(1)
  const packed = deflateSync(Buffer.from([0, 20, 40, 80, 255]))
  const data = chunk('IDAT', packed), trailer = chunk('IEND')
  const damaged = Buffer.from(data)
  damaged[8] = 0
  const assemble = (...parts: readonly Uint8Array[]) => Buffer.concat([start, ...parts]).toString('base64')
  const valid = assemble(head, chunk('IDAT', packed.subarray(0, 3)), chunk('IDAT', packed.subarray(3)), trailer)
  return { valid, invalid: [
    assemble(head, data), assemble(head, damaged, trailer), assemble(head, trailer), assemble(head, chunk('IDAT'), trailer),
    assemble(head, head, data, trailer), assemble(header(0), data, trailer), assemble(header(20000), data, trailer),
    assemble(head, data, trailer, Buffer.from([1])), assemble(head, data.subarray(0, 10)), assemble(head, data, chunk('IEND', Buffer.from([0]))),
    assemble(head, data, chunk('tEXt', Buffer.from('key\0note')), data, trailer), valid.slice(0, -1), valid + 'A'.repeat(4000000),
  ] }
}

function office(host: string) {
  return { onReady: async () => ({ host, platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
}

test('L07 refuses incomplete or corrupt PNG fills before PowerPoint approval or mutation [cap:POWERPOINT-REFRESH]', async () => {
  const writes: string[] = []
  const shape = { id: '42', type: 'GeometricShape', name: 'Image', load() {}, fill: { setImage(bytes: string) { writes.push(bytes) } } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '256', setSelectedShapes() {} }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
    bindings: { items: [{ id: 'AgentOffice.revenue' }], load() {}, getItem: () => ({ getShape: () => shape }), add() {} },
  }
  const runtime: PowerPointRuntime = { run: async (action) => action({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(office('PowerPoint'), runtime))
  const snapshot = accepted(await pane.inspect()), link = { slide: '256', shape: '42', binding: 'revenue' }
  const provider = { expires: 3, current: () => ({ tenant: 'T', principal: 'owner', instance: 'deck', selection: 'shape', revision: 2, editor: true, now: 1, permitted: true, connected: true }) }
  const { valid, invalid } = images()
  for (const image of invalid) {
    expect(await pane.refresh(link, image)).toMatchObject({ refused: 'invalid' })
    expect(pane.approveEdit(snapshot, provider, { operation: 'powerpoint.refresh', request: 'one', binding: 'revenue', image })).toMatchObject({ refused: 'invalid' })
  }
  expect(writes).toEqual([])
  expect(await pane.refresh(link, valid)).toEqual(link)
  expect(writes).toEqual([valid])
})

test('H09 refuses incomplete or corrupt images before Excel settings or staging [cap:HOST-2216]', async () => {
  const writes: string[] = []
  const shape = {
    name: 'New', id: '1', type: 'Image', isNullObject: false, visible: true, left: 0, top: 0, width: 0, height: 0,
    fill: { setSolidColor() {} }, set(properties: object) { Object.assign(this, properties) }, load() {}, delete() {},
  }
  const shapes = {
    addImage: (bytes: string) => { writes.push(bytes); return shape },
    addGroup: () => shape, addGeometricShape: () => shape, getItemOrNullObject: () => shape,
  }
  const values = [['Step', 'Change'], ['Sales', 1]]
  const range = {
    worksheet: { id: 'sheet', name: 'Sheet', shapes, load() {} }, address: 'Sheet!A1:B2',
    rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2, load() {},
    values, formulas: values, text: [['Step', 'Change'], ['Sales', '1']], valueTypes: [['String', 'String'], ['String', 'Integer']],
    numberFormat: [['General', 'General'], ['General', 'General']],
    getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
  }
  const settings = new Map<string, string>()
  const workbook = {
    getSelectedRange: () => range, settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !settings.has(key), load() {}, value: settings.get(key), delete() { settings.delete(key) } }),
      add(key: string, text: string) { writes.push('settings'); settings.set(key, text) },
    },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {} }) }
  const pane = accepted(await openExcel(office('Excel'), runtime)), snapshot = accepted(await pane.read())
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 0, strategy: 'image', bounds: { left: 10, top: 20, width: 100, height: 200 } }
  const { valid, invalid } = images()
  for (const image of invalid) expect(await pane.project(snapshot, request, () => image)).toMatchObject({ refused: 'invalid' })
  expect(writes).toEqual([])
  expect(accepted(await pane.project(snapshot, request, () => valid)).object).toBe('1')
  expect(writes.filter((item) => item !== 'settings')).toEqual([valid])
  const reopened = accepted(await openExcel(office('Excel'), runtime))
  expect(await reopened.stored('growth')).toMatchObject({ object: '1', revision: 1, interrupted: false })
})
