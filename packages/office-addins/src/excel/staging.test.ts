import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('H09 keeps a staged image out of view when Excel loses the settings write [cap:HOST-2228]', async () => {
  const visible: string[] = []
  const shape = {
    name: 'Pending', id: '1', type: 'Image', isNullObject: false, visible: true, left: 0, top: 0, width: 0, height: 0,
    fill: { setSolidColor() {} }, set(properties: object) { Object.assign(this, properties) }, load() {}, delete() {},
  }
  let created = false
  const shapes = {
    addImage: () => { created = true; return shape },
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
  const workbook = {
    getSelectedRange: () => range, settings: {
      getItemOrNullObject: () => ({ isNullObject: true, load() {}, value: undefined, delete() {} }),
      add() { if (created) throw new Error('Disconnected') },
    },
  }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {
    if (created && shape.visible) visible.push(shape.name)
  } }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const pane = accepted(await openExcel(office, runtime))
  const request = { chart: 'growth', request: 'first', expected: 0, kind: 'bridge', anchor: 0, strategy: 'image', bounds: { left: 10, top: 20, width: 100, height: 200 } }
  const png = () => 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  expect(await pane.project(accepted(await pane.read()), request, png)).toMatchObject({ refused: 'locked' })
  expect(created).toBe(true)
  expect(visible).toEqual([])
})
