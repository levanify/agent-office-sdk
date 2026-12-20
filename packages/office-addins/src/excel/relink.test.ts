import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, type ExcelRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('S09 lists only approved bindings and relinks a duplicate without reusing the old target [cap:EXCEL-LISTBINDINGS] [cap:EXCEL-RELINK] [cap:HOST-2208] [cap:HOST-2226] [cap:HOST-2229]', async () => {
  const original = { schema: 1, revision: 1, instance: 'prior', sheet: 'tab', chart: 'old', binding: 'first', key: 'Key', values: ['Total'] }
  const settings = new Map([['AgentOffice.first', JSON.stringify(original)]])
  const ids = new Set(['AgentOffice.first'])
  const values = [['Key', 'Total'], ['Private', 12345]]
  const range = {
    address: 'Same!A1:B2', worksheet: { id: 'duplicate', name: 'Same', load() {} }, rowIndex: 0, columnIndex: 0,
    rowCount: 2, columnCount: 2, load() {}, getRow: () => ({ rowHidden: false, load() {} }), getColumn: () => ({ columnHidden: false, load() {} }),
    values, formulas: values, text: values.map((row) => row.map(String)),
    valueTypes: [['String', 'String'], ['String', 'Double']], numberFormat: values.map((row) => row.map(() => 'General')),
  }
  const workbook = {
    getSelectedRange: () => range,
    settings: {
      getItemOrNullObject: (key: string) => ({ isNullObject: !settings.has(key), value: settings.get(key), load() {}, delete() { settings.delete(key) } }),
      add(key: string, text: string) { settings.set(key, text) },
    },
    bindings: {
      getItemOrNullObject: (id: string) => ({ isNullObject: !ids.has(id), type: 'Range', getRange: () => range, load() {}, delete() { ids.delete(id) } }),
      add(_source: unknown, _type: string, id: string) { ids.add(id) },
    },
  }
  const current = { tenant: 'T', principal: 'editor', revision: 4, instance: 'next', selection: 'cells', now: 1, editor: true, connected: true, permitted: true }
  const provider = { expires: 10, current: () => current }
  const runtime: ExcelRuntime = { run: async (fn) => fn({ workbook, sync: async () => {} }) }
  const office = { onReady: async () => ({ host: 'Excel', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const open = async () => accepted(await openExcel(office, runtime))
  const pane = await open()
  expect(pane.editChoices).toContain('excel.relink')
  const grant = accepted(pane.approveBindings(provider, ['first', 'new']))
  expect(grant.discover()).toEqual(['excel.listBindings'])
  expect(await grant.invoke('excel.listBindings')).toEqual([])
  const preview = accepted(await pane.read())
  const action = { operation: 'excel.relink', request: 'relocate', original, target: { instance: 'next', chart: 'newchart', binding: 'new' } }
  const changed = accepted(pane.approveEdit(preview, provider, { ...action, original: { ...original, chart: 'wrong' } }))
  expect(await changed.invoke('excel.relink', 'relocate')).toMatchObject({ refused: 'changed_since' })
  const move = accepted(pane.approveEdit(preview, provider, action))
  const mapped = await move.invoke('excel.relink', 'relocate')
  expect(mapped).toEqual({ ...original, ...action.target, sheet: 'duplicate' })
  expect(settings.get('AgentOffice.first')).toBe(JSON.stringify(original))
  const reopened = await open()
  const list = accepted(reopened.approveBindings(provider, ['new', 'first']))
  expect(await list.invoke('excel.listBindings')).toEqual([mapped])
  expect(JSON.stringify(mapped)).not.toMatch(/Private|12345/)
  expect(reopened.approveBindings(provider, ['new', 'new'])).toMatchObject({ refused: 'invalid' })
  expect(reopened.approveBindings(provider, Array.from({ length: 101 }, (_, i) => String(i)))).toMatchObject({ refused: 'invalid' })
  current.instance = 'prior'
  expect(await list.invoke('excel.listBindings')).toMatchObject({ refused: 'host_unavailable' })
})
