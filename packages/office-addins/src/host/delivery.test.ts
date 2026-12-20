import { Lifetime } from '@office/draw/editor'
import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openExcel, openPowerPoint, type ExcelRuntime, type PowerPointRuntime } from '../public.ts'

function accepted<T>(answer: T | Refusal): T {
  if (isRefusal(answer)) throw new Error(answer.message)
  return answer
}

function approval(host: string) {
  const office = { onReady: async () => ({ host, platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const provider = { expires: 2, current: () => ({
    tenant: 'tenant', principal: 'editor', instance: 'file', selection: 'target', revision: 2, editor: true, now: 1, permitted: true, connected: true,
  }) }
  return { office, provider }
}

test('P03 withholds Excel source details if the activity observer withdraws at delivery [cap:XL05]', async () => {
  const { office, provider } = approval('Excel')
  const source = { schema: 1, revision: 1, instance: 'file', sheet: 'sheet', chart: 'chart', binding: 'source', key: 'Secret', values: ['Margin'] }
  const workbook = {
    getSelectedRange() { throw new Error('No range read required') },
    settings: { getItemOrNullObject: () => ({ isNullObject: false, value: JSON.stringify(source), load() {}, delete() {} }), add() {} },
    bindings: { getItemOrNullObject: () => ({
      isNullObject: false, type: 'Range', getRange() { throw new Error('No binding range required') }, load() {}, delete() {},
    }), add() {} },
  }
  const runtime: ExcelRuntime = { run: async (perform) => perform({ workbook, sync: async () => {} }) }
  const pane = accepted(await openExcel(office, runtime)), read = accepted(pane.approveBindings(provider, ['source']))
  const lifetime = new Lifetime()
  lifetime.follow(pane.agent.subscribe, () => {
    if (pane.agent.activity().at(-1)?.outcome === 'read') pane.agent.revokeAll()
  })
  const result = await read.invoke('excel.listBindings')
  lifetime.close()
  expect(result).toMatchObject({ refused: 'host_unavailable' })
  expect(JSON.stringify([result, pane.agent.activity()])).not.toMatch(/Secret|Margin/)
  expect(read.discover()).toEqual([])
})

test('P03 withholds the PowerPoint receipt after withdrawal without repeating the completed write [cap:XL06]', async () => {
  const { office, provider } = approval('PowerPoint')
  let writes = 0
  const shape = { id: '3', name: 'Secret', type: 'GeometricShape', load() {}, fill: { setImage() {} } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [{ id: '2', setSelectedShapes() { writes++ } }] }),
    getSelectedShapes: () => ({ load() {}, items: [shape] }),
  }
  const runtime: PowerPointRuntime = { run: async (perform) => perform({ presentation, sync: async () => {} }) }
  const pane = accepted(await openPowerPoint(office, runtime))
  const edit = accepted(pane.approveEdit(accepted(await pane.inspect()), provider, { operation: 'powerpoint.select', request: 'first' }))
  const lifetime = new Lifetime()
  lifetime.follow(pane.agent.subscribe, () => {
    if (pane.agent.activity().at(-1)?.outcome === 'edited') pane.agent.revokeAll()
  })
  const run = () => edit.invoke('powerpoint.select', 'first')
  const first = await run()
  lifetime.close()
  expect(first).toMatchObject({ refused: 'host_unavailable' })
  expect(await run()).toMatchObject({ refused: 'host_unavailable' })
  expect(writes).toBe(1)
  expect(pane.agent.activity().map((entry) => entry.outcome)).toEqual(['approved', 'edited', 'revoked'])
})
