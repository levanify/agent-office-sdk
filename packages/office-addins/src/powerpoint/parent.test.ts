import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openPowerPoint, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

async function deck() {
  const link = { slide: '256', shape: '7', binding: 'sales' }
  const image = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  const state = { active: '256', selected: '7', parent: '257', available: true, moved: false, lookups: 0 }
  const writes: string[] = []
  const item = { id: 'AgentOffice.sales' }
  const selected = { id: '7', name: 'Plot', type: 'GeometricShape', load() {}, fill: { setImage() { throw new Error('Wrong object') } } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, get items() { return [{ id: state.active, setSelectedShapes() {} }] } }),
    getSelectedShapes: () => ({ load() {}, get items() { return [{ ...selected, id: state.selected }] } }),
    bindings: {
      items: [item], load() {}, add() {},
      getItem: () => ({ getShape() {
        state.lookups++
        const bound = { ...selected, fill: { setImage() { writes.push(state.parent) } } }
        return state.available ? { ...bound, getParentSlide: () => ({ id: state.parent, load() {} }) } : bound
      } }),
    },
  }
  const runtime: PowerPointRuntime = { run: async (perform) => perform({ presentation, sync: async () => {
    if (state.moved && state.lookups > 0) state.active = '257'
  } }) }
  const office = { onReady: async () => ({ host: 'PowerPoint', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const pane = accepted(await openPowerPoint(office, runtime))
  const provider = { expires: 3, current: () => ({ tenant: 'T', principal: 'editor', instance: 'file', selection: 'target', revision: 1, now: 1, editor: true, permitted: true, connected: true }) }
  const action = { operation: 'powerpoint.refresh', request: 'first', binding: link.binding, image }
  return { state, writes, pane, provider, action, duplicate: () => presentation.bindings.items.push(item), refresh: () => pane.refresh(link, image) }
}

test('L07 refuses a PowerPoint binding with the same shape ID on a different slide [cap:POWERPOINT-REFRESH]', async () => {
  const f = await deck()
  const snapshot = accepted(await f.pane.inspect()), grant = accepted(f.pane.approveEdit(snapshot, f.provider, f.action))
  expect(await grant.invoke(f.action.operation, f.action.request)).toMatchObject({ refused: 'changed_since' })
  expect(f.writes).toEqual([])
  f.state.parent = '256'
  f.state.available = false
  expect(await f.refresh()).toMatchObject({ refused: 'unsupported' })
  f.state.available = true
  expect(await f.refresh()).toEqual({ slide: '256', shape: '7', binding: 'sales' })
  f.duplicate()
  expect(await f.refresh()).toMatchObject({ refused: 'changed_since' })
  expect(f.writes).toEqual(['256'])
})

test('L07 rechecks the active PowerPoint slide during binding lookup before any fill [cap:POWERPOINT-REFRESH]', async () => {
  const f = await deck()
  f.state.parent = '256'
  f.state.moved = true
  expect(await f.refresh()).toMatchObject({ refused: 'changed_since' })
  expect(f.state.active).toBe('257')
  expect(f.writes).toEqual([])
})
