import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openPowerPoint, type PowerPointRuntime } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

const image = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='

function slides() {
  const entries = [{ id: 'AgentOffice.user' }], writes: string[] = []
  const state = { repair: 'normal', lookup: 'normal' }
  const shape = { id: '42', name: 'Internal', type: 'GeometricShape', load() {}, fill: { setImage() { writes.push('fill') } } }
  const bindings = {
    items: [...entries],
    load() { this.items = [...entries] },
    add(_shape: unknown, _type: string, id: string) {
      writes.push('add')
      if (state.repair !== 'missing') entries.push({ id })
      if (state.repair === 'duplicate') entries.push({ id })
    },
    getItem(id: string) {
      return { getShape() {
        if (state.lookup === 'duplicate') entries.push({ id })
        if (state.lookup === 'missing') entries.pop()
        return {
          ...shape, id: state.repair === 'redirect' ? '44' : shape.id,
          getParentSlide: () => ({ id: state.repair === 'foreign' ? '257' : '256', load() {} }),
        }
      } }
    },
  }
  const presentation = {
    bindings,
    getSelectedSlides: () => ({ items: [{ id: '256', setSelectedShapes() {} }], load() {} }),
    getSelectedShapes: () => ({ items: [shape], load() {} }),
  }
  const office = { onReady: async () => ({ host: 'PowerPoint', platform: 'Mac' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: () => true },
  } }
  const runtime: PowerPointRuntime = { run: async (fn) => fn({ presentation, sync: async () => {} }) }
  const provider = { expires: 10, current: () => ({
    tenant: 'org', principal: 'owner', selection: 'shape', instance: 'deck', revision: 1, now: 2, connected: true, permitted: true, editor: true,
  }) }
  return { open: async () => accepted(await openPowerPoint(office, runtime)), state, writes, entries, provider }
}

test('L07 confirms PowerPoint repair against a single binding on the reviewed slide before returning IDs [cap:POWERPOINT-REPAIR]', async () => {
  for (const event of ['missing', 'duplicate', 'foreign', 'redirect', 'normal']) {
    const f = slides(), pane = await f.open()
    f.state.repair = event
    const request = { operation: 'powerpoint.repair', request: 'one', binding: 'plot' }
    const grant = accepted(pane.approveEdit(accepted(await pane.inspect()), f.provider, request))
    const run = () => grant.invoke(request.operation, request.request)
    const result = await run()
    expect(await run()).toEqual(result)
    expect(f.writes).toEqual(['add'])
    expect(f.entries[0]).toEqual({ id: 'AgentOffice.user' })
    expect(JSON.stringify(result)).not.toContain('Internal')
    if (event === 'normal') {
      const expected = { slide: '256', shape: '42', binding: 'plot' }
      expect(result).toEqual(expected)
      expect(await (await f.open()).refresh(expected, image)).toEqual(expected)
      expect(f.writes).toEqual(['add', 'fill'])
    } else expect(result).toMatchObject({ refused: 'changed_since' })
  }
})

test('L07 blocks image fills after a PowerPoint binding disappears or duplicates during lookup [cap:POWERPOINT-REFRESH]', async () => {
  for (const event of ['duplicate', 'missing']) {
    const f = slides(), pane = await f.open()
    const link = accepted(await pane.bind(accepted(await pane.inspect()), 'plot'))
    f.state.lookup = event
    expect(await (await f.open()).refresh(link, image)).toMatchObject({ refused: 'changed_since' })
    expect(f.writes).toEqual(['add'])
    expect(f.entries[0]).toEqual({ id: 'AgentOffice.user' })
  }
})
