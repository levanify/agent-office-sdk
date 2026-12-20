import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { openPowerPoint, type PowerPointRuntime } from '../public.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

function slides() {
  const images: string[] = []
  const shape = { id: '42', name: 'Sales', type: 'GeometricShape', fill: { setImage(data: string) { images.push(data) } }, load() {} }
  const links = new Map<string, typeof shape>()
  const selected = [shape]
  const slide = { id: '256', setSelectedShapes(ids: readonly string[]) {
    if (ids.some((id) => id !== shape.id)) throw new Error('Shape missing')
    selected.splice(0, selected.length, shape)
  } }
  const presentation = {
    getSelectedSlides: () => ({ load() {}, items: [slide] }),
    getSelectedShapes: () => ({ load() {}, items: selected }),
    bindings: {
      load() {},
      get items() { return [...links].map(([id]) => ({ id })) },
      getItem(id: string) { return { getShape() {
        const found = links.get(id)
        if (!found) throw new Error('Missing shape')
        return found
      } } },
      add(target: typeof shape, kind: string, id: string) {
        if (kind !== 'Shape') throw new Error('Wrong binding type')
        links.set(id, target)
      },
    },
  }
  const office = { onReady: async () => ({ host: 'PowerPoint', platform: 'PC' }), context: {
    document: { mode: 'readWrite' }, requirements: { isSetSupported: (set: string, v: string) => set === 'PowerPointApi' && ['1.5', '1.8'].includes(v) },
  } }
  const runtime: PowerPointRuntime = { run: async (fn) => fn({ presentation, sync: async () => {} }) }
  return { connect: async () => accepted(await openPowerPoint(office, runtime)), office, images, shape, slide, links, selected }
}

test('D12 restores the selected shape only on the same slide [cap:XL06]', async () => {
  const f = slides(), pane = await f.connect()
  const snapshot = accepted(await pane.inspect())
  expect(snapshot).toEqual({ slide: '256', shapes: [{ id: '42', name: 'Sales', type: 'GeometricShape' }] })
  f.selected.pop()
  expect(await pane.select(snapshot)).toEqual(snapshot)
  f.slide.id = '257'
  f.selected.pop()
  expect(await pane.select(snapshot)).toMatchObject({ refused: 'changed_since' })
  expect(f.selected).toHaveLength(0)
})

test('L07 refreshes only the approved bound image after reopening PowerPoint [cap:XL06]', async () => {
  const f = slides(), pane = await f.connect()
  const image = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII='
  const selection = accepted(await pane.inspect())
  const binding = accepted(await pane.bind(selection, 'sales'))
  expect(await pane.bind(selection, 'sales')).toMatchObject({ refused: 'changed_since' })
  const reopened = await f.connect()
  expect(await reopened.refresh(binding, image)).toEqual(binding)
  f.office.context.document.mode = 'readOnly'
  expect(await reopened.refresh(binding, image)).toMatchObject({ refused: 'not_allowed' })
  f.office.context.document.mode = 'readWrite'
  f.shape.id = '43'
  expect(await reopened.refresh(binding, image)).toMatchObject({ refused: 'changed_since' })
  f.links.clear()
  expect(await reopened.refresh(binding, image)).toMatchObject({ refused: 'deleted' })
  expect(f.images).toEqual([image])
})

test('L07 keeps inspection available when PowerPoint lacks bindings [cap:XL06]', async () => {
  const f = slides()
  f.office.context.requirements.isSetSupported = (_, v) => v === '1.5'
  const pane = await f.connect(), selection = accepted(await pane.inspect())
  expect(await pane.bind(selection, 'sales')).toMatchObject({ refused: 'unsupported' })
  expect(f.links.size).toBe(0)
})
