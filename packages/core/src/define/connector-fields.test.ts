import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('D08 T13 validates points and complete native attachment references in object and content replies [cap:SL-22]', async () => {
  const point = { x: 20, y: 30 },
    start = { ...point, target: 'p_1/s_2', site: 0 },
    end = { x: 80, y: 50 }
  const connector = { start, end }
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Slide 1/Route' }
    const field = what === 'object' ? 'objects' : 'text'
    const fetch = async (values: Readonly<Record<string, unknown>>) => {
      const client = actionClient(async () => ({
        request: 'q_1',
        seen: 'q_1.2',
        generation: 'g1',
        revision: 1,
        id: request.id,
        type: 'deck',
        what,
        [field]: [{ id: 'p_1/s_1', place: request.place, kind: 'line', text: '', ...values }],
      }))
      return client.act('fetch', request)
    }
    expect(await fetch({})).toMatchObject({ revision: 1 })
    expect(await fetch({ connector })).toMatchObject({ [field]: [{ connector }] })
    const connectionSites = [{ index: 0, ...point }]
    expect(await fetch({ connectionSites })).toMatchObject({ [field]: [{ connectionSites }] })
    for (const bad of [
      null,
      {},
      { start },
      { start: { ...point, target: 'p_1/s_2' }, end },
      { start: { ...point, site: 0 }, end },
      { start: { ...start, site: -1 }, end },
      { start: { ...start, site: 1.2 }, end },
      { start, end: { x: '30', y: 40 } },
    ]) {
      expect(await fetch({ connector: bad })).toHaveProperty('refused', 'invalid')
    }
    for (const bad of [null, {}, [{ index: -1, ...point }], [{ index: '0', ...point }], [{ index: 0, x: 20 }]]) {
      expect(await fetch({ connectionSites: bad })).toHaveProperty('refused', 'invalid')
    }
  }
})
