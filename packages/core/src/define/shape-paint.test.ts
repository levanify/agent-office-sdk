import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('D08 T13 checks normalized stop fields and resolved line colours in shape replies [cap:SL-25]', async () => {
  const first = { at: 0, colour: '#2288CC', opacity: 0.9 }
  const fill = {
    kind: 'gradient',
    shape: 'line',
    angle: 90,
    stops: [first, { at: 1, colour: '#119922', opacity: 1 }],
    editable: true,
  }
  const line = { colour: '#223344', width: 2, dash: 'dashDot', opacity: 1 }
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Slide 1/Badge' }
    const field = what === 'object' ? 'objects' : 'text'
    const fetch = async (shapePaint: unknown) => {
      const client = actionClient(async () => ({
        request: 'q_1',
        seen: 'q_1.2',
        generation: 'g1',
        revision: 1,
        id: request.id,
        type: 'deck',
        what,
        [field]: [{ id: 'p_1/s_1', place: request.place, kind: 'shape', text: '', shapePaint }],
      }))
      return client.act('fetch', request)
    }
    expect(await fetch({ fill, line })).toMatchObject({ [field]: [{ shapePaint: { fill, line } }] })
    for (const invalid of [
      null,
      {},
      { fill: { ...fill, angle: '90' } },
      { fill: { ...fill, stops: [first, { ...first, at: 1.1 }] } },
      { fill: { ...fill, stops: [first, { ...first, opacity: -1 }] } },
      { fill, line: { ...line, width: -1 } },
      { fill, line: { ...line, colour: '#bad' } },
    ])
      expect(await fetch(invalid)).toHaveProperty('refused', 'invalid')
  }
})
