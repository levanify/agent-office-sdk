import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('D08 T13 rejects malformed group frames, member addresses and stacking depth in shape replies [cap:SL-23] [cap:SL-24]', async () => {
  const frame = { x: 10, y: 30, width: 110, height: 20, rotation: 0, flipH: false, flipV: false }
  const group = { frame, depth: 1, groups: ['p_1/s_2'], members: ['p_1/s_3', 'p_1/s_4'] }
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Slide 1/Group 4' }
    const field = what === 'object' ? 'objects' : 'text'
    const fetch = async (shapePlacement: unknown) => {
      const client = actionClient(async () => ({
        request: 'q_1',
        seen: 'q_1.2',
        generation: 'g1',
        revision: 1,
        id: request.id,
        type: 'deck',
        what,
        [field]: [{ id: 'p_1/s_1', place: request.place, kind: 'group', text: '', shapePlacement }],
      }))
      return client.act('fetch', request)
    }
    expect(await fetch(group)).toMatchObject({ [field]: [{ shapePlacement: group }] })
    for (const invalid of [
      null,
      {},
      { ...group, frame: { ...frame, width: -1 } },
      { ...group, frame: { ...frame, flipH: 0 } },
      { ...group, depth: -1 },
      { ...group, depth: 1.5 },
      { ...group, groups: 42 },
      { ...group, groups: [''] },
      { ...group, members: [false] },
    ])
      expect(await fetch(invalid)).toHaveProperty('refused', 'invalid')
  }
})
