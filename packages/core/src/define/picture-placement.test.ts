import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('D10 T13 validates picture placement in object and content replies without requiring a picture on ordinary text [cap:SL-19]', async () => {
  const frame = { x: 70, y: 30, width: 50, height: 20, rotation: 90, flipH: true, flipV: false }
  const crop = { left: -0.1, right: 0.25, top: 0.2, bottom: 0 }
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Slide 1/Photo' }
    const field = what === 'object' ? 'objects' : 'text'
    const fetch = async (picture: unknown) => {
      const entry = {
        id: 'p_1/s_1',
        place: request.place,
        kind: 'picture',
        text: 'New',
        ...(picture === undefined ? {} : { picture }),
      }
      const client = actionClient(async () => ({
        request: 'q_1',
        seen: 'q_1.2',
        generation: 'g1',
        revision: 1,
        id: request.id,
        type: 'deck',
        what,
        [field]: [entry],
      }))
      return client.act('fetch', request)
    }
    expect(await fetch(undefined)).toMatchObject({ revision: 1 })
    expect(await fetch({ crop, frame })).toMatchObject({ [field]: [{ picture: { crop, frame } }] })
    for (const invalid of [
      null,
      {},
      { frame },
      { crop },
      { frame, crop: { ...crop, left: '0.1' } },
      { frame, crop: { ...crop, top: null } },
      { crop, frame: { ...frame, width: -1 } },
      { crop, frame: { ...frame, height: '30' } },
      { crop, frame: { ...frame, flipV: 0 } },
      { crop, frame: { ...frame, rotation: null } },
    ]) {
      expect(await fetch(invalid)).toHaveProperty('refused', 'invalid')
    }
  }
})
