import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('N05 T13 accepts a local fixed region only with its top left origin on both cell surfaces [cap:SH-41]', async () => {
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Sheet1!A1' }
    const fetch = async (fixedArray: unknown) => {
      const cell = { state: 'calculated', value: 2, fixedArray }
      const client = actionClient(async () => ({
        request: 'q_1',
        seen: 'q_1.2',
        generation: 'g1',
        revision: 1,
        id: request.id,
        type: 'spreadsheet',
        what,
        ...(what === 'object'
          ? { objects: [{ id: 'w_1/r_1/c_1', place: request.place, kind: 'cell', text: '#SPILL!', cell }] }
          : { range: request.place, cells: [[cell]] }),
      }))
      return client.act('fetch', request)
    }
    for (const fixedArray of [
      { origin: 'A1', range: 'A1' },
      { origin: 'A1', range: 'A1:XFD1048576' },
      { origin: 'Z9', range: 'Z9:AA10' },
    ]) {
      expect(await fetch(fixedArray)).toMatchObject(
        what === 'object' ? { objects: [{ cell: { fixedArray } }] } : { cells: [[{ fixedArray }]] },
      )
    }
    for (const bad of [
      null,
      8,
      {},
      { origin: 'A1' },
      { origin: 'A1', range: 'B1:C2' },
      { origin: 'AA2', range: 'AA2:Z3' },
      { origin: 'A2', range: 'A2:B1' },
      { origin: 'A1', range: 'A1:B1:C1' },
      { origin: 'A1', range: 'A1:XFE1' },
      { origin: 'A1', range: 'A1:A1048577' },
      { origin: 'Sheet1!C3', range: 'Sheet1!C3' },
      { origin: 'A1', range: 'A1', unknown: 1 },
    ])
      expect(await fetch(bad)).toHaveProperty('refused', 'invalid')
  }
})
