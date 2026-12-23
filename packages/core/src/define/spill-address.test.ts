import { expect, it } from 'vitest'
import { actionClient } from '../public.ts'

it('N12 T13 accepts one local spill obstruction and rejects malformed and out of sheet addresses [cap:SH-38]', async () => {
  for (const what of ['object', 'content'] as const) {
    const request = { id: 'f_1', what, place: 'Sheet1!A1' }
    const fetch = async (spillBlocker: unknown) => {
      const cell = { state: 'calculated', formula: '=SEQUENCE(3)', error: '#SPILL!', spillBlocker }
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
    for (const spillBlocker of ['A2', 'AA9999', 'XFD1048576']) {
      expect(await fetch(spillBlocker)).toMatchObject(
        what === 'object' ? { objects: [{ cell: { spillBlocker } }] } : { cells: [[{ spillBlocker }]] },
      )
    }
    for (const bad of [null, 8, '', 'Z0', 'A-1', 'AA00', 'A1:B2', 'Sheet1!C3', 'XFE1', 'YAA1', 'B1048577'])
      expect(await fetch(bad)).toHaveProperty('refused', 'invalid')
  }
})
