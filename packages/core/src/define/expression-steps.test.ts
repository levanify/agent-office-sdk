import { Result } from 'effect'
import { expect, it } from 'vitest'
import { readAs } from './read-as.ts'
import { actions } from '../public.ts'
it('N05 T16 accepts only bounded operator steps or a reason without partial operands [cap:SH-46]', () => {
  const accepts = (evaluation: unknown) =>
    Result.isSuccess(
      readAs(actions.fetch.reply, {
        id: 'f',
        type: 'spreadsheet',
        what: 'object',
        request: 'r',
        seen: 's',
        generation: 'g1',
        revision: 4,
        objects: [
          {
            id: 'w_1/r_1/c_1',
            place: 'Sheet1!A1',
            kind: 'cell',
            cell: { state: 'calculated', formula: '=2+2', value: 4, evaluation },
          },
        ],
      }),
    )
  const op = { operation: '+', left: 2, right: 2, result: 4 }
  const complete = { state: 'complete', steps: [op] }
  const unavailable = { state: 'unavailable', reason: 'restricted' }
  expect(accepts(complete)).toBe(true)
  expect(accepts(unavailable)).toBe(true)
  expect(accepts({ ...unavailable, reason: 'moved' })).toBe(true)
  expect(accepts({ ...complete, steps: [{ ...op, operation: '&' }] })).toBe(true)
  for (const bad of [
    null,
    {},
    { ...complete, steps: [] },
    { ...complete, steps: Array.from({ length: 65 }, () => op) },
    { ...complete, steps: [{ ...op, result: Infinity }] },
    { ...complete, steps: [{ ...op, left: 'secret' }] },
    { ...complete, steps: [{ operation: 'read', at: '', result: 3 }] },
    { ...complete, steps: [{ operation: 'read', at: 'Sheet1!C1', result: { error: 5 } }] },
    { ...complete, steps: [{ operation: '+', left: 2, result: 4 }] },
    { ...unavailable, steps: [op] },
  ])
    expect(accepts(bad)).toBe(false)
})
