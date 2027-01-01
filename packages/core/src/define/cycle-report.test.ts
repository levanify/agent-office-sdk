import { Result } from 'effect'
import { readAs } from './read-as.ts'
import { actions } from '../public.ts'
import { expect, it } from 'vitest'
it('N10 T16 accepts only bounded iteration reports with a nonnegative last-round residual [cap:SH-45]', () => {
  const accepts = (iteration: unknown) =>
    Result.isSuccess(
      readAs(actions.fetch.reply, {
        id: 'file',
        type: 'spreadsheet',
        what: 'content',
        revision: 1,
        request: 'req',
        seen: 's',
        generation: 'g',
        range: 'Sheet1!A1',
        cells: [[{ state: 'calculated', formula: '=A1+1', value: 4, iteration }]],
      }),
    )
  const valid = { state: 'limit', rounds: 4, residual: 1 }
  expect(accepts(valid)).toBe(true)
  expect(accepts({ state: 'converged', rounds: 1, residual: 0 })).toBe(true)
  expect(accepts({ ...valid, state: 'paused', later: 1 })).toBe(true)
  for (const bad of [
    null,
    {},
    { ...valid, rounds: 0 },
    { ...valid, rounds: 1.2 },
    { ...valid, rounds: 32768 },
    { ...valid, residual: -1 },
  ])
    expect(accepts(bad)).toBe(false)
})
