import { Result } from 'effect'
import { readAs } from './read-as.ts'
import { actions } from '../public.ts'
import { expect, it } from 'vitest'
it('S10 T16 validates complete portable function fragments before exposing outline metadata [cap:SH-44]', () => {
  const accepts = (namedFunction: unknown) =>
    Result.isSuccess(
      readAs(actions.fetch.reply, {
        id: 'file',
        type: 'spreadsheet',
        what: 'outline',
        revision: 1,
        request: 'req',
        seen: 's',
        generation: 'g',
        outline: [{ place: 'Cost', title: 'Function', namedFunction }],
      }),
    )
  const valid = {
    name: 'Cost',
    parameters: ['quantity'],
    parts: ['LAMBDA(quantity,quantity*', { sheet: 'Rates', address: '$C$2' }, ')'],
  }
  expect(accepts(valid)).toBe(true)
  expect(accepts({ ...valid, sheet: 'Local' })).toBe(true)
  expect(accepts({ ...valid, later: true })).toBe(true)
  for (const bad of [
    null,
    {},
    { ...valid, parts: [] },
    { ...valid, parameters: [''] },
    { ...valid, parts: [{ sheet: 'Rates', address: 'Other!B3' }] },
    { ...valid, parts: [{ sheet: 'Rates', address: 'A1+5' }] },
    { ...valid, parts: [null] },
  ])
    expect(accepts(bad)).toBe(false)
})
