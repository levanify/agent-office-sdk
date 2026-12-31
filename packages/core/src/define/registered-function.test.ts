import { Result } from 'effect'
import { readAs } from './read-as.ts'
import { actions } from '../public.ts'
import { expect, it } from 'vitest'

it('S10 T16 validates scalar workbook registrations and their execution limits in outline replies [cap:SH-48]', () => {
  const valid = {
    package: 'Sales',
    version: 1,
    parameters: [{ name: 'price', type: 'number' }],
    returns: 'number',
    functions: ['ROUND'],
    limits: { parameters: 8, characters: 512, tokens: 128 },
  }
  const accepts = (registeredFunction: unknown) =>
    Result.isSuccess(
      readAs(actions.fetch.reply, {
        id: 'file',
        type: 'spreadsheet',
        what: 'outline',
        revision: 1,
        request: 'req',
        seen: 's',
        generation: 'g',
        outline: [{ place: 'AO_Sales_Gross_v1', title: 'Function', registeredFunction }],
      }),
    )
  expect(accepts(valid)).toBe(true)
  for (const later of [{ returns: 'date' }, { functions: ['MEDIAN'] }, { family: 'Sales' }])
    expect(accepts({ ...valid, ...later })).toBe(true)
  for (const bad of [
    null,
    {},
    { ...valid, version: 0 },
    { ...valid, package: ' ' },
    { ...valid, parameters: [] },
    { ...valid, parameters: Array.from({ length: 9 }, () => valid.parameters[0]) },
    { ...valid, functions: ['SUM', 'SUM'] },
    { ...valid, limits: { ...valid.limits, tokens: 129 } },
  ])
    expect(accepts(bad)).toBe(false)
})
