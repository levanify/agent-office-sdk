import { z } from 'zod'
import { expect, it } from 'vitest'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

async function contracts() {
  const entries = z.array(specification).parse(JSON.parse(await original(ourRepository, 'specifications.json')))
  const command = entries.find((row) => row.id === 'CMD-DECK-REPLACE-PICTURE')
  const service = entries.find((row) => row.id === 'ACTION-EDIT')
  if (!command || !service) throw Error('Missing picture or edit contract')
  const prior = command.outputs
  const change = { id: command.id, field: 'outputs', prior, current: prior + ', unsupported' }
  const apply = (changes: unknown) => evolve([command, service], [], [], changes)
  return { command, service, change, apply }
}

it('C02 M04 publishes additional picture refusals without changing existing edit guarantees [cap:WORK-G1]', async () => {
  const { command, service, change, apply } = await contracts()
  const next = { ...change, prior: change.current, current: change.current + ', invalid, locked' }
  expect(() => apply([change, next])).not.toThrow()
  expect(apply([change, next])).toEqual([{ ...command, outputs: next.current }, service])
  expect(command.outputs).toBe(change.prior)
})
it('C02 M04 rejects substituted actions, partial output histories and repeated refusal codes [cap:WORK-G1]', async () => {
  const { service, change, apply } = await contracts()
  const { prior, current } = change
  for (const invalid of [
    { ...change, id: service.id, prior: service.outputs, current: service.outputs + ', unsupported' },
    { ...change, id: 'CMD-MISSING' },
    { ...change, field: 'inputs' },
    { ...change, prior: current },
    ...[
      prior,
      prior + ', deleted',
      prior + ', invalid, invalid',
      prior + ', invented',
      prior + ',  locked',
      current + ' ',
      current.replace('undo', 'redo'),
      current.replace('deleted, unsupported', 'unsupported, deleted'),
      prior.replace('deleted', 'unsupported'),
    ].map((value) => ({ ...change, current: value })),
  ])
    expect(() => apply([invalid])).toThrow()
  expect(() => apply([change, change])).toThrow()
})
