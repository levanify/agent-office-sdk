import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

it('C02 M04 binds session discovery wording to both directions of the same reviewed session revision [cap:WORK-G1]', async () => {
  const entries = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const session = entries.find((e) => e.id === 'ACTION-SESSION')
  if (session === undefined) throw Error('Missing session')
  const change = {
    id: session.id,
    prior: session.purpose,
    current: 'Navigate an installed presentation or PDF session.',
  }
  const pair = ['inputs', 'outputs'].map((field, index) => ({
    id: session.id,
    field,
    prior: (field === 'inputs' ? session.inputs : session.outputs).slice(-64),
    current: String(index + 1).repeat(64),
  }))
  const apply = () => evolve([session], pair, [], [change])
  expect(apply).not.toThrow()
  expect(apply()[0]).toMatchObject({ purpose: change.current, operation: session.operation, route: 'session' })
  for (const missing of [[], pair.slice(1), pair.slice(0, 1)])
    expect(() => evolve([session], missing, [], [change])).toThrow()
  expect(() => evolve([session], pair, [], [{ ...change, prior: 'wrong' }])).toThrow()
  expect(() =>
    evolve([session], pair, [], [change, { ...change, prior: change.current, current: change.prior }]),
  ).toThrow()
  expect(() => evolve([{ ...session, route: 'governed' }], pair, [], [change])).toThrow()
})
