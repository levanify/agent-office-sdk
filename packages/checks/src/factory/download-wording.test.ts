import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { ourRepository } from './small-repository.ts'

it('C02 M04 advertises a new download format only with the reviewed viewer request and unchanged read reply [cap:WORK-G1]', async () => {
  const entries = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const download = entries.find((e) => e.id === 'ACTION-DOWNLOAD')
  if (download === undefined) throw Error('Missing download')
  const change = {
    id: download.id,
    prior: download.purpose,
    current: 'Get a link to the Office file, a PDF, a picture, a CSV or a TSV',
  }
  const request = { id: download.id, field: 'inputs', prior: download.inputs.slice(-64), current: '1'.repeat(64) }
  const response = { id: download.id, field: 'outputs', prior: download.outputs.slice(-64), current: '2'.repeat(64) }
  const apply = () => evolve([download], [request], [], [change])
  expect(apply).not.toThrow()
  expect(apply()[0]).toMatchObject({
    purpose: change.current,
    operation: 'download',
    route: 'fetch',
    outputs: download.outputs,
  })
  for (const revisions of [[], [response]]) expect(() => evolve([download], revisions, [], [change])).toThrow()
  const alterations: readonly Partial<typeof download>[] = [
    { route: 'session' },
    { operation: 'edit' },
    { inputs: download.inputs.replace('viewer', 'editor') },
    { outputs: download.outputs.replace('reads', 'writes') },
  ]
  for (const alteration of alterations)
    expect(() => evolve([{ ...download, ...alteration }], [request], [], [change])).toThrow()
  expect(() => evolve([download], [request], [], [{ ...change, prior: 'Something else' }])).toThrow()
  expect(() =>
    evolve([download], [request], [], [change, { ...change, prior: change.current, current: change.prior }]),
  ).toThrow()
})
