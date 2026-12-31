import { expect, it } from 'vitest'
import { Schema } from 'effect'
import { evolve } from '../../factory/expanded/action-contracts.ts'
import { original, specification } from '../../factory/expanded/catalog.ts'
import { drift } from '../../factory/expanded/commands.ts'
import { ourRepository } from './small-repository.ts'

it('M04 registers only ordered edit input digests while preserving roles, examples and versions', async () => {
  const rows = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const edit = rows.find((r) => r.id === 'CMD-DOCUMENT-SET-NAMED-STYLE')
  const action = rows.find((r) => r.id === 'ACTION-EDIT')
  if (edit === undefined || action === undefined) throw Error('Missing edit contract')
  const prior = edit.inputs.slice(-64)
  const current = 'a'.repeat(64)
  const change = { id: edit.id, field: 'inputs', prior, current }
  const expected = { ...edit, inputs: edit.inputs.slice(0, -64) + current }
  const revised = evolve([edit], [], [change])
  expect(revised).toEqual([expected])
  expect(edit.inputs.endsWith(prior)).toBe(true)
  expect(drift([edit], revised)).toContain(edit.id + ' changed contract')
  expect(drift([{ ...expected, inputs: 'admin v2 {} under schema ' + current }], revised)).toContain(
    edit.id + ' changed contract',
  )
  for (const changes of [
    [change, change],
    [{ ...change, current: prior }],
    [{ ...change, prior: current, current: prior }],
    [change, { ...change, prior: current, current: prior }],
    [{ ...change, field: 'outputs' }],
    [{ ...change, id: 'CMD-UNKNOWN' }],
    [{ ...change, id: action.id, prior: action.inputs.slice(-64) }],
  ]) {
    expect(() => evolve([action, edit], [], changes)).toThrow()
  }
  expect(() => evolve([edit], [change])).toThrow()
  expect(() => evolve([{ ...edit, family: 'Lifecycle' }], [], [change])).toThrow()
})

it('M04 refuses to add a refusal code to a registered command, also one that another command already gives', async () => {
  const rows = Schema.decodeUnknownSync(Schema.Array(specification))(
    JSON.parse(await original(ourRepository, 'specifications.json')),
  )
  const picture = rows.find((r) => r.id === 'CMD-SPREADSHEET-ADD-PICTURE')
  const other = rows.find((r) => r.family === 'Command' && r.outputs.includes('part_of_array'))
  if (picture === undefined || other === undefined) throw Error('Missing edit contract')
  const prior = picture.outputs
  expect(evolve([picture, other], [], [], [])).toEqual([picture, other])
  for (const current of [
    prior + ', part_of_array',
    prior + ', part_of_nothing',
    prior + ', deleted',
    prior.replace('deleted, ', 'part_of_array, deleted, '),
  ])
    expect(() => evolve([picture, other], [], [], [{ id: picture.id, field: 'outputs', prior, current }])).toThrow()
})
