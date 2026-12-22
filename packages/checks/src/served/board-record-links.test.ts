import { shelfContext } from '@office/draw'
import { boardFrames, Contract } from '@office/server'
import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'

const binding = {
  source: 'a_2',
  table: 't_1',
  group: 'f_2',
  order: 'f_3',
  fields: ['f_1', 'f_2', 'f_3'],
  measure: null,
}
const ask = { role: 'viewer', what: 'object', place: undefined, after: undefined, limit: 10 } as const
it('A02 T13 reopens a Board link without copying rows and limits commands to announced hosts [cap:BO-18] [cap:BO-21] [cap:CMD-BOARD-BIND-RECORDS]', () => {
  const provider = boardFrames({ layout: true, allow: (name) => name === 'bindRecords' })
  expect(boardFrames({ layout: true }).edits.find((e) => e.name === 'bindRecords')).toBeUndefined()
  const file = provider.open(provider.empty('Queue'))
  const context = shelfContext(),
    settle = { now: context.now, fresh: 'no' } as const
  expect(
    file.request(
      [{ edit: 'addFrame', label: 'Tasks', width: 460, height: 160, x: 0, y: 0, clip: true }],
      context,
      settle,
    ),
  ).not.toHaveProperty('refusal')
  const read = file.read(ask)
  if (isRefusal(read)) throw Error(read.message)
  const id = read.objects?.[0]?.id
  if (id === undefined) throw Error('Missing frame')
  const edit = { edit: 'bindRecords', id, binding }
  expect(file.request([edit], context, settle)).not.toHaveProperty('refusal')
  const saved = file.snapshotFor('viewer')
  const reopened = provider.open(saved)
  expect(reopened.read({ ...ask, place: id })).toMatchObject({ objects: [{ id, frame: { binding } }] })
  expect(() => boardFrames({ layout: true }).open(saved)).toThrow()
  expect(
    reopened.request([{ ...edit, binding: { ...binding, fields: ['f_1', 'f_1'] } }], context, settle),
  ).toHaveProperty('refusal')
  expect(reopened.snapshotFor('viewer')).toEqual(saved)
  expect(reopened.request([{ ...edit, binding: null }], context, settle)).not.toHaveProperty('refusal')
  expect(reopened.read({ ...ask, place: id })).not.toHaveProperty('objects.0.frame.binding')
})
it('T13 announces Board context only on hosts with both Boards and records [cap:BO-18] [cap:BO-21]', () => {
  const contract = new Contract()
  for (const action of ['fetch', 'edit'] as const) {
    expect(contract.inputOf(action, new Set(['board', 'records']))).toHaveProperty('properties.boardAt')
    expect(contract.inputOf(action, new Set(['records']))).not.toHaveProperty('properties.boardAt')
    expect(contract.inputOf(action, new Set(['board']))).not.toHaveProperty('properties.boardAt')
  }
})
