import { actions, isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { boards, scene, type BoardEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const input = { id: 'a_1', changeId: 'g1-restore', baseRevision: 3, revision: 1 }
const box = { edit: 'addFrame', x: 10, y: 20, width: 250, height: 100, clip: true, label: 'Group' } satisfies BoardEdit
function example() {
  const session = boards.create('Hierarchy', host())
  value(session.edit([box, { ...box, label: 'Child', x: 60, width: 90 }, { edit: 'reparentFrame', id: 'b_2', parent: 'b_1' },
    { edit: 'connectFrames', from: { id: 'b_1', side: 'bottom' }, to: { id: 'b_2', side: 'top' }, label: 'Task' }]))
  const target = { revision: 1, bytes: value(session.save()) }
  value(session.edit([{ edit: 'reparentFrame', id: 'b_2', parent: null }]))
  value(session.edit([{ ...box, x: 500 }]))
  const head = { revision: 3, bytes: value(session.save()) }
  return { id: 'a_1', subject: 'u_1', role: 'editor', fullHistory: true, head, target }
}

test('A02 reopens a restored hierarchy with exact port references and separate retained head [cap:BO-29]', () => {
  expect(boards.history).toBeTypeOf('function')
  const source = example()
  const preview = value(boards.history(input, () => source))
  expect(preview.changes.frames).toMatchObject({ changed: ['b_2'], removed: ['b_4'], added: [] })
  expect(preview.changes.parents).toEqual([{ id: 'b_2', from: null, to: 'b_1' }])
  expect(preview.changes.edges).toEqual({ changed: [], removed: [], added: [] })
  const revisions = [source.target.bytes, source.head.bytes]
  expect(preview.restore((request, bytes) => {
    expect(actions.restore.input.parse(request)).toEqual(input)
    revisions.push(bytes)
    return 4
  })).toBe(4)
  const restored = revisions.at(-1)
  if (restored === undefined) throw new Error('Missing restoration')
  expect(restored).not.toBe(source.target.bytes)
  const reopened = value(boards.open(restored, host()))
  expect(reopened.save()).toEqual(source.target.bytes)
  expect(Array.from(reopened.reader?.edges.values() ?? [])).toMatchObject([{ from: { id: 'b_1', side: 'bottom' }, to: { id: 'b_2', side: 'top' } }])
  value(reopened.edit([{ edit: 'moveFrame', id: 'b_1', x: 40, y: 20 }]))
  expect(scene(reopened.reader).at(1)).toMatchObject({ parent: 'b_1', x: 90 })
  expect(scene(value(boards.open(source.head.bytes, host())).reader)).toHaveLength(3)
})

test('A06 refuses board restoration after role loss, source revocation or an account switch [cap:BO-29]', () => {
  expect(boards.history).toBeTypeOf('function')
  const source = example()
  let active = source
  const preview = value(boards.history(input, () => active))
  let writes = 0
  for (active of [{ ...source, role: 'viewer' }, { ...source, fullHistory: false }, { ...source, subject: 'u_9' }, { ...source, id: 'a_9' }]) {
    expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'not_allowed' })
  }
  const bound = value(boards.open(source.target.bytes, host()))
  value(bound.edit([{ edit: 'bindRecords', id: 'b_1', binding: { source: 'a_8', table: 't_1', group: 'f_1', order: 'f_2', measure: null, fields: ['f_1'] } }]))
  let allowed = true
  const linked = value(boards.history(input, () => ({ ...source, target: { revision: 1, bytes: value(bound.save()) }, canReadSource: (id: string) => allowed && id === 'a_8' })))
  allowed = false
  expect(linked.restore(() => ++writes)).toMatchObject({ refused: 'not_allowed' })
  expect(writes).toBe(0)
})

test('A05 rejects stale heads, exchanged snapshot bytes and invalid restoration targets [cap:BO-29]', () => {
  expect(boards.history).toBeTypeOf('function')
  const source = example()
  let active = source
  const preview = value(boards.history(input, () => active))
  let writes = 0
  active = { ...source, head: { ...source.head, revision: 4 } }
  expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'changed_since' })
  active = { ...source, target: { ...source.target, bytes: source.head.bytes } }
  expect(preview.restore(() => ++writes)).toMatchObject({ refused: 'changed_since' })
  expect(boards.history(input, () => ({ ...source, target: { ...source.target, bytes: new Uint8Array([255]) } }))).toMatchObject({ refused: 'invalid' })
  expect(writes).toBe(0)
})
