import { Change, isRefusal, OpenArtifact, type Context, type Recorded, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { records, tables, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
const config = { id: 'a_1', table: 't_1', prefix: 'PR-', digits: 3 }
const add = { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Task' }] } satisfies TableEdit
function context(start: number): Context {
  let id = start
  return { ids: { next: () => String(++id) }, author: 'u_local', now: '2026-01-01T00:00:00Z', linked: () => undefined, upload: () => undefined }
}

function example() {
  expect(tables.auditFields).toBeTypeOf('function')
  const file = new OpenArtifact(records, records.empty('Plan'))
  const log: Change[] = []
  function commit(recorded: Recorded, by: string, via: Change['via']) {
    const revision = log.length + 1
    log.push(Change.parse({ id: 'h_' + String(revision), revision, by, byName: 'Actor ' + by, via, session: 'example', changeId: 'g1-' + String(revision),
      requestId: 'q_' + String(revision), at: '2026-05-01T12:00:0' + String(revision) + 'Z', undoes: [], says: 'Task', recorded }))
  }
  const first = file.request([{ edit: 'createTable', label: 'Plan', fields: [{ id: 'f_1', label: 'Name', kind: 'text', required: true }] }], context(0), undefined)
  if ('refusal' in first) throw new Error(first.refusal.message)
  commit(first, 'u_1', 'web')
  const one = new OpenArtifact(records, file.save()), two = new OpenArtifact(records, file.save())
  const a = one.request([add], context(20), undefined), b = two.request([add, add], context(3), undefined)
  if ('refusal' in a || 'refusal' in b) throw new Error('Insertion refused')
  for (const proposal of [a, b]) {
    const saved = file.accept(proposal.edits, undefined)
    if ('refusal' in saved) throw new Error(saved.refusal.message)
    commit(saved, proposal === a ? 'u_2' : 'u_3', 'web')
  }
  const read = () => ({ id: config.id, subject: 'u_1', role: 'owner', fullHistory: true, revision: log.length, bytes: file.save(), changes: log })
  return { file, commit, read, log }
}

test('E03 orders simultaneous creations by accepted revision and insert order instead of record ID [cap:RT-08]', () => {
  const { read } = example()
  const rows = value(tables.auditFields(config, read))
  expect(rows).toMatchObject([{ id: 'r_21', number: 1, display: 'PR-001' }, { id: 'r_4', number: 2, display: 'PR-002' }, { id: 'r_5', number: 3, display: 'PR-003' }])
  expect(value(tables.auditFields({ ...config, digits: 1 }, read)).at(2)?.display).toBe('PR-3')
})

test('A03 distinguishes a contributor from a later agent and rebuilds their timestamps after reopen [cap:RT-07]', () => {
  const { file, commit, read } = example()
  const patch = file.request([{ edit: 'setField', table: 't_1', record: 'r_21', field: 'f_1', display: 'Changed' }], context(40), undefined)
  if ('refusal' in patch) throw new Error(patch.refusal.message)
  commit(patch, 'u_8', 'agent')
  const copy = new OpenArtifact(records, file.save())
  const rows = value(tables.auditFields(config, () => ({ ...read(), bytes: copy.save() })))
  expect(rows.at(0)).toMatchObject({
    created: { by: 'u_2', byName: 'Actor u_2', via: 'web', at: '2026-05-01T12:00:02Z', revision: 2 },
    modified: { by: 'u_8', byName: 'Actor u_8', via: 'agent', at: '2026-05-01T12:00:04Z', revision: 4 },
  })
  expect(rows.at(1)?.modified).toEqual(rows.at(1)?.created)
})

test('A07 preserves reserved numbers and creators through duplicate delivery, delete and restoration [cap:RT-07] [cap:RT-08]', () => {
  const { file, commit, read, log } = example()
  const remove = file.request([{ edit: 'deleteRecord', table: 't_1', record: 'r_4' }], context(40), undefined)
  if ('refusal' in remove) throw new Error(remove.refusal.message)
  commit(remove, 'u_1', 'web')
  const next = file.request([add], context(40), undefined)
  if ('refusal' in next) throw new Error(next.refusal.message)
  commit(next, 'u_1', 'web')
  expect(value(tables.auditFields(config, read)).map(row => row.number)).toEqual([1, 3, 4])
  const restored = file.accept(remove.undo, undefined, {}, 'undo')
  if ('refusal' in restored) throw new Error(restored.refusal.message)
  commit(restored, 'u_1', 'web')
  const rows = value(tables.auditFields(config, () => ({ ...read(), changes: [...log, ...log] })))
  expect(rows.map(row => row.number)).toEqual([1, 2, 3, 4])
  expect(rows.at(1)).toMatchObject({ id: 'r_4', created: { by: 'u_3' }, modified: { by: 'u_1', revision: 6 } })
  const prior = log.at(1)
  if (prior === undefined) throw new Error('Missing committed change')
  expect(tables.auditFields(config, () => ({ ...read(), changes: [...log, { ...prior, by: 'u_9' }] }))).toMatchObject({ refused: 'changed_since' })
})

test('A06 denies partial history and mismatched artifact access before exposing row authors [cap:RT-07] [cap:RT-08]', () => {
  const { read } = example()
  for (const change of [{ fullHistory: false }, { id: 'a_2' }, { role: 'viewer' }]) {
    expect(tables.auditFields(config, () => ({ ...read(), ...change }))).toMatchObject({ refused: 'not_allowed' })
  }
})

test('A09 refuses broken revision sequences, detached snapshots and invalid number formats [cap:RT-07] [cap:RT-08]', () => {
  const { read, log } = example()
  expect(tables.auditFields(config, () => ({ ...read(), changes: log.slice(1) }))).toMatchObject({ refused: 'changed_since' })
  expect(tables.auditFields(config, () => ({ ...read(), bytes: records.empty('Plan') }))).toMatchObject({ refused: 'changed_since' })
  expect(tables.auditFields({ ...config, digits: -1 }, read)).toMatchObject({ refused: 'invalid' })
})
