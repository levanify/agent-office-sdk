import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { records, tables, type PublicationAccess, type TableEdit } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const fields = [
  { id: 'f_1', label: 'Reply', kind: 'flag', required: true },
  { id: 'f_2', label: 'Email', kind: 'email', required: false },
  { id: 'f_3', label: 'Private', kind: 'text', required: false },
] satisfies Extract<TableEdit, { readonly edit: 'createTable' }>['fields']
const reply = { field: 'f_1', required: true }
const contact = { field: 'f_2', required: true, when: { field: 'f_1', equals: 'true' } }
const revision = { edit: 'reviseForm', form: 'm_2', version: 1, label: 'Contact', questions: [reply, contact] } satisfies TableEdit
const no = { field: 'f_1', display: 'false' }, yes = { field: 'f_1', display: 'true' }
const email = { field: 'f_2', display: 'alpha@example.org' }
const publication = { tenant: 'tenantOne', publication: 'publicOne', form: 'm_2', audience: 'guest', expires: 500 } satisfies Parameters<typeof tables.publish>[1]
const guest: PublicationAccess = { tenant: 'tenantOne', publication: 'publicOne', subject: 'u_2', audience: 'guest', permitted: ['guest'], now: 100 }

function sample() {
  const session = tables.create('Requests', host())
  value(session.edit([
    { edit: 'createTable', label: 'Requests', fields },
    { edit: 'createForm', table: 't_1', questions: [reply], label: 'Reply' },
  ]))
  return session
}

function published() {
  expect(tables.publish).toBeTypeOf('function')
  const session = sample()
  value(session.edit([revision]))
  let access: PublicationAccess | undefined = guest
  const handle = value(tables.publish(session, publication, () => access))
  return { session, handle, set: (next?: PublicationAccess) => { access = next } }
}

test('A01 edits a conditional form, reopens it and reverses the definition atomically [cap:RT-28-EXT] [cap:RT-29-EXT]', () => {
  expect(records.listed('reviseForm')?.role).toBe('editor')
  const session = sample()
  const before = session.save()
  value(session.edit([revision]))
  const saved = value(session.save())
  const restored = value(tables.open(saved, host()))
  const intake = value(tables.publish(restored, publication, () => guest))
  expect(intake.preview([no])).toEqual({ version: 2, label: 'Contact', questions: [{ field: 'f_1', label: 'Reply', kind: 'flag', required: true }] })
  expect(value(intake.preview([yes])).questions.at(1)).toEqual({ field: 'f_2', label: 'Email', kind: 'email', required: true })
  value(session.undo())
  expect(session.save()).toEqual(before)
  value(session.redo())
  expect(session.save()).toEqual(saved)
})

test('E03 refuses stale forms and backward conditions before changing the table [cap:RT-28-EXT] [cap:RT-29-EXT]', () => {
  const { session, handle } = published()
  const saved = session.save()
  expect(session.edit([revision])).toMatchObject({ refused: 'changed_since' })
  expect(handle.submit('q_1', 1, [no])).toMatchObject({ refused: 'changed_since' })
  expect(session.edit([{ ...revision, version: 2, questions: [contact, reply] }])).toMatchObject({ refused: 'invalid' })
  expect(session.edit([{ ...revision, version: 2, questions: [reply, reply] }])).toMatchObject({ refused: 'invalid' })
  expect(session.save()).toEqual(saved)
})

test('A02 reopens accepted guest rows without disclosing a record locator in the receipt [cap:RT-28-EXT] [cap:RT-30-EXT]', () => {
  const { session, handle } = published()
  expect(Object.keys(handle).sort()).toEqual(['preview', 'submit'])
  expect(handle.submit('q_1', 2, [no])).toEqual({ accepted: 'q_1' })
  expect(handle.submit('q_2', 2, [yes, email])).toEqual({ accepted: 'q_2' })
  const editor = value(tables.open(value(session.save()), host()))
  expect(value(editor.page('t_1')).rows.map(row => row.cells.map(cell => cell.value))).toEqual([[false, null, null], [true, 'alpha@example.org', null]])
})

test('A08 rejects hidden, private and missing conditional answers without consuming a request [cap:RT-29-EXT] [cap:RT-30]', () => {
  const { session, handle } = published()
  const before = session.save()
  for (const answers of [[yes], [no, email], [yes, { ...email, display: 'invalid' }], [no, { field: 'f_3', display: 'extra' }]]) {
    expect(handle.submit('q_1', 2, answers)).toMatchObject({ refused: 'invalid' })
    expect(session.save()).toEqual(before)
  }
  expect(handle.submit('q_1', 2, [no])).toEqual({ accepted: 'q_1' })
})

test('A06 rechecks audience, publication, tenant, revocation and exclusive expiry before intake [cap:RT-30] [cap:RT-30-EXT]', () => {
  const { session, handle, set } = published()
  expect(tables.publish(session, publication, () => undefined)).toMatchObject({ refused: 'not_allowed' })
  const wrong: readonly (PublicationAccess | undefined)[] = [
    undefined, { ...guest, now: 500 }, { ...guest, tenant: 'tenantTwo' }, { ...guest, publication: 'other' },
    { ...guest, audience: 'member' }, { ...guest, permitted: ['member'] },
  ]
  for (const next of wrong) {
    set(next)
    expect(handle.preview([])).toMatchObject({ refused: 'not_allowed' })
    expect(handle.submit('q_1', 2, [no])).toMatchObject({ refused: 'not_allowed' })
  }
  expect(value(session.page('t_1')).rows).toHaveLength(0)
})

test('A07 scopes duplicate guest requests by subject and rechecks revoked retries [cap:RT-30] [cap:RT-30-EXT]', () => {
  const { session, handle, set } = published()
  const first = value(handle.submit('q_1', 2, [yes, email]))
  const saved = session.save()
  expect(handle.submit('q_1', 2, [email, yes])).toEqual(first)
  expect(handle.submit('q_1', 2, [no])).toMatchObject({ refused: 'changed_since' })
  set()
  expect(handle.submit('q_1', 2, [yes, email])).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(saved)
  set({ ...guest, subject: 'u_3' })
  expect(handle.submit('q_1', 2, [no])).toEqual(first)
  expect(value(session.page('t_1')).rows).toHaveLength(2)
})
