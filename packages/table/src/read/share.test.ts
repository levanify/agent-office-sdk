import { isRefusal, type Refusal } from '@office/core'
import { expect, test } from 'vitest'
import { tables, type Access, type PublicationAccess } from '../public.ts'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let id = 0
  return { context: () => ({ ids: { next: () => String(++id) }, author: 'u_1', now: '2026-04-01T00:00:00Z', linked: () => undefined, upload: () => undefined }) }
}
const guest: PublicationAccess = {
  tenant: 'tenantOne', publication: 'publicOne', subject: 'u_2', audience: 'guest', permitted: ['guest'], now: 100, credentialRef: 'approvalOne',
}
const grant = { table: 't_1', read: ['f_1', 'f_2', 'f_3'], write: [], rows: ['r_2'] }
function sample() {
  const session = tables.create('Members', host())
  value(session.edit([
    { edit: 'createTable', label: 'Members', fields: [
      { id: 'f_1', label: 'Name', kind: 'text', required: true },
      { id: 'f_2', label: 'Team', kind: 'text', required: true },
      { id: 'f_3', label: 'Private', kind: 'text', required: false },
    ] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'One' }, { field: 'f_2', display: 'East' }, { field: 'f_3', display: 'Private' }] },
    { edit: 'addRecord', table: 't_1', values: [{ field: 'f_1', display: 'Two' }, { field: 'f_2', display: 'West' }] },
  ]))
  let current: Access = { role: 'viewer', tables: [grant] }
  const api = tables.authorize(session, () => current)
  const saved = value(api.grid({ version: 1, table: 't_1', columns: ['f_2', 'f_1'], frozen: 1, detail: [{ label: 'More', fields: ['f_3'] }] })).save()
  expect(api.shareGrid).toBeTypeOf('function')
  let access: PublicationAccess | undefined = guest
  const share = (fields: readonly string[]) => api.shareGrid(saved, {
    tenant: 'tenantOne', publication: 'publicOne', subject: 'u_2', audience: 'guest', expires: 500, credentialRef: 'approvalOne', fields,
  }, () => access)
  return { session, share, set: (next?: PublicationAccess) => { access = next }, grants: (next: Access) => { current = next } }
}

test('A06 restricts a saved grid to selected columns with no detail, session or write handle [cap:RT-47]', () => {
  const { session, share, grants } = sample()
  const before = session.save()
  const handle = value(share(['f_1', 'f_2']))
  expect(Object.keys(handle).sort()).toEqual(['next', 'read'])
  expect(value(handle.read()).rows).toMatchObject([{ id: 'r_2', cells: [{ display: 'East' }, { display: 'One' }] }])
  expect(JSON.stringify(handle.read())).not.toContain('Private')
  expect(value(value(share(['f_1'])).read()).rows.at(0)?.cells).toHaveLength(1)
  expect(share(['f_3'])).toMatchObject({ refused: 'not_allowed' })
  expect(share([])).toMatchObject({ refused: 'invalid' })
  grants({ role: 'viewer', tables: [{ ...grant, read: ['f_1'] }] })
  expect(handle.read()).toMatchObject({ refused: 'not_allowed' })
  expect(session.save()).toEqual(before)
})

test('A06 verifies current recipient, tenant, credential reference, expiry and revocation on every page [cap:RT-47] [cap:RT-48]', () => {
  const { share, set } = sample()
  const handle = value(share(['f_1']))
  for (const next of [undefined, { ...guest, now: 500 }, { ...guest, subject: 'u_3' }, { ...guest, tenant: 'tenantTwo' }, { ...guest, credentialRef: 'different' }]) {
    set(next)
    expect(share(['f_1'])).toMatchObject({ refused: 'not_allowed' })
    expect(handle.read()).toMatchObject({ refused: 'not_allowed' })
    expect(handle.next()).toMatchObject({ refused: 'not_allowed' })
  }
  set(guest)
  expect(value(handle.read()).rows).toHaveLength(1)
})
