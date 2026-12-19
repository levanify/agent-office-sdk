import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office, Reply } from '@office/server'
import { agentOf, company, good, idIn, joins, makePlace, numberIn, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

describe('names that were written from what somebody had read', () => {
  let place: Place, office: Office, acme: Company, agent: Caller, ben: Caller
  beforeAll(async () => { place = await makePlace(); office = openOffice(place); acme = await company(office, 'acme'); agent = await agentOf(acme.boss); ben = await joins(office, acme, 'ben', 'editor') }, 170_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const basis = (look: Reply) => ({ request: idIn(look, 'request'), seen: [idIn(look, 'seen')] })
  const sends = (id: string, look: Reply, edit: Readonly<Record<string, unknown>>, more = {}) => agent.send('edit', { id, changeId: agent.changeId(), ...basis(look), baseRevision: numberIn(look), edits: [edit], ...more })

  it('T06 K34 refuses a title, and a folder, that were named after a total which has moved since', async () => {
    const id = await acme.boss.note('Plan', ['Total', 200], acme.shared), look = await agent.read(id), items = await agent.do('fetch', { id: acme.shared, what: 'items', ...basis(look) })
    await ben.edit(id, [{ edit: 'setLine', at: 'L2', to: { number: 240 } }])
    const named = { edit: 'rename', title: 'Plan, total 200' }, folder = { edit: 'addFolder', name: 'Total 200' }
    expect(await sends(id, look, named)).toMatchObject({ refused: 'changed_since', message: saying('has changed since you read it') })
    expect(await sends(acme.shared, items, folder)).toMatchObject({ refused: 'changed_since', message: saying('"Plan"') })
    good(await sends(acme.shared, items, folder, { reliedOn: [idIn(items, 'seen')] }))
    good(await sends(id, await agent.read(id), { edit: 'rename', title: 'Plan, total 240' }))
  }, 170_000)
  it('C02 T06 refuses to write over a name that somebody else gave the file since, and takes a second one of its own', async () => {
    const id = await acme.boss.note('Draft plan', ['x'], acme.shared), look = await agent.read(id)
    await ben.edit(id, [{ edit: 'rename', title: 'Signed plan' }])
    expect(await sends(id, look, { edit: 'rename', title: 'Plan 2027' })).toMatchObject({ refused: 'changed_since', message: saying('"Signed plan"') })
    const again = await agent.read(id), first = good(await sends(id, again, { edit: 'rename', title: 'Plan 2027' }))
    good(await sends(id, { ...again, ...first, revision: numberIn(again) }, { edit: 'rename', title: 'Plan 2028' }))
  }, 170_000)
})
