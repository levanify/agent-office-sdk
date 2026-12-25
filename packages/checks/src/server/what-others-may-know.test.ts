import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { Browser } from './browser.ts'
import {
  agentOf,
  company,
  good,
  joins,
  makePlace,
  openOffice,
  whomOf,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('what people and agents may know about others', () => {
  let place: Place, office: Office, acme: Company, web: Browser, ben: Caller, agent: Caller
  const gives = (who: Caller, id: string, to: string, role = 'viewer') =>
    who.send('share', { id, change: { kind: 'give', to, role }, changeId: who.changeId() })
  const takes = (who: Caller, id: string, from: string) =>
    who.send('share', { id, change: { kind: 'remove', from }, changeId: who.changeId() })
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    web = new Browser(`http://127.0.0.1:${(await office.listen({ port: 0 })).port}`)
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben')
    agent = await agentOf(acme.boss)
  }, 240_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('P05 shows email addresses to nobody, and stores none', async () => {
    const id = await acme.boss.note('Shared', ['x'], acme.shared)
    good(await acme.boss.approve(await gives(acme.boss, id, whomOf(acme, 'ben'), 'editor')))
    for (const path of ['/v1/people', `/v1/access/${id}`])
      for (const who of [acme.boss, ben, agent]) {
        const page = await web.get(path, who.shows)
        expect([page.status, page.text.includes('@'), page.text.includes('ben')]).toEqual([200, false, true])
      }
    for (const table of ['person', 'principal', 'member', 'session'])
      expect(JSON.stringify(await place.database.ask(`select * from ${table}`))).not.toContain('@')
  })
  it('P05 answers an agent that shares the same for somebody who exists and somebody who does not', async () => {
    const id = await acme.boss.note('By ID', ['x']),
      known = await gives(agent, id, whomOf(acme, 'ben')),
      unknown = await gives(agent, id, `member:${acme.id}:usr_9999`)
    expect(known).toMatchObject({ refused: 'not_allowed' })
    expect(unknown).toEqual(known)
    expect(await takes(agent, id, whomOf(acme, 'ben'))).toMatchObject({ refused: 'not_allowed' })
    expect(await ben.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
  })
  it('P05 answers a person the same for an ID of nobody, of another organisation and of the whole internet', async () => {
    const id = await acme.boss.note('Only here', ['x']),
      rival = await company(office, 'rival')
    for (const to of [
      'member:org_9999:usr_9999',
      whomOf(rival, 'boss'),
      `organization:${rival.id}`,
      'boss@example.com',
      'everyone',
    ])
      expect(await gives(acme.boss, id, to)).toHaveProperty('refused')
    expect(await rival.boss.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    good(await acme.boss.approve(await gives(acme.boss, id, whomOf(acme, 'ben'))))
    expect(await ben.lines(id)).toEqual(['x'])
  })
})
