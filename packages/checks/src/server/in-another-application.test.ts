import { hostApp, signHostPerson, type HostPerson } from '@agent-access/client'
import { createServer, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Browser } from './browser.ts'
import { notes } from './notes-served.ts'
import { good, holderOf, makePlace, type Caller, type Place } from './test-office.ts'

const secret = 'only for tests, and long enough for it',
  origin = 'https://office.test',
  page = 'https://app.test'
const customer = { id: 'customer', name: 'Customer', role: 'member' } as const,
  nia: HostPerson = { id: 'user-7', name: 'Nia', organizations: [customer] }

describe('the people of an application that Office is part of', () => {
  let place: Place, office: Office
  beforeAll(async () => {
    place = await makePlace()
    office = createServer({
      database: { owner: place.database.owner, password: place.database.password },
      files: place.folder,
      origin,
      alsoFrom: [page],
      types: [notes],
      report: (error) => {
        process.stderr.write(`${String(error)}\n`)
      },
      people: hostApp({
        project: 'office',
        origin,
        resource: `${origin}/mcp`,
        scopes: ['read', 'write'],
        secret,
        signInUrl: `${page}/`,
      }),
    })
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const signed = async (person: HostPerson, how = {}): Promise<Caller> =>
    holderOf(office, await signHostPerson(secret, origin, person, how))

  it('P01 P13 takes a person that the application signed, from its own page, and nobody that somebody else signed', async () => {
    const token = await signHostPerson(secret, origin, nia),
      { port } = await office.listen({ port: 0 }),
      asks = async (authorization: string) =>
        new Browser(`http://127.0.0.1:${port}`).get('/v1/me', { authorization, origin: page }),
      there = await asks(`Bearer ${token}`)
    expect(there.json).toMatchObject({ person: { id: 'user-7', name: 'Nia' }, organisation: { name: 'Customer' } })
    expect(there.headers.get('access-control-allow-origin')).toBe(page)
    const hour = 3_600_000
    for (const wrong of [
      await signHostPerson('another secret that is also long enough', origin, nia),
      await signHostPerson(secret, 'https://other.test', nia),
      await signHostPerson(secret, origin, nia, { now: () => Date.now() - hour }),
      `${token.slice(0, -4)}AAAA`,
    ])
      expect((await asks(`Bearer ${wrong}`)).status).toBe(401)
  })
  it('P02 shares inside an organisation of the application, with a person who has been here and with everybody', async () => {
    const who = await signed(nia),
      eli = await signed({ ...nia, id: 'user-8', name: 'Eli' }),
      far = await signed({ ...nia, id: 'user-9', name: 'Far', organizations: [{ ...customer, id: 'other' }] }),
      id = await who.note('Budget', ['total 200']),
      reads = async (by: Caller) => !('refused' in (await by.send('fetch', { id, what: 'content' })))
    expect([await reads(eli), await reads(far)]).toEqual([false, false])
    for (const { key } of [who, eli, far]) good(await office.settings.me(key))
    const people = good(await office.settings.people(who.key)).map(({ name, principal }) => [name, principal])
    expect(people).toEqual([
      ['Eli', 'member:customer:user-8'],
      ['Nia', 'member:customer:user-7'],
    ])
    for (const to of ['member:customer:user-8', 'organization:customer']) {
      const share = (change: object) => who.send('share', { id, change, changeId: who.changeId() })
      good(await who.approve(await share({ kind: 'give', to, role: 'viewer' })))
      expect([to, await reads(eli), await reads(far)]).toEqual([to, true, false])
      good(await who.approve(await share({ kind: 'remove', from: to })))
      expect([to, await reads(eli)]).toEqual([to, false])
    }
  })
  it('T06 lets an agent do what the application signed for it, and no more', async () => {
    const who = await signed(nia),
      id = await who.note('For an agent', ['one']),
      agent = { id: 'assistant', name: 'Assistant', organization: customer.id },
      writes = await signed({ ...nia, agent: { ...agent, scopes: ['read', 'write'] } }),
      reads = await signed({ ...nia, agent: { ...agent, scopes: ['read'] } }),
      edits = [{ edit: 'insertLine', after: 'start', line: { text: 'two' } }]
    await writes.edit(id, edits)
    expect(await reads.lines(id)).toEqual(['two', 'one'])
    expect(await reads.tryEdit(id, edits)).toMatchObject({ refused: 'not_allowed' })
  })
})
