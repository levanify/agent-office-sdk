import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { Browser, type Page } from './browser.ts'
import { SignInService, type Spoils } from './sign-in-service.ts'
import { company, good, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('signing in with the service of a company', () => {
  let place: Place, office: Office, acme: Company, origin: string
  const service = new SignInService()
  beforeAll(async () => {
    place = await makePlace()
    await service.start()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin, signInWith: [{ name: 'acme', title: 'Acme sign-in', issuer: service.issuer, client: 'office' }] })
    await office.listen({ port })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => { await office.close(); await service.stop(); await place.drop() })
  const through = async (web: Browser, query = ''): Promise<Page> => {
    const begun = await web.get(`/sign-in/with/acme${query}`), there = await fetch(begun.headers.get('location') ?? '', { redirect: 'manual' })
    return web.get(there.headers.get('location') ?? '')
  }

  it('P01 tells the sign-in page which services there are, before anybody has signed in', async () => {
    expect((await new Browser(origin).get('/v1/sign-in')).json).toEqual({ with: [{ name: 'acme', title: 'Acme sign-in', address: `${origin}/sign-in/with/acme` }] })
  })
  it('P01 says that the service took too long, and does not call that a fault of ours', async () => {
    service.saysNothing(true)
    const page = await new Browser(origin).get('/sign-in/with/acme')
    service.saysNothing(false)
    expect(page.text).toContain('Acme sign-in did not answer within 10 seconds. Begin again')
    expect((await new Browser(origin).get('/sign-in/with/acme')).status).toBe(302)
  }, 60_000)
  it('P08 lets in a person whom the service names, and knows them again by their ID, not by their address', async () => {
    const invite = good(await office.settings.invite(acme.boss.key, 'zoe@acme.test', false)), web = new Browser(origin)
    service.isUsedBy({ sub: 'id-1', email: 'zoe@acme.test', email_verified: true, name: 'Zoe' })
    expect((await through(web, `?invite=${invite.key}&next=/files/a_1`)).headers.get('location')).toBe('/files/a_1')
    expect((await web.get('/v1/me')).json).toMatchObject({ person: { name: 'Zoe' }, organisation: { name: 'acme' } })
    service.isUsedBy({ sub: 'id-1', email: 'zoe.new@acme.test', email_verified: true, name: 'Zoe' })
    const later = new Browser(origin)
    await through(later)
    expect((await later.get('/v1/me')).json).toMatchObject({ person: { name: 'Zoe' }, organisation: { name: 'acme' } })
    service.isUsedBy({ sub: 'id-2', email: 'zoe@acme.test', email_verified: true, name: 'New Zoe' })
    const taken = new Browser(origin)
    expect((await through(taken)).text).toContain('Name your organisation')
    expect((await taken.get('/v1/me')).status).toBe(401)
  })
  it('P08 finds a person by their address of today after it changed at the service, and never by an address that nobody checked', async () => {
    const invite = good(await office.settings.invite(acme.boss.key, 'lee@acme.test', false)), id = await acme.boss.note('For Lee', ['x'], acme.shared)
    const share = async (to: string): Promise<Reply | Refusal> => acme.boss.send('share', { id, change: { kind: 'give', to, role: 'viewer' }, changeId: acme.boss.changeId() })
    service.isUsedBy({ sub: 'id-9', email: 'lee@acme.test', email_verified: true, name: 'Lee' })
    await through(new Browser(origin), `?invite=${invite.key}`)
    service.isUsedBy({ sub: 'id-9', email: 'lee.park@acme.test', email_verified: true, name: 'Lee' })
    await through(new Browser(origin))
    service.isUsedBy({ sub: 'id-9', email: 'unchecked@acme.test', email_verified: false, name: 'Lee' })
    await through(new Browser(origin))
    expect(await share('lee.park@acme.test')).toMatchObject({ status: 'waiting_for_approval' })
    for (const other of ['lee@acme.test', 'unchecked@acme.test']) expect([other, await share(other)]).toMatchObject([other, { refused: 'not_found' }])
  })
  it('P08 gives an invitation only to a checked address, and never sends anybody to another website', async () => {
    const invite = good(await office.settings.invite(acme.boss.key, 'kai@acme.test', false)), web = new Browser(origin)
    service.isUsedBy({ sub: 'id-3', email: 'kai@acme.test', email_verified: false, name: 'Kai' })
    expect((await through(web, `?invite=${invite.key}`)).text).toContain('another email address')
    service.isUsedBy({ sub: 'id-3', email: 'kai@acme.test', email_verified: true, name: 'Kai' })
    expect((await through(web, `?invite=${invite.key}&next=//evil.test`)).headers.get('location')).toBe('/')
  })
  it('P08 refuses a token that was made for another app, by another key, for another sign-in, or is too old', async () => {
    const now = Math.floor(Date.now() / 1000), spoils: readonly Spoils[] = [{ aud: 'other' }, { iss: 'https://evil.test' }, { nonce: 'other' }, { exp: now - 600 }, { iat: now - 7_200 }, { otherKey: true }, { azp: 'other' }]
    for (const spoil of spoils) {
      service.spoil(spoil)
      const web = new Browser(origin), page = await through(web)
      expect([spoil, page.text.includes('did not work'), (await web.get('/v1/me')).status]).toEqual([spoil, true, 401])
    }
    service.spoil({})
  })
  it('P08 finishes a sign-in only in the browser that began it, and once', async () => {
    const victim = new Browser(origin), thief = new Browser(origin), begun = await thief.get('/sign-in/with/acme'), back = (await fetch(begun.headers.get('location') ?? '', { redirect: 'manual' })).headers.get('location') ?? ''
    expect((await victim.get(back)).text).toContain('did not finish')
    expect((await thief.get(back)).status).toBe(303)
    expect((await thief.get(back)).text).toContain('did not finish')
  })
})
