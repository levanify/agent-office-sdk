import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { LivePerson, overTheWire } from './live-person.ts'
import { SignInService } from './sign-in-service.ts'
import { company, good, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('two servers behind one address', () => {
  let place: Place, offices: readonly Office[] = [], origins: readonly string[] = [], acme: Company
  const service = new SignInService()
  beforeAll(async () => {
    place = await makePlace()
    await service.start()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    const origin = `http://127.0.0.1:${port}`, opens = (server: string) => openOffice(place, { server, origin, signInWith: ['acme', 'other'].map((name) => ({ name, title: name, issuer: service.issuer, client: 'office' })) })
    offices = [opens('one'), opens('two')]
    const ports = await Promise.all(offices.map((office, i) => office.listen({ port: i === 0 ? port : 0 })))
    origins = ports.map((its) => `http://127.0.0.1:${its.port}`)
    acme = await company(office(0), 'acme')
  }, 60_000)
  afterAll(async () => { await Promise.all(offices.map((its) => its.close())); await service.stop(); await place.drop() })
  const office = (n: number): Office => { const its = offices[n]; if (its === undefined) throw new Error(`There is no server ${n}`); return its }
  const web = (n: number): Browser => new Browser(origins[n] ?? '')
  const begins = async (n: number, query = ''): Promise<{ readonly back: string; readonly cookie: string }> => {
    const browser = web(n), begun = await browser.get(`/sign-in/with/acme${query}`), there = await fetch(begun.headers.get('location') ?? '', { redirect: 'manual' }), back = new URL(there.headers.get('location') ?? '')
    return { back: `${back.pathname}${back.search}`, cookie: [...browser.cookies].map(([name, value]) => `${name}=${value}`).join('; ') }
  }
  const ticketFrom = async (n: number): Promise<string> => z.object({ ticket: z.string() }).parse((await web(n).post('/v1/ticket', {}, { authorization: `Bearer ${acme.boss.key}` })).json).ticket
  const uses = async (n: number, artifact: string, ticket: string): Promise<'welcome' | 'closed'> => {
    const person = new LivePerson((hear) => overTheWire(`${(origins[n] ?? '').replace('http', 'ws')}/live`, hear)), ends = Promise.withResolvers<'welcome' | 'closed'>()
    void person.next('welcome').then(() => { ends.resolve('welcome') })
    void person.next('closed').then(() => { ends.resolve('closed') })
    person.say({ kind: 'hello', id: artifact, revision: 0, ticket })
    const which = await ends.promise
    person.leave()
    return which
  }

  it('P08 finishes a sign-in on another server than the one that began it, with the invitation, and once', async () => {
    const invite = good(await office(0).settings.invite(acme.boss.key, 'zoe@acme.test', false))
    service.isUsedBy({ sub: 'id-1', email: 'zoe@acme.test', email_verified: true, name: 'Zoe' })
    const { back, cookie } = await begins(0, `?invite=${invite.key}&next=/files/a_1`), other = web(1)
    expect((await other.get(back, { cookie })).headers.get('location')).toBe('/files/a_1')
    expect((await other.get('/v1/me')).json).toMatchObject({ person: { name: 'Zoe' }, organisation: { name: 'acme' } })
    for (const n of [0, 1]) expect((await web(n).get(back, { cookie })).text).toContain('took too long')
  })
  it('P08 finishes a sign-in only with the service it was begun with, and only in time', async () => {
    const mixed = await begins(0)
    expect((await web(1).get(mixed.back.replace('/acme?', '/other?'), { cookie: mixed.cookie })).text).toContain('took too long')
    const late = await begins(1)
    await place.database.ask("update single_use set ends_at = now() - interval '1 second'")
    expect((await web(0).get(late.back, { cookie: late.cookie })).text).toContain('took too long')
  })
  it('E05 takes a ticket on another server than the one that gave it, once, and not when it is old', async () => {
    const id = await acme.boss.on(office(1)).note('Opened over there', ['x'], acme.shared), ticket = await ticketFrom(0)
    expect(await uses(1, id, ticket)).toBe('welcome')
    expect([await uses(0, id, ticket), await uses(1, id, ticket)]).toEqual(['closed', 'closed'])
    const old = await ticketFrom(0)
    await place.database.ask("update single_use set ends_at = now() - interval '1 second'")
    expect(await uses(1, id, old)).toBe('closed')
  })
  it('P03 keeps nothing in the database that opens a session or finishes a sign-in, and throws away what was never used', async () => {
    const ticket = await ticketFrom(0), { back } = await begins(0, '?invite=in_secret'), state = new URL(back, 'http://x').searchParams.get('state') ?? ''
    const kept = JSON.stringify(await place.database.ask('select * from single_use'))
    for (const secret of [ticket, acme.boss.key, 'in_secret', state]) expect([secret.length > 5, kept.includes(secret), kept.includes(Buffer.from(secret).toString('base64url').slice(0, -2))]).toEqual([true, false, false])
    await place.database.ask("update single_use set ends_at = now() - interval '1 second'")
    await office(0).care.clean()
    expect(await place.database.ask('select count(*)::int as n from single_use')).toEqual([{ n: 0 }])
  })
})
