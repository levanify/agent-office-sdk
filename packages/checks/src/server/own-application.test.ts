import { createPrivateKey } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Office } from '@office/server'
import { Browser, type Page } from './browser.ts'
import { changed, messageFrom, pairOf, signedWithThePublicHalf, unsigned, type SigningKey } from './own-application.ts'
import { Caller, company, good, joins, makePlace, openOffice, saying, type Company, type Place } from './test-office.ts'

const Made = z.object({ id: z.string(), algorithm: z.enum(['EdDSA', 'ES256', 'RS256']), issuer: z.string(), audience: z.string(), privateKey: z.string().optional() })
const In = z.object({ token: z.string(), endsAt: z.string() })
const Me = z.object({ person: z.object({ id: z.string(), name: z.string() }), organisation: z.object({ id: z.string() }), administrator: z.boolean() })
const bearer = (key: string): Readonly<Record<string, string>> => ({ authorization: `Bearer ${key}` })

describe('a customer signs its own people in', () => {
  let place: Place, office: Office, acme: Company, rival: Company, web: Browser, key: SigningKey
  const makeKey = async (of: Company, name: string): Promise<SigningKey> => {
    const made = Made.parse((await web.post('/v1/signing-keys', { name }, bearer(of.boss.key))).json)
    return { id: made.id, algorithm: made.algorithm, issuer: made.issuer, audience: made.audience, secret: createPrivateKey(made.privateKey ?? '') }
  }
  const swap = (message: string): Promise<Page> => web.post('/v1/sign-in', { message }, { origin: 'http://localhost:4100' })
  const enters = async (message: string): Promise<string> => { const page = await swap(message); expect([page.status, page.text]).toEqual([200, page.text]); return In.parse(page.json).token }
  const who = async (token: string): Promise<z.infer<typeof Me>> => Me.parse((await web.get('/v1/me', bearer(token))).json)
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { alsoFrom: ['https://app.customer.test'] })
    web = new Browser(`http://127.0.0.1:${(await office.listen({ port: 0 })).port}`)
    acme = await company(office, 'acme')
    rival = await company(office, 'rival')
    key = await makeKey(acme, 'Customer app')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  it('P01 swaps a signed message for an hour in exactly the organisation of the key, and the token works for everything a page does', async () => {
    const page = await swap(messageFrom(key)), { token, endsAt } = In.parse(page.json), me = await who(token)
    expect(Date.parse(endsAt) - Date.now()).toBeLessThanOrEqual(3_600_000)
    expect(me).toMatchObject({ person: { name: 'Nia' }, organisation: { id: acme.id }, administrator: false })
    const nia = new Caller(office, token), file = await nia.note('From my own app', ['one'])
    expect(await nia.lines(file)).toEqual(['one'])
    expect((await web.post('/v1/ticket', {}, { ...bearer(token), origin: 'https://app.customer.test' })).status).toBe(200)
    expect((await web.get(`/v1/files/${file}/snapshot`, bearer(token))).status).toBe(200)
    const again = await who(await enters(messageFrom(key, { name: 'Nia Lee' })))
    expect(again.person).toEqual({ id: me.person.id, name: 'Nia Lee' })
  })
  it('P01 refuses a message that is unsigned, signed another way, changed, too old, without an end, or for somebody else', async () => {
    const now = Math.floor(Date.now() / 1000), theirs = await makeKey(rival, 'Rival app'), good = messageFrom(key)
    const bad: Readonly<Record<string, string>> = {
      none: unsigned(key), publicHalf: signedWithThePublicHalf(key), changed: changed(good, { sub: 'user-2' }), otherSecret: messageFrom({ ...key, secret: pairOf('EdDSA').privateKey }), otherAlgorithm: messageFrom({ ...key, algorithm: 'RS256', secret: pairOf('RS256').privateKey }),
      ended: messageFrom(key, { iat: now - 200, exp: now - 60 }), old: messageFrom(key, { iat: now - 400, exp: now + 4_000 }), notYet: messageFrom(key, { nbf: now + 600 }), fromTheFuture: messageFrom(key, { iat: now + 600, exp: now + 900 }), noEnd: messageFrom(key, { exp: undefined }), noStart: messageFrom(key, { iat: undefined }),
      otherAudience: messageFrom(key, { aud: 'https://other.test' }), noAudience: messageFrom(key, { aud: undefined }), otherOrganisation: messageFrom(key, { iss: rival.id }), theirKeyOurName: messageFrom({ ...theirs, issuer: acme.id }), theirKeyOurId: messageFrom({ ...theirs, id: key.id, issuer: acme.id }),
      noKey: messageFrom(key, {}, { kid: undefined }), unknownKey: messageFrom(key, {}, { kid: `y_${'z'.repeat(22)}` }), critical: messageFrom(key, {}, { crit: ['x'], x: 1 }), nonsense: 'a.b.c', empty: '',
    }
    for (const [why, message] of Object.entries(bad)) expect([why, (await swap(message)).status]).toEqual([why, 403])
    for (const claims of [{ sub: undefined }, { sub: '' }, { name: undefined }, { email: 'not an address' }]) expect([claims, (await swap(messageFrom(key, claims))).status]).not.toEqual([claims, 200])
    expect(await who(await enters(messageFrom(theirs)))).toMatchObject({ organisation: { id: rival.id } })
  })
  it('P01 takes a message with a one-time ID once, also when it is sent many times at the same moment', async () => {
    const message = messageFrom(key, { jti: 'only-once', sub: 'user-once' }), all = await Promise.all(Array.from({ length: 8 }, () => swap(message)))
    expect(all.filter((p) => p.status === 200)).toHaveLength(1)
    expect((await swap(message)).text).toContain('used already')
  })
  it('P01 makes one person of two first sign-ins at the same moment', async () => {
    const tokens = await Promise.all(Array.from({ length: 6 }, () => enters(messageFrom(key, { sub: 'user-fast', name: 'Fast' }))))
    expect(new Set((await Promise.all(tokens.map(who))).map((me) => me.person.id)).size).toBe(1)
  })
  it('P01 takes a public key that the customer made, of three kinds, and never the secret half', async () => {
    for (const algorithm of ['EdDSA', 'ES256', 'RS256'] as const) {
      const pair = pairOf(algorithm), publicKey = algorithm === 'ES256' ? pair.publicKey.export({ format: 'jwk' }) : pair.publicKey.export({ type: 'spki', format: 'pem' }).toString()
      const answer = await web.post('/v1/signing-keys', { name: algorithm, publicKey }, bearer(acme.boss.key)), made = Made.parse(answer.json)
      expect([made.algorithm, made.privateKey]).toEqual([algorithm, undefined])
      expect(await who(await enters(messageFrom({ ...made, secret: pair.privateKey })))).toMatchObject({ organisation: { id: acme.id } })
      for (const secret of [pair.privateKey.export({ type: 'pkcs8', format: 'pem' }).toString(), pair.privateKey.export({ format: 'jwk' })]) expect((await web.post('/v1/signing-keys', { name: 'x', publicKey: secret }, bearer(acme.boss.key))).text).toContain('secret half')
    }
    expect((await web.post('/v1/signing-keys', { name: 'x', publicKey: 'hello' }, bearer(acme.boss.key))).status).toBe(400)
    expect((await place.database.ask("select count(*)::int as n from signing_key where public_key like '%PRIVATE%'"))).toEqual([{ n: 0 }])
  })
  it('P03 ends every session of a key with the key, also that of an agent the person connected', async () => {
    const short = await makeKey(acme, 'Short'), token = await enters(messageFrom(short)), agent = z.object({ key: z.string() }).parse((await web.post('/v1/keys', { name: 'Agent', onlyReads: false }, bearer(token))).json).key
    expect((await web.get('/v1/me', bearer(agent))).status).toBe(200)
    expect((await web.get('/v1/signing-keys', bearer(acme.boss.key))).text).toContain(short.id)
    expect((await web.send('DELETE', `/v1/signing-keys/${short.id}`, undefined, bearer(acme.boss.key))).status).toBe(200)
    expect([(await web.get('/v1/me', bearer(token))).status, (await web.get('/v1/me', bearer(agent))).status, (await swap(messageFrom(short))).status]).toEqual([401, 401, 403])
    expect((await web.get('/v1/signing-keys', bearer(acme.boss.key))).text).not.toContain(short.id)
  })
  it('O03 lets only an administrator on our own page see, add or end a key, and nobody whom a key signed in', async () => {
    const token = await enters(messageFrom(key, { sub: 'user-chief', name: 'Chief' })), me = await who(token), member = await joins(office, acme, 'ben')
    good(await office.settings.setAdministrator(acme.boss.key, me.person.id, true))
    for (const other of [token, member.key]) for (const [method, path] of [['GET', ''], ['POST', ''], ['DELETE', `/${key.id}`]] as const) expect([method, (await web.send(method, `/v1/signing-keys${path}`, method === 'POST' ? { name: 'x' } : undefined, bearer(other))).status]).toEqual([method, 403])
    expect((await web.send('DELETE', `/v1/signing-keys/${key.id}`, undefined, bearer(rival.boss.key))).status).toBe(404)
    expect((await web.get('/v1/signing-keys', bearer(rival.boss.key))).text).not.toContain(key.id)
  })
  it('P09 keeps somebody out who was removed, until an administrator lets them back, and never takes two people for one by their address', async () => {
    const me = await who(await enters(messageFrom(key, { sub: 'user-gone', name: 'Gone', email: 'boss@acme.test' })))
    const shared = await acme.boss.send('share', { id: acme.shared, change: { kind: 'give', to: 'boss@acme.test', role: 'editor' }, changeId: acme.boss.changeId() })
    expect(shared).toMatchObject({ refused: 'invalid', message: saying('More than one person') })
    expect((await web.send('DELETE', `/v1/people/${me.person.id}`, undefined, bearer(acme.boss.key))).status).toBe(200)
    expect((await swap(messageFrom(key, { sub: 'user-gone', name: 'Gone' }))).text).toContain('removed this person')
    expect((await web.post(`/v1/people/${me.person.id}/back`, {}, bearer(acme.boss.key))).status).toBe(200)
    expect((await who(await enters(messageFrom(key, { sub: 'user-gone', name: 'Gone' })))).person.id).toBe(me.person.id)
  })
})
