import { createPrivateKey } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Refusal } from '@office/core'
import type { Office, Reply } from '@office/server'
import { Browser, type Page } from './browser.ts'
import { messageFrom, type Claims, type SigningKey } from './own-application.ts'
import { agentOf, Caller, company, emailOf, good, idIn, joins, makePlace, openOffice, saying, type Company, type Place } from './test-office.ts'

const bearer = (key: string): Readonly<Record<string, string>> => ({ authorization: `Bearer ${key}` }), day = 86_400_000
const Made = z.object({ id: z.string(), algorithm: z.enum(['EdDSA', 'ES256', 'RS256']), issuer: z.string(), audience: z.string(), privateKey: z.string() }), Me = z.object({ person: z.object({ id: z.string() }) }), In = z.object({ token: z.string(), endsAt: z.string() })
const here = { refused: 'not_allowed', message: saying('signed in to our own app') }, waits = { status: 'waiting_for_approval' }

describe('what an agent and a customer’s user may make and know', () => {
  let place: Place, office: Office, acme: Company, web: Browser, key: SigningKey, nia: Caller, ben: Caller, agent: Caller
  const swap = (claims: Claims): Promise<Page> => web.post('/v1/sign-in', { message: messageFrom(key, claims) }, { origin: 'http://localhost:4100' })
  const enters = async (claims: Claims = {}): Promise<z.infer<typeof In>> => { const page = await swap(claims); expect([page.status, page.text]).toEqual([200, page.text]); return In.parse(page.json) }
  const makesKey = (who: Caller): Promise<Page> => web.post('/v1/keys', { name: 'x', onlyReads: false }, bearer(who.key))
  const gives = (who: Caller, id: string, to: string, role = 'viewer') => who.send('share', { id, change: { kind: 'give', to, role }, changeId: who.changeId() })
  const shown = async (who: Caller, asked: Reply | Refusal): Promise<string> => (await web.get(`/v1/approvals/${idIn(good(asked), 'approvalUrl').split('/').at(-1) ?? ''}`, bearer(who.key))).text
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    web = new Browser(`http://127.0.0.1:${(await office.listen({ port: 0 })).port}`)
    acme = await company(office, 'acme')
    const { privateKey, ...made } = Made.parse((await web.post('/v1/signing-keys', { name: 'Customer app' }, bearer(acme.boss.key))).json)
    key = { ...made, secret: createPrivateKey(privateKey) }
    ben = await joins(office, acme, 'ben')
    agent = await agentOf(acme.boss)
    nia = new Caller(office, (await enters()).token)
  }, 240_000)
  afterAll(async () => { await office.close(); await place.drop() })

  it('P03 lets neither a customer’s user nor an agent make a key or connect an app, and says who can', async () => {
    for (const who of [nia, agent]) expect((await makesKey(who)).json).toEqual({ error: here })
    expect(await office.signIn.askFor(nia.key, { app: 'some-app', appName: 'Some app', kind: 'agent', onlyReads: true, resource: 'https://x.test/mcp', days: 90 })).toMatchObject(here)
    expect((await makesKey(ben)).status).toBe(200)
  })
  it('P01 P03 gives an agent’s key to the customer’s server that asks for it in the message it signs, and ends it with the signing key', async () => {
    const made = await enters({ agent: { name: 'Assistant', onlyReads: false } }), reads = await enters({ agent: { name: 'Reader', onlyReads: true } }), assistant = new Caller(office, made.token)
    expect(Math.round((Date.parse(made.endsAt) - Date.now()) / day)).toBe(90)
    const id = await nia.note('Nia’s own', ['x'])
    expect(await assistant.lines(id)).toEqual(['x'])
    expect(await new Caller(office, reads.token).tryEdit(id, [{ edit: 'deleteLine', at: 'L1' }])).toMatchObject({ refused: 'not_allowed' })
    expect(await gives(assistant, id, 'everyone')).toMatchObject(waits)
    expect((await makesKey(assistant)).json).toEqual({ error: here })
    expect((await swap({ agent: { name: '' } })).json).toMatchObject({ error: { refused: 'invalid' } })
    expect((await web.get('/v1/keys', bearer(nia.key))).text).toContain('Assistant')
    await place.database.ask('update session set ended_at = now() where signed_with is not null and kind = $1 and app_name = $2', ['agent', 'Reader'])
    expect((await web.get('/v1/me', bearer(reads.token))).status).toBe(401)
  })
  it('P05 shows email addresses only to people who are signed in to our own app', async () => {
    const id = await acme.boss.note('Shared', ['x'], acme.shared)
    good(await acme.boss.approve(await gives(acme.boss, id, Me.parse((await web.get('/v1/me', bearer(nia.key))).json).person.id, 'owner')))
    for (const path of ['/v1/people', `/v1/access/${id}`]) {
      expect((await web.get(path, bearer(acme.boss.key))).text).toContain('@')
      for (const who of [nia, agent]) {
        const page = await web.get(path, bearer(who.key))
        expect([page.status, page.text.includes('@'), /"id":"u_/.test(page.text)]).toEqual([200, false, true])
      }
    }
  })
  it('P05 answers an agent that shares the same for an address that exists and one that does not, and tells the person', async () => {
    const id = await acme.boss.note('By address', ['x']), known = await gives(agent, id, emailOf(acme, 'ben')), unknown = await gives(agent, id, 'nobody@acme.test')
    expect([known, unknown]).toEqual([expect.objectContaining(waits), expect.objectContaining(waits)])
    expect(await shown(acme.boss, unknown)).toContain('Nobody in this organisation')
    expect(await acme.boss.approve(unknown)).toMatchObject({ refused: 'not_found' })
    expect(await ben.send('fetch', { id })).toMatchObject({ refused: 'not_found' })
    good(await acme.boss.approve(known))
    expect(await ben.lines(id)).toEqual(['x'])
  })
  it('P05 tells a customer’s user nothing about an address before they have said yes to sharing', async () => {
    const origin = await acme.boss.note('Origin', ['slide']), to = [emailOf(acme, 'ben'), 'nobody@acme.test'] as const
    await acme.boss.edit(origin, [{ edit: 'setSecret', at: 'L1', text: 'only for us' }])
    good(await acme.boss.approve(await gives(acme.boss, origin, Me.parse((await web.get('/v1/me', bearer(nia.key))).json).person.id, 'editor')))
    const own = await nia.note('From Nia', ['x']), copy = idIn(await nia.do('create', { type: 'document', title: 'From Nia', from: origin })), removes = (address: string) => nia.send('share', { id: own, change: { kind: 'remove', from: address }, changeId: nia.changeId() })
    const unnamed = async (asked: Reply | Refusal): Promise<string> => to.reduce((text, address) => text.replaceAll(address, '…'), await shown(nia, asked)).replace(/"endsAt":"[^"]*"/, '')
    for (const asks of [(address: string) => gives(nia, own, address), (address: string) => gives(nia, copy, address, 'editor'), removes]) expect(await unnamed(await asks(to[0]))).toBe(await unnamed(await asks(to[1])))
    expect(await nia.approve(await gives(nia, copy, to[0], 'editor'))).toMatchObject({ refused: 'not_allowed' })
    expect(await ben.send('fetch', { id: copy })).toMatchObject({ refused: 'not_found' })
    good(await nia.approve(await gives(nia, own, to[0])))
    expect(await ben.lines(own)).toEqual(['x'])
    expect(await nia.approve(await gives(nia, own, to[1]))).toMatchObject({ refused: 'not_found' })
  })
})
