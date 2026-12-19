import { createPrivateKey } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { z } from 'zod'
import { Browser, type Page } from '../server/browser.ts'
import { messageFrom } from '../server/own-application.ts'
import { agentOf, anyText, company, good, joins, makePlace, openOffice, saying, type Caller, type Company, type Place } from '../server/test-office.ts'

const hidden = 'Plumgarden', Made = z.object({ id: z.string(), algorithm: z.enum(['EdDSA', 'ES256', 'RS256']), issuer: z.string(), audience: z.string(), privateKey: z.string() })

describe('who sees what an organisation uses, and who brings a closed one back', () => {
  let place: Place, office: Office, origin: string, acme: Company, rival: Company, ben: Caller, former: Caller
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`; office = openOffice(place, { origin }); await office.listen({ port })
    acme = await company(office, 'acme'); rival = await company(office, 'rival')
    ben = await joins(office, acme, 'ben', 'editor'); former = await joins(office, acme, 'former', 'editor')
    const people = good(await office.settings.people(acme.boss.key)), id = people.find((p) => p.name === 'former')?.id ?? ''
    good(await office.settings.setAdministrator(acme.boss.key, id, true))
    good(await office.settings.setAdministrator(acme.boss.key, id, false))
    good(await office.settings.removePerson(acme.boss.key, id))
    await place.database.ask('update member set administrator = true where person_id = $1', [id])
    await place.database.ask('update organisation set name = $2 where id = $1', [acme.id, hidden])
    for (const title of ['One', 'Two', 'Three']) await acme.boss.note(title, [], acme.shared)
  }, 120_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const arrives = (name: string, where: string) => office.signIn.arrive({ issuer: 'https://test', subject: `${name}@${where}`, email: `${name}@${where}.test`, emailChecked: true, name })
  const asks = (key: string | undefined, path = '/v1/organisation', more: Readonly<Record<string, string>> = {}): Promise<Page> => new Browser(origin).get(path, { ...(key === undefined ? {} : { authorization: `Bearer ${key}` }), ...more })

  it('P04 shows the plan and its use to an administrator of that organisation on our own page, and to nobody else', async () => {
    const web = new Browser(origin), made = Made.parse((await web.post('/v1/signing-keys', { name: 'Customer app' }, { authorization: `Bearer ${acme.boss.key}` })).json)
    const { token } = z.object({ token: z.string() }).parse((await web.post('/v1/sign-in', { message: messageFrom({ ...made, secret: createPrivateKey(made.privateKey) }) })).json)
    expect((await asks(acme.boss.key)).json).toMatchObject({ files: { used: 3 }, people: { used: 3 } })
    const tries: readonly (readonly [string, string | undefined, number])[] = [
      ['nobody', undefined, 401], ['a guessed key', `ow_${'0'.repeat(64)}`, 401], ['somebody who left', former.key, 401], ['a member', ben.key, 403], ['an agent of the administrator', (await agentOf(acme.boss)).key, 403],
      ['a reading agent of the administrator', (await agentOf(acme.boss, true)).key, 403], ['an agent of a member', (await agentOf(ben)).key, 403], ['a person whom a customer signed in', token, 403],
    ]
    for (const [name, key, status] of tries) {
      const { status: got, text, json } = await asks(key)
      expect([name, got, json]).toEqual([name, status, { error: { refused: status === 401 ? 'no_session' : 'not_allowed', message: anyText() } }])
      expect([name, text.includes(hidden)]).toEqual([name, false])
    }
  })
  it('P04 shows an administrator of another organisation only their own, whichever one the request names', async () => {
    const own = (await asks(rival.boss.key)).json
    expect(own).toMatchObject({ files: { used: 0 }, people: { used: 1 } })
    for (const of of [acme.id, hidden, `${acme.id}'--`]) {
      for (const name of ['organisation', 'id', 'of']) expect((await asks(rival.boss.key, `/v1/organisation?${new URLSearchParams({ [name]: of }).toString()}`)).json).toEqual(own)
      expect((await asks(rival.boss.key, `/v1/organisation/${encodeURIComponent(of)}`)).status).toBe(404)
    }
    expect((await asks(rival.boss.key, '/v1/organisation', { 'x-office-organisation': acme.id })).json).toEqual(own)
  })

  const sendsBack = (arrival: unknown, organisation: unknown, headers: Readonly<Record<string, string>> = {}): Promise<Page> => new Browser(origin).post('/sign-in/back', { arrival, organisation }, headers)
  const state = async (): Promise<unknown> => place.database.ask('select o.closed_for, o.closed_at, o.closed_by, (select count(*)::int from session s where s.organisation_id = o.id) as sessions from organisation o where o.id = any ($1) order by o.id', [[acme.id, rival.id]])
  it('P04 brings a closed organisation back for nobody but its administrators, and tells the others nothing about it', async () => {
    const bossBefore = await arrives('boss', 'acme'), asAgent = await agentOf(acme.boss), where = acme.id.toLowerCase()
    good(await office.settings.deleteOrganisation(acme.boss.key, hidden, new Date()))
    const before = await state(), nowhere = `o_${'z'.repeat(acme.id.length - 2)}`, rivals = await arrives('boss', 'rival'), stranger = await arrives('stranger', 'nowhere'), member = await arrives('ben', where), left = await arrives('former', where), used = await arrives('boss', 'acme'), old = await arrives('boss', 'acme')
    for (const who of [rivals, stranger, left]) expect(await office.signIn.closed(who.arrival)).toEqual([])
    const another = await office.signIn.foundOrganisation(used.arrival, 'Another'), second = good(await office.signIn.choose(used.arrival, typeof another === 'string' ? another : ''))
    good(await office.signIn.start(used.arrival, second.print))
    await place.database.ask("update arrival set ends_at = now() - interval '1 second' where key_print = encode(sha256(convert_to($1, 'utf8')), 'hex')", [old.arrival])
    const atAll = (await sendsBack(rivals.arrival, nowhere)).text, tries: readonly (readonly [string, unknown, unknown])[] = [
      ['an administrator of another one', rivals.arrival, acme.id], ['somebody who belongs nowhere', stranger.arrival, acme.id], ['a member', member.arrival, acme.id], ['an administrator who left', left.arrival, acme.id],
      ['a page that was used', used.arrival, acme.id], ['a page that is too old', old.arrival, acme.id], ['a guessed page', `ar_${'0'.repeat(43)}`, acme.id], ['no page', '', acme.id],
      ['a web key as the page', acme.boss.key, acme.id], ['the key of an agent as the page', asAgent.key, acme.id], ['its name', bossBefore.arrival, hidden], ['its ID in other letters', bossBefore.arrival, acme.id.toUpperCase()],
      ['a pattern for all', bossBefore.arrival, '%'], ['nothing', bossBefore.arrival, ''], ['one that is not closed', rivals.arrival, rival.id], ['an open one of others', bossBefore.arrival, rival.id],
    ]
    for (const [name, arrival, organisation] of tries) {
      const { status, text, headers } = await sendsBack(arrival, organisation, { authorization: `Bearer ${rival.boss.key}`, cookie: `office=${acme.boss.key}` })
      expect([name, status, text, headers.has('set-cookie')]).toEqual([name, 403, atAll, false])
    }
    expect((await sendsBack([rivals.arrival], { id: acme.id })).status).toBe(400)
    expect((await new Browser(origin).get(`/v1/me`, { authorization: `Bearer ${rival.boss.key}` })).text).not.toContain(hidden)
    expect(await state()).toEqual(before)
    for (const key of [acme.boss.key, ben.key]) expect((await asks(key)).json).toMatchObject({ error: { refused: 'closed', message: saying(hidden) } })
    expect((await asks(former.key)).text).not.toContain(hidden)

    for (const why of ['ended', 'moved', 'copying', 'arriving', 'deleting']) {
      await place.database.ask('update organisation set closed_for = $2 where id = $1', [acme.id, why])
      expect([why, (await sendsBack(bossBefore.arrival, acme.id)).status]).toEqual([why, 403])
    }
    await place.database.ask("update organisation set closed_for = 'asked', closed_at = closed_at - interval '30 days' where id = $1", [acme.id])
    expect((await sendsBack(bossBefore.arrival, acme.id)).status).toBe(403)
    await place.database.ask("update organisation set closed_at = closed_at + interval '30 days' where id = $1", [acme.id])
    expect((await sendsBack(bossBefore.arrival, acme.id)).status).toBe(200)
    expect((await sendsBack(bossBefore.arrival, acme.id)).status).toBe(403)
    expect((await asks(ben.key, '/v1/me')).status).toBe(200)
  }, 60_000)
})
