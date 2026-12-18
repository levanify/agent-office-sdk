import { createPrivateKey } from 'node:crypto'
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { z } from 'zod'
import { Browser } from './browser.ts'
import { messageFrom } from './own-application.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import { company, comesBack, good, holding, joins, makePlace, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const Made = z.object({ id: z.string(), algorithm: z.enum(['EdDSA', 'ES256', 'RS256']), issuer: z.string(), audience: z.string(), privateKey: z.string() }), In = z.object({ token: z.string() })
describe('who looks after an organisation', () => {
  let place: Place, office: Office, acme: Company, web: Browser, name: string
  const turn = { number: 0 }
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    office = openOffice(place, { origin: `http://127.0.0.1:${port}` })
    await office.listen({ port })
    web = new Browser(`http://127.0.0.1:${port}`)
  }, 60_000)
  beforeEach(async () => { name = `acme${++turn.number}`; acme = await company(office, name) })
  afterAll(async () => { await office.close(); await place.drop() })
  const idOf = async (who: Caller): Promise<string> => good(await office.settings.me(who.key)).person.id
  const signedIn = async (subject: string): Promise<string> => {
    const { privateKey, ...made } = Made.parse((await web.post('/v1/signing-keys', { name: 'CRM' }, { authorization: `Bearer ${acme.boss.key}` })).json)
    const { token } = In.parse((await web.post('/v1/sign-in', { message: messageFrom({ ...made, secret: createPrivateKey(privateKey) }, { sub: subject }) })).json)
    return good(await office.settings.me(token)).person.id
  }
  const refusal = { refused: 'invalid', message: saying('last administrator') }
  const isLookedAfter = async (): Promise<boolean> => good(await office.settings.me(acme.boss.key)).administrator

  it('O03 does not count somebody who can only come in through another application as the last administrator', async () => {
    const boss = await idOf(acme.boss), chief = await signedIn('user-chief')
    good(await office.settings.setAdministrator(acme.boss.key, chief, true))
    expect(await office.settings.setAdministrator(acme.boss.key, boss, false)).toMatchObject(refusal)
    expect(await office.settings.removePerson(acme.boss.key, boss)).toMatchObject(refusal)
    expect(await office.settings.setAdministrator(acme.boss.key, chief, false)).toBe(true)
    expect(await isLookedAfter()).toBe(true)
  })
  it('O03 leaves an administrator what they are when they accept an ordinary invitation', async () => {
    const again = good(await office.settings.invite(acme.boss.key, `boss@${name}.test`, false)), joined = await place.database.ask('select joined_at from member where person_id = $1', [await idOf(acme.boss)])
    const { arrival } = await office.signIn.arrive({ issuer: 'https://test', subject: `boss@${name}`, email: `boss@${name}.test`, emailChecked: true, name: 'boss' })
    expect(await office.signIn.acceptInvite(arrival, again.key)).toBe(acme.id)
    expect(await isLookedAfter()).toBe(true)
    expect(await place.database.ask('select joined_at from member where person_id = $1', [await idOf(acme.boss)])).toEqual(joined)
  })
  it('O03 makes nobody an administrator again who was removed and invited as an ordinary person', async () => {
    const eva = await joins(office, acme, 'eva'), id = await idOf(eva)
    good(await office.settings.setAdministrator(acme.boss.key, id, true))
    good(await office.settings.removePerson(acme.boss.key, id))
    const back = await joins(office, acme, 'eva')
    expect(good(await office.settings.me(back.key)).administrator).toBe(false)
  })
  it('O03 keeps one of two administrators who take it from each other at the same moment', async () => {
    const zed = await joins(office, acme, 'zed'), [boss, other] = [await idOf(acme.boss), await idOf(zed)]
    good(await office.settings.setAdministrator(acme.boss.key, other, true))
    const paused = await pausedAfter(place, 'update', 'member', 'old.administrator and not new.administrator'), first = office.settings.setAdministrator(zed.key, boss, false)
    await paused.reached()
    const second = office.settings.removePerson(acme.boss.key, other)
    await waitsOrEnds(place, second)
    await paused.goOn()
    expect([await first, await second]).toMatchObject([true, refusal])
    await paused.drop()
    good(await office.settings.setAdministrator(zed.key, boss, true))
    good(await office.settings.removePerson(acme.boss.key, other))
    expect(good(await office.settings.people(acme.boss.key))).toEqual(holding({ id: boss, administrator: true }))
    expect(await comesBack(office, acme, 'zed')).toBeUndefined()
  })
  it('O03 has the database itself refuse every change that would leave nobody', async () => {
    for (const change of ['set administrator = false', 'set left_at = now()', 'set administrator = false, left_at = now()']) await expect(place.database.ask(`update member ${change} where administrator`)).rejects.toMatchObject({ message: 'last_administrator' })
    expect(await isLookedAfter()).toBe(true)
  })
  it('O03 lets any administrator end a signing key, with every session it opened, whoever made the key', async () => {
    const deputy = await joins(office, acme, 'deputy')
    good(await office.settings.setAdministrator(acme.boss.key, await idOf(deputy), true))
    const { id } = good(await office.settings.addSigningKey(acme.boss.key, 'Lost laptop', undefined))
    expect(await office.settings.endSigningKey(deputy.key, id)).toBe(true)
    expect(good(await office.settings.signingKeys(deputy.key)).map((k) => k.id)).not.toContain(id)
  })
})
