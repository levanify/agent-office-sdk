import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { keyFrom, type Office } from '@office/server'
import { Browser, type Page } from '../server/browser.ts'
import {
  comesIn,
  headersOf,
  leaves,
  personIn,
  peopleOf,
  agentOf,
  anyText,
  company,
  good,
  joins,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from '../server/test-office.ts'

const hidden = 'Plumgarden',
  guessed = keyFrom({ authorization: `Bearer ${'0'.repeat(64)}` })

describe('who sees what an organisation uses, and who brings a closed one back', () => {
  let place: Place, office: Office, origin: string, acme: Company, rival: Company, ben: Caller, former: Caller
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, hidden)
    rival = await company(office, 'rival')
    ben = await joins(office, acme, 'ben', 'editor')
    former = await joins(office, acme, 'former', 'editor')
    peopleOf(office).join(personIn(acme, 'former'), acme.id, 'admin')
    expect(good(await office.settings.me(former.key)).administrator).toBe(true)
    await leaves(office, acme, 'former')
    for (const title of ['One', 'Two', 'Three']) await acme.boss.note(title, [], acme.shared)
  }, 120_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const asks = (
    key: string | undefined,
    path = '/v1/organisation',
    more: Readonly<Record<string, string>> = {},
  ): Promise<Page> => new Browser(origin).get(path, { ...(key === undefined ? {} : headersOf(key)), ...more })

  it('P04 shows the plan and its use to an administrator of that organisation on our own page, and to nobody else', async () => {
    expect((await asks(acme.boss.key)).json).toMatchObject({ files: { used: 3 } })
    const tries: readonly (readonly [string, string | undefined, number])[] = [
      ['nobody', undefined, 401],
      ['a guessed key', guessed, 401],
      ['somebody who left', former.key, 401],
      ['a member', ben.key, 403],
      ['an agent of the administrator', (await agentOf(acme.boss)).key, 403],
      ['a reading agent of the administrator', (await agentOf(acme.boss, true)).key, 403],
      ['an agent of a member', (await agentOf(ben)).key, 403],
    ]
    for (const [name, key, status] of tries) {
      const { status: got, text, json } = await asks(key)
      expect([name, got, json]).toEqual([
        name,
        status,
        { error: { refused: status === 401 ? 'no_session' : 'not_allowed', message: anyText() } },
      ])
      expect([name, text.includes(hidden)]).toEqual([name, false])
    }
  })
  it('P04 shows an administrator of another organisation only their own, whichever one the request names', async () => {
    const own = (await asks(rival.boss.key)).json
    expect(own).toMatchObject({ files: { used: 0 } })
    for (const of of [acme.id, hidden, `${acme.id}'--`]) {
      for (const name of ['organisation', 'id', 'of'])
        expect(
          (await asks(rival.boss.key, `/v1/organisation?${new URLSearchParams({ [name]: of }).toString()}`)).json,
        ).toEqual(own)
      expect((await asks(rival.boss.key, `/v1/organisation/${encodeURIComponent(of)}`)).status).toBe(404)
    }
    expect((await asks(rival.boss.key, '/v1/organisation', { 'x-office-organisation': acme.id })).status).toBe(401)
  })

  const sendsBack = (who: Caller | undefined): Promise<Page> =>
    new Browser(origin).post('/organisation/back', new URLSearchParams({ organisation: acme.id }), who?.shows ?? {})
  const state = async (): Promise<unknown> =>
    place.database.ask('select closed_for, closed_at, closed_by from organisation where id = any ($1) order by id', [
      [acme.id, rival.id],
    ])
  it('P04 brings a closed organisation back for nobody but its administrators, and tells the others nothing about it', async () => {
    const agent = await agentOf(acme.boss)
    good(await office.settings.deleteOrganisation(acme.boss.key, hidden, new Date()))
    const before = await state(),
      stranger = peopleOf(office).person('stranger').id,
      boss = comesIn(office, personIn(acme, 'boss'), acme.id)
    const tries: readonly (readonly [string, Caller | undefined, number])[] = [
      ['nobody', undefined, 303],
      ['an administrator of another one', rival.boss, 303],
      ['somebody who belongs nowhere', comesIn(office, stranger, acme.id), 303],
      ['a member', ben, 403],
      ['an administrator who left', former, 303],
      ['an agent of the administrator', agent, 303],
    ]
    for (const [name, who, status] of tries) {
      const page = await sendsBack(who)
      expect([name, page.status]).toEqual([name, status])
      expect([name, page.text.includes(hidden)]).toEqual([name, who === ben])
      expect([name, await state()]).toEqual([name, before])
    }
    expect((await new Browser(origin).get('/v1/me', rival.boss.shows)).text).not.toContain(hidden)
    for (const { key } of [acme.boss, ben])
      expect((await asks(key)).json).toMatchObject({ error: { refused: 'closed', message: saying(hidden) } })
    expect((await asks(former.key)).text).not.toContain(hidden)

    for (const why of ['ended', 'moved', 'copying', 'arriving', 'deleting']) {
      await place.database.ask('update organisation set closed_for = $2 where id = $1', [acme.id, why])
      expect([why, (await sendsBack(boss)).status]).toEqual([why, 403])
    }
    await place.database.ask(
      "update organisation set closed_for = 'asked', closed_at = closed_at - interval '30 days' where id = $1",
      [acme.id],
    )
    expect((await sendsBack(boss)).status).toBe(403)
    await place.database.ask("update organisation set closed_at = closed_at + interval '30 days' where id = $1", [
      acme.id,
    ])
    expect((await sendsBack(boss)).headers.get('location')).toBe('/')
    expect((await asks(ben.key, '/v1/me')).status).toBe(200)
  }, 60_000)
})
