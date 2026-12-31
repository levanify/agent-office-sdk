import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { giving } from '@office/core'
import { Browser, type Page } from './browser.ts'
import { LivePerson, overTheWire } from './live-person.ts'
import {
  agentOf,
  comesIn,
  company,
  everybodyIn,
  good,
  idIn,
  joins,
  makePlace,
  openOffice,
  peopleOf,
  personIn,
  principalOf,
  whomOf,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const line = (text: string) => [{ edit: 'insertLine', after: 'start', line: { text } }]
const Results = Schema.Struct({ results: Schema.Array(giving({ id: Schema.String })) })

describe('people, groups, organisations and agents of Agent Access', () => {
  let place: Place, office: Office, origin: string, acme: Company, rival: Company, ben: Caller, mia: Caller
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'acme')
    rival = await company(office, 'rival')
    ben = await joins(office, acme, 'ben')
    mia = await joins(office, acme, 'mia')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const make = async (title: string, who = acme.boss): Promise<string> => who.note(title, [`words of ${title}`])
  const asks = (who: Caller, method: string, id: string, body?: unknown): Promise<Page> =>
    new Browser(origin).send(method, `/v1/sharing/${id}`, body, who.shows)
  const shares = async (id: string, principal: string, role = 'viewer'): Promise<void> => {
    const { status, text } = await asks(acme.boss, 'POST', id, { principal, role })
    expect([status, text.length > 0]).toEqual([200, true])
  }
  const sees = async (who: Caller, id: string): Promise<boolean> =>
    !('refused' in (await who.send('fetch', { id, what: 'content' })))
  const found = async (who: Caller, query: string): Promise<readonly string[]> => [
    ...new Set(Schema.decodeUnknownSync(Results)(await who.do('search', { query })).results.map(({ id }) => id)),
  ]
  const opens = async (who: Caller, id: string): Promise<LivePerson> => {
    const answer = await new Browser(origin).post('/v1/ticket', {}, who.shows),
      { ticket } = Schema.decodeUnknownSync(Schema.Struct({ ticket: Schema.String }))(answer.json),
      live = new LivePerson((hear) => overTheWire(`${origin.replace('http', 'ws')}/live`, hear))
    live.say({ kind: 'hello', id, ticket })
    await live.next('welcome')
    return live
  }

  it('P02 shares a file with a person, a group and the whole organisation, and each takes only that way in back', async () => {
    const id = await make('Three ways'),
      group = peopleOf(office).group('Deal team', acme.id, personIn(acme, 'mia'))
    expect([await sees(ben, id), await sees(mia, id)]).toEqual([false, false])
    await shares(id, whomOf(acme, 'ben'), 'editor')
    expect([await sees(ben, id), await sees(mia, id)]).toEqual([true, false])
    await shares(id, group)
    expect([await sees(ben, id), await sees(mia, id)]).toEqual([true, true])
    expect(await mia.tryEdit(id, line('by mia'))).toMatchObject({ refused: 'not_allowed' })
    await asks(acme.boss, 'DELETE', id, { principal: group })
    expect(await sees(mia, id)).toBe(false)
    await shares(id, everybodyIn(acme))
    const late = await joins(office, acme, 'late')
    expect([await sees(mia, id), await sees(late, id), await sees(rival.boss, id)]).toEqual([true, true, false])
  })
  it('P04 answers somebody who may not open a file as if there were none, and shares with nobody of another organisation', async () => {
    const id = await make('Not yours'),
      none = `a_${'z'.repeat(22)}`
    for (const who of [ben, rival.boss]) {
      const [there, not] = [await asks(who, 'GET', id), await asks(who, 'GET', none)]
      expect([there.status, there.text]).toEqual([not.status, not.text])
    }
    const principal = whomOf(rival, 'boss'),
      { status } = await asks(acme.boss, 'POST', id, { principal, role: 'viewer' })
    expect(status).toBeGreaterThanOrEqual(400)
    expect(await sees(rival.boss, id)).toBe(false)
  })
  it('T06 lets an agent of one organisation find nothing of another one and nothing that its person has alone', async () => {
    const people = peopleOf(office),
      both = await joins(office, acme, 'both')
    people.join(personIn(acme, 'both'), rival.id)
    const there = comesIn(office, personIn(acme, 'both'), rival.id),
      alone = comesIn(office, personIn(acme, 'both'), `alone:${personIn(acme, 'both')}`),
      files = [await make('Walrus here', both), await make('Walrus there', there), await make('Walrus alone', alone)],
      agent = await agentOf(both)
    expect(await found(agent, 'walrus')).toEqual(files.slice(0, 1))
    expect([await sees(agent, files[1] ?? ''), await sees(agent, files[2] ?? '')]).toEqual([false, false])
    expect(await found(alone, 'walrus')).toEqual(files.slice(2))
    expect((await asks(alone, 'POST', files[2] ?? '', { principal: everybodyIn(acme), role: 'viewer' })).status).toBe(
      400,
    )
  })
  it('T06 lets an agent that only reads read, and lets no agent share', async () => {
    const id = await make('For agents'),
      [reads, writes] = [await agentOf(acme.boss, true), await agentOf(acme.boss)]
    expect(await sees(reads, id)).toBe(true)
    expect(await reads.tryEdit(id, line('by an agent'))).toMatchObject({ refused: 'not_allowed' })
    expect(await reads.send('create', { type: 'document', title: 'x', changeId: reads.changeId() })).toMatchObject({
      refused: 'not_allowed',
    })
    await writes.edit(id, line('by an agent'))
    for (const agent of [reads, writes]) {
      expect((await asks(agent, 'POST', id, { principal: whomOf(acme, 'ben'), role: 'viewer' })).status).toBe(403)
      const change = { kind: 'give', to: whomOf(acme, 'ben'), role: 'viewer' }
      expect(await agent.send('share', { id, change, changeId: agent.changeId() })).toMatchObject({
        refused: 'not_allowed',
      })
    }
    expect(await sees(ben, id)).toBe(false)
  })
  it('P03 ends an open line at once when the share is taken away here, and soon when Agent Access removes the person or the agent', async () => {
    const id = await make('Open while it ends'),
      zoe = await joins(office, acme, 'zoe'),
      people = peopleOf(office)
    await shares(id, whomOf(acme, 'ben'))
    await shares(id, whomOf(acme, 'zoe'))
    const now = await opens(ben, id),
      soon = await opens(zoe, id),
      agent = await agentOf(acme.boss),
      agents = await opens(agent, id)
    expect((await asks(acme.boss, 'DELETE', id, { principal: await principalOf(ben) })).status).toBe(200)
    expect(await now.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    const began = Date.now()
    people.leave(personIn(acme, 'zoe'), acme.id)
    people.disallow(agent.shows['authorization']?.replace('Bearer ', '') ?? '')
    await Promise.all([soon.next('closed'), agents.next('closed')])
    expect(Date.now() - began).toBeLessThan(15_000)
    expect([await sees(zoe, id), await sees(agent, id), await sees(acme.boss, id)]).toEqual([false, false, true])
  }, 60_000)
  it('P01 says that it cannot ask now while Agent Access is away, and goes on when it is back', async () => {
    const people = peopleOf(office),
      id = await make('While it was away')
    people.away = true
    expect(await ben.send('fetch', { id })).toMatchObject({ refused: 'again' })
    people.away = false
    expect(await sees(acme.boss, id)).toBe(true)
  })
  it('O03 lets only somebody with the file share it, and an administrator only what is theirs', async () => {
    const id = idIn(await ben.do('create', { type: 'document', title: 'Private to Ben' }))
    expect((await asks(acme.boss, 'GET', id)).status).toBe(404)
    expect((await asks(ben, 'GET', id)).status).toBe(200)
    expect(good(await office.settings.me(acme.boss.key)).administrator).toBe(true)
  })
})
