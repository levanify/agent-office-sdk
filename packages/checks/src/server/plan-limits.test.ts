import { isRefusal, type Refusal } from '@office/core'
import type { Office, PlanOptions, Reply } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Browser } from './browser.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import { agentOf, company, good, idIn, joins, makePlace, numberIn, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const trial = { name: 'trial', files: 2, people: 3, agentWork: 3, requests: 40, days: 14 }, create = (title: string, changeId: string, into: string) => ({ type: 'document', title, changeId, in: into })
const full = (part: string) => ({ refused: 'not_allowed', message: saying(part) }), usedUp = (part: string) => ({ refused: 'too_many', message: saying(part) })

describe('V06 a server with plans', () => {
  let place: Place, office: Office
  const open = (more: Partial<PlanOptions> = {}): Office => openOffice(place, { plans: { trial, ...more } })
  const rowsOf = async (its: Company, table: string): Promise<number> => Number((await place.database.ask(`select count(*)::int as n from ${table} where organisation_id = $1`, [its.id]))[0]?.['n'])
  const used = async (its: Company): Promise<unknown> => (await place.database.ask('select used from agent_work where organisation_id = $1', [its.id]))[0]?.['used'] ?? 0
  const change = (its: Company, what: string): Promise<unknown> => place.database.ask(`update plan set ${what} where organisation_id = $1`, [its.id])
  beforeAll(async () => { place = await makePlace(); office = open() }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  async function bothAtOnce(table: string, its: Company, first: () => Promise<unknown>, second: () => Promise<unknown>): Promise<readonly [unknown, unknown]> {
    const pause = await pausedAfter(place, 'insert', table, `new.organisation_id = '${its.id}'`), one = first()
    await pause.reached()
    const two = second()
    await waitsOrEnds(place, two)
    await pause.goOn()
    const both = [await one, await two] as const
    await pause.drop()
    return both
  }

  it('V06 gives the last free file to exactly one of two who create at the same moment, and names the limit to the other', async () => {
    const its = await company(office, 'two-files'), { boss, shared } = its, ben = await joins(office, its, 'ben', 'editor')
    await boss.note('First', ['one'], shared)
    const [one, two] = await bothAtOnce('artifact', its, () => boss.send('create', create('Second', boss.changeId(), shared)), () => ben.send('create', create('Third', ben.changeId(), shared)))
    expect(isRefusal(one)).toBe(false)
    expect(two).toMatchObject(full('room for 2 files'))
    expect(await rowsOf(its, 'artifact')).toBe(2)
  })
  it('V06 shows an administrator the plan and what is used of it, and nobody else', async () => {
    const its = await company(office, 'shown'), ben = await joins(office, its, 'ben', 'editor'), { port } = await office.listen({ port: 0 })
    const asks = async (who: Caller): Promise<unknown> => (await new Browser(`http://127.0.0.1:${port}`).send('GET', '/v1/organisation', undefined, { authorization: `Bearer ${who.key}` })).json
    await its.boss.note('First', ['one'], its.shared)
    await (await agentOf(its.boss)).do('search', { query: 'one' })
    const shown = await asks(its.boss)
    expect(shown).toMatchObject({ plan: 'trial', files: { used: 1, most: 2 }, people: { used: 2, most: 3 }, agentWork: { used: Number(await used(its)), most: 3 } })
    expect(shown).toHaveProperty('endsAt')
    expect(await asks(ben)).toMatchObject({ error: { refused: 'not_allowed' } })
    await change(its, 'files = null, ends_at = null')
    expect(await asks(its.boss)).toMatchObject({ files: { used: 1 } })
    expect(await asks(its.boss)).not.toHaveProperty('files.most')
    expect(await asks(its.boss)).not.toHaveProperty('endsAt')
  })
  it('V06 counts the question of a view inside a chat only when something has changed', async () => {
    const its = await company(office, 'looks-on'), agent = await agentOf(its.boss), id = idIn(await its.boss.do('create', { type: 'spreadsheet', title: 'Budget' })), before = Number(await used(its)), first = await agent.do('fetch', { id, what: 'view', place: 'Sheet1!A1' })
    expect(Number(await used(its)) - before).toBe(1)
    for (let i = 0; i < 4; i++) expect(await agent.do('fetch', { id, what: 'view', place: 'Sheet1!A1', since: numberIn(first) })).not.toHaveProperty('view')
    expect(Number(await used(its)) - before).toBe(1)
  })
  it('V06 counts what is open to people and not the bin, refuses to bring a file back when it is full, and gives a repeated request its first answer', async () => {
    const { boss, shared } = await company(office, 'bin'), first = await boss.note('First', ['one'], shared), changeId = boss.changeId(), second = await boss.do('create', create('Second', changeId, shared))
    expect(idIn(await boss.do('create', create('Second', changeId, shared)))).toBe(idIn(second))
    good(await boss.approve(await boss.send('delete', { id: first, changeId: boss.changeId() })))
    await boss.note('Third', [], shared)
    expect(await boss.send('restore', { id: first, baseRevision: 0, changeId: boss.changeId() })).toMatchObject(full('room for 2 files'))
    expect(await boss.lines(idIn(second))).toEqual([])
  })
  it('V06 takes nothing away when a plan becomes smaller than what is there', async () => {
    const its = await company(office, 'smaller'), { boss, shared } = its, id = await boss.note('First', ['one'], shared)
    await boss.note('Second', [], shared)
    await change(its, 'files = 1, people = 1')
    await boss.edit(id, [{ edit: 'insertLine', after: 'start', line: { text: 'zero' } }])
    expect(await boss.lines(id)).toEqual(['zero', 'one'])
    expect(await boss.send('create', create('Third', boss.changeId(), shared))).toMatchObject(full('room for 1 files'))
  })
  it('V06 lets exactly one of two people in who accept the last place at the same moment', async () => {
    const its = await company(office, 'people')
    await joins(office, its, 'ben')
    const arrives = async (name: string): Promise<() => Promise<string | Refusal>> => {
      const { key } = good(await office.settings.invite(its.boss.key, `${name}@people.test`, false)), { arrival } = await office.signIn.arrive({ issuer: 'https://test', subject: `${name}@people`, email: `${name}@people.test`, emailChecked: true, name })
      return () => office.signIn.acceptInvite(arrival, key)
    }
    const cara = await arrives('cara'), dan = await arrives('dan'), [one, two] = await bothAtOnce('member', its, cara, dan)
    expect(one).toBe(its.id)
    expect(two).toMatchObject(full('room for 3 people'))
    expect(await office.settings.invite(its.boss.key, 'eve@people.test', false)).toMatchObject(full('room for 3 people'))
    expect(await rowsOf(its, 'member')).toBe(3)
  })

  const search = (its: Caller): Promise<Reply | Refusal> => its.send('search', { query: 'plan' })
  it('V06 gives the last step of the day to one of two agents, counts a repeated request once, and leaves people alone', async () => {
    const its = await company(office, 'agents'), { boss, shared } = its, id = await boss.note('Plan', ['one'], shared), agent = await agentOf(boss), other = await agentOf(boss), changeId = agent.changeId()
    expect(await used(its)).toBe(0)
    await agent.do('create', create('By an agent', changeId, shared))
    expect(await agent.send('create', create('By an agent', changeId, shared))).not.toHaveProperty('refused')
    expect(await used(its)).toBe(1)
    good(await search(agent))
    const pause = await pausedAfter(place, 'update', 'agent_work', `new.organisation_id = '${its.id}' and new.used = 3`), one = search(agent)
    await pause.reached()
    const two = search(other)
    await waitsOrEnds(place, two)
    await pause.goOn()
    expect(isRefusal(await one)).toBe(false)
    expect(await two).toMatchObject(usedUp('3 steps of agent work a day'))
    await pause.drop()
    expect(await used(its)).toBe(3)
    expect(await agent.send('create', create('By an agent', changeId, shared))).not.toHaveProperty('refused')
    expect(await boss.lines(id)).toEqual(['one'])
    await place.database.ask('update agent_work set day = day - 1 where organisation_id = $1', [its.id])
    good(await search(other))
  })
  it('V06 writes nothing for an agent whose day is used up, and tells it over HTTP when to try again', async () => {
    const its = await company(office, 'tomorrow'), { boss, shared } = its, agent = await agentOf(boss), { port } = await office.listen({ port: 0 })
    for (let i = 0; i < 3; i++) good(await search(agent))
    const answer = await fetch(`http://127.0.0.1:${port}/v1/create`, { method: 'POST', headers: { authorization: `Bearer ${agent.key}`, 'content-type': 'application/json' }, body: JSON.stringify(create('Too late', agent.changeId(), shared)) })
    expect(answer.status).toBe(429)
    const wait = Number(answer.headers.get('retry-after')), untilMidnight = 86_400 - (Date.now() / 1_000) % 86_400
    expect(Math.abs(wait - untilMidnight)).toBeLessThan(5)
    expect(await answer.json()).toMatchObject({ error: usedUp('00:00 UTC') })
    expect([await rowsOf(its, 'artifact'), await used(its)]).toEqual([0, 3])
  })
  it('V06 makes trials wait when all together have used up the day, and no paying organisation', async () => {
    await place.database.ask('delete from service_work')
    const whole = open({ agentWorkOfAllTrials: 2 }), first = await company(whole, 'trial-one'), second = await company(whole, 'trial-two'), paying = await company(whole, 'paying')
    await change(paying, 'waits = false')
    const [a, b, c] = [await agentOf(first.boss), await agentOf(second.boss), await agentOf(paying.boss)]
    good(await search(a))
    good(await search(b))
    expect(await search(a)).toMatchObject(usedUp('All trials together'))
    expect(await used(first)).toBe(1)
    good(await search(c))
    good(await search(second.boss))
    await whole.close()
  })
  it('V06 stops an agent in a loop at the number of its plan, with a time to try again, and nobody else', async () => {
    const looping = await company(office, 'looping'), quiet = await company(office, 'quiet'), agent = await agentOf(looping.boss), { port } = await office.listen({ port: 0 })
    await change(looping, 'agent_work = null')
    const asks = (its: Caller): Promise<Response> => fetch(`http://127.0.0.1:${port}/v1/search`, { method: 'POST', headers: { authorization: `Bearer ${its.key}`, 'content-type': 'application/json' }, body: '{"query":"plan"}' })
    expect((await asks(agent)).status).toBe(200)
    const answers = await Promise.all(Array.from({ length: 120 }, () => asks(agent)))
    const tooMany = answers.filter((answer) => answer.status === 429)
    expect(answers.filter((answer) => answer.status === 200).length).toBeLessThanOrEqual(80)
    expect(tooMany.length).toBeGreaterThanOrEqual(40)
    expect(tooMany.every((answer) => answer.headers.get('retry-after') === '60')).toBe(true)
    expect((await asks(quiet.boss)).status).toBe(200)
  })
})

describe('V06 a server without plans', () => {
  it('V06 has no limits, and keeps no count', async () => {
    const place = await makePlace(), office = openOffice(place), { boss, shared } = await company(office, 'own-server'), agent = await agentOf(boss)
    for (let i = 0; i < 4; i++) await agent.note(`File ${i}`, [], shared)
    expect(await place.database.ask('select (select count(*) from plan)::int as plans, (select count(*) from agent_work)::int as days')).toEqual([{ plans: 0, days: 0 }])
    await office.close()
    await place.drop()
  })
})
