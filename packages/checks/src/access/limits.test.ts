import { randomUUID } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { limits } from '@office/server'
import { Browser } from '../server/browser.ts'
import { goesLive, type LivePerson } from '../server/live-person.ts'
import {
  headersOf,
  agentOf,
  Caller,
  company,
  good,
  joins,
  makePlace,
  openOffice,
  type Company,
  type Place,
} from '../server/test-office.ts'
import type { Office } from '@office/server'

const slowest = (times: readonly number[]): number => Math.max(...times)
describe('how much one may ask for', () => {
  const started = new Date()
  let place: Place, office: Office, acme: Company, bolt: Company, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin, now: () => started })
    await office.listen({ port })
    acme = await company(office, 'acme')
    bolt = await company(office, 'bolt')
  }, 600_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const typing = async (live: LivePerson, revision: number, count: number): Promise<readonly number[]> => {
    const times: number[] = []
    let base = revision
    for (let turn = 1; turn <= count; turn++) {
      const from = performance.now()
      live.say({ kind: 'hold', turn, place: `typing/${turn}` })
      await live.next('held')
      live.say({ kind: 'change', turn, baseRevision: base, changeId: `g1-${randomUUID()}`, edits: [] })
      const answer = await Promise.race([live.next('changed'), live.next('refused')])
      base = answer.kind === 'changed' ? answer.change.revision : base
      times.push(performance.now() - from)
    }
    return times
  }
  it('V11 keeps a person typing at their usual speed while agents of the same and of another organisation send all they can', async () => {
    const id = await acme.boss.note('Typed in', ['one']),
      live = goesLive(office, acme.boss, id),
      { revision } = await live.next('welcome'),
      calm = await typing(live, revision, 30)
    const agents = [
        await agentOf(await joins(office, acme, 'ann', 'editor')),
        await agentOf(bolt.boss),
        await agentOf(await joins(office, bolt, 'bob', 'editor')),
      ],
      theirs = await Promise.all(agents.map((a, i) => a.note('Busy', ['x'], i === 0 ? acme.shared : undefined)))
    let asked = 0,
      done = 0
    const floods = agents.flatMap((agent, i) =>
      Array.from({ length: 500 }, async () => {
        asked++
        await agent.send('fetch', { id: theirs[i] ?? '', what: 'content' })
        done++
      }),
    )
    const busy = await typing(live, revision + calm.length, 30),
      waiting = asked - done
    await Promise.all(floods)
    live.leave()
    expect(waiting).toBeGreaterThan(300)
    expect(slowest(busy)).toBeLessThan(1_000 + 10 * slowest(calm))
  }, 600_000)
  it('V11 refuses more than one key, one person or one address may ask for in a minute, also for settings and tickets', async () => {
    const who = await joins(office, acme, 'cleo'),
      web = new Browser(origin),
      answers: number[] = []
    for (let i = 0; i < limits.inAMinute.key + 20; i += 20)
      answers.push(
        ...(await Promise.all(Array.from({ length: 20 }, () => web.get('/v1/people', who.shows)))).map((p) => p.status),
      )
    expect([answers.filter((s) => s === 200).length, answers.at(-1)]).toEqual([limits.inAMinute.key, 429])
    for (const [method, path] of [
      ['GET', '/v1/me'],
      ['POST', '/v1/ticket'],
      ['POST', '/v1/fetch'],
      ['GET', `/v1/files/a_${'0'.repeat(22)}/snapshot`],
    ] as const) {
      const page = await web.send(method, path, method === 'POST' ? {} : undefined, who.shows)
      expect([path, page.status, page.headers.get('retry-after')]).toEqual([path, 429, '60'])
    }
    expect((await web.get('/v1/people', acme.boss.shows)).status).toBe(200)
  }, 600_000)
  it('V11 adds up all keys of one person', async () => {
    const who = await joins(office, bolt, 'dana'),
      keys = [who, ...(await Promise.all(Array.from({ length: 4 }, () => agentOf(who))))],
      web = new Browser(origin)
    for (const { key } of keys) expect((await web.get('/v1/me', headersOf(key))).status).toBe(200)
    let fine = 0
    for (let i = 0; i < Math.ceil(limits.inAMinute.person / 100) + 15; i++)
      fine += (
        await Promise.all(
          Array.from({ length: 100 }, (_, n) => web.get('/v1/me', (keys[n % keys.length] ?? who).shows)),
        )
      ).filter((p) => p.status === 200).length
    expect(fine).toBeLessThanOrEqual(limits.inAMinute.person)
    expect(fine).toBeGreaterThan(limits.inAMinute.person * 0.9)
    expect(good(await new Caller(office, bolt.boss.key).send('search', { query: 'x' }))).toBeDefined()
  }, 600_000)
  it('V11 counts every call of an MCP message that holds many, and takes at most 50 in one', async () => {
    const who = await agentOf(await joins(office, bolt, 'eve')),
      web = new Browser(origin),
      headers = { accept: 'application/json, text/event-stream', ...who.shows }
    const sends = async (many: number): Promise<number> =>
      (
        await web.post(
          '/mcp',
          Array.from({ length: many }, (_, id) => ({
            jsonrpc: '2.0',
            id,
            method: 'tools/call',
            params: { name: 'search', arguments: { query: 'x' } },
          })),
          headers,
        )
      ).status
    expect(await sends(limits.callsInOneMessage + 1)).toBe(429)
    let taken = 0
    for (let i = 0; i < limits.inAMinute.key / 50 + 2; i++) if ((await sends(50)) === 200) taken += 50
    expect(taken).toBeGreaterThanOrEqual(limits.inAMinute.key - 100)
    expect(taken).toBeLessThanOrEqual(limits.inAMinute.key)
  }, 600_000)
})
