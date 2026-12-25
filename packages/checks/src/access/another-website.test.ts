import { request } from 'node:http'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { justMe } from '@agent-access/client'
import { createServer, limits, type Office } from '@office/server'
import { Browser } from '../server/browser.ts'
import { company, makePlace, openOffice, type Company, type Place } from '../server/test-office.ts'
import { notes } from '../server/notes-served.ts'

const evil = 'https://evil.test',
  answeredByAccess: ReadonlySet<string> = new Set(['/access/*', '/mcp'])
describe('what another website, or a request that lies, can do', () => {
  let place: Place, office: Office, web: Browser, origin: string, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'Acme')
    web = new Browser(origin, acme.boss.shows)
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const everything = async (): Promise<unknown> =>
    Promise.all(
      ['artifact', 'request', 'grant', 'session', 'workspace', 'organisation', 'move_in', 'move_out'].map(
        async (table) => [table, await place.database.ask(`select count(*)::int as many from "${table}"`, [])],
      ),
    )

  it('P08 never takes a session that the browser brought and Agent Access does not know', async () => {
    for (const cookie of [
      'pretend-session=planted',
      `office-in=${acme.id}`,
      `office-in=${acme.id}; pretend-session=session_9999`,
    ])
      expect((await new Browser(origin).get('/v1/me', { cookie })).status).toBe(401)
  })
  const key = 'an owner key for the tests'
  let mine: Office, at: string
  const signsInAlone = async (next: string, headers: Readonly<Record<string, string>> = {}) => {
    const who = new Browser(at)
    return { who, page: await who.post('/access/signin', new URLSearchParams({ return: next, key }), headers) }
  }
  beforeAll(async () => {
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    at = `http://127.0.0.1:${port}`
    mine = createServer({
      database: { owner: place.database.owner, password: place.database.password },
      files: place.folder,
      origin: at,
      types: [notes],
      report: () => undefined,
      people: justMe({
        ownerKey: key,
        project: 'office',
        origin: at,
        resource: `${at}/mcp`,
        scopes: ['read', 'write'],
      }),
    })
    await mine.listen({ port })
  }, 60_000)
  afterAll(() => mine.close())
  it('P08 gives a fresh key at each sign-in, and never takes one that the browser brought', async () => {
    const [name = ''] = [...(await signsInAlone('/')).who.cookies.keys()],
      planted = 'p'.repeat(43),
      { who, page } = await signsInAlone('/', { cookie: `${name}=${planted}` })
    expect([page.status, who.cookies.size, [...who.cookies.values()].includes(planted)]).toEqual([303, 1, false])
    expect((await new Browser(at).get('/v1/me', { cookie: `${name}=${planted}` })).status).toBe(401)
    expect((await who.get('/v1/me')).status).toBe(200)
  })
  it('P08 sends nobody to another website after signing in, however the address is written', async () => {
    for (const next of [
      '//evil.test',
      '/\\evil.test',
      'https:evil.test',
      'https://evil.test',
      '/\t/evil.test',
      '\\\\evil.test',
      '/%09/evil.test',
      'javascript:alert(1)',
      '/\n/evil.test',
      '///evil.test',
      '/..//evil.test',
      '/.//evil.test',
    ]) {
      const form = await new Browser(at).get(`/access/signin?${new URLSearchParams({ return: next }).toString()}`),
        { page } = await signsInAlone(next)
      expect([next, page.status, new URL(page.headers.get('location') ?? '', at).origin]).toEqual([next, 303, at])
      expect([next, /href="[^"]*evil|action="[^"]*evil/.test(form.text)]).toEqual([next, false])
    }
  }, 60_000)
  it('P08 does nothing at any address that changes something when a page of another website sends our cookie', async () => {
    const changing = [
      ...new Set(
        office.http.routes
          .filter((r) => r.method !== 'GET' && r.method !== 'ALL' && !answeredByAccess.has(r.path))
          .map((r) => `${r.method} ${r.path}`),
      ),
    ].map((r) => r.split(' '))
    expect(changing.length).toBeGreaterThan(15)
    const before = await everything(),
      wrong: unknown[] = [],
      ways = [
        { origin: evil },
        { origin: 'null' },
        { origin: `${origin}.evil.test` },
        { origin: origin.replace('127.0.0.1', 'localhost') },
        { origin: evil, 'sec-fetch-site': 'same-origin' },
      ]
    for (const [method = '', path = ''] of changing)
      for (const lies of ways) {
        const at = path.replace(':action', 'create').replace(/:\w+/g, 'a_0000000000000000000000'),
          answer = await web.send(
            method,
            at,
            { title: 'x', name: 'x', id: acme.id, principal: `organization:${acme.id}`, role: 'owner' },
            lies,
          )
        if (
          answer.status !== 403 ||
          answer.headers.has('access-control-allow-origin') ||
          !answer.text.includes('another website')
        )
          wrong.push([method, path, lies, answer.status])
        const asks = await web.send('OPTIONS', at, undefined, { ...lies, 'access-control-request-method': method })
        if (asks.headers.has('access-control-allow-origin')) wrong.push([method, path, lies, 'allowed to ask'])
      }
    expect(wrong).toEqual([])
    expect(await everything()).toEqual(before)
  }, 120_000)
  it('P08 gives a page of another website nothing to read, and no line', async () => {
    for (const path of [
      '/v1/me',
      '/v1/organisation',
      '/v1/people',
      '/v1/places',
      '/v1/connecting',
      `/v1/sharing/${acme.shared}`,
    ]) {
      const { status, headers } = await web.get(path, { origin: evil })
      expect([
        path,
        status,
        headers.get('access-control-allow-origin'),
        headers.get('cross-origin-resource-policy'),
      ]).toEqual([path, 200, null, expect.any(String)])
    }
    const opens = (from: string): Promise<number> =>
      new Promise((done) => {
        const asks = request(`${origin}/live`, {
          headers: {
            origin: from,
            connection: 'Upgrade',
            upgrade: 'websocket',
            'sec-websocket-version': '13',
            'sec-websocket-key': 'dGhlIHNhbXBsZSBub25jZQ==',
          },
        })
        asks.on('upgrade', (_answer, socket) => {
          socket.destroy()
          done(101)
        })
        asks.on('response', (answer) => {
          answer.resume()
          done(answer.statusCode ?? 0)
        })
        asks.on('error', () => {
          done(0)
        })
        asks.end()
      })
    expect([await opens(origin), (await opens(evil)) === 101, (await opens('null')) === 101]).toEqual([
      101,
      false,
      false,
    ])
  })
  it('P08 writes its own address into every link, whatever host a request names', async () => {
    const asks = (method: string, path: string, body?: string): Promise<string> =>
      new Promise((done, fails) => {
        const { port } = new URL(origin),
          { cookie = '' } = acme.boss.shows
        const sent = request(
          {
            port,
            host: '127.0.0.1',
            method,
            path,
            headers: {
              host: 'evil.test',
              'x-forwarded-host': 'evil.test',
              'x-forwarded-proto': 'https',
              forwarded: 'host=evil.test',
              'x-original-url': '/evil',
              'content-type': 'application/json',
              origin,
              cookie,
            },
          },
          (answer) => {
            let all = JSON.stringify(answer.headers)
            answer.on('data', (part) => {
              all += String(part)
            })
            answer.on('end', () => {
              done(all)
            })
          },
        )
        sent.on('error', fails)
        sent.end(body)
      })
    const told = [
      await asks('GET', '/v1/me'),
      await asks('GET', '/.well-known/oauth-protected-resource/mcp'),
      await asks('GET', '/organisation/delete'),
      await asks('GET', '/v1/connecting'),
      await asks('POST', '/mcp', '{}'),
      await asks('GET', `/v1/sharing/${acme.shared}`),
      await asks('POST', '/v1/upload', JSON.stringify({ name: 'a.txt', size: 1, changeId: 'g1-host' })),
      await asks('GET', '/v1/description'),
    ]
    expect(told.filter((text) => text.includes('evil'))).toEqual([])
    expect(told.filter((text) => text.includes(origin)).length).toBeGreaterThan(4)
  })
  it('P08 counts tries by the address a request comes from, not by the one it says', async () => {
    const tries = await Promise.all(
      Array.from({ length: limits.inAMinute.signInsFromOneAddress + 8 }, (_, i) =>
        new Browser(origin).post('/access/signout', new URLSearchParams(), {
          'x-forwarded-for': `10.0.0.${i}`,
          'x-real-ip': `10.0.0.${i}`,
          forwarded: `for=10.0.0.${i}`,
        }),
      ),
    )
    expect(tries.filter((t) => t.status === 429)).toHaveLength(8)
  })
})
