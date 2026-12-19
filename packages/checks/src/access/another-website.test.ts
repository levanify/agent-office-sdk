import { request } from 'node:http'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { limits } from '@office/server'
import { Browser } from '../server/browser.ts'
import { makePlace, openOffice, type Place } from '../server/test-office.ts'
import type { Office } from '@office/server'

const password = 'a long enough one', email = 'boss@acme.test', evil = 'https://evil.test'
const Arrived = z.object({ arrival: z.string() }), withoutCookie: ReadonlySet<string> = new Set(['/mcp', '/oauth/register', '/oauth/token', '/oauth/revoke'])
describe('what another website, or a request that lies, can do', () => {
  let place: Place, office: Office, web: Browser, origin: string
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`; office = openOffice(place, { origin }); await office.listen({ port }); web = new Browser(origin)
    const { arrival } = Arrived.parse((await web.post('/sign-in/new', { key: await office.signIn.firstKey(), email, name: 'Boss', password })).json)
    await web.post('/sign-in/found', { arrival, name: 'Acme' })
    if ((await web.get('/v1/me')).status !== 200) throw new Error('The boss is not signed in')
  }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const everything = async (): Promise<unknown> => Promise.all(['artifact', 'request', 'grant', 'session', 'workspace', 'team', 'invite', 'signing_key'].map(async (table) => [table, await place.database.ask(`select count(*)::int as many from "${table}"`, [])]))

  it('P08 gives a fresh key at each sign-in, and never takes one that the browser brought', async () => {
    const planted = `ow_${'p'.repeat(43)}`, other = new Browser(origin), signed = await other.send('POST', '/arrive', new URLSearchParams({ next: '/', email, password }), { cookie: `office=${planted}` })
    expect([signed.status, other.cookies.size, [...other.cookies.values()].includes(planted)]).toEqual([303, 1, false])
    expect((await new Browser(origin).get('/v1/me', { cookie: `office=${planted}` })).status).toBe(401)
    expect([...other.cookies.values()]).not.toEqual([...web.cookies.values()])
  })
  it('P08 does nothing at any address that changes something when a page of another website sends our cookie', async () => {
    const changing = [...new Set(office.http.routes.filter((r) => !['GET', 'ALL'].includes(r.method)).map((r) => `${r.method} ${r.path}`))].map((r) => r.split(' ')).filter(([, path = '']) => !withoutCookie.has(path))
    expect(changing.length).toBeGreaterThan(20)
    const before = await everything(), wrong: unknown[] = [], ways = [{ origin: evil }, { origin: 'null' }, { origin: `${origin}.evil.test` }, { origin: origin.replace('127.0.0.1', 'localhost') }, { origin: evil, 'sec-fetch-site': 'same-origin' }]
    for (const [method = '', path = ''] of changing) for (const lies of ways) {
      const at = path.replace(':action', 'create').replace(/:\w+/g, 'a_0000000000000000000000'), answer = await web.send(method, at, { title: 'x', name: 'x', email: 'x@x.test', administrator: true, onlyReads: false }, lies)
      if (answer.status !== 403 || answer.headers.has('access-control-allow-origin') || !answer.text.includes('another website')) wrong.push([method, path, lies, answer.status])
      const asks = await web.send('OPTIONS', at, undefined, { ...lies, 'access-control-request-method': method })
      if (asks.headers.has('access-control-allow-origin')) wrong.push([method, path, lies, 'allowed to ask'])
    }
    expect(wrong).toEqual([])
    expect(await everything()).toEqual(before)
  }, 120_000)
  it('P08 gives a page of another website nothing to read, and no line', async () => {
    for (const path of ['/v1/me', '/v1/organisation', '/v1/people', '/v1/keys', '/v1/invites']) {
      const { status, headers } = await web.get(path, { origin: evil })
      expect([path, status, headers.get('access-control-allow-origin'), headers.get('cross-origin-resource-policy')]).toEqual([path, 200, null, expect.any(String)])
    }
    const opens = (from: string): Promise<number> => new Promise((done) => {
      const asks = request(`${origin}/live`, { headers: { origin: from, connection: 'Upgrade', upgrade: 'websocket', 'sec-websocket-version': '13', 'sec-websocket-key': 'dGhlIHNhbXBsZSBub25jZQ==' } })
      asks.on('upgrade', (_answer, socket) => { socket.destroy(); done(101) }); asks.on('response', (answer) => { answer.resume(); done(answer.statusCode ?? 0) }); asks.on('error', () => { done(0) }); asks.end()
    })
    expect([await opens(origin), await opens(evil) === 101, await opens('null') === 101]).toEqual([101, false, false])
  })
  it('P08 sends nobody to another website after signing in, however the address is written', async () => {
    for (const next of ['//evil.test', '/\\evil.test', 'https:evil.test', 'https://evil.test', '/\t/evil.test', '\\\\evil.test', '/%09/evil.test', 'javascript:alert(1)', '/\n/evil.test', '///evil.test', '/..//evil.test', '/.//evil.test']) {
      const page = await web.get(`/sign-in?${new URLSearchParams({ next }).toString()}`), sent = await new Browser(origin).post('/arrive', new URLSearchParams({ next, email, password })), to = sent.headers.get('location') ?? '/'
      expect([next, new URL(to, origin).origin]).toEqual([next, origin])
      expect([next, /href="[^"]*evil|action="[^"]*evil/.test(page.text)]).toEqual([next, false])
    }
  }, 60_000)
  it('P08 writes its own address into every link, whatever host a request names', async () => {
    const asks = (method: string, path: string, body?: string): Promise<string> => new Promise((done, fails) => {
      const { port } = new URL(origin), cookie = [...web.cookies].map(([name, value]) => `${name}=${value}`).join('; ')
      const sent = request({ port, host: '127.0.0.1', method, path, headers: { host: 'evil.test', 'x-forwarded-host': 'evil.test', 'x-forwarded-proto': 'https', forwarded: 'host=evil.test', 'x-original-url': '/evil', 'content-type': 'application/json', origin, cookie } }, (answer) => {
        let all = JSON.stringify(answer.headers)
        answer.on('data', (part) => { all += String(part) }); answer.on('end', () => { done(all) })
      })
      sent.on('error', fails); sent.end(body)
    })
    const told = [await asks('GET', '/v1/me'), await asks('GET', '/.well-known/oauth-authorization-server'), await asks('GET', '/.well-known/oauth-protected-resource/mcp'), await asks('GET', '/sign-in'), await asks('POST', '/mcp', '{}'),
      await asks('POST', '/v1/invites', JSON.stringify({ email: 'new@acme.test', administrator: false })), await asks('POST', '/v1/upload', JSON.stringify({ name: 'a.txt', size: 1, changeId: 'g1-host' })), await asks('GET', '/v1/description')]
    expect(told.filter((text) => text.includes('evil'))).toEqual([])
    expect(told.filter((text) => text.includes(origin)).length).toBeGreaterThan(4)
  })
  it('P08 counts tries by the address a request comes from, not by the one it says', async () => {
    const tries = await Promise.all(Array.from({ length: limits.inAMinute.signInsToOneAccountFromOneAddress + 8 }, (_, i) => web.post('/sign-in', { email: 'victim@acme.test', password: 'guess guess guess' }, { 'x-forwarded-for': `10.0.0.${i}`, 'x-real-ip': `10.0.0.${i}`, forwarded: `for=10.0.0.${i}` })))
    expect(tries.filter((t) => t.status === 429)).toHaveLength(8)
  })
})
