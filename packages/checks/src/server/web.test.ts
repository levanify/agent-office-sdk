import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Office } from '@office/server'
import { version } from '../../../../packaging/image-tag.mjs'
import { Browser, type Page } from './browser.ts'
import { holding, makePlace, openOffice, saying, type Place } from './test-office.ts'

const field = (page: Page, name: string): string =>
  z
    .record(z.string(), z.unknown())
    .transform((r) => String(r[name]))
    .parse(page.json)
describe('the server over HTTP', () => {
  let place: Place, office: Office, web: Browser, origin: string
  const password = 'a long enough one',
    email = 'boss@acme.test'
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      listening = await first.listen({ port: 0 }),
      { port } = listening
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin })
    await office.listen({ port })
    web = new Browser(origin)
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const act = async (who: Browser, name: string, input: Readonly<Record<string, unknown>>): Promise<Page> =>
    who.post(
      `/v1/${name}`,
      name === 'fetch' || name === 'search' || name === 'download' || name === 'open'
        ? input
        : { changeId: `g1-${Math.random().toString(36)}`, ...input },
    )

  it('P08 lets the first person in with the key from the server, once', async () => {
    const key = await office.signIn.firstKey()
    expect((await web.get('/v1/me')).status).toBe(401)
    expect((await web.post('/sign-in/new', { key, email, name: 'Boss', password: 'short' })).status).toBe(400)
    const arrived = await web.post('/sign-in/new', { key, email, name: 'Boss', password })
    expect(arrived.json).toMatchObject({ organisations: [] })
    expect((await web.post('/sign-in/found', { arrival: field(arrived, 'arrival'), name: 'Acme' })).json).toEqual({
      status: 'done',
    })
    expect((await web.get('/v1/me')).json).toMatchObject({
      person: { name: 'Boss', email },
      organisation: { name: 'Acme' },
      administrator: true,
      generation: 'g1',
      mcp: `${origin}/mcp`,
    })
    expect(
      (await new Browser(origin).post('/sign-in/new', { key, email: 'other@acme.test', name: 'Other', password }))
        .status,
    ).toBe(403)
    expect(await office.signIn.firstKey()).toBeUndefined()
  })
  it('P08 tells the browser that every answer depends on the asking page, so a copy kept from our own page never blocks an application on another address [cap:WORK-K3]', async () => {
    const said = await Promise.all(
      ['/health', '/v1/me', '/nothing-here'].flatMap((path) =>
        [{}, { origin }, { origin: 'https://app.acme.test' }].map(async (asking) =>
          (await web.get(path, asking)).headers.get('vary'),
        ),
      ),
    )
    expect(said).toEqual(said.map(() => 'Origin'))
  })
  it('P08 keeps the key out of reach of scripts, and refuses a wrong password and a guessed key', async () => {
    const other = new Browser(origin),
      arrived = await other.post('/sign-in', { email, password })
    const [only] = z.object({ organisations: z.array(z.object({ id: z.string() })) }).parse(arrived.json).organisations,
      chosen = await other.post('/sign-in/organisation', { arrival: field(arrived, 'arrival'), organisation: only?.id })
    expect(chosen.headers.get('set-cookie')).toMatch(/HttpOnly.*SameSite=Lax/)
    expect((await other.get('/v1/me')).status).toBe(200)
    expect(
      (await other.post('/sign-in/organisation', { arrival: field(arrived, 'arrival'), organisation: only?.id }))
        .status,
    ).toBe(403)
    await other.post('/sign-out', {})
    expect((await other.get('/v1/me')).status).toBe(401)
    const wrong = await other.post('/sign-in', { email, password: 'wrong wrong wrong' }),
      nobody = await other.post('/sign-in', { email: 'nobody@acme.test', password: 'wrong wrong wrong' })
    expect([wrong.status, wrong.json]).toEqual([403, nobody.json])
    expect(
      (await other.get('/v1/me', { authorization: 'Bearer ow_00000000000000000000000000000000000000' })).status,
    ).toBe(401)
  })
  it('P08 stops somebody who tries many passwords', async () => {
    const tries = await Promise.all(
      Array.from({ length: 14 }, () =>
        web.post('/sign-in', { email: 'victim@acme.test', password: 'guess guess guess' }),
      ),
    )
    expect(tries.filter((t) => t.status === 429)).toHaveLength(4)
  })
  it('P08 does nothing for a page of another website, although the browser sends our cookie', async () => {
    const steal = await web.post(
        '/v1/create',
        { type: 'document', title: 'Forged', changeId: 'g1-forged' },
        { origin: 'https://evil.test' },
      ),
      hidden = await web.post(
        '/v1/create',
        { type: 'document', title: 'Forged', changeId: 'g1-forged' },
        { origin: 'null' },
      )
    expect([steal.status, hidden.status]).toEqual([403, 403])
    expect(steal.headers.get('access-control-allow-origin')).toBeNull()
    expect((await web.post('/v1/search', new URLSearchParams({ query: '' }))).status).toBe(400)
    expect((await act(web, 'search', { query: 'Forged' })).json).toMatchObject({ results: [] })
  })
  it('T01 answers every action, says what it needs, and shows nothing of its inside', async () => {
    const made = await act(web, 'create', { type: 'document', title: 'Überblick / 2027' }),
      id = field(made, 'id'),
      look = await act(web, 'fetch', { id })
    const edited = await act(web, 'edit', {
      id,
      request: field(look, 'request'),
      seen: [field(look, 'seen')],
      baseRevision: 0,
      edits: [{ edit: 'insertLine', after: 'start', line: { number: 7 } }],
    })
    expect(edited.json).toMatchObject({ status: 'done', revision: 1 })
    const snapshot = await web.get(`/v1/files/${id}/snapshot`)
    expect([
      snapshot.status,
      snapshot.headers.get('x-office-revision'),
      decodeURIComponent(snapshot.headers.get('x-office-title') ?? ''),
      snapshot.headers.get('x-office-role'),
    ]).toEqual([200, '1', 'Überblick / 2027', 'owner'])
    expect((await web.get('/v1/files/a_nothing/snapshot')).status).toBe(404)
    expect((await act(web, 'nothing', {})).status).toBe(404)
    expect((await web.post('/v1/fetch', { id: 5 })).json).toMatchObject({ error: { refused: 'invalid' } })
    const big = await web.post('/v1/search', { query: 'x'.repeat(9_000_000) })
    expect(big.status).toBe(413)
    for (const path of ['/v1/description', '/v1/me', '/nothing', '/v1/nothing'])
      expect((await web.get(path)).headers.get('x-content-type-options')).toBe('nosniff')
    expect((await web.get('/v1/description')).json).toMatchObject({
      version,
      actions: { edit: { role: 'commenter' } },
      edits: { document: holding({ name: 'setLine' }) },
    })
  })
  it('P11 takes a file and gives one at addresses that work once and end with the access', async () => {
    const bytes = new TextEncoder().encode('one\n2\n'),
      asked = await act(web, 'upload', { name: 'x.txt', size: bytes.length }),
      url = field(asked, 'url'),
      stranger = new Browser(origin)
    expect((await stranger.send('PUT', url, new Uint8Array([...bytes, 1]))).status).toBe(413)
    expect((await stranger.send('PUT', url.replace(/key=.*/, 'key=uk_wrong'), bytes)).status).toBe(404)
    expect((await stranger.send('PUT', url, bytes)).status).toBe(200)
    expect((await stranger.send('PUT', url, bytes)).status).toBe(404)
    const made = await act(web, 'create', { type: 'document', title: 'From a file', from: field(asked, 'uploadId') }),
      id = field(made, 'id')
    const first = await act(web, 'download', { id, format: 'office' }),
      got = await stranger.get(field(first, 'url'))
    expect([got.status, got.text.includes('one')]).toEqual([200, true])
    expect(got.headers.get('content-disposition')).toContain('attachment')
    expect((await stranger.get(field(first, 'url'))).status).toBe(404)
    const second = await act(web, 'download', { id, format: 'office' }),
      asking = await act(web, 'delete', { id }),
      approval = field(asking, 'approvalUrl').split('/').at(-1) ?? ''
    expect((await web.get(`/v1/approvals/${approval}`)).json).toMatchObject({
      state: 'waiting',
      askedBy: 'Boss',
      items: holding({ name: 'From a file' }),
    })
    await act(web, 'decide', { id: approval, decisions: [{ item: approval, choice: 'approve' }] })
    expect((await stranger.get(field(second, 'url'))).status).toBe(404)
  })
  it('P09 invites, lists, makes administrators and removes, and an invitation works once for one address', async () => {
    const made = await web.post('/v1/invites', { email: 'Ann@acme.test', administrator: false }),
      words = new URLSearchParams(new URL(field(made, 'url')).hash.slice(1)),
      key = words.get('invite') ?? '',
      ann = new Browser(origin)
    expect((await ann.post('/sign-in/new', { key, email: 'thief@acme.test', name: 'Thief', password })).status).toBe(
      403,
    )
    const arrived = await ann.post('/sign-in/new', { key, email: 'ann@acme.test', name: 'Ann', password }),
      { organisations, arrival } = z
        .object({ arrival: z.string(), organisations: z.array(z.object({ id: z.string(), name: z.string() })) })
        .parse(arrived.json)
    expect(organisations).toMatchObject([{ name: 'Acme' }])
    await ann.post('/sign-in/organisation', { arrival, organisation: organisations[0]?.id })
    expect((await ann.get('/v1/invites')).status).toBe(403)
    expect(
      (await new Browser(origin).post('/sign-in/new', { key, email: 'ann@acme.test', name: 'Ann', password })).status,
    ).toBe(403)
    const people = z
        .object({ people: z.array(z.object({ id: z.string(), name: z.string(), administrator: z.boolean() })) })
        .parse((await ann.get('/v1/people')).json).people,
      idOf = (name: string): string => people.find((p) => p.name === name)?.id ?? ''
    expect((await ann.send('DELETE', `/v1/people/${idOf('Boss')}`)).status).toBe(403)
    expect((await web.post(`/v1/people/${idOf('Boss')}`, { administrator: false })).json).toMatchObject({
      error: { message: saying('last administrator') },
    })
    const keyed = field(await ann.post('/v1/keys', { name: 'My script', onlyReads: true }), 'key'),
      script = new Browser(origin),
      bearer = { authorization: `Bearer ${keyed}` }
    expect((await script.post('/v1/search', {}, { ...bearer, origin: 'https://anywhere.test' })).status).toBe(200)
    expect((await script.post('/v1/create', { type: 'document', title: 'x', changeId: 'g1-x' }, bearer)).status).toBe(
      403,
    )
    expect((await script.get('/v1/invites', bearer)).status).toBe(403)
    expect((await web.send('DELETE', `/v1/people/${idOf('Ann')}`)).status).toBe(200)
    expect([(await ann.get('/v1/me')).status, (await script.post('/v1/search', {}, bearer)).status]).toEqual([401, 401])
  })
})
