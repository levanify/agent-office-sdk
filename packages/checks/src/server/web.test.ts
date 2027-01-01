import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { turnedInto } from '@office/core'
import { limits, type Office } from '@office/server'
import { Browser, type Page } from './browser.ts'
import {
  leaves,
  agentOf,
  joins,
  comesIn,
  personIn,
  company,
  holding,
  makePlace,
  openOffice,
  somePeople,
  type Company,
  type Place,
} from './test-office.ts'
import { version } from './release-version.ts'

const field = (page: Page, name: string): string =>
  Schema.decodeUnknownSync(turnedInto(Schema.Record(Schema.String, Schema.Unknown), (r) => String(r[name])))(page.json)
describe('the server over HTTP', () => {
  let place: Place, office: Office, web: Browser, origin: string
  let acme: Company
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      listening = await first.listen({ port: 0 }),
      { port } = listening
    await first.close()
    origin = `http://127.0.0.1:${port}`
    place = { ...place, people: somePeople(origin) }
    office = openOffice(place, { origin })
    await office.listen({ port })
    acme = await company(office, 'Acme')
    web = new Browser(origin, acme.boss.shows)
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

  it('P08 lets in whom Agent Access knows, says who they are and where they work, and nobody else', async () => {
    const nobody = new Browser(origin)
    expect((await nobody.get('/v1/me')).status).toBe(401)
    for (const guess of [{ cookie: 'pretend-session=session_9999' }, { authorization: 'Bearer token_9999' }])
      expect((await nobody.get('/v1/me', guess)).status).toBe(401)
    expect((await web.get('/v1/me')).json).toMatchObject({
      person: { name: 'boss' },
      organisation: { id: acme.id, name: 'Acme' },
      administrator: true,
      mayBeShared: true,
      generation: 'g1',
    })
  })
  it('P08 lets somebody choose where they work, only among the places that are theirs, and keeps the choice', async () => {
    const rival = await company(office, 'Rival'),
      { cookie = '' } = acme.boss.shows,
      browser = new Browser(origin, { cookie }),
      { places } = Schema.decodeUnknownSync(
        Schema.Struct({ places: Schema.Array(Schema.Struct({ id: Schema.String, kind: Schema.String })) }),
      )((await browser.get('/v1/places')).json)
    expect(places.map(({ id, kind }) => [id, kind])).toEqual([
      [acme.id, 'organisation'],
      [`alone:${personIn(acme, 'boss')}`, 'alone'],
    ])
    expect((await browser.post('/v1/places', { id: rival.id })).status).toBe(404)
    const chosen = await browser.post('/v1/places', { id: `alone:${personIn(acme, 'boss')}` })
    expect(chosen.headers.get('set-cookie')).toMatch(/^office-in=.*HttpOnly.*SameSite=Lax/)
    expect(
      (
        await new Browser(origin, {
          cookie: `${cookie}; ${chosen.headers.get('set-cookie')?.split(';')[0] ?? ''}`,
        }).get('/v1/me')
      ).json,
    ).toMatchObject({
      organisation: { name: 'Only me' },
      mayBeShared: false,
    })
    expect((await web.get('/v1/me', { 'x-office-organisation': rival.id })).status).toBe(401)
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
  it('P08 ends the session at once when somebody signs out on our own page, and not for another page', async () => {
    const { shows } = comesIn(office, personIn(acme, 'boss'), acme.id),
      other = new Browser(origin, shows)
    expect((await other.post('/access/signout', new URLSearchParams(), { origin: 'https://evil.test' })).status).toBe(
      403,
    )
    expect((await other.get('/v1/me')).status).toBe(200)
    expect((await other.post('/access/signout', new URLSearchParams(), { origin })).status).toBe(303)
    expect((await other.get('/v1/me')).status).toBe(401)
  })
  it('P08 stops somebody who asks for a sign-in many times', async () => {
    const tries = await Promise.all(
      Array.from({ length: limits.inAMinute.signInsFromOneAddress + 4 }, () =>
        new Browser(origin).post('/access/signout', new URLSearchParams()),
      ),
    )
    expect(tries.filter((t) => t.status === 429).length).toBeGreaterThanOrEqual(4)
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
      askedBy: 'boss',
      items: holding({ name: 'From a file' }),
    })
    await act(web, 'decide', { id: approval, decisions: [{ item: approval, choice: 'approve' }] })
    expect((await stranger.get(field(second, 'url'))).status).toBe(404)
  })
  it('P09 lists the people of the organisation, connects an agent of one of them, and lets both in only as long as they belong', async () => {
    const ann = await joins(office, acme, 'ann'),
      reader = await agentOf(ann, true),
      people = async () =>
        Schema.decodeUnknownSync(
          Schema.Struct({
            people: Schema.Array(Schema.Struct({ name: Schema.String, administrator: Schema.Boolean })),
          }),
        )((await web.get('/v1/people')).json).people.map(({ name, administrator }) => [name, administrator]),
      script = new Browser(origin, reader.shows)
    await ann.do('search', {})
    expect(await people()).toEqual([
      ['ann', false],
      ['boss', true],
    ])
    expect((await script.post('/v1/search', {}, { origin: 'https://anywhere.test' })).status).toBe(200)
    expect((await script.post('/v1/create', { type: 'document', title: 'x', changeId: 'g1-x' })).status).toBe(403)
    expect((await script.get('/v1/organisation')).status).toBe(403)
    await leaves(office, acme, 'ann')
    expect(await people()).toEqual([['boss', true]])
    expect([
      (await new Browser(origin, ann.shows).get('/v1/me')).status,
      (await script.post('/v1/search', {})).status,
    ]).toEqual([401, 401])
  })
})
