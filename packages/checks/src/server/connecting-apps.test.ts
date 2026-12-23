import { createHash, randomBytes } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Office } from '@office/server'
import { Browser, type Page } from './browser.ts'
import { company, joins, makePlace, openOffice, saying, type Company, type Place } from './test-office.ts'

const Answer = z.object({
  result: z.record(z.string(), z.unknown()).optional(),
  error: z.object({ message: z.string() }).optional(),
})
const Told = z.object({
  isError: z.boolean().optional(),
  structuredContent: z.record(z.string(), z.unknown()),
  content: z.array(z.object({ type: z.string(), text: z.string().optional() })),
})
const Tokens = z.object({ access_token: z.string(), refresh_token: z.string(), expires_in: z.number() })
const comesBackTo = 'https://claude.ai/api/mcp/auth_callback'

describe('agents that connect over MCP', () => {
  let place: Place, office: Office, acme: Company, web: Browser, origin: string
  let ahead = 0
  const email = 'ann@acme.test',
    password = 'a long enough one'
  beforeAll(async () => {
    place = await makePlace()
    const first = openOffice(place),
      { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, {
      origin,
      now: () => new Date(Date.now() + ahead),
      inChat: '<!doctype html><title>A file</title>',
    })
    await office.listen({ port })
    acme = await company(office, 'acme')
    web = new Browser(origin)
    const invite = await office.settings.invite(acme.boss.key, email, false)
    if ('refused' in invite) throw new Error(invite.message)
    await web.post('/sign-in/new', { key: invite.key, email, name: 'Ann', password })
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  const call = async (
    key: string | undefined,
    method: string,
    params: Readonly<Record<string, unknown>> = {},
  ): Promise<Page> =>
    new Browser(origin).post(
      '/mcp',
      { jsonrpc: '2.0', id: 1, method, params },
      {
        accept: 'application/json, text/event-stream',
        ...(key === undefined ? {} : { authorization: `Bearer ${key}` }),
      },
    )
  const result = (page: Page): Readonly<Record<string, unknown>> => {
    const { result: its, error } = Answer.parse(page.json)
    if (its === undefined) throw new Error(error?.message)
    return its
  }
  const tool = async (
    key: string,
    name: string,
    args: Readonly<Record<string, unknown>>,
  ): Promise<z.infer<typeof Told>> => Told.parse(result(await call(key, 'tools/call', { name, arguments: args })))
  const pair = () => {
    const verifier = randomBytes(32).toString('base64url')
    return { verifier, challenge: createHash('sha256').update(verifier).digest('base64url') }
  }
  const register = async (redirects: readonly string[]): Promise<Page> =>
    new Browser(origin).post('/oauth/register', {
      client_name: 'Claude <b>',
      redirect_uris: redirects,
      token_endpoint_auth_method: 'none',
    })
  const ask = (client: string, challenge: string, more: Readonly<Record<string, string>> = {}): string =>
    `/oauth/authorize?${new URLSearchParams({ response_type: 'code', client_id: client, redirect_uri: comesBackTo, code_challenge: challenge, code_challenge_method: 'S256', state: 's 1', resource: `${origin}/mcp`, ...more }).toString()}`
  const exchange = (fields: Readonly<Record<string, string>>): Promise<Page> =>
    new Browser(origin).post('/oauth/token', new URLSearchParams(fields))
  const connect = async (button = 'Let it read and change files', by = web) => {
    const client = z.object({ client_id: z.string() }).parse((await register([comesBackTo])).json).client_id,
      { verifier, challenge } = pair()
    const page = await by.get(ask(client, challenge)),
      back = new URL((await by.submit(page, button)).headers.get('location') ?? ''),
      code = back.searchParams.get('code') ?? ''
    return {
      client,
      verifier,
      page,
      back,
      code,
      tokens: () =>
        exchange({
          grant_type: 'authorization_code',
          code,
          client_id: client,
          redirect_uri: comesBackTo,
          code_verifier: verifier,
        }),
    }
  }

  it('T11 restricts chat searches to current consent and its intended service [cap:ACTION-SEARCH]', async () => {
    const client = z.object({ client_id: z.string() }).parse((await register([comesBackTo])).json).client_id
    const person = new Browser(origin)
    const signIn = await person.get(ask(client, pair().challenge))
    const inside = await person.submit(signIn, 'Sign in', { email, password })
    const pending = await person.get(inside.headers.get('location') ?? '')
    await place.database.ask("update arrival set ends_at = now() - interval '1 second' where used_at is null")
    const expired = await person.submit(pending, 'Let it only read')
    expect(expired.status).toBe(400)
    expect(expired.headers.get('location')).toBeNull()
    const authorized = async () => {
      const app = await connect('Let it only read', person)
      const tokens = Tokens.parse((await app.tokens()).json)
      const answer = await tool(tokens.access_token, 'search', {})
      expect(answer.isError).not.toBe(true)
      expect(
        z.array(z.object({ id: z.string(), title: z.string() })).safeParse(answer.structuredContent['results']).success,
      ).toBe(true)
      return { app, tokens }
    }
    const search = { name: 'search', arguments: {} }
    const first = await authorized()
    expect(
      (await new Browser(origin).post('/v1/search', {}, { authorization: 'Bearer ' + first.tokens.access_token }))
        .status,
    ).toBe(403)
    expect(
      (await new Browser(origin).post('/oauth/revoke', new URLSearchParams({ token: first.tokens.refresh_token })))
        .status,
    ).toBe(200)
    expect((await call(first.tokens.access_token, 'tools/call', search)).status).toBe(401)
    const second = await authorized()
    await place.database.ask("update session set key_ends_at = now() - interval '1 second' where client_id = $1", [
      second.app.client,
    ])
    expect((await call(second.tokens.access_token, 'tools/call', search)).status).toBe(401)
  })
  it('T12 leads an unknown app to our sign-in page, as Claude expects it', async () => {
    const answer = await call(undefined, 'tools/list'),
      where = /resource_metadata="([^"]+)"/.exec(answer.headers.get('www-authenticate') ?? '')?.[1] ?? ''
    expect(answer.status).toBe(401)
    const about = z
      .object({ resource: z.string(), authorization_servers: z.array(z.string()) })
      .parse((await web.get(where)).json)
    expect(about).toEqual({ resource: `${origin}/mcp`, authorization_servers: [origin] })
    expect((await web.get('/.well-known/oauth-authorization-server')).json).toMatchObject({
      issuer: origin,
      code_challenge_methods_supported: ['S256'],
      registration_endpoint: `${origin}/oauth/register`,
    })
    for (const bad of ['http://evil.test/back', 'javascript:alert(1)', 'https://a.test/#x', 'data:text/html,x'])
      expect((await register([bad])).status).toBe(400)
    expect((await register(['http://localhost:5555/callback', 'cursor://anysphere/oauth'])).status).toBe(201)
  })
  it('T12 asks the person, names the app, the person and the organisation, and gives a key only after their yes', async () => {
    const client = z.object({ client_id: z.string() }).parse((await register([comesBackTo])).json).client_id,
      { challenge } = pair(),
      other = new Browser(origin)
    const before = await other.get(ask(client, challenge))
    expect([before.status, before.text.includes('Sign in to Agent Office')]).toEqual([200, true])
    const wrong = await other.submit(before, 'Sign in', { email, password: 'not the password' })
    expect(wrong.text).toContain('do not belong together')
    const inside = await other.submit(before, 'Sign in', { email, password }),
      consent = await other.get(inside.headers.get('location') ?? '')
    expect(consent.text).toContain('Connect Claude &#60;b&#62;?')
    for (const word of ['Ann', email, 'acme', 'claude.ai']) expect(consent.text).toContain(word)
    expect(consent.headers.get('content-security-policy')).toMatch(/frame-ancestors 'none'/)
    const no = new URL((await other.submit(consent, 'Do not connect it')).headers.get('location') ?? '')
    expect([
      no.origin + no.pathname,
      no.searchParams.get('error'),
      no.searchParams.get('state'),
      no.searchParams.get('code'),
    ]).toEqual([comesBackTo, 'access_denied', 's 1', null])
    expect((await other.get(ask(client, challenge, { redirect_uri: 'https://evil.test/' }))).status).toBe(400)
    expect(
      new URL(
        (await other.get(ask(client, challenge, { resource: 'https://elsewhere.test/mcp' }))).headers.get('location') ??
          '',
      ).searchParams.get('error'),
    ).toBe('invalid_target')
    expect(
      new URL((await other.get(ask(client, 'short'))).headers.get('location') ?? '').searchParams.get('error'),
    ).toBe('invalid_request')
    const forged = await new Browser(origin).post(
      '/oauth/decide',
      new URLSearchParams({
        choice: 'allow',
        client,
        redirect: comesBackTo,
        arrival: 'ar_x',
        confirmed: 'x',
        challenge,
      }),
      { origin: 'https://evil.test' },
    )
    expect(forged.status).toBe(403)
    web = other
  })
  it('T12 reports the seconds left on a key using the server clock', async () => {
    const { tokens } = await connect()
    ahead = 30 * 60_000
    try {
      const { expires_in: left } = Tokens.parse((await tokens()).json)
      expect(left).toBeGreaterThan(1700)
      expect(left).toBeLessThanOrEqual(1800)
    } finally {
      ahead = 0
    }
  })
  it('T12 gives keys for one code once, only to the app that can prove it asked, and ends them when a code is used twice', async () => {
    const { client, back, code, tokens } = await connect()
    expect([back.searchParams.get('state'), back.searchParams.get('iss')]).toEqual(['s 1', origin])
    expect(
      (
        await exchange({
          grant_type: 'authorization_code',
          code,
          client_id: client,
          redirect_uri: comesBackTo,
          code_verifier: pair().verifier,
        })
      ).json,
    ).toMatchObject({ error: 'invalid_grant' })
    const { access_token: key, refresh_token: refresh } = Tokens.parse((await tokens()).json)
    expect((await call(key, 'tools/list')).status).toBe(200)
    expect((await web.post('/v1/search', {}, { authorization: `Bearer ${key}` })).status).toBe(403)
    expect((await web.get('/v1/people', { authorization: `Bearer ${key}` })).status).toBe(403)
    const next = Tokens.parse(
      (await exchange({ grant_type: 'refresh_token', refresh_token: refresh, client_id: client })).json,
    )
    expect([(await call(key, 'tools/list')).status, (await call(next.access_token, 'tools/list')).status]).toEqual([
      401, 200,
    ])
    expect((await exchange({ grant_type: 'refresh_token', refresh_token: refresh, client_id: client })).status).toBe(
      400,
    )
    expect((await call(next.access_token, 'tools/list')).status).toBe(401)
    const second = await connect(),
      its = Tokens.parse((await second.tokens()).json)
    expect((await second.tokens()).status).toBe(400)
    expect((await call(its.access_token, 'tools/list')).status).toBe(401)
    const third = await connect(),
      last = Tokens.parse((await third.tokens()).json)
    await new Browser(origin).post('/oauth/revoke', new URLSearchParams({ token: last.refresh_token }))
    expect((await call(last.access_token, 'tools/list')).status).toBe(401)
  })
  it('P03 connects no app any more once the session that was asked has ended, neither with the yes nor with the code', async () => {
    const other = new Browser(origin)
    await other.post('/arrive', new URLSearchParams({ email, password }))
    const { tokens } = await connect('Let it only read', other),
      still = await connect('Let it only read', other)
    expect((await still.tokens()).status).toBe(200)
    await other.post('/sign-out', {})
    expect((await tokens()).json).toMatchObject({ error: 'invalid_grant' })
    const ben = await joins(office, acme, 'bea', 'viewer'),
      asked = await office.signIn.askFor(ben.key, {
        app: 'key',
        appName: 'Own key',
        kind: 'agent',
        onlyReads: true,
        resource: '',
        days: 1,
      })
    if ('refused' in asked) throw new Error(asked.message)
    const its = await office.settings.sessions(ben.key),
      [only] = 'refused' in its ? [] : its
    await office.settings.endSession(ben.key, only?.id ?? '')
    expect(await office.signIn.arrived(asked.arrival)).toBeUndefined()
    expect(await office.signIn.start(asked.arrival, asked.says.print)).toMatchObject({ refused: 'not_allowed' })
  })
  it('T13 offers thirteen tools that say what they do, what they risk, and how the common edits look', async () => {
    const key = Tokens.parse((await (await connect()).tokens()).json).access_token,
      hello = result(
        await call(key, 'initialize', {
          protocolVersion: '2025-06-18',
          capabilities: {},
          clientInfo: { name: 'test', version: '1' },
        }),
      )
    expect(hello).toMatchObject({ serverInfo: { name: 'agent-office' }, instructions: saying('g1') })
    const { tools } = z
      .object({
        tools: z.array(
          z.object({
            name: z.string(),
            description: z.string(),
            inputSchema: z.object({ type: z.string() }),
            annotations: z.object({ readOnlyHint: z.boolean(), destructiveHint: z.boolean(), title: z.string() }),
            _meta: z.record(z.string(), z.unknown()).optional(),
          }),
        ),
      })
      .parse(result(await call(key, 'tools/list')))
    expect(tools.map((t) => t.name)).toEqual([
      'search',
      'fetch',
      'download',
      'open',
      'upload',
      'create',
      'edit',
      'undo',
      'restore',
      'merge',
      'share',
      'delete',
      'decide',
      'session',
    ])
    expect(tools.filter((t) => t.annotations.readOnlyHint).map((t) => t.name)).toEqual([
      'search',
      'fetch',
      'download',
      'open',
    ])
    expect(tools.find((t) => t.name === 'edit')?.description).toContain('"edit":"setLine"')
    const uri = z
      .object({ ui: z.object({ resourceUri: z.string() }) })
      .parse(tools.find((t) => t.name === 'open')?._meta).ui.resourceUri
    expect(result(await call(key, 'resources/read', { uri }))).toMatchObject({
      contents: [{ uri, mimeType: 'text/html;profile=mcp-app' }],
    })
    process.stdout.write(`the tool list has ${JSON.stringify(tools).length} characters\n`)
    const reads = Tokens.parse((await (await connect('Let it only read')).tokens()).json).access_token
    expect(
      z
        .object({ tools: z.array(z.object({ name: z.string() })) })
        .parse(result(await call(reads, 'tools/list')))
        .tools.map((t) => t.name),
    ).toEqual(['search', 'fetch', 'download', 'open'])
    expect(
      Answer.parse((await call(reads, 'tools/call', { name: 'create', arguments: {} })).json).error?.message,
    ).toContain('no tool')
  })
  it('T14 lets an agent find, make, read and change a file, and leaves the yes to the person', async () => {
    const key = Tokens.parse((await (await connect()).tokens()).json).access_token,
      made = await tool(key, 'create', { type: 'document', title: 'From Claude', changeId: 'g1-c1' }),
      { id, request, seen } = z
        .object({ id: z.string(), request: z.string(), seen: z.string() })
        .parse(made.structuredContent)
    const edited = await tool(key, 'edit', {
      id,
      request,
      seen: [seen],
      baseRevision: 0,
      changeId: 'g1-c2',
      edits: [{ edit: 'insertLine', after: 'start', line: { number: 12 } }],
    })
    expect(edited.structuredContent).toMatchObject({ status: 'done', revision: 1 })
    expect(edited.content[0]?.text).toContain('"status":"done"')
    expect(
      (await tool(key, 'edit', { id, baseRevision: 0, changeId: 'g1-c3', edits: [{ edit: 'nothing' }] })).isError,
    ).toBe(true)
    expect((await tool(key, 'open', { id })).structuredContent).toMatchObject({ url: `${origin}/files/${id}` })
    const asked = await tool(key, 'delete', { id, changeId: 'g1-c4' }),
      url = String(asked.structuredContent['approvalUrl']),
      approval = url.split('/').at(-1) ?? ''
    expect((await web.get(`/v1/approvals/${approval}`)).json).toMatchObject({
      askedBy: 'Ann',
      app: 'Claude <b>',
      state: 'waiting',
    })
    expect(
      (
        await web.post('/v1/decide', {
          id: approval,
          decisions: [{ item: approval, choice: 'approve' }],
          changeId: 'g1-d1',
        })
      ).json,
    ).toMatchObject({ status: 'done' })
    expect((await tool(key, 'delete', { id, changeId: 'g1-c4' })).structuredContent).toMatchObject({ status: 'done' })
    const ben = await joins(office, acme, 'ben', 'viewer'),
      personal = await office.signIn.askFor(ben.key, {
        app: 'key',
        appName: 'Own key',
        kind: 'agent',
        onlyReads: false,
        resource: '',
        days: 1,
      })
    if ('refused' in personal) throw new Error(personal.message)
    const own = await office.signIn.start(personal.arrival, personal.says.print)
    expect((await tool('refused' in own ? '' : own.key, 'fetch', { id })).structuredContent).toMatchObject({
      error: { refused: 'not_found' },
    })
  })
})
