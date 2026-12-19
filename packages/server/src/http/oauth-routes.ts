import { isRefusal, refuse } from '@office/core'
import { Hono, type Context } from 'hono'
import { z } from 'zod'
import { describesItself, goesBackTo, type Tokens } from '../access/connected-apps.ts'
import { limits } from '../access/limits.data.ts'
import { formOf, jsonOf } from './answers.ts'
import { signInPage } from './arrival-pages.ts'
import { addressOf, cookieKey } from './caller.ts'
import type { Doors } from './doors.ts'
import { hidden, html, page } from './pages.ts'

const scopes: readonly string[] = ['read', 'write'], agentDays = 90
const Registering = z.looseObject({ redirect_uris: z.array(z.string()).min(1), client_name: z.string().optional(), token_endpoint_auth_method: z.string().optional(), grant_types: z.array(z.string()).optional(), response_types: z.array(z.string()).optional() })
const Wanted = z.object({ client_id: z.string(), redirect_uri: z.string(), response_type: z.string(), code_challenge: z.string().optional(), code_challenge_method: z.string().optional(), state: z.string().max(2_000).optional(), scope: z.string().optional(), resource: z.string().optional() })
const wrong = (c: Context, error: string, why: string, status: 400 | 401 | 429 = 400): Response => c.json({ error, error_description: why }, status)
const noPage = (c: Context, why: string): Response => page(c, 'This app cannot be connected', html`<p>${why}</p>`, { status: 400 })
export const doorOfMcp = (doors: Doors): string => `${doors.origin}/mcp`

export function oauthRoutes(doors: Doors): Hono {
  const app = new Hono(), { apps, origin, signIn } = doors, mcp = doorOfMcp(doors)
  const back = (redirect: string, values: Readonly<Record<string, string | undefined>>): string => {
    const url = new URL(redirect)
    for (const [name, value] of Object.entries<string | undefined>({ ...values, iss: origin })) if (value !== undefined) url.searchParams.set(name, value)
    return url.href
  }
  const about = (c: Context): Response => c.json({ resource: mcp, authorization_servers: [origin], scopes_supported: scopes, bearer_methods_supported: ['header'], resource_name: 'Agent Office' })
  app.get('/.well-known/oauth-protected-resource', about)
  app.get('/.well-known/oauth-protected-resource/mcp', about)
  app.get('/.well-known/oauth-authorization-server', (c) => c.json({
    issuer: origin, authorization_endpoint: `${origin}/oauth/authorize`, token_endpoint: `${origin}/oauth/token`, registration_endpoint: `${origin}/oauth/register`, revocation_endpoint: `${origin}/oauth/revoke`,
    scopes_supported: scopes, response_types_supported: ['code'], grant_types_supported: ['authorization_code', 'refresh_token'], token_endpoint_auth_methods_supported: ['none'], code_challenge_methods_supported: ['S256'], authorization_response_iss_parameter_supported: true, client_id_metadata_document_supported: true,
  }))
  app.post('/oauth/register', async (c) => {
    if (!doors.pace.isWithin('newAppsFromOneAddress', addressOf(c, doors))) return wrong(c, 'temporarily_unavailable', 'Too many apps at once. Wait a minute', 429)
    const raw = await jsonOf(c, limits.bytes.description), read = Registering.safeParse(raw)
    if (isRefusal(raw) || !read.success) return wrong(c, 'invalid_client_metadata', 'Send JSON with redirect_uris')
    const { redirect_uris: redirects, client_name: name = 'An app' } = read.data, id = await apps.register(name, redirects)
    if (typeof id !== 'string') return wrong(c, 'invalid_redirect_uri', id.message)
    return c.json({ client_id: id, client_id_issued_at: Math.floor(doors.now().getTime() / 1000), client_name: name, redirect_uris: redirects, token_endpoint_auth_method: 'none', grant_types: ['authorization_code', 'refresh_token'], response_types: ['code'] }, 201)
  })

  app.get('/oauth/authorize', async (c) => {
    const read = Wanted.safeParse(c.req.query())
    if (!read.success) return noPage(c, 'The app did not say who it is. Connect it again from the app.')
    const asked = read.data, client = asked.client_id, isPage = describesItself(client), from = isPage ? new URL(client).host : undefined
    const key = cookieKey(c, doors), me = key === undefined ? undefined : await doors.settings.me(key), here = `/oauth/authorize?${new URL(c.req.url).searchParams.toString()}`
    if (isPage && (me === undefined || isRefusal(me))) return signInPage(c, doors, here, undefined, `An app of ${from ?? ''} wants to connect to your files. Sign in first.`)
    if (isPage && !doors.pace.isWithin('newAppsFromOneAddress', addressOf(c, doors))) return noPage(c, 'Too many apps at once. Wait a minute.')
    const its = isPage ? await apps.described(client) : await apps.app(client)
    if (isRefusal(its)) return noPage(c, `${its.message}. Tell the people who make the app.`)
    if (its === undefined || !goesBackTo(its, asked.redirect_uri)) return noPage(c, 'We do not know this app, or it wants to go to an address that it has not told us. Connect it again from the app.')
    const no = (error: string, why: string): Response => c.redirect(back(asked.redirect_uri, { error, error_description: why, state: asked.state }), 302)
    if (asked.response_type !== 'code') return no('unsupported_response_type', 'Only "code" is supported')
    if (asked.code_challenge_method !== 'S256' || !/^[\w-]{43}$/.test(asked.code_challenge ?? '')) return no('invalid_request', 'Send a code_challenge made with S256')
    if (asked.resource !== undefined && ![mcp, `${mcp}/`, origin, `${origin}/`].includes(asked.resource)) return no('invalid_target', `The resource is ${mcp}`)
    if (key === undefined || me === undefined || isRefusal(me)) return signInPage(c, doors, here, undefined, `${its.name} wants to connect to your files. Sign in first.`)
    const ask = (onlyReads: boolean) => signIn.askFor(key, { app: asked.client_id, appName: its.name, kind: 'agent', onlyReads, resource: mcp, days: agentDays })
    const mayWrite = asked.scope === undefined || asked.scope === '' || asked.scope.split(' ').includes('write'), reads = await ask(true), writes = mayWrite ? await ask(false) : undefined
    if (isRefusal(reads)) return signInPage(c, doors, here, reads)
    if (isRefusal(writes)) return signInPage(c, doors, here, writes)
    const form = (which: typeof reads, says: string, look: string) => html`<form method="post" action="/oauth/decide">${hidden({ client: asked.client_id, redirect: asked.redirect_uri, challenge: asked.code_challenge ?? '', state: asked.state ?? '', arrival: which.arrival, confirmed: which.says.print })}<button class="${look}" name="choice" value="allow">${says}</button></form>`
    const where = new URL(asked.redirect_uri)
    return page(c, `Connect ${its.name}?`, html`<p>${its.name} will work as <b>${me.person.name}</b> (${me.person.email}) in <b>${me.organisation.name}</b>. It sees what you may see. Sharing, deleting and giving people more access still wait for your yes.</p>
      <p class="soft">${from === undefined ? 'We did not check this app.' : html`This app is described by <b>${from}</b>. We did not check it.`} Afterwards you go to <b>${where.protocol === 'https:' || where.protocol === 'http:' ? where.host : where.protocol}</b>. You can end the connection in your settings. It ends by itself after ${agentDays} days.</p>
      ${writes === undefined ? undefined : form(writes, 'Let it read and change files', 'main')}${form(reads, 'Let it only read', writes === undefined ? 'main' : '')}
      <form method="post" action="/oauth/decide">${hidden({ client: asked.client_id, redirect: asked.redirect_uri, state: asked.state ?? '' })}<button name="choice" value="decline">Do not connect it</button></form>`, { goesTo: where.protocol === 'https:' || where.protocol === 'http:' ? where.origin : where.protocol })
  })
  app.post('/oauth/decide', async (c) => {
    const form = await formOf(c), of = (name: string): string => form.get(name) ?? '', redirect = of('redirect'), its = await apps.app(of('client')), state = of('state') === '' ? undefined : of('state')
    if (its === undefined || !goesBackTo(its, redirect)) return noPage(c, 'We do not know this app.')
    if (of('choice') !== 'allow') return c.redirect(back(redirect, { error: 'access_denied', state }), 303)
    const key = cookieKey(c, doors), me = key === undefined ? refuse('no_session', 'Sign in first') : await doors.settings.me(key)
    if (isRefusal(me)) return noPage(c, 'Your session has ended. Connect the app again.')
    const code = await apps.code({ arrival: of('arrival'), confirmed: of('confirmed'), client: of('client'), redirect, challenge: of('challenge') })
    return typeof code === 'string' ? c.redirect(back(redirect, { code, state }), 303) : noPage(c, code.message)
  })

  const given = (c: Context, tokens: Tokens | undefined): Response => {
    c.header('cache-control', 'no-store')
    if (tokens === undefined) return wrong(c, 'invalid_grant', 'This was used already, has ended, or belongs to another app')
    return c.json({ access_token: tokens.key, token_type: 'Bearer', expires_in: Math.max(0, Math.floor((tokens.key_ends_at.getTime() - doors.now().getTime()) / 1000)), refresh_token: tokens.refresh })
  }
  app.post('/oauth/token', async (c) => {
    if (!doors.pace.isWithin('exchangesFromOneAddress', addressOf(c, doors))) return wrong(c, 'temporarily_unavailable', 'Too much at once. Wait a minute', 429)
    const form = await formOf(c), of = (name: string): string => form.get(name) ?? '', client = of('client_id'), resource = form.get('resource')
    if (resource !== undefined && ![mcp, `${mcp}/`, origin, `${origin}/`].includes(resource)) return wrong(c, 'invalid_target', `The resource is ${mcp}`)
    if (of('grant_type') === 'authorization_code') return given(c, await apps.exchange(of('code'), client, of('redirect_uri'), of('code_verifier')))
    if (of('grant_type') === 'refresh_token') return given(c, await apps.refresh(of('refresh_token'), client))
    return wrong(c, 'unsupported_grant_type', 'Use authorization_code or refresh_token')
  })
  app.post('/oauth/revoke', async (c) => { const token = (await formOf(c)).get('token'); if (token !== undefined) await apps.end(token); return c.json({}) })
  return app
}
