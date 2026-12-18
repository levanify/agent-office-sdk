import { createHash, randomBytes } from 'node:crypto'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Office } from '@office/server'
import { appWebsite, type AppWebsite } from './app-descriptions.ts'
import { Browser, type Page } from './browser.ts'
import { company, good, makePlace, openOffice, type Company, type Place } from './test-office.ts'

const Tokens = z.object({ access_token: z.string(), refresh_token: z.string() })
describe('agents that describe themselves on their own website', () => {
  let place: Place, office: Office, acme: Company, web: Browser, origin: string, website: AppWebsite
  beforeAll(async () => {
    place = await makePlace()
    website = await appWebsite()
    const first = openOffice(place), { port } = await first.listen({ port: 0 })
    await first.close()
    origin = `http://127.0.0.1:${port}`
    office = openOffice(place, { origin, internalHosts: [website.host] })
    await office.listen({ port })
    acme = await company(office, 'acme')
    web = new Browser(origin)
    await web.post('/sign-in/new', { key: good(await office.settings.invite(acme.boss.key, 'ann@acme.test', false)).key, email: 'ann@acme.test', name: 'Ann', password: 'a long enough one' })
    await web.post('/arrive', new URLSearchParams({ email: 'ann@acme.test', password: 'a long enough one', next: '/' }))
  }, 60_000)
  afterAll(async () => { await office.close(); await website.close(); await place.drop() })
  const pair = () => { const verifier = randomBytes(32).toString('base64url'); return { verifier, challenge: createHash('sha256').update(verifier).digest('base64url') } }
  const describes = (path: string, more: Readonly<Record<string, unknown>> = {}): string => { const id = `https://${website.host}${path}`; website.answer(path, { body: JSON.stringify({ client_id: id, client_name: 'Helper', redirect_uris: ['https://helper.test/back', 'http://localhost/back'], token_endpoint_auth_method: 'none', ...more }) }); return id }
  const ask = (client: string, challenge: string, redirect: string, who = web): Promise<Page> => who.get(`/oauth/authorize?${new URLSearchParams({ response_type: 'code', client_id: client, redirect_uri: redirect, code_challenge: challenge, code_challenge_method: 'S256' }).toString()}`)
  const exchange = (fields: Readonly<Record<string, string>>): Promise<Page> => new Browser(origin).post('/oauth/token', new URLSearchParams(fields))

  it.each(['https://helper.test/back', 'http://localhost:53172/back'])('T12 connects an app that was never registered, and goes back to %s', async (redirect) => {
    expect((await web.get('/.well-known/oauth-authorization-server')).json).toMatchObject({ client_id_metadata_document_supported: true })
    const client = describes('/app.json'), { verifier, challenge } = pair(), page = await ask(client, challenge, redirect)
    expect(page.text).toContain('Connect Helper?')
    expect(page.text).toContain(`described by <b>${website.host}</b>`)
    const back = new URL((await web.submit(page, 'Let it only read')).headers.get('location') ?? ''), code = back.searchParams.get('code') ?? ''
    expect(back.href.startsWith(redirect)).toBe(true)
    const tokens = Tokens.parse((await exchange({ grant_type: 'authorization_code', code, client_id: client, redirect_uri: redirect, code_verifier: verifier })).json)
    expect((await exchange({ grant_type: 'refresh_token', refresh_token: tokens.refresh_token, client_id: client })).status).toBe(200)
  })
  it('T12 reads nothing for somebody who is not signed in, and reads a description again only after a while', async () => {
    const client = describes('/quiet.json'), { challenge } = pair(), before = website.asked(), stranger = await ask(client, challenge, 'https://helper.test/back', new Browser(origin))
    expect([stranger.text.includes('Sign in to Agent Office'), stranger.text.includes(website.host), website.asked() - before]).toEqual([true, true, 0])
    for (let n = 0; n < 3; n++) expect((await ask(client, challenge, 'https://helper.test/back')).status).toBe(200)
    expect(website.asked() - before).toBe(1)
  })
  it('T12 refuses a description that names somebody else, hides something, or lies inside our network', async () => {
    const { challenge } = pair(), status = async (client: string, redirect = 'https://helper.test/back'): Promise<number> => (await ask(client, challenge, redirect)).status, at = (path: string): string => `https://${website.host}${path}`
    const good = describes('/good.json')
    website.answer('/moved.json', { status: 302, body: '', goesTo: good })
    website.answer('/page.json', { type: 'text/html', body: JSON.stringify({ client_id: at('/page.json'), redirect_uris: ['https://helper.test/back'] }) })
    website.answer('/broken.json', { body: '{"client_id":' })
    const bad = [describes('/other.json', { client_id: good }), describes('/secret.json', { token_endpoint_auth_method: 'client_secret_basic' }), describes('/script.json', { redirect_uris: ['javascript:alert(1)'] }), describes('/huge.json', { more: 'x'.repeat(100_000) }), describes('/none.json', { redirect_uris: [] }),
      at('/moved.json'), at('/page.json'), at('/broken.json'), at('/missing.json'), 'https://localhost/app.json', 'https://127.0.0.1/app.json', 'https://nobody.invalid/app.json']
    for (const client of bad) expect([client, await status(client)]).toEqual([client, 400])
    expect([await status(good), await status(good, 'https://evil.test/back'), await status(good, 'http://localhost:1234/other')]).toEqual([200, 400, 400])
  })
})
