import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Browser } from './browser.ts'
import { version } from './release-version.ts'
import { company, makePlace, openOffice, type Place } from './test-office.ts'

describe('the addresses that a machine asks first', () => {
  let place: Place, office: Office, web: Browser
  const document = '/.well-known/oauth-protected-resource/mcp'
  beforeAll(async () => {
    place = await makePlace()
    const { people } = place,
      handle: typeof people.handle = (request) => {
        const { pathname } = new URL(request.url)
        return pathname === document
          ? Promise.resolve(Response.json({ resource: 'https://office.test/mcp' }))
          : people.handle(request)
      }
    office = openOffice({ ...place, people: { ...people, handle } })
    const { port } = await office.listen({ port: 0 })
    web = new Browser(`http://127.0.0.1:${port}`)
  }, 60_000)
  afterAll(() => office.close())

  it('T01 shows an agent without a key where it can sign in, as Agent Access says it [cap:WORK-K1]', async () => {
    expect(await web.get(document)).toMatchObject({ status: 200, json: { resource: 'https://office.test/mcp' } })
    expect((await web.get('/.well-known/anything-else')).status).toBe(404)
  })
  it('P09 tells somebody who is signed in where to connect an agent, and nobody else', async () => {
    const { boss } = await company(office, 'acme')
    expect((await web.get('/v1/connecting', boss.shows)).json).toMatchObject({ key: null })
    expect((await web.get('/v1/connecting')).status).toBe(401)
  })
  it('V04 says that it is healthy only as long as the database answers [cap:WORK-H1]', async () => {
    expect((await web.get('/health')).json).toEqual({ status: 'done', version })
    await place.drop()
    expect((await web.get('/health')).status).toBeGreaterThanOrEqual(500)
  })
})
