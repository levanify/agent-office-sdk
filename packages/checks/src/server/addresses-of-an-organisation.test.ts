import { newMoveKey, type Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Browser } from './browser.ts'
import {
  company,
  holding,
  isRemoved,
  joins,
  makePlace,
  matching,
  openOffice,
  personIn,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('what the page of an organisation sends', () => {
  let place: Place, office: Office, its: Company, ben: Caller, web: Browser, bens: Browser
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    its = await company(office, 'acme')
    ben = await joins(office, its, 'ben', 'editor')
    const { port } = await office.listen({ port: 0 })
    web = new Browser(`http://127.0.0.1:${port}`, its.boss.shows)
    bens = new Browser(`http://127.0.0.1:${port}`, ben.shows)
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('P02 adds a workspace for somebody, and shows it to nobody else until they share it', async () => {
    const finds = { query: '' }
    expect((await bens.post('/v1/workspaces', { name: '' })).status).toBe(400)
    const added = await bens.post('/v1/workspaces', { name: 'Finance', zone: 'Asia/Singapore' })
    expect(added.json).toEqual({ id: matching(/^w_/) })
    expect(await ben.do('search', finds)).toMatchObject({ results: holding({ title: 'Finance' }) })
    expect(await its.boss.do('search', finds)).not.toMatchObject({ results: holding({ title: 'Finance' }) })
  })
  it('O03 lists the files that nobody owns any more, and gives one to somebody', async () => {
    const leaves = await joins(office, its, 'nia', 'editor'),
      id = await leaves.note('Left behind', ['one'])
    expect((await web.get('/v1/ownerless')).json).toEqual({ files: [] })
    await isRemoved(its.boss, leaves)
    expect((await bens.get('/v1/ownerless')).json).toMatchObject({ error: { refused: 'not_allowed' } })
    expect((await web.get('/v1/ownerless')).json).toEqual({ files: holding({ id }) })
    expect((await web.post(`/v1/ownerless/${id}`, { person: personIn(its, 'ben') })).status).toBe(200)
    expect((await web.get('/v1/ownerless')).json).toEqual({ files: [] })
    expect(await ben.lines(id)).toEqual(['one'])
  })
  it('V08 asks for a move with the code of the new server, and takes that back [cap:WORK-H1]', async () => {
    const asks = await web.get('/organisation/move')
    expect((await web.submit(asks, 'Ask for the move', { code: 'office-move-abc' })).status).toBe(403)
    const will = await web.submit(asks, 'Ask for the move', { code: newMoveKey().code })
    expect(will.text).toContain('acme will move')
    expect((await bens.get('/v1/me')).json).toMatchObject({ notice: saying('boss has asked to move acme') })
    expect((await web.submit(will, 'Do not move')).text).toContain('Move acme to another server')
    expect((await bens.get('/v1/me')).json).not.toHaveProperty('notice')
  })
  it('V09 deletes the organisation only when its name is typed, and says until when it can come back', async () => {
    expect((await web.post('/v1/organisation/delete', { name: 'something else' })).status).toBe(400)
    expect((await web.post('/v1/organisation/delete', { name: 'acme' })).json).toMatchObject({
      status: 'done',
      bringBack: saying('/organisation/back'),
    })
    expect(await office.settings.me(its.boss.key)).toMatchObject({ refused: 'closed' })
  })
})
