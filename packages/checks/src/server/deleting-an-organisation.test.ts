import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { outsideListIn, type Office, type OutsidePlace } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { fillEveryKind } from '../access/both-filled.ts'
import { Browser } from './browser.ts'
import { goesLive } from './live-person.ts'
import { foundAnywhere, rowsOf } from './searched-everywhere.ts'
import {
  comesIn,
  personIn,
  peopleOf,
  agentOf,
  company,
  good,
  idIn,
  joins,
  makePlace,
  openOffice,
  saying,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

const shut = { refused: 'closed' }

describe('deleting an organisation', () => {
  let place: Place, office: Office, outside: string
  const gone = (): OutsidePlace => ({ list: join(outside, 'gone.txt'), number: join(outside, 'last') })
  const open = (): Office => openOffice(place, { outside: gone() })
  const asks = async (its: Company, who = its.boss, name = 'acme') =>
    office.settings.deleteOrganisation(who.key, name, new Date())
  const daysPass = (its: Company, days: number): Promise<unknown> =>
    place.database.ask('update organisation set closed_at = closed_at - make_interval(days => $2) where id = $1', [
      its.id,
      days,
    ])
  const looks = async (its: Company, at = office): Promise<void> => {
    await at.plans.look(its.id)
    await at.plans.run()
  }
  beforeAll(async () => {
    place = await makePlace()
    outside = await mkdtemp(join(tmpdir(), 'office-outside-'))
    office = open()
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
    await rm(outside, { recursive: true, force: true })
  })

  it('V09 asks an administrator to type the name, then shuts everybody out at once, with open pages, agents and links', async () => {
    const its = await company(office, 'acme'),
      ben = await joins(office, its, 'ben', 'editor'),
      agent = await agentOf(its.boss),
      id = await its.boss.note('Plan', ['one'], its.shared),
      person = goesLive(office, ben, id)
    await person.next('welcome')
    const url = new URL(idIn(await its.boss.do('download', { id, format: 'office' }), 'url'), 'http://localhost'),
      { port } = await office.listen({ port: 0 }),
      link = `http://127.0.0.1:${port}${url.pathname}${url.search}`
    expect((await fetch(link)).status).toBe(200)
    expect(await asks(its, ben)).toMatchObject({ refused: 'not_allowed' })
    expect(await asks(its, agent)).toMatchObject({ refused: 'not_allowed' })
    expect(await asks(its, its.boss, 'acne')).toMatchObject({ refused: 'invalid', message: saying('acme') })
    good(await asks(its))
    expect(await person.next('closed')).toMatchObject({ why: 'no_access' })
    for (const who of [its.boss, ben, agent])
      expect(await who.send('fetch', { id, what: 'content' })).toMatchObject(shut)
    expect((await fetch(link)).status).toBe(404)
    expect(await office.settings.closed(ben.key)).toMatchObject({ says: saying('boss'), mayBringBack: false })
    expect(await office.settings.bringBack(ben.key, new Date())).toMatchObject({ refused: 'not_allowed' })
    person.leave()
  })
  it('V09 brings everything back within 30 days, also the keys and the time that a file still has in the bin', async () => {
    const its = await company(office, 'acme'),
      agent = await agentOf(its.boss),
      id = await its.boss.note('Plan', ['one'], its.shared),
      binned = await its.boss.note('Old', ['two'], its.shared)
    good(await its.boss.approve(await its.boss.send('delete', { id: binned, changeId: its.boss.changeId() })))
    await place.database.ask("update artifact set gone_at = now() - interval '20 days' where id = $1", [binned])
    good(await asks(its))
    await daysPass(its, 29)
    await place.database.ask("update artifact set gone_at = gone_at - interval '29 days' where id = $1", [binned])
    await looks(its)
    await office.care.clean()
    expect(await office.settings.closed(its.boss.key)).toMatchObject({ name: 'acme', mayBringBack: true })
    expect(await office.settings.bringBack(its.boss.key, new Date())).toBe(true)
    await office.care.clean()
    expect(await agent.lines(id)).toEqual(['one'])
    good(await its.boss.send('restore', { id: binned, baseRevision: 0, changeId: its.boss.changeId() }))
    expect(await its.boss.lines(binned)).toEqual(['two'])
  })

  const words = ['Zirkonium', 'Quetzalweg', 'xylophia']
  const filled = async (name: string): Promise<{ readonly its: Company; readonly ben: Caller }> => {
    const its = await company(office, name),
      ben = await joins(office, its, 'xylophia', 'editor')
    await fillEveryKind(its, ben)
    const id = await its.boss.note('Zirkonium', ['The Quetzalweg is closed', 5], its.shared)
    await (await agentOf(its.boss)).do('search', { query: 'Quetzalweg' })
    await its.boss.do('download', { id, format: 'office' })
    await office.care.run()
    return { its, ben }
  }
  it('V09 leaves no row and no stored file with its ID or its words, and touches nothing of the others', async () => {
    const other = await company(office, 'rival')
    await fillEveryKind(other, await joins(office, other, 'ann', 'editor'))
    const { its } = await filled('acme'),
      both = await joins(office, other, 'both')
    peopleOf(office).join(personIn(other, 'both'), its.id)
    await comesIn(office, personIn(other, 'both'), its.id).do('search', { query: 'Quetzalweg' })
    await office.care.run()
    const before = await rowsOf(place, other.id),
      everywhere = (await foundAnywhere(place, [its.id, ...words])).map((where) =>
        where.replace(/.* in the (table|file|name)/, '$1'),
      )
    expect(new Set(everywhere).size).toBeGreaterThan(20)
    good(await asks(its))
    await daysPass(its, 29)
    await looks(its)
    expect(Object.keys(await rowsOf(place, its.id)).length).toBeGreaterThan(20)
    await daysPass(its, 1)
    await looks(its)
    expect(await foundAnywhere(place, [its.id, ...words])).toEqual([])
    expect(await rowsOf(place, other.id)).toEqual(before)
    expect(good(await office.settings.me(both.key)).organisation.name).toBe('rival')
    expect(await readFile(join(outside, 'gone.txt'), 'utf8')).toContain(its.id)
  }, 60_000)
  it('V09 finishes after a server stopped between the files and the rows, and nobody brings back half of it', async () => {
    const { its } = await filled('acme')
    await place.database.ask(
      `create function stops() returns trigger language plpgsql as $$ begin if old.id = '${its.id}' then raise exception 'the server stopped'; end if; return old; end $$`,
    )
    await place.database.ask('create trigger stops before delete on organisation for each row execute function stops()')
    good(await asks(its))
    await daysPass(its, 30)
    await looks(its)
    expect(Object.keys(await rowsOf(place, its.id)).length).toBeGreaterThan(20)
    expect(await office.settings.bringBack(its.boss.key, new Date())).toMatchObject({ refused: 'not_allowed' })
    await place.database.ask('drop trigger stops on organisation')
    await office.close()
    office = open()
    await office.care.clean()
    await office.plans.run()
    expect(await foundAnywhere(place, [its.id, ...words])).toEqual([])
  }, 60_000)
  it('V09 deletes it again when an older state of the database comes back', async () => {
    const { its } = await filled('acme'),
      entry = {
        what: 'deleted',
        organisation: its.id,
        about: its.id,
        whose: null,
        role: null,
        at: new Date().toISOString(),
      } as const
    await office.close()
    await outsideListIn(gone()).add([entry], { number: 0, print: '' })
    office = open()
    await office.listen({ port: 0 })
    expect(await its.boss.on(office).send('search', { query: 'Zirkonium' })).toMatchObject(shut)
    await office.plans.run()
    expect(await foundAnywhere(place, [its.id, ...words])).toEqual([])
  }, 60_000)
})

describe('the pages around deleting an organisation', () => {
  it('V09 is asked for on a page, and undone with a button on another, and tells everybody who closed it and until when', async () => {
    const place = await makePlace(),
      first = openOffice(place),
      { port } = await first.listen({ port: 0 }),
      origin = `http://127.0.0.1:${port}`
    await first.close()
    const office = openOffice(place, { origin })
    await office.listen({ port })
    const its = await company(office, 'Acme & Co'),
      ben = new Browser(origin, (await joins(office, its, 'ben')).shows),
      web = new Browser(origin, its.boss.shows)
    expect((await new Browser(origin).get('/organisation/delete')).headers.get('location')).toBe(
      '/access/signin?return=%2Forganisation%2Fdelete',
    )
    expect((await ben.get('/organisation/delete')).status).toBe(403)
    const asks = await web.get('/organisation/delete'),
      wrong = await web.submit(asks, 'Delete', { name: 'Acme' })
    expect([wrong.status, wrong.text]).toEqual([403, saying('type the name of the organisation')])
    expect((await web.submit(asks, 'Delete', { name: 'Acme & Co' })).text).toContain('is closed')
    for (const who of [web, ben]) {
      const told = await who.get('/v1/me')
      expect([told.status, told.json]).toEqual([
        401,
        { error: { refused: 'closed', message: saying('because boss asked to delete it') } },
      ])
    }
    const bens = await ben.get('/organisation/back'),
      back = await web.get('/organisation/back')
    for (const page of [bens, back]) expect(page.text).toContain('because boss asked to delete it')
    expect(bens.text).not.toContain('<form')
    expect((await web.submit(back, 'Bring')).status).toBe(303)
    for (const who of [web, ben])
      expect((await who.get('/v1/me')).json).toMatchObject({ organisation: { name: 'Acme & Co' } })
    await office.close()
    await place.drop()
  }, 60_000)
})
