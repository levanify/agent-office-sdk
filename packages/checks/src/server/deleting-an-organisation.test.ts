import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { outsideListIn, type Office, type OutsidePlace } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import { fillEveryKind } from '../access/both-filled.ts'
import { Browser } from './browser.ts'
import { goesLive } from './live-person.ts'
import { foundAnywhere, rowsOf } from './searched-everywhere.ts'
import { agentOf, comesBack, company, good, idIn, joins, makePlace, openOffice, saying, type Caller, type Company, type Place } from './test-office.ts'

const shut = { refused: 'closed' }

describe('deleting an organisation', () => {
  let place: Place, office: Office, outside: string
  const gone = (): OutsidePlace => ({ list: join(outside, 'gone.txt'), number: join(outside, 'last') })
  const open = (): Office => openOffice(place, { outside: gone() })
  const arrives = (name: string, where: string) => office.signIn.arrive({ issuer: 'https://test', subject: `${name}@${where}`, email: `${name}@${where}.test`, emailChecked: true, name })
  const asks = async (its: Company, who = its.boss, name = 'acme') => office.settings.deleteOrganisation(who.key, name, new Date())
  const daysPass = (its: Company, days: number): Promise<unknown> => place.database.ask('update organisation set closed_at = closed_at - make_interval(days => $2) where id = $1', [its.id, days])
  const looks = async (its: Company, at = office): Promise<void> => { await at.plans.look(its.id); await at.plans.run() }
  beforeAll(async () => { place = await makePlace(); outside = await mkdtemp(join(tmpdir(), 'office-outside-')); office = open() }, 60_000)
  afterAll(async () => { await office.close(); await place.drop(); await rm(outside, { recursive: true, force: true }) })

  it('V09 asks an administrator to type the name, then shuts everybody out at once, with open pages, agents and links', async () => {
    const its = await company(office, 'acme'), ben = await joins(office, its, 'ben', 'editor'), agent = await agentOf(its.boss), id = await its.boss.note('Plan', ['one'], its.shared), person = goesLive(office, ben, id)
    await person.next('welcome')
    const url = new URL(idIn(await its.boss.do('download', { id, format: 'office' }), 'url'), 'http://localhost'), { port } = await office.listen({ port: 0 }), link = `http://127.0.0.1:${port}${url.pathname}${url.search}`
    expect((await fetch(link)).status).toBe(200)
    expect(await asks(its, ben)).toMatchObject({ refused: 'not_allowed' })
    expect(await asks(its, agent)).toMatchObject({ refused: 'not_allowed' })
    expect(await asks(its, its.boss, 'acne')).toMatchObject({ refused: 'invalid', message: saying('acme') })
    good(await asks(its))
    expect(await person.next('closed')).toMatchObject({ why: 'no_access' })
    for (const who of [its.boss, ben, agent]) expect(await who.send('fetch', { id, what: 'content' })).toMatchObject(shut)
    expect((await fetch(link)).status).toBe(404)
    const { arrival, organisations } = await arrives('ben', its.id.toLowerCase())
    expect(organisations).toEqual([])
    expect(await office.signIn.choose(arrival, its.id)).toHaveProperty('refused')
    expect(await office.signIn.bringBack(arrival, its.id, new Date())).toMatchObject({ refused: 'not_allowed' })
    person.leave()
  })
  it('V09 brings everything back within 30 days, also the keys and the time that a file still has in the bin', async () => {
    const its = await company(office, 'acme'), agent = await agentOf(its.boss), id = await its.boss.note('Plan', ['one'], its.shared), binned = await its.boss.note('Old', ['two'], its.shared)
    good(await its.boss.approve(await its.boss.send('delete', { id: binned, changeId: its.boss.changeId() })))
    await place.database.ask("update artifact set gone_at = now() - interval '20 days' where id = $1", [binned])
    good(await asks(its))
    await daysPass(its, 29)
    await place.database.ask("update artifact set gone_at = gone_at - interval '29 days' where id = $1", [binned])
    await looks(its)
    await office.care.clean()
    const { arrival } = await arrives('boss', 'acme')
    expect(await office.signIn.closed(arrival)).toContainEqual(expect.objectContaining({ id: its.id, closed_for: 'asked', administrator: true }))
    expect(await office.signIn.bringBack(arrival, its.id, new Date())).toBe(true)
    await office.care.clean()
    expect(await agent.lines(id)).toEqual(['one'])
    good(await its.boss.send('restore', { id: binned, baseRevision: 0, changeId: its.boss.changeId() }))
    expect(await its.boss.lines(binned)).toEqual(['two'])
  })

  const words = ['Zirkonium', 'Quetzalweg', 'xylophia']
  const filled = async (name: string): Promise<{ readonly its: Company; readonly ben: Caller }> => {
    const its = await company(office, name), ben = await joins(office, its, 'xylophia', 'editor')
    await fillEveryKind(its, ben)
    const id = await its.boss.note('Zirkonium', ['The Quetzalweg is closed', 5], its.shared)
    good(await office.settings.addTeam(its.boss.key, 'Zirkonium team'))
    good(await office.settings.invite(its.boss.key, 'late@quetzalweg.test', false))
    good(await office.settings.addSigningKey(its.boss.key, 'Zirkonium key', undefined))
    await (await agentOf(its.boss)).do('search', { query: 'Quetzalweg' })
    await its.boss.do('download', { id, format: 'office' })
    await office.care.run()
    return { its, ben }
  }
  it('V09 leaves no row and no stored file with its ID or its words, and touches nothing of the others', async () => {
    const other = await company(office, 'rival')
    await fillEveryKind(other, await joins(office, other, 'ann', 'editor'))
    const { its } = await filled('acme'), { key } = good(await office.settings.invite(other.boss.key, 'both@acme.test', false)), both = await arrives('both', 'acme')
    expect(await office.signIn.acceptInvite(both.arrival, key)).toBe(other.id)
    const second = good(await office.settings.invite(its.boss.key, 'both@acme.test', false)), again = await arrives('both', 'acme')
    expect(await office.signIn.acceptInvite(again.arrival, second.key)).toBe(its.id)
    await office.care.run()
    const before = await rowsOf(place, other.id), everywhere = (await foundAnywhere(place, [its.id, ...words])).map((where) => where.replace(/.* in the (table|file|name)/, '$1'))
    expect(new Set(everywhere).size).toBeGreaterThan(20)
    good(await asks(its))
    await daysPass(its, 29)
    await looks(its)
    expect(Object.keys(await rowsOf(place, its.id)).length).toBeGreaterThan(20)
    await daysPass(its, 1)
    await looks(its)
    expect(await foundAnywhere(place, [its.id, ...words])).toEqual([])
    expect(await rowsOf(place, other.id)).toEqual(before)
    expect(await comesBack(office, other, 'both', 'acme')).toBeDefined()
    expect(await readFile(join(outside, 'gone.txt'), 'utf8')).toContain(its.id)
  }, 60_000)
  it('V09 finishes after a server stopped between the files and the rows, and nobody brings back half of it', async () => {
    const { its } = await filled('acme')
    await place.database.ask(`create function stops() returns trigger language plpgsql as $$ begin if old.id = '${its.id}' then raise exception 'the server stopped'; end if; return old; end $$`)
    await place.database.ask('create trigger stops before delete on organisation for each row execute function stops()')
    good(await asks(its))
    await daysPass(its, 30)
    await looks(its)
    expect(Object.keys(await rowsOf(place, its.id)).length).toBeGreaterThan(20)
    const { arrival } = await arrives('boss', 'acme')
    expect(await office.signIn.bringBack(arrival, its.id, new Date())).toMatchObject({ refused: 'not_allowed' })
    await place.database.ask('drop trigger stops on organisation')
    await office.close()
    office = open()
    await office.care.clean()
    await office.plans.run()
    expect(await foundAnywhere(place, [its.id, ...words])).toEqual([])
  }, 60_000)
  it('V09 deletes it again when an older state of the database comes back', async () => {
    const { its } = await filled('acme'), entry = { what: 'deleted', organisation: its.id, about: its.id, whose: null, role: null, at: new Date().toISOString() } as const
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
  it('V09 is asked for on a page, and undone with a button where people sign in', async () => {
    const place = await makePlace(), first = openOffice(place), { port } = await first.listen({ port: 0 }), origin = `http://127.0.0.1:${port}`
    await first.close()
    const office = openOffice(place, { origin }), web = new Browser(origin), email = 'olga@acme.test', password = 'long enough to type'
    await office.listen({ port })
    const { arrival } = good(await office.signIn.newPassword(await office.signIn.firstKey() ?? '', email, 'Olga', password))
    expect((await web.get('/organisation/delete')).headers.get('location')).toBe('/sign-in?next=%2Forganisation%2Fdelete')
    await web.post('/arrive/found', new URLSearchParams({ arrival, name: 'Acme & Co' }))
    const asks = await web.get('/organisation/delete'), wrong = await web.submit(asks, 'Delete', { name: 'Acme' })
    expect([wrong.status, wrong.text]).toEqual([403, saying('type the name of the organisation')])
    expect((await web.submit(asks, 'Delete', { name: 'Acme & Co' })).text).toContain('is closed')
    expect((await web.get('/v1/me')).status).toBe(401)
    const back = await web.post('/arrive', new URLSearchParams({ email, password }))
    expect(back.text).toContain('because Olga asked to delete it')
    expect((await web.submit(back, 'Bring')).status).toBe(303)
    expect((await web.get('/v1/me')).json).toMatchObject({ organisation: { name: 'Acme & Co' } })
    await office.close()
    await place.drop()
  }, 60_000)
  it('V09 tells everybody in the app who closed it and until when, and lets an administrator bring it back there', async () => {
    const place = await makePlace(), before = openOffice(place), { port } = await before.listen({ port: 0 }), origin = `http://127.0.0.1:${port}`, [olga, ben] = [new Browser(origin), new Browser(origin)], password = 'long enough to type'
    await before.close()
    const office = openOffice(place, { origin })
    await office.listen({ port })
    const first = good(await office.signIn.newPassword(await office.signIn.firstKey() ?? '', 'olga@acme.test', 'Olga', password)), Reply = z.object({ arrival: z.string(), organisations: z.array(z.unknown()), closed: z.array(z.object({ id: z.string(), says: z.string(), mayBringBack: z.boolean() })) })
    await olga.send('POST', '/sign-in/found', { arrival: first.arrival, name: 'Acme' })
    const invited = z.object({ url: z.string() }).parse((await olga.send('POST', '/v1/invites', { email: 'ben@acme.test', administrator: false })).json), key = new URLSearchParams(new URL(invited.url).hash.slice(1)).get('invite') ?? ''
    const its = Reply.parse((await ben.send('POST', '/sign-in/new', { key, email: 'ben@acme.test', name: 'Ben', password })).json), id = z.object({ id: z.string() }).parse(its.organisations[0]).id
    expect(its.closed).toEqual([])
    await ben.send('POST', '/sign-in/organisation', { arrival: its.arrival, organisation: id })
    expect((await ben.get('/v1/me')).json).toMatchObject({ person: { name: 'Ben' } })
    await olga.send('POST', '/v1/organisation/delete', { name: 'Acme' })
    const told = await ben.get('/v1/me'), signsIn = async (who: Browser, email: string) => Reply.parse((await who.send('POST', '/sign-in', { email, password })).json)
    expect([told.status, told.json]).toEqual([401, { error: { refused: 'closed', message: saying('because Olga asked to delete it') } }])
    const bens = await signsIn(ben, 'ben@acme.test'), hers = await signsIn(olga, 'olga@acme.test')
    expect([bens, hers]).toMatchObject([{ organisations: [], closed: [{ id, says: saying('Olga'), mayBringBack: false }] }, { organisations: [], closed: [{ id, says: saying('Olga'), mayBringBack: true }] }])
    expect((await ben.send('POST', '/sign-in/back', { arrival: bens.arrival, organisation: id })).status).toBe(403)
    expect((await olga.send('POST', '/sign-in/back', { arrival: hers.arrival, organisation: id })).status).toBe(200)
    for (const who of [olga, ben]) expect((await who.get('/v1/me')).json).toMatchObject({ organisation: { name: 'Acme' } })
    await office.close()
    await place.drop()
  }, 60_000)
})
