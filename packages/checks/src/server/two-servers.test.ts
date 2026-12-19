import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Lifetime } from '@office/draw/editor'
import type { Office } from '@office/server'
import { pause } from './faulty-door.ts'
import { goesLive, type LivePerson } from './live-person.ts'
import { SilentWire } from './silent-wire.ts'
import { company, good, idIn, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

const revisionsSaid = (live: LivePerson): readonly (number | undefined)[] => [...new Set(live.heard.flatMap((m) => (m.kind === 'now' ? [m.revision] : [])))]
const until = async (is: () => boolean): Promise<void> => { while (!is()) await pause(20) }
describe('two servers of one product', () => {
  let place: Place, one: Office, two: Office, acme: Company, wire: SilentWire
  beforeAll(async () => {
    place = await makePlace()
    const owner = new URL(place.database.owner)
    wire = new SilentWire({ host: owner.hostname, port: Number(owner.port) }, 'office_access')
    owner.port = String(await wire.start())
    one = openOffice(place, { server: 'one' })
    two = openOffice({ ...place, database: { ...place.database, owner: owner.toString() } }, { server: 'two' })
    await until(() => !two.rooms.isDeaf())
    acme = await company(one, 'acme')
  }, 120_000)
  afterAll(async () => { wire.carriesAgain(); await two.close(); await one.close(); await wire.stop(); await place.drop() }, 60_000)
  const opened = async (name: string): Promise<{ readonly id: string; readonly who: Caller; readonly live: LivePerson }> => {
    const id = await acme.boss.on(two).note(name, ['a'], acme.shared), who = await joins(one, acme, name, 'viewer')
    const live = goesLive(two, who, id)
    expect(await live.next('welcome')).toMatchObject({ role: 'viewer' })
    return { id, who, live }
  }

  it('P03 closes the open file of somebody on another server within a second after their access was taken away', async () => {
    const { live, who } = await opened('vic'), person = good(await one.settings.me(who.key)).person.id, began = Date.now()
    good(await one.settings.removePerson(acme.boss.key, person))
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    expect(Date.now() - began).toBeLessThan(1_000)
  }, 60_000)
  it('P03 sends nothing more from a server that cannot hear the others, before it has asked', async () => {
    const { live, who, id } = await opened('zoe'), person = good(await one.settings.me(who.key)).person.id
    wire.carriesNothing()
    await until(() => two.rooms.isDeaf())
    good(await one.settings.removePerson(acme.boss.key, person))
    const often = new Lifetime()
    often.every(1, () => { two.rooms.sayNow() })
    await acme.boss.on(two).edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'after the end' } }])
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    often.close()
    expect(JSON.stringify(live.heard)).not.toContain('after the end')
    expect(revisionsSaid(live)).toEqual([1])
    wire.carriesAgain()
    await until(() => !two.rooms.isDeaf())
  }, 60_000)
  it('E09 says the revision of the draft to whoever has the draft open, and that of the file to the others', async () => {
    const id = await acme.boss.note('Both', ['a'], acme.shared), draft = idIn(await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'mine' } }], { draft: 'new' }), 'draft')
    for (const text of ['b', 'c', 'd']) await acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text } }])
    const inDraft = goesLive(one, acme.boss, id, undefined, draft), inFile = goesLive(one, acme.boss, id), its = (await inDraft.next('welcome')).revision
    expect((await inFile.next('welcome')).revision).toBe(4)
    expect(its).not.toBe(4)
    one.rooms.sayNow()
    expect([(await inDraft.next('now')).revision, (await inFile.next('now')).revision]).toEqual([its, 4])
    inDraft.leave()
    inFile.leave()
  }, 60_000)
  it('P03 goes on for everybody who still may, also while it cannot hear the others', async () => {
    const { live, id } = await opened('kim')
    wire.carriesNothing()
    await until(() => two.rooms.isDeaf())
    await acme.boss.on(two).edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'still here' } }])
    expect((await live.next('changed')).change.revision).toBe(2)
    wire.carriesAgain()
  }, 60_000)
})
