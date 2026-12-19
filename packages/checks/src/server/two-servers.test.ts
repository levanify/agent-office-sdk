import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { pause } from './faulty-door.ts'
import { goesLive, type LivePerson } from './live-person.ts'
import { SilentWire } from './silent-wire.ts'
import { company, good, joins, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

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
    await acme.boss.on(two).edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'after the end' } }])
    expect(await live.next('closed')).toEqual({ kind: 'closed', why: 'no_access' })
    expect(JSON.stringify(live.heard)).not.toContain('after the end')
    wire.carriesAgain()
    await until(() => !two.rooms.isDeaf())
  }, 60_000)
  it('P03 goes on for everybody who still may, also while it cannot hear the others', async () => {
    const { live, id } = await opened('kim')
    wire.carriesNothing()
    await until(() => two.rooms.isDeaf())
    await acme.boss.on(two).edit(id, [{ edit: 'setLine', at: 'L1', to: { text: 'still here' } }])
    expect(await live.next('welcome')).toMatchObject({ revision: 2, role: 'viewer' })
    wire.carriesAgain()
  }, 60_000)
})
