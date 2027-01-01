import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { pause } from './faulty-door.ts'
import { LivePerson, overTheWire } from './live-person.ts'
import { SilentWire } from './silent-wire.ts'
import { company, joins, listIn, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'
import { Schema } from 'effect'

describe('a connection that dies without a word', () => {
  let place: Place, office: Office, acme: Company, ben: Caller, port: number
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    port = (await office.listen({ port: 0 })).port
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 120_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  }, 60_000)
  const dials = async (who: Caller, id: string, at: number): Promise<LivePerson> => {
    const live = new LivePerson((hear) => overTheWire(`ws://127.0.0.1:${at}/live`, hear))
    live.say({ kind: 'hello', id, ticket: await office.rooms.tickets.keep(who.key) })
    await live.next('welcome')
    return live
  }

  it('E04 gives back the place of a laptop that fell silent within ten seconds, and keeps that of a person who only thinks', async () => {
    const id = await acme.boss.note('Silent', ['a', 'b'], acme.shared),
      [a = '', b = ''] = listIn(await acme.boss.read(id), 'text', Schema.Struct({ id: Schema.String })).map((l) => l.id)
    const wire = new SilentWire({ host: '127.0.0.1', port }),
      laptop = await dials(ben, id, await wire.start()),
      thinks = await dials(ben, id, port),
      other = await dials(acme.boss, id, port)
    laptop.say({ kind: 'hold', turn: 1, place: a })
    thinks.say({ kind: 'hold', turn: 1, place: b })
    await Promise.all([laptop.next('held'), thinks.next('held')])
    wire.carriesNothing()
    const began = Date.now(),
      free = await other.untilHeard((heard) =>
        heard.find((m) => m.kind === 'holding' && m.place === a && m.by === undefined),
      )
    expect([free.kind, Date.now() - began < 10_000, Date.now() - began > 5_000]).toEqual(['holding', true, true])
    await pause(6_000)
    other.say({ kind: 'hold', turn: 1, place: b })
    expect(await other.next('refused')).toMatchObject({ refused: 'locked' })
    await wire.stop()
  }, 90_000)
})
