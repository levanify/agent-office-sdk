import type { Office } from '@office/server'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { Browser } from './browser.ts'
import { LivePerson, overTheWire } from './live-person.ts'
import { company, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('two servers behind one address', () => {
  let place: Place, offices: readonly Office[], origins: readonly string[], acme: Company
  beforeAll(async () => {
    place = await makePlace()
    offices = [openOffice(place, { server: 'one' }), openOffice(place, { server: 'two' })]
    const ports = await Promise.all(offices.map((office) => office.listen({ port: 0 })))
    origins = ports.map(({ port }) => `http://127.0.0.1:${port}`)
    acme = await company(office(0), 'acme')
  }, 60_000)
  afterAll(async () => {
    await Promise.all(offices.map((office) => office.close()))
    await place.drop()
  })
  const office = (n: number): Office => {
    const its = offices[n]
    if (its === undefined) throw new Error(`There is no server ${n}`)
    return its
  }
  const ticketFrom = async (n: number): Promise<string> =>
    Schema.decodeUnknownSync(Schema.Struct({ ticket: Schema.String }))(
      (await new Browser(origins[n] ?? '').post('/v1/ticket', {}, acme.boss.shows)).json,
    ).ticket
  const uses = async (n: number, id: string, ticket: string): Promise<string> => {
    const person = new LivePerson((hear) => overTheWire(`${(origins[n] ?? '').replace('http', 'ws')}/live`, hear))
    person.say({ kind: 'hello', id, revision: 0, ticket })
    const { kind } = await Promise.race([person.next('welcome'), person.next('closed')])
    person.leave()
    return kind
  }
  const allEnd = () => place.database.ask("update single_use set ends_at = now() - interval '1 second'")

  it('E05 takes a ticket on another server than the one that gave it, once, and not when it is old', async () => {
    const id = await acme.boss.on(office(1)).note('Opened over there', ['x'], acme.shared),
      ticket = await ticketFrom(0)
    expect(await uses(1, id, ticket)).toBe('welcome')
    expect([await uses(0, id, ticket), await uses(1, id, ticket)]).toEqual(['closed', 'closed'])
    const old = await ticketFrom(0)
    await allEnd()
    expect(await uses(1, id, old)).toBe('closed')
  })
  it('P03 keeps nothing in the database that opens a session, and throws away what was never used', async () => {
    const ticket = await ticketFrom(0),
      kept = JSON.stringify(await place.database.ask('select * from single_use'))
    for (const secret of [ticket, acme.boss.shows['cookie']?.split('=')[1]?.split(';')[0] ?? ''])
      expect([
        secret.length > 5,
        kept.includes(secret),
        kept.includes(Buffer.from(secret).toString('base64url').slice(0, -2)),
      ]).toEqual([true, false, false])
    await allEnd()
    await office(0).care.clean()
    expect(await place.database.ask('select count(*)::int as n from single_use')).toEqual([{ n: 0 }])
  })
})
