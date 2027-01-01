import { afterAll, beforeAll, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { goesLive } from './live-person.ts'
import { company, joins, makePlace, openOffice, peopleOf, personIn, type Place } from './test-office.ts'

let place: Place, office: Office
beforeAll(async () => {
  place = await makePlace()
  office = openOffice(place, { report: () => undefined, leaseSeconds: 3_600 })
})
afterAll(async () => {
  await office.close()
  await place.drop()
})

it('R05 closes the lines of everybody who has left at once, also when the file of another line cannot be checked [cap:WORK-L1]', async () => {
  const acme = await company(office, 'acme'),
    broken = await acme.boss.note('Broken', ['a'], acme.shared),
    names = Array.from({ length: 24 }, (_, i) => `p${i}`),
    first = goesLive(office, acme.boss, broken)
  await first.next('welcome')
  const lines = []
  for (const name of names) {
    const person = await joins(office, acme, name, 'editor'),
      line = goesLive(office, person, await acme.boss.note(name, ['a'], acme.shared))
    await line.next('welcome')
    lines.push(line)
  }
  await place.database.ask(
    `create function cannot() returns trigger language plpgsql as $$ begin raise exception 'broken'; end $$`,
  )
  await place.database.ask(
    `create trigger cannot before update on artifact for each row when (old.id = '${broken}') execute function cannot()`,
  )
  for (const name of names) peopleOf(office).leave(personIn(acme, name), acme.id)
  await expect(office.rooms.checkAll()).rejects.toMatchObject({ reason: 'broken' })
  await Promise.all(lines.map((line) => line.next('closed')))
  expect(lines.length).toBe(24)
}, 60_000)
