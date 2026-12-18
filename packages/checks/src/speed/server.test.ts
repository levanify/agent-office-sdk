import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { z } from 'zod'
import type { Office } from '@office/server'
import { changing, goesLive, puts } from '../server/live-person.ts'
import { company, idIn, joins, listIn, makePlace, openOffice, type Caller, type Company, type Place } from '../server/test-office.ts'

const said = (what: string, took: readonly number[]): number => {
  const sorted = [...took].sort((a, b) => a - b), at = (part: number): number => sorted[Math.floor(sorted.length * part)] ?? Number.NaN
  process.stdout.write(`${what}: half under ${at(0.5).toFixed(1)} ms, 95 of 100 under ${at(0.95).toFixed(1)} ms\n`)
  return at(0.95)
}
describe('how long people wait for the server', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  beforeAll(async () => { place = await makePlace(); office = openOffice(place, { report: () => undefined }); acme = await company(office, 'acme'); ben = await joins(office, acme, 'ben', 'editor') }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })

  it('E09 confirms an edit within 50 ms', async () => {
    const id = await acme.boss.note('Speed', Array.from({ length: 50 }, (_, i) => i), acme.shared), look = await acme.boss.read(id), took: number[] = []
    let seen = idIn(look, 'seen')
    for (let n = 0; n < 100; n++) {
      const at = performance.now(), reply = await acme.boss.do('edit', { id, request: idIn(look, 'request'), seen: [seen], baseRevision: n + 1, edits: [{ edit: 'setLine', at: 'L1', to: { number: n } }] })
      took.push(performance.now() - at)
      seen = idIn(reply, 'seen')
    }
    expect(said('one edit', took)).toBeLessThan(50)
  })
  it('E02 shows a change to fifty people within 150 ms', async () => {
    const id = await acme.boss.note('Crowd', ['a'], acme.shared), [line] = listIn(await acme.boss.read(id), 'text', z.object({ id: z.string() })), people = Array.from({ length: 50 }, (_, i) => goesLive(office, i % 2 === 0 ? ben : acme.boss, id, 1)), [first] = people, took: number[] = []
    await Promise.all(people.map((p) => p.next('welcome')))
    for (let n = 0; n < 40; n++) {
      const began = performance.now()
      first?.say(changing(n, n + 1, [puts(line?.id ?? '', `v${n}`)]))
      await Promise.all(people.map((p) => p.next('changed')))
      took.push(performance.now() - began)
    }
    for (const p of people) p.leave()
    expect(said('one live change to 50 people', took)).toBeLessThan(150)
  })
})
