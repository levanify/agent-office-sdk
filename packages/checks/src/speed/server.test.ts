import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { Schema } from 'effect'
import { joinedTypes, type Office } from '@office/server'
import { sheetWith } from '../server/changed-in-office.ts'
import { changing, goesLive, puts } from '../server/live-person.ts'
import {
  company,
  idIn,
  joins,
  listIn,
  makePlace,
  openOffice,
  type Caller,
  type Company,
  type Place,
} from '../server/test-office.ts'

const said = (what: string, took: readonly number[]): number => {
  const sorted = [...took].sort((a, b) => a - b),
    at = (part: number): number => sorted[Math.floor(sorted.length * part)] ?? Number.NaN
  process.stdout.write(`${what}: half under ${at(0.5).toFixed(1)} ms, 95 of 100 under ${at(0.95).toFixed(1)} ms\n`)
  return at(0.95)
}
describe('how long people wait for the server', () => {
  let place: Place, office: Office, acme: Company, ben: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { report: () => undefined })
    acme = await company(office, 'acme')
    ben = await joins(office, acme, 'ben', 'editor')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })

  it('E09 confirms an edit within 50 ms', async () => {
    const id = await acme.boss.note(
        'Speed',
        Array.from({ length: 50 }, (_, i) => i),
        acme.shared,
      ),
      look = await acme.boss.read(id),
      took: number[] = []
    let seen = idIn(look, 'seen')
    for (let n = 0; n < 100; n++) {
      const at = performance.now(),
        reply = await acme.boss.do('edit', {
          id,
          request: idIn(look, 'request'),
          seen: [seen],
          baseRevision: n + 1,
          edits: [{ edit: 'setLine', at: 'L1', to: { number: n } }],
        })
      took.push(performance.now() - at)
      seen = idIn(reply, 'seen')
    }
    expect(said('one edit', took)).toBeLessThan(50)
  })
  it('E09 confirms a change to one cell of a spreadsheet with 20,000 filled cells within 50 ms, with all that depends on it', async () => {
    const own = await makePlace(),
      server = openOffice(own, {
        types: await joinedTypes(new URL('../../../draw/fonts/', import.meta.url)),
        report: () => undefined,
      })
    try {
      const { boss, shared } = await company(server, 'sheets'),
        id = await sheetWith(
          boss,
          'Speed',
          Array.from({ length: 2_000 }, (_, i) => [
            ...Array.from({ length: 9 }, (_, n) => i * 10 + n),
            `=SUM(A${i + 1}:I${i + 1})`,
          ]),
          shared,
        ),
        took: number[] = []
      for (let n = 0; n < 100; n++) {
        const look = await boss.do('fetch', { id, what: 'outline' }),
          input = {
            id,
            request: idIn(look, 'request'),
            seen: [idIn(look, 'seen')],
            baseRevision: look['revision'],
            edits: [{ edit: 'setCells', at: `Sheet1!B${n * 17 + 1}`, values: [[n]] }],
          },
          at = performance.now()
        await boss.do('edit', input)
        took.push(performance.now() - at)
      }
      expect(said('one cell of a spreadsheet', took)).toBeLessThan(50)
    } finally {
      await server.close()
      await own.drop()
    }
  }, 120_000)
  it('E02 shows a change to fifty people within 150 ms', async () => {
    const id = await acme.boss.note('Crowd', ['a'], acme.shared),
      [line] = listIn(await acme.boss.read(id), 'text', Schema.Struct({ id: Schema.String })),
      people = Array.from({ length: 50 }, (_, i) => goesLive(office, i % 2 === 0 ? ben : acme.boss, id, 1)),
      [first] = people,
      took: number[] = []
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
