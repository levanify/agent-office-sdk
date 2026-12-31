import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { onTheSpot, registryOf, Workbench, type Office, type Workshop } from '@office/server'
import { Schema } from 'effect'
import { notes } from './notes-served.ts'
import { pausedAfter, waitsOrEnds } from './pausing.ts'
import { company, listIn, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('a long file that is searched while it changes', () => {
  let place: Place, office: Office, other: Office, acme: Company
  const bench = onTheSpot(
      new Workbench(registryOf([notes]), undefined, (error) => {
        process.stderr.write(`${String(error)}\n`)
      }),
    ),
    first = { waits: false, made: Promise.withResolvers<undefined>(), goes: Promise.withResolvers<undefined>() }
  const workshop: Workshop = {
    run: async (name, takes, whose) => {
      const made = await bench.run(name, takes, whose)
      if (name === 'entries' && first.waits) {
        first.waits = false
        first.made.resolve(undefined)
        await first.goes.promise
      }
      return made
    },
    close: () => bench.close(),
  }
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, { workshop, server: 'one' })
    other = openOffice(place, { workshop, server: 'two' })
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await Promise.all([office.close(), other.close()])
    await place.drop()
  })
  const finds = async (query: string): Promise<readonly string[]> =>
    listIn(
      await acme.boss.do('search', { query }),
      'results',
      Schema.Struct({ text: Schema.optional(Schema.String) }),
    ).flatMap((r) => r.text ?? [])
  const works = async (): Promise<void> => {
    await place.database.ask("update job set due_at = now() where what = 'refresh search' and done_at is null")
    await Promise.all([office.care.run(), other.care.run()])
  }

  it('T08 finds what stands in the file now, when the work for an older version ends during that for a later one', async () => {
    const id = await acme.boss.note(
        'Long',
        ['apple', ...Array.from({ length: 320 }, (_, n) => `line ${n}`)],
        acme.shared,
      ),
      puts = (text: string) => acme.boss.edit(id, [{ edit: 'setLine', at: 'L1', to: { text } }])
    await works()
    expect([await finds('apple'), await finds('zebra')]).toEqual([['apple'], []])
    first.waits = true
    await puts('zebra')
    const older = works()
    await first.made.promise
    await puts('apple')
    const paused = await pausedAfter(place, 'update', 'artifact', 'new.searched_to = 2 and old.searched_to <> 2')
    first.goes.resolve(undefined)
    await paused.reached()
    const later = works()
    await waitsOrEnds(place, later)
    await paused.goOn()
    await Promise.all([older, later])
    await works()
    expect([await finds('apple'), await finds('zebra')]).toEqual([['apple'], []])
  }, 30_000)
})
