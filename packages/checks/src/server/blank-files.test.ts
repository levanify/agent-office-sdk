import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { isRefusal, refuse } from '@office/core'
import type { Office } from '@office/server'
import { company, good, idIn, makePlace, openOffice, type Company, type Place } from './test-office.ts'

describe('a new empty file while all file workers are busy', () => {
  let place: Place, office: Office, acme: Company
  const asked: string[] = []
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, {
      workshop: {
        run: (name) => {
          asked.push(name)
          return Promise.resolve(refuse('again', 'Busy'))
        },
        close: () => Promise.resolve(),
      },
    })
    acme = await company(office, 'acme')
  }, 300_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  it.each(['spreadsheet', 'document', 'deck', 'board'])('F04 is made at once: %s', async (type) => {
    asked.length = 0
    const made = good(await acme.boss.send('create', { type, title: 'New', in: acme.shared }))
    expect(good(await acme.boss.send('fetch', { id: idIn(made), what: 'content' }))).toMatchObject({ type })
    expect(asked).toEqual([])
  })
  it('F04 leaves the copy of a file to the workers', async () => {
    const made = good(await acme.boss.send('create', { type: 'document', title: 'New', in: acme.shared })),
      copy = await acme.boss.send('create', { type: 'document', title: 'Copy', from: idIn(made), in: acme.shared })
    expect(isRefusal(copy) && copy.refused).toBe('again')
  })
})
