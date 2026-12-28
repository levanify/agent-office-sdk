import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { refuse } from '@office/core'
import { joinedTypes, type Office } from '@office/server'
import { company, idIn, makePlace, openOffice, type Company, type Place } from './test-office.ts'

const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
describe('a new empty file while all file workers are busy', () => {
  let place: Place, office: Office, acme: Company
  const asked: string[] = []
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place, {
      types: await joinedTypes(fontFolder),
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
  it.each(['spreadsheet', 'document', 'deck'])('F04 is made at once: %s', async (type) => {
    asked.length = 0
    const made = await acme.boss.do('create', { type, title: 'New', in: acme.shared })
    expect(await acme.boss.do('fetch', { id: idIn(made), what: 'content' })).toMatchObject({ type })
    expect(asked).toEqual([])
  })
  it('F04 leaves the copy of a file to the workers', async () => {
    const made = await acme.boss.do('create', { type: 'document', title: 'New', in: acme.shared }),
      copy = await acme.boss.send('create', {
        type: 'document',
        title: 'Copy',
        from: idIn(made),
        in: acme.shared,
        changeId: 'g1-copy',
      })
    expect(copy).toMatchObject({ refused: 'again' })
  })
})
