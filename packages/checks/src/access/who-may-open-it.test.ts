import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { company, whomOf, good, joins, makePlace, openOffice, type Company, type Place } from '../server/test-office.ts'
import { sharesWith } from './marked-files.ts'

describe('the list of those who may open a file', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  it('P04 P01 does not tell the name of the workspace to somebody who was given one file of it', async () => {
    const { boss } = acme,
      room = good(await office.settings.addWorkspace(boss.key, 'Project Plum', 'UTC')).id,
      id = await boss.note('Open file', ['x'], room),
      otto = await joins(office, acme, 'otto')
    await sharesWith(boss, id, whomOf(acme, 'otto'), 'editor')
    const its = JSON.stringify([
      good(await office.settings.access(otto.key, id)),
      await otto.read(id),
      await otto.send('fetch', { id, what: 'history' }),
      await otto.send('search', { query: 'open' }),
    ])
    expect(its).toContain(whomOf(acme, 'otto'))
    expect(its).not.toContain('Plum')
    expect(JSON.stringify(good(await office.settings.access(boss.key, id)))).toContain('Project Plum')
    expect(await office.settings.access(otto.key, room)).toMatchObject({ refused: 'not_found' })
  }, 60_000)
})
