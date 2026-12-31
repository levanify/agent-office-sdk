import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { company, makePlace, openOffice, type Company, type Place } from './test-office.ts'

let place: Place, office: Office, acme: Company
beforeAll(async () => {
  place = await makePlace()
  office = openOffice(place, { report: () => undefined })
  acme = await company(office, 'acme')
})
afterAll(async () => {
  await office.close()
  await place.drop()
})
const statusOf = async (path: string): Promise<number> =>
  (await office.http.request(path, { headers: acme.boss.shows })).status

describe('addresses in odd spellings', () => {
  it('V11 opens a file by its ID, however the ID is written', async () => {
    const id = await acme.boss.note('Plan', ['a'], acme.shared),
      coded = [...id].map((letter) => `%${letter.charCodeAt(0).toString(16)}`).join('')
    for (const written of [id, id.replace('_', '%5F'), id.replace('_', '%5f'), coded])
      expect(await statusOf(`/v1/files/${written}/snapshot`), written).toBe(200)
  })
  it.each([
    '/V1/me',
    '/v1//me',
    '//v1/me',
    '/%761/me',
    '/v1/%6de',
    '/v1/me%2f',
    '/v1/me;a',
    '/v1/%zz',
    '/v1/files/%2e%2e/snapshot',
  ])('V11 answers that there is nothing at %s', async (path) => {
    expect(await statusOf('/v1/me')).toBe(200)
    expect(await statusOf(path)).toBe(404)
  })
})
