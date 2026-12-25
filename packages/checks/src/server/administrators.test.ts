import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import {
  company,
  comesIn,
  good,
  joins,
  makePlace,
  openOffice,
  peopleOf,
  personIn,
  type Caller,
  type Company,
  type Place,
} from './test-office.ts'

describe('who looks after an organisation', () => {
  let place: Place, office: Office, acme: Company, eva: Caller
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    eva = await joins(office, acme, 'eva')
  }, 60_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const isLookedAfterBy = async (who: Caller): Promise<boolean> => good(await office.settings.me(who.key)).administrator

  it('O03 takes from Agent Access who is an administrator, from the next request on', async () => {
    const as = (role: 'admin' | 'member'): void => {
      peopleOf(office).join(personIn(acme, 'eva'), acme.id, role)
    }
    expect([await isLookedAfterBy(acme.boss), await isLookedAfterBy(eva)]).toEqual([true, false])
    as('admin')
    expect(await isLookedAfterBy(eva)).toBe(true)
    good(await office.settings.planAndUse(eva.key))
    as('member')
    expect(await isLookedAfterBy(eva)).toBe(false)
    expect(await office.settings.planAndUse(eva.key)).toMatchObject({ refused: 'not_allowed' })
  })
  it('O03 makes an administrator of one organisation nothing more in another one', async () => {
    const rival = await company(office, 'rival')
    peopleOf(office).join(personIn(acme, 'eva'), rival.id, 'admin')
    expect(await isLookedAfterBy(eva)).toBe(false)
    expect(await isLookedAfterBy(comesIn(office, personIn(acme, 'eva'), rival.id))).toBe(true)
  })
})
