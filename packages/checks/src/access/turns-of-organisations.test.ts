import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { company, makePlace, openOffice, type Place } from '../server/test-office.ts'

describe('work in the background for two organisations', () => {
  let place: Place, office: Office
  beforeAll(async () => { place = await makePlace(); office = openOffice(place) }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  it('V11 O02 does not let the long list of one organisation hold back the one thing of another', async () => {
    const busy = await company(office, 'busy'), calm = await company(office, 'calm')
    await office.care.run()
    const add = (organisation: string, many: number, age: string): Promise<unknown> => place.database.ask(`insert into job (organisation_id, id, what, about, due_at) select $1, 'j_' || $1 || n, 'close old drafts', n::text, now() - interval '${age}' from generate_series(1, ${many}) n`, [organisation])
    await add(busy.id, 60, '1 hour')
    await add(calm.id, 2, '1 second')
    await office.care.run()
    const order = await place.database.ask("select organisation_id from job where id like 'j_o%' and done_at is not null order by done_at", [])
    expect(order).toHaveLength(62)
    expect(order.map((row) => JSON.stringify(row).includes(calm.id)).lastIndexOf(true)).toBeLessThan(5)
  }, 60_000)
})
