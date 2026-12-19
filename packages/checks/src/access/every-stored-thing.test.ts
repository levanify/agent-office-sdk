import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Licence } from '@office/server'
import { company, type Company } from '../server/test-office.ts'
import { realOffice, type RealOffice } from './office-with-real-files.ts'
import { secret, secretNumber, stageFor, storedThings, takesAway, type Used } from './stored-list.ts'

const day = 86_400_000
const tellsNothing = ({ isRefused, says }: Used): void => {
  expect({ isRefused, says }).toMatchObject({ isRefused: true })
  for (const word of [secret, String(secretNumber), '%PDF']) expect(says).not.toContain(word)
}
describe('every thing that is kept and used later', () => {
  const licence: Licence = { id: 'l1', customer: 'Harbour Lane', issued: new Date().toISOString(), lastDay: new Date(Date.now() + 5 * day).toISOString().slice(0, 10) }, names = { next: 0 }
  let real: RealOffice, acme: Company
  beforeAll(async () => { real = await realOffice({ licence }); acme = await company(real.office, 'harbour') }, 300_000)
  afterAll(() => real.close())
  const stage = () => stageFor(real, acme, `ben${names.next++}`)

  it.each(storedThings)('P03 $name can be used while its reasons stand', async ({ make }) => { expect(await (await make(await stage())).use()).toMatchObject({ isRefused: false }) }, 300_000)
  const cases = storedThings.flatMap(({ name, endsWith, make }) => endsWith.flatMap((why) => (why === 'licence ended' ? [] : [{ name, why, make }])))
  it.each(cases)('P03 $name is refused after: $why', async ({ why, make }) => {
    const its = await stage(), { use, draft } = await make(its)
    await takesAway[why](its, draft)
    tellsNothing(await use())
  }, 300_000)
  it('V03 what was asked for before the licence ended is not carried out after it', async () => {
    const all: { readonly name: string; readonly use: () => Promise<Used> }[] = []
    for (const { name, endsWith, make } of storedThings) if (endsWith.includes('licence ended')) all.push({ name, ...await make(await stage()) })
    for (let hour = 0; hour < 24 * 7; hour++) { real.clock.passes(3_600_000); await real.office.licence?.keepTime() }
    for (const { name, use } of all) expect({ name, ...await use() }).toMatchObject({ name, isRefused: true })
  }, 600_000)
})
