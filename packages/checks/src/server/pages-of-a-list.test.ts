import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Office } from '@office/server'
import { z } from 'zod'
import { company, good, idIn, joins, listIn, makePlace, openOffice, type Caller, type Company, type Place } from './test-office.ts'

const Title = z.object({ title: z.string() })
describe('lists that are longer than one page', () => {
  let place: Place, office: Office, acme: Company
  beforeAll(async () => { place = await makePlace(); office = openOffice(place); acme = await company(office, 'acme') }, 60_000)
  afterAll(async () => { await office.close(); await place.drop() })
  const paged = async (who: Caller, more: Readonly<Record<string, unknown>>, limit: number): Promise<readonly string[]> => {
    const titles: string[] = []
    let after: unknown
    for (let turn = 0; turn < 50; turn++) {
      const page = await who.do('fetch', { id: acme.shared, what: 'items', ...more, limit, ...(after === undefined ? {} : { after }) })
      titles.push(...listIn(page, 'items', Title).map((i) => i.title))
      after = page['next']
      if (after === undefined) return titles
    }
    throw new Error('The pages never end')
  }
  const names = ['Zeta', 'alpha', 'İstanbul', 'ÅRE', 'beta', 'Beta', 'same', 'same']

  it('T17 shows everything in the bin page by page, the newest first', async () => {
    for (const title of names) good(await acme.boss.approve(await acme.boss.send('delete', { id: await acme.boss.note(title, ['x'], acme.shared), changeId: acme.boss.changeId() })))
    const whole = await paged(acme.boss, { place: 'bin' }, 500)
    expect(whole).toEqual([...names].reverse())
    for (const limit of [1, 3]) expect(await paged(acme.boss, { place: 'bin' }, limit)).toEqual(whole)
  })
  it('T17 shows every file that was shared with somebody page by page', async () => {
    const guest = await joins(office, acme, 'guest'), ids = await Promise.all(names.map((title) => acme.boss.note(title, [], acme.shared)))
    for (const id of ids) good(await acme.boss.approve(await acme.boss.send('share', { id, change: { kind: 'give', to: `guest@${acme.id.toLowerCase()}.test`, role: 'viewer' }, changeId: acme.boss.changeId() })))
    const { id } = await guest.do('create', { type: 'folder', title: 'Own' }), whole = await paged(guest, { id, place: 'shared' }, 500)
    expect([...whole].sort()).toEqual([...names].sort())
    for (const limit of [1, 3]) expect(await paged(guest, { id, place: 'shared' }, limit)).toEqual(whole)
  })
  it('T17 shows a folder page by page, whatever letters the names have', async () => {
    const folder = idIn(await acme.boss.do('create', { type: 'folder', title: 'Letters', in: acme.shared }))
    for (const title of names) await acme.boss.note(title, [], folder)
    const whole = await paged(acme.boss, { id: folder }, 500)
    expect([...whole].sort()).toEqual([...names].sort())
    for (const limit of [1, 3]) expect(await paged(acme.boss, { id: folder }, limit)).toEqual(whole)
  })
})
