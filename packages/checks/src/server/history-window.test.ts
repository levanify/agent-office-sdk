import { expect, it } from 'vitest'
import { openFiles, sheetWith } from './changed-in-office.ts'
import { idIn, numberIn } from './test-office.ts'

it('S12 E07 keeps a cell history cursor across a full page of unrelated edits and a renamed sheet [cap:SH-68]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme, mia } = files
    const id = await sheetWith(boss, 'Budget', [[8, 0]], acme.shared)
    const initial = numberIn(await boss.read(id))
    const written = numberIn(await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[10]] }]))
    await boss.edit(id, [{ edit: 'renameSheet', sheet: 'Sheet1', name: 'Final budget' }])
    for (let i = 1; i <= 23; i++) await boss.edit(id, [{ edit: 'setCells', at: "'Final budget'!B1", values: [[i]] }])
    const revision = numberIn(await boss.read(id))
    expect(revision).toBe(written + 24)
    const query = { what: 'history', place: "'Final budget'!A1", revision, since: initial }
    const page = await boss.read(id, query)
    expect(page['changes']).toEqual([])
    const after = idIn(page, 'next')
    expect(await boss.send('fetch', { id, ...query, after, since: 0 })).toMatchObject({ refused: 'changed_since' })
    await boss.edit(id, [{ edit: 'setCells', at: "'Final budget'!A1", values: [[55]] }])
    const earlier = await boss.read(id, { ...query, after })
    expect(earlier['changes']).toMatchObject([
      { revision: written, by: 'mia', cellChange: { place: 'Sheet1!A1', before: { value: 8 }, after: { value: 10 } } },
    ])
    expect(earlier['next']).toBeUndefined()
    const same = await boss.read(id, { ...query, after })
    expect(same['changes']).toEqual(earlier['changes'])
    const bounded = await boss.read(id, { ...query, since: written })
    expect(bounded['changes']).toEqual([])
    expect(bounded['next']).toBeUndefined()
  } finally {
    await files.close()
  }
}, 120000)
