import { expect, it } from 'vitest'
import { cellsIn, openFiles, sheetWith } from './changed-in-office.ts'
import { idIn, numberIn } from './test-office.ts'

it('S12 E07 looks up the last two authors and values of a stable cell following a sort [cap:SH-68]', async () => {
  const files = await openFiles()
  try {
    const { boss, mia, acme } = files
    const id = await sheetWith(
      boss,
      'Regions',
      [
        ['Region', 'Revenue'],
        ['West', 20],
        ['East', 10],
      ],
      acme.shared,
    )
    const first = numberIn(await boss.read(id))
    const second = numberIn(await mia.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[25]] }]))
    const sorted = numberIn(await boss.edit(id, [{ edit: 'sort', range: 'Sheet1!A1:B3', by: [{ column: 'Region' }] }]))
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!B2', values: [[999]] }])
    const place = 'Sheet1!B3',
      query = { what: 'history', place }
    expect(await cellsIn(boss, id, 'Sheet1!B2:B3')).toEqual([[999], [25]])
    const previous = {
      revision: second,
      by: 'mia',
      cellChange: { place: 'Sheet1!B2', before: { value: 20 }, after: { value: 25 } },
    }
    const original = { revision: first, by: 'boss', cellChange: { place: 'Sheet1!B2', after: { value: 20 } } }
    const history = await boss.read(id, query)
    expect(history['changes']).toMatchObject([previous, original])
    const page = await boss.read(id, { ...query, limit: 1 })
    expect(page['changes']).toMatchObject([previous])
    const after = idIn(page, 'next')
    expect((await boss.read(id, { ...query, after }))['changes']).toMatchObject([original])
    expect((await boss.read(id, { ...query, since: first, revision: sorted }))['changes']).toMatchObject([previous])
    expect((await boss.read(id, { ...query, since: second }))['changes']).toEqual([])
    expect((await boss.read(id, { ...query, place: 'Sheet1!B2', revision: second }))['changes']).toMatchObject([
      previous,
      original,
    ])
    for (const extra of [
      { place: 'Sheet1!A1:B2' },
      { place: 'Missing!A1' },
      { since: second, revision: first },
      { revision: sorted + 2 },
    ]) {
      expect(await boss.send('fetch', { id, ...query, ...extra })).toMatchObject({ refused: 'invalid' })
    }
    for (const extra of [{ place: 'Sheet1!B2' }, { since: first }, { revision: first }]) {
      expect(await boss.send('fetch', { id, ...query, after, ...extra })).toMatchObject({ refused: 'changed_since' })
    }
    expect(await mia.send('fetch', { id, ...query, after })).toMatchObject({ refused: 'changed_since' })
    expect(numberIn(await boss.read(id))).toBe(numberIn(history))
    const changed = await mia.edit(id, [{ edit: 'setCells', at: place, values: [['=5*5']] }])
    expect(await boss.send('fetch', { id, ...query, after })).toMatchObject({ refused: 'changed_since' })
    const undo = await boss.do('undo', { of: [idIn(changed, 'change')] })
    const undone = numberIn(await boss.read(id))
    const redo = await boss.do('undo', { of: [idIn(undo, 'change')] })
    expect((await boss.read(id, { ...query, since: numberIn(history) }))['changes']).toMatchObject([
      {
        id: idIn(redo, 'change'),
        revision: numberIn(await boss.read(id)),
        by: 'boss',
        cellChange: { before: { value: 25 }, after: { formula: '=5*5', value: 25 } },
      },
      {
        id: idIn(undo, 'change'),
        revision: undone,
        by: 'boss',
        cellChange: { before: { formula: '=5*5' }, after: { state: 'typed', value: 25 } },
      },
      {
        revision: numberIn(changed),
        by: 'mia',
        cellChange: { before: { value: 25 }, after: { formula: '=5*5', value: 25 } },
      },
    ])
  } finally {
    await files.close()
  }
}, 120000)
