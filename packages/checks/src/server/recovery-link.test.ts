import { expect, it } from 'vitest'
import { given, importCopy, inOffice, openFiles, sheetWith, textsOf } from './changed-in-office.ts'
import { idIn, numberIn } from './test-office.ts'

it('E07 L02 N20 restores saved result warnings and keeps dependent slides bound to the same workbook cell [cap:SH-66]', async () => {
  const files = await openFiles()
  try {
    const { boss, acme } = files
    const source = await sheetWith(
      boss,
      'Model',
      [
        [10, '=A1*2'],
        [7, '=A2*3'],
        [2, '=A3*4'],
      ],
      acme.shared,
    )
    const bytes = inOffice(await given(boss, source), (text, path) =>
      path === 'xl/worksheets/sheet1.xml'
        ? text.replace('<f>A1*2</f>', '<f>FDS("price",A1)</f>').replace('<f>A3*4</f><v>8</v>', '<f>FDS("price",A3)</f>')
        : text,
    )
    const id = await importCopy(boss, source, 'xlsx', bytes, acme.shared)
    const previous = numberIn(await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A1', values: [[11]] }]))
    const deck = idIn(await boss.do('create', { type: 'deck', title: 'Revenue', in: acme.shared }))
    await boss.edit(deck, [
      { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Estimate REV' },
      { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'REV' }, artifact: id, address: 'Sheet1!B2' },
    ])
    const cells = async (revision?: number) =>
      (await boss.read(id, { place: 'Sheet1!B1:B3', ...(revision === undefined ? {} : { revision }) }))['cells']
    const before = await cells()
    expect(before).toMatchObject([[{ state: 'out_of_date', lastKnown: 20 }], [{ value: 21 }], [{ state: 'missing' }]])
    await boss.edit(id, [{ edit: 'confirmResults', range: 'Sheet1!B1', oldIsFine: true }])
    const base = numberIn(await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!A2', values: [[8]] }]))
    const current = await cells()
    expect(current).toMatchObject([[{ state: 'saved', value: 20 }], [{ value: 24 }], [{ state: 'missing' }]])
    const update = async () => {
      await boss.edit(deck, [{ edit: 'updateLinks', links: 'all' }])
      expect((await boss.read(deck, { what: 'trace', only: 'linked' }))['sources']).toMatchObject([
        { state: 'current' },
      ])
      return (await textsOf(boss, deck)).join(' ')
    }
    expect(await update()).toBe('Estimate 24')
    expect(await cells(previous)).toEqual(before)
    expect((await textsOf(boss, deck)).join(' ')).toBe('Estimate 24')
    const restored = await boss.do('restore', { id, revision: previous, baseRevision: base })
    expect(numberIn(restored)).toBe(base + 1)
    expect(await cells()).toEqual(before)
    expect(await cells(base)).toEqual(current)
    expect(await update()).toBe('Estimate 21')
    await boss.do('undo', { of: [idIn(restored, 'change')] })
    expect(await cells()).toEqual(current)
    expect(await update()).toBe('Estimate 24')
  } finally {
    await files.close()
  }
}, 120000)
