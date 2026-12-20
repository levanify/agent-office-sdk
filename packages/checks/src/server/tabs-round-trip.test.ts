import { expect, it } from 'vitest'
import { cellsIn, given, importCopy, openFiles, sheetWith } from './changed-in-office.ts'
import { checkNumericReopen, checkNumericRetry } from './numeric-replay.ts'
import { idIn } from './test-office.ts'

const row = {
  names: ['SHEET', 'SHEETS'],
  formulas: ['=SHEET(A1)*A1', '=SHEETS()+A1'],
  original: [0.5, 1.5],
  updated: [0.25, 1.25],
  end: 'C1', prefixed: /(SHEETS?)\(/,
}

it('N05 reopens worksheet references with Excel prefixes in XLSX [cap:FN-SHEET] [cap:FN-SHEETS]', () => {
  expect(checkNumericReopen(row)).toEqual(row.updated)
})

it('N05 T16 retries concurrent edits dependent on sheet positions across clients [cap:FN-SHEET] [cap:FN-SHEETS]', async () => {
  expect(await checkNumericRetry(row)).toEqual([row.original])
}, 120_000)

it('N02 tracks inserted, moved, renamed and deleted tabs through XLSX and undo [cap:FN-SHEET] [cap:FN-SHEETS]', async () => {
  const { close, boss, acme } = await openFiles()
  try {
    const id = await sheetWith(boss, 'Positions', [['=SHEET()', '=SHEETS()']], acme.shared)
    const read = (file: string) => cellsIn(boss, file, 'Sheet1!A1:B1')
    expect(await read(id)).toEqual([[1, 1]])
    await boss.edit(id, [{ edit: 'addSheet', name: 'Data', position: 1 }])
    expect(await read(id)).toEqual([[2, 2]])
    await boss.edit(id, [{ edit: 'setCells', at: 'Sheet1!C1', values: [['=SHEET(Data!B1)', '=SHEET("Data")']] }])
    const copy = await importCopy(boss, id, 'xlsx', await given(boss, id), acme.shared)
    const values = () => cellsIn(boss, copy, 'Sheet1!A1:D1')
    expect(await values()).toEqual([[2, 2, 1, 1]])
    await boss.edit(copy, [{ edit: 'moveSheet', sheet: 'Data', position: 2 }])
    expect(await values()).toEqual([[1, 2, 2, 2]])
    await boss.edit(copy, [{ edit: 'renameSheet', sheet: 'Data', name: 'Now' }])
    expect(await boss.read(copy, { place: 'Sheet1!A1:D1' })).toMatchObject({ cells: [[{ value: 1 }, { value: 2 }, { value: 2 }, { error: '#N/A' }]] })
    const removed = await boss.edit(copy, [{ edit: 'deleteSheet', sheet: 'Now' }])
    expect(await read(copy)).toEqual([[1, 1]])
    await boss.do('undo', { of: [idIn(removed, 'change')] })
    expect(await boss.read(copy, { place: 'Sheet1!A1:D1' })).toMatchObject({ cells: [[{ value: 1 }, { value: 2 }, { value: 2 }, { error: '#N/A' }]] })
    expect(await read(id)).toEqual([[2, 2]])
  } finally { await close() }
}, 120_000)
