import { Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { unpackFiles } from '@office/ooxml'
import { Amount, UserText } from '@office/core'
import { columnKey, rowKey } from '../model/ids.ts'
import { emptyWorkbook } from './empty-workbook.ts'
import {
  cellAt,
  faultsIn,
  formulaAt,
  madeFile,
  opened,
  pathsIn,
  put,
  putFormula,
  sameFile,
  valueAt,
  written,
} from './made-file.ts'
import { tallyCells } from './tally-cells.ts'
import { openSnapshot, saveSnapshot } from './snapshot.ts'

const file = madeFile({
  sheets: [
    {
      rows: '<row r="1" ht="30" customHeight="1"><c r="A1"><v>1</v></c><c r="B1" t="str"><f>"a"&amp;A1</f><v>a1</v></c></row><row r="2" hidden="1" outlineLevel="1"/><row r="3" hidden="1" outlineLevel="1"/>',
      after: '<mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells>',
    },
    { name: 'Two', state: 'veryHidden' },
  ],
  workbook: {
    relations:
      '<Relationship Id="x" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>',
  },
  parts: { 'customXml/item1.xml': '<a/>' },
})
describe('our own saved form', () => {
  it('E07 holds every kind of result and value', () => {
    const book = opened(file),
      values = [
        0,
        -0,
        1.5,
        -7,
        1e300,
        2 ** 45,
        5e-324,
        'text',
        '',
        '\uD83D',
        '\u{1F600}',
        true,
        false,
        null,
        { error: '#N/A' },
        { error: '#SPILL!' },
      ] as const
    values.forEach((typed, i) => {
      put(book, `F${i + 1}`, { typed })
    })
    for (const [i, state] of (['calculated', 'saved'] as const).entries())
      putFormula(book, `G${i + 1}`, '=SUM(Two!$A$1:B2,A:A)', { state, value: i })
    for (const [i, state] of (['may_be_old', 'out_of_date'] as const).entries())
      putFormula(book, `H${i + 1}`, '=A1+1', { state, lastKnown: 'was' })
    putFormula(book, 'I1', '=A1', { state: 'missing' })
    put(book, 'J1', {
      typed: 'red bold',
      rich: [
        { text: Schema.decodeUnknownSync(UserText)('red ') },
        { text: Schema.decodeUnknownSync(UserText)('bold'), font: { bold: true } },
      ],
    })
    const saved = saveSnapshot(book),
      again = openSnapshot(saved),
      all = book.sheets.flatMap((s) => [...s.filledRows.values()].flatMap((line) => [...line.values()]))
    expect(tallyCells(unpackFiles(saved).get('cells.bin') ?? new Uint8Array())).toEqual({
      cells: all.length,
      numbers: all.filter(({ typed }) => typed !== null && typeof typed !== 'string').length,
      texts: all.filter(({ typed }) => typeof typed === 'string').length,
      spilled: all.filter(({ spilledFrom }) => spilledFrom !== undefined).length,
      formulas: all.filter(({ formula }) => formula !== undefined).length,
      parts: all.reduce((sum, { formula }) => sum + (formula?.parts.length ?? 0), 0),
      different: all.reduce((sum, { formula }) => sum + (formula?.parts.length ?? 0), 0),
    })
    for (const [row, cells] of book.sheets[0]?.filledRows ?? [])
      for (const [column, cell] of cells) expect(again.sheets[0]?.cell(row, column)).toEqual(cell)
    expect(Object.is(valueAt(again, 'F2'), -0)).toBe(true)
    expect(formulaAt(again, 'G1')).toBe('SUM(Two!$A$1:B2,A:A)')
  })
  it('T06 counts the parts of a formula that is filled down once, and all of the others each time', () => {
    const rows = Array.from({ length: 50 }, (_, i) => i + 1),
      filled = Object.fromEntries(rows.map((row) => [`B${row}`, `=A${row}*$C$1`])),
      others = Object.fromEntries(rows.map((row) => [`D${row}`, `=A${row}*${row}`])),
      told = (cells: typeof filled): readonly number[] => {
        const packed = unpackFiles(saveSnapshot(writtenWorkbook({ sheets: { S: cells } }))).get('cells.bin'),
          { formulas, parts, different } = tallyCells(packed ?? new Uint8Array())
        return [formulas, parts / different]
      }
    expect(told(filled)).toEqual([50, 50])
    expect(told(others)).toEqual([50, 1])
  })
  it('E07 holds keys, sizes, sheets and the parts that were kept', () => {
    const book = opened(file),
      [sheet] = book.sheets,
      third = sheet?.rows.keyAt(3)
    if (sheet === undefined || third === undefined) throw new Error('The file has a sheet')
    book.insertRows(sheet.id, third, [{ first: rowKey(5_000_000), count: rowKey(3) }])
    book.putCell(sheet.id, rowKey(5_000_001), columnKey(1), {
      typed: 'inserted',
      rich: undefined,
      formula: undefined,
      result: undefined,
      spilledFrom: undefined,
      style: 0,
    })
    const again = openSnapshot(saveSnapshot(book))
    expect(valueAt(again, 'A4')).toBe('inserted')
    expect(again.sheets[0]?.rows.keyAt(6)).toBe(3)
    expect([...(again.sheets[0]?.rowSizes ?? [])]).toEqual([...sheet.rowSizes])
    expect(again.sheets.map((s) => [s.id, s.name, s.visibility, s.part])).toEqual(
      book.sheets.map((s) => [s.id, s.name, s.visibility, s.part]),
    )
    expect([...again.keptPaths].sort()).toEqual([...book.keptPaths].sort())
    expect(again.changedHere).toBe(true)
  })
  it('E07 gives the same bytes again, also after cells were put in another order', () => {
    const one = opened(file),
      two = opened(file),
      places = ['C9', 'A5', 'B5', 'A2']
    for (const p of places) put(one, p, { typed: p })
    for (const p of [...places].reverse()) put(two, p, { typed: p })
    const saved = saveSnapshot(one)
    expect(sameFile(saveSnapshot(openSnapshot(saved)), saved)).toBe(true)
    expect(sameFile(saveSnapshot(two), saved)).toBe(true)
  })
  it('F01 writes the same Office file from a snapshot', () => {
    const book = opened(file)
    expect(sameFile(written(openSnapshot(saveSnapshot(book))).bytes, file)).toBe(true)
    put(book, 'A1', { typed: 5 })
    expect(sameFile(written(openSnapshot(saveSnapshot(book))).bytes, written(book).bytes)).toBe(true)
  })
  it('E07 forgets and adds kept parts as the workbook did', () => {
    const book = opened(file),
      path = 'customXml/item1.xml'
    book.putKept(path, Uint8Array.from([60, 98, 47, 62]))
    expect(openSnapshot(saveSnapshot(book)).keptPart(path)).toEqual(Uint8Array.from([60, 98, 47, 62]))
    book.putKept(path, undefined)
    const again = openSnapshot(saveSnapshot(book))
    expect(again.keptPart(path)).toBeUndefined()
    expect(pathsIn(written(again).bytes)).not.toContain(path)
    expect(faultsIn(written(again).bytes)).toEqual([])
  })
  it('F04 refuses bytes that are no snapshot', () => {
    expect(() => openSnapshot(file)).toThrow()
    expect(() => openSnapshot(Uint8Array.from([1, 2, 3]))).toThrow()
  })
})
describe('a new workbook', () => {
  it('F09 has one empty sheet and no faults', () => {
    const book = emptyWorkbook('Plan')
    expect([book.title, book.sheets.map((s) => s.name), book.changedHere]).toEqual(['Plan', ['Sheet1'], false])
    expect(faultsIn(written(book).bytes)).toEqual([])
    put(book, 'B2', { typed: 'hello' })
    const [sheet] = book.sheets
    if (sheet === undefined) throw new Error('It has a sheet')
    book.putRowSize(sheet.id, rowKey(2), {
      size: Schema.decodeUnknownSync(Amount)(40),
      hidden: false,
      level: Schema.decodeUnknownSync(Amount)(0),
      folded: false,
    })
    book.putColumnSize(sheet.id, columnKey(2), {
      size: Schema.decodeUnknownSync(Amount)(25),
      hidden: false,
      level: Schema.decodeUnknownSync(Amount)(1),
      folded: false,
    })
    const saved = written(book).bytes,
      again = opened(saved)
    expect([
      valueAt(again, 'B2'),
      again.sheets[0]?.rowSizes.get(rowKey(2))?.size,
      again.sheets[0]?.columnSizes.get(columnKey(2)),
    ]).toEqual(['hello', 40, { size: 25, hidden: false, level: 1, folded: false }])
    expect(faultsIn(saved)).toEqual([])
    expect(cellAt(openSnapshot(saveSnapshot(again)), 'B2')?.typed).toBe('hello')
  })
})
