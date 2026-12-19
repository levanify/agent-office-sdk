import { describe, expect, it } from 'vitest'
import { writtenWorkbook } from '../../../sheet/src/calculator/written-workbook.ts'
import { calculated, openSheet } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { Workbook } from '../../../sheet/src/model/open-workbook.ts'
import { wholeNumbers } from '../long-runs/sheet-chains.ts'
import { Turns } from '../long-runs/turns.ts'
import { changeAtRandom, unlikeAFullCalculation } from './changed-at-random.ts'
import { comparedWithSaved, notAsKnown } from './compared-with-excel.ts'

const saved = (second: number, third: number) => comparedWithSaved({ hash: 'made' }, writtenWorkbook({ sheets: { One: { A1: 2, B1: { formula: '=A1*2', saved: 4 }, B2: { formula: '=A1*3', saved: second }, B3: { formula: '=A1*A1', saved: third } } } })).different
describe('the check of the real models', () => {
  it('N01 accepts each known difference, and fails at one more, at another one, and at one that is gone', () => {
    const known = saved(7, 4)
    expect(known.map((d) => d.cell)).toEqual(['1!R2C2'])
    expect(notAsKnown(saved(7, 4), known)).toEqual([])
    expect(notAsKnown(saved(7, 5), known)).toEqual([expect.stringContaining('1!R3C2 differs')])
    expect(notAsKnown(saved(6, 5), known)).toHaveLength(2)
    expect(notAsKnown(known, known.map((d) => ({ ...d, ours: 'another' })))).toEqual([expect.stringContaining('another way')])
  })
  it('N01 counts the name of the file without its folder apart, and only when the sheet is the same', () => {
    const named = (path: string) => comparedWithSaved({ hash: 'made' }, writtenWorkbook({ sheets: { One: { A1: { formula: '=CELL("filename",A1)', saved: path } } } })), folder = 'C:\\Users\\somebody\\'
    expect(named(`${folder}[Old name.xlsx]One`)).toMatchObject({ counts: { 'the title, without the folder': 1 }, different: [] })
    expect(named(`${folder}[Old name.xlsx]Two`).different).toHaveLength(1)
    expect(named('One').different).toHaveLength(1)
  })
  it('N02 compares with a full calculation after each change, with names, changing references, INDIRECT, circles and undo', () => {
    const totals: Record<string, number> = {}
    for (const seed of [1, 2, 3, 4]) {
      const turns = new Turns(seed, wholeNumbers(5_381)(seed)), { wrong, counts } = changeAtRandom(openSheet(calculated()), turns, 40)
      expect(wrong, turns.said.slice(-5).join('\n')).toBeUndefined()
      for (const [kind, n] of Object.entries(counts)) totals[kind] = (totals[kind] ?? 0) + n
    }
    expect(totals['compared']).toBe(160)
    for (const kind of ['numbers', 'formulas copied', 'names', 'steering', 'references', 'into the model', 'circles', 'undone']) expect(totals[kind], kind).toBeGreaterThan(0)
  }, 300_000)
  it('N02 sees one wrong number after a change', () => {
    const { reader } = openSheet(calculated()), sheet = reader.sheets.find((s) => s.name === 'Model'), row = sheet?.rows.keyAt(3), column = sheet?.columns.keyAt(2)
    expect(unlikeAFullCalculation(reader)).toBeUndefined()
    if (!(reader instanceof Workbook) || sheet === undefined || row === undefined || column === undefined) throw new Error('Model!B3 is not there')
    reader.putResult(sheet.id, row, column, { state: 'calculated', value: 31 })
    expect(unlikeAFullCalculation(reader)).toMatch(/R3C2 is not what/)
  })
})
