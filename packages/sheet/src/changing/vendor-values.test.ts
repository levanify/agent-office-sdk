import { describe, expect, it } from 'vitest'
import { formulaAt, madeFile, opened, partIn, reopened, valueAt, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { cellReply } from '../read/cell-reply.ts'
import { atNine, contextOf, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'

const text = (at: string, says: string): string => `<c r="${at}" t="str"><v>${says}</v></c>`,
  formula = (at: string, says: string, saved: number): string => `<c r="${at}"><f>${says}</f><v>${saved}</v></c>`
const rows = [
  `<row r="1">${text('A1', 'AAPL US Equity')}${formula('B1', '_xll.BDP($A1,"PX_LAST")', 101.5)}${formula('C1', 'B1*10', 1015)}</row>`,
  `<row r="2">${text('A2', 'IQ24937')}${formula('B2', 'IFERROR(CIQ(A2,"IQ_TOTAL_REV",IQ_FY),0)', 77)}${formula('C2', 'IFERROR(B2+B1,0)', 178.5)}</row>`,
  `<row r="3">${text('A3', 'FDS')}${formula('B3', '_xldudf_FDS(A3,"FF_SALES(ANN,0)")', 9)}${formula('C3', '1+1', 2)}</row>`,
  `<row r="4">${text('A4', 'VOD.L')}${formula('B4', 'TR(A4,"TR.Revenue")/1000', 4)}${formula('C4', 'LEN("BDP(1)")', 6)}</row>`,
].join('')
const model = (more = ''): OpenSheet =>
  openSheet(saveSnapshot(opened(madeFile({ sheets: [{ name: 'Model', rows: rows + more }] }))))
const doing = (file: OpenSheet, edit: Readonly<Record<string, unknown>> & { readonly edit: string }): string => {
  const tried = file.request([edit], contextOf(), atNine)
  return 'refusal' in tried ? tried.refusal.message : 'done'
}
const reply = (file: OpenSheet, row: number, column: number) => {
  const [sheet] = file.reader.sheets
  if (sheet === undefined) throw new Error('The sheet is there')
  return cellReply(file.reader, { sheet, row, column })
}
const newTicker = { edit: 'setCells', at: 'Model!A1', values: [['MSFT US Equity']] } as const
describe('formulas of data providers', () => {
  it('F11 says whose last saved value a cell holds, and which results rest on it', () => {
    const file = model()
    expect([1, 2, 3, 4].map((row) => reply(file, row, 2))).toMatchObject([
      { state: 'saved', value: 101.5, savedFrom: 'Bloomberg' },
      { state: 'saved', value: 77, savedFrom: 'S&P Capital IQ' },
      { state: 'saved', value: 9, savedFrom: 'FactSet' },
      { state: 'saved', value: 4, savedFrom: 'LSEG' },
    ])
    expect([1, 2].map((row) => reply(file, row, 3).restsOn)).toEqual([['Bloomberg'], ['Bloomberg', 'S&P Capital IQ']])
    expect([3, 4].map((row) => reply(file, row, 3))).toEqual([
      { state: 'calculated', value: 2, formula: '=1+1' },
      { state: 'calculated', value: 6, formula: '=LEN("BDP(1)")' },
    ])
  })
  it('F11 keeps the number and the formula of a data provider in a download, and marks what rests on it', () => {
    const file = model()
    expect(doing(file, newTicker)).toBe('done')
    const { bytes, notCurrent } = written(file.reader),
      again = opened(bytes),
      sheet = partIn(bytes, 'xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<c r="B1"><f>_xll.BDP($A1,"PX_LAST")</f><v>101.5</v></c>')
    expect([valueAt(again, 'C1'), valueAt(again, 'C2')]).toEqual([{ error: '#N/A' }, { error: '#N/A' }])
    expect([formulaAt(again, 'C1'), formulaAt(again, 'C2')]).toEqual(['B1*10', 'IFERROR(B2+B1,0)'])
    expect(notCurrent.map((n) => [n.place, n.formulaRemoved])).toEqual([
      ['Model!B1', false],
      ['Model!C1', false],
      ['Model!C2', false],
    ])
    expect(again.sheets[0]?.parts.notes.map((n) => n.text)[0]).toContain('Bloomberg, last saved value')
    expect(partIn(bytes, 'xl/workbook.xml')).not.toContain('fullCalcOnLoad')
  })
  it('F11 keeps the numbers of data providers when another result in the file differs from ours', () => {
    const file = model(`<row r="5">${formula('A5', '2+2', 5)}</row>`)
    expect(reply(file, 1, 2)).toMatchObject({ state: 'saved', value: 101.5 })
    expect(valueAt(reopened(file.reader), 'C1')).toBe(1015)
  })
  it('F11 takes new values for them, keeps the formulas, calculates what rests on them, and can take it back', () => {
    const file = model()
    doing(file, newTicker)
    const values = [
      { place: 'Model!B1', value: 420 },
      { place: 'Model!B2', value: 80 },
    ]
    expect(doing(file, { edit: 'confirmResults', values })).toBe('done')
    expect(reply(file, 1, 2)).toMatchObject({ state: 'saved', value: 420, formula: '=_xll.BDP($A1,"PX_LAST")' })
    expect([reply(file, 1, 3).value, reply(file, 2, 3).value]).toEqual([4200, 500])
    const left = written(file.reader)
    expect(left.notCurrent).toEqual([])
    expect(partIn(left.bytes, 'xl/worksheets/sheet1.xml')).toContain(
      '<c r="B1"><f>_xll.BDP($A1,"PX_LAST")</f><v>420</v></c>',
    )
    expect(file.reader.margin.sources.map((s) => s.note)[0]).toContain('gave this value on 2026-12-19')
  })
  it('F11 takes new values only for formulas that Excel alone can work out', () => {
    const file = model(),
      giving = (place: string) => doing(file, { edit: 'confirmResults', values: [{ place, value: 1 }] })
    expect(giving('Model!C1')).toContain('Write to it with setCells')
    expect(giving('Model!A1')).toContain('Write to it with setCells')
    expect(giving('Model!B1:B2')).toContain('by itself')
    expect(
      doing(file, { edit: 'confirmResults', range: 'Model!B1', values: [{ place: 'Model!B1', value: 1 }] }),
    ).toContain('without a range')
  })
})
