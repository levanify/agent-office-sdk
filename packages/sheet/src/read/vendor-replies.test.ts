import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { openSheet } from '../changing/on-the-rich-workbook.ts'
import { madeFile, opened } from '../file/made-file.ts'
import { readWorkbook } from '../file/read-workbook.ts'
import { saveSnapshot } from '../file/snapshot.ts'
import { readSheet } from './read-workbook.ts'

const text = (at: string, says: string): string => `<c r="${at}" t="str"><v>${says}</v></c>`,
  formula = (at: string, says: string, saved: number): string => `<c r="${at}"><f>${says}</f><v>${saved}</v></c>`
const file = openSheet(
  saveSnapshot(
    opened(
      madeFile({
        sheets: [
          {
            name: 'Prices',
            rows: `<row r="1">${text('A1', 'AAPL US Equity')}${formula('B1', '_xll.BDP($A1,"PX_LAST")', 101.5)}${formula('C1', 'B1*10', 1015)}</row><row r="2">${text('A2', 'IQ24937')}${formula('B2', 'IFERROR(CIQ(A2,"IQ_TOTAL_REV",MAX(1,2)),0)-_xll.BDP("MSFT US Equity","PX_LAST")', 77)}</row>`,
          },
          { name: 'Rates', rows: `<row r="1">${formula('A1', '_xll.BDP(Prices!A1,"CRNCY")', 3)}</row>` },
        ],
      }),
    ),
  ),
)
const read = (place?: string, after?: string, limit = 100) => {
  const found = readSheet(file.reader, { what: 'addIns', place, after, limit, role: 'editor' })
  if (isRefusal(found)) throw new Error(found.message)
  return found
}
it('N13 lists each formula of a data provider with its source, inputs and last saved value', () => {
  const { addIns, notes } = read()
  expect(addIns?.map(({ place, state, value }) => [place, state, value])).toEqual([
    ['Prices!B1', 'saved', 101.5],
    ['Prices!B2', 'saved', 77],
    ['Rates!A1', 'saved', 3],
  ])
  expect(addIns?.[0]?.calls).toEqual([
    {
      source: 'Bloomberg',
      function: '_xll.BDP',
      inputs: [
        { name: 'security', says: '$A1', value: 'AAPL US Equity' },
        { name: 'field', says: '"PX_LAST"', value: 'PX_LAST' },
      ],
    },
  ])
  expect(addIns?.[1]?.calls.map((c) => [c.source, c.inputs.map((i) => i.says)])).toEqual([
    ['S&P Capital IQ', ['A2', '"IQ_TOTAL_REV"', 'MAX(1,2)']],
    ['Bloomberg', ['"MSFT US Equity"', '"PX_LAST"']],
  ])
  expect(addIns?.[2]?.calls[0]?.inputs[0]).toMatchObject({ says: 'Prices!A1', value: 'AAPL US Equity' })
  expect(notes?.[0]).toContain('3 from Bloomberg, 1 from S&P Capital IQ')
})
it('N13 reads the formulas of data providers in pages and in one range', () => {
  expect(read(undefined, undefined, 2)).toMatchObject({ next: '2' })
  expect(read(undefined, '2', 2).addIns?.map((a) => a.place)).toEqual(['Rates!A1'])
  expect(read('Prices!B2').addIns?.map((a) => a.place)).toEqual(['Prices!B2'])
  expect(read('Prices!C1').notes).toEqual(['No formula here needs an Excel add-in'])
})
it('N13 says after an upload how many formulas need a data provider', () => {
  const { notes } = readWorkbook(
    madeFile({ sheets: [{ rows: `<row r="1">${formula('A1', 'FDS("X","P_PRICE")', 1)}</row>` }] }),
    { title: 'Book', zone: 'UTC' },
  )
  expect(notes).toEqual([expect.stringMatching(/^1 formulas get their numbers from FactSet/)])
})
