import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { atNine, calculated, contextOf, done, openSheet } from './on-the-rich-workbook.ts'

it('S28 S18 does not take back a link after another person has protected its sheet [cap:CMD-SPREADSHEET-SET-HYPERLINK]', () => {
  const file = openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 4 } } }))),
    linked = done(
      file.request(
        [{ edit: 'setHyperlink', at: 'Plan!A1', to: 'https://example.com/report' }],
        contextOf('u_1', 'ax'),
        atNine,
      ),
    )
  done(file.request([{ edit: 'protectSheet', sheet: 'Plan', on: true }], contextOf('u_2', 'bx'), atNine))
  const back = file.accept(linked.undo, atNine, {}, 'undo', [linked.resultsBefore])
  expect(['refusal' in back ? back.refusal.refused : 'taken back', file.reader.sheets[0]?.parts.links.length]).toEqual([
    'not_allowed',
    1,
  ])
})
