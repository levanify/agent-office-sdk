import { expect, it } from 'vitest'
import { shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { savedAndAgain } from './structure-edits.ts'
import { doing, made } from './trying-edits.ts'

const start = (): OpenSheet => doing(made({ S: { A2: 1 } }), { edit: 'setCells', at: 'S!A1', values: [['=SEQUENCE(3)', '=1/0']] })
it('A05 F02 an error that a file has no word for becomes #VALUE! when it is written down, here and in the file', () => {
  const file = doing(start(), { edit: 'copyCells', from: 'S!A1:B1', to: 'S!D1', what: 'values' })
  expect(shown(file, 'S!A1 S!D1 S!E1')).toEqual(['#SPILL!', '#VALUE!', '#DIV/0!'].map((error) => ({ error })))
  const { saved, again } = savedAndAgain(file)
  expect(again).toEqual(saved)
})
