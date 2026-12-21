import { expect, it } from 'vitest'
import { WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { madeFile, opened, reopened } from './made-file.ts'

it('N05 calculates DGET despite empty formula elements on literal errors [cap:FN-DGET]', () => {
  const rows = [
    '<row r="1"><c r="A1" t="str"><v>Key</v></c><c r="B1" t="str"><v>Result</v></c><c r="C1" t="str"><v>Key</v></c><c r="D1"><f>DGET(A1:B3,2,C1:C2)</f><v>4</v></c></row>',
    '<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>7</v></c><c r="C2"><v>1</v></c><c r="E2" t="e"><f t="shared" si="0" ref="E2:E3">1/0</f><v>#DIV/0!</v></c></row>',
    '<row r="3"><c r="A3"><v>2</v></c><c r="B3" t="e"><f aca="false"></f><v>#NUM!</v></c><c r="E3" t="e"><f t="shared" si="0"/><v>#DIV/0!</v></c></row>',
  ].join('')
  const book = new WorkedWorkbook(opened(madeFile({ sheets: [{ rows }] })))
  expect(book.state('D1')).toBe('calculated')
  expect(book.value('D1')).toBe(7)
  expect(book.cell('B3')?.formula).toBeUndefined()
  expect(book.cell('E3')?.formula).toBeDefined()
  expect(book.value('E3')).toBe('#DIV/0!')
  book.type({ C2: 2 })
  expect(book.value('D1')).toBe('#NUM!')
  expect(new WorkedWorkbook(reopened(book.book)).value('D1')).toBe('#NUM!')
})
