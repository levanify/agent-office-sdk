import { expect, it } from 'vitest'
import { WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { madeFile, opened, reopened } from './made-file.ts'
import { openSnapshot, saveSnapshot } from './snapshot.ts'

const rows = '<row r="1"><c r="A1"><f>AND("1",1)</f></c><c r="B1"><f>MODE(1,"1",2,3)</f></c><c r="C1"><f>MODE("1",1,1/0,2)</f></c><c r="D1"><f>AND("true",1)</f></c><c r="E1" t="str"><v>1</v></c><c r="F1"><f>MODE(E1,2,2)</f></c></row>'
it.each([
  [152511, ['#VALUE!', '#VALUE!', '#VALUE!', true, 2]],
  [191029, [true, '#N/A', '#DIV/0!', true, 2]],
] as const)('N22 keeps the text argument rules of calculation version %i through snapshot and Office saves', (id, expected) => {
  const source = opened(madeFile({ sheets: [{ rows }], workbook: { after: `<calcPr calcId="${id}"/>` } }))
  for (const book of [source, openSnapshot(saveSnapshot(source)), reopened(source), reopened(source, 'clean')]) {
    const data = new WorkedWorkbook(book)
    data.settle()
    expect(data.values('A1', 'B1', 'C1', 'D1', 'F1')).toEqual(expected)
  }
})
