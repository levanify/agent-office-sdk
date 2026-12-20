import { expect, it } from 'vitest'
import { WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { madeFile, opened, reopened } from './made-file.ts'
import { openSnapshot, saveSnapshot } from './snapshot.ts'

function calculated(id: number, rows: string): readonly WorkedWorkbook[] {
  const book = opened(madeFile({ sheets: [{ rows }], workbook: { after: `<calcPr calcId="${id}"/>` } }))
  return [book, openSnapshot(saveSnapshot(book)), reopened(book), reopened(book, 'clean')].map((source) => {
    const data = new WorkedWorkbook(source)
    data.settle()
    return data
  })
}

it('N22 recalculates quarter turns with the imported precision across snapshot and XLSX saves [cap:FN-SIN] [cap:FN-COS]', () => {
  const rows = '<row r="1"><c r="A1"><v>90</v></c><c r="B1"><f>COS(RADIANS(A1))</f></c><c r="C1"><f>SIN(RADIANS(-2*A1))</f></c><c r="D1"><f>AND("1",1)</f></c></row>'
  for (const data of calculated(125725, rows)) {
    expect(data.values('B1', 'C1', 'D1')).toEqual([6.1257422745431e-17, -1.22514845490862e-16, true])
    data.type({ A1: 0 })
    expect(data.values('B1', 'C1')).toEqual([1, 0])
  }
  for (const data of calculated(191029, rows)) expect(data.values('B1', 'C1')).toEqual([6.123233995736766e-17, -1.2246467991473532e-16])
})

it('N22 distinguishes absent pairs from matched zeros without replacing the current calculation rule [cap:FN-SUMX2MY2] [cap:FN-SUMX2PY2] [cap:FN-SUMXMY2]', () => {
  const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="C1"><f>SUMX2MY2(A1:A2,B1:B2)</f></c><c r="D1"><f>SUMX2PY2(A1:A2,B1:B2)</f></c><c r="E1"><f>SUMXMY2(A1:A2,B1:B2)</f></c></row><row r="2"><c r="B2"><v>3</v></c></row>'
  for (const data of calculated(152511, rows)) {
    expect(data.values('C1', 'D1', 'E1')).toEqual(['#DIV/0!', '#DIV/0!', '#DIV/0!'])
    data.type({ A1: 0, B1: 0 })
    expect(data.values('C1', 'D1', 'E1')).toEqual([0, 0, 0])
    data.type({ B1: '=1/0' })
    expect(data.values('C1', 'D1', 'E1')).toEqual(['#DIV/0!', '#DIV/0!', '#DIV/0!'])
  }
  for (const data of calculated(191029, rows)) expect(data.values('C1', 'D1', 'E1')).toEqual([0, 0, 0])
})
