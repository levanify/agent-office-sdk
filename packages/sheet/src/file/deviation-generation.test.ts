import { expect, it } from 'vitest'
import { WorkedWorkbook } from '../calculator/worked-workbook.ts'
import { madeFile, opened, reopened } from './made-file.ts'
import { openSnapshot, saveSnapshot } from './snapshot.ts'

it('N22 distinguishes a version 15 text-only deviation range from one containing a numeric zero [cap:FN-AVEDEV] [cap:FN-DEVSQ]', () => {
  const rows = '<row r="1"><c r="A1" t="str"><f>"1"</f></c><c r="B1"><f>AVEDEV(A1:A3)</f></c><c r="C1"><f>DEVSQ(A1:A3)</f></c></row>'
  for (const generation of [152511, 191029]) {
    const file = opened(madeFile({ sheets: [{ rows }], workbook: { after: `<calcPr calcId="${generation}"/>` } }))
    const empty = generation === 152511 ? '#NUM!' : '#DIV/0!'
    for (const book of [file, openSnapshot(saveSnapshot(file)), reopened(file), reopened(file, 'clean')]) {
      const data = new WorkedWorkbook(book)
      data.settle()
      expect(data.values('B1', 'C1')).toEqual([empty, empty])
      data.type({ A2: 0 })
      expect(data.values('B1', 'C1')).toEqual([0, 0])
      data.type({ A3: '=NA()' })
      expect(data.values('B1', 'C1')).toEqual(['#N/A', '#N/A'])
    }
  }
})
