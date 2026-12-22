import { expect, it } from 'vitest'
import { cameBack, openSheet } from '../changing/on-the-rich-workbook.ts'
import { made, doing } from '../changing/trying-edits.ts'
import { opened, written } from '../file/made-file.ts'
import { saveSnapshot } from '../file/snapshot.ts'

it('F11 S09 refuses a returned chart tab when two identically named charts disappeared [cap:SH-57]', () => {
  const add = { edit: 'addChart', name: 'Sales', kind: 'line', data: { range: 'Data!A1:B3' } }
  const file = doing(
    made({ Data: { A1: 'Month', B1: 'Net', A2: 'May', B2: 13, A3: 'June', B3: 14 }, Other: { A1: 0 } }),
    { ...add, on: 'Data!G4' },
    { ...add, on: 'Other!H3' },
  )
  const mine = file.save(),
    gave = written(file.reader).bytes,
    other = openSheet(saveSnapshot(opened(gave)))
  doing(
    other,
    { edit: 'moveChartToSheet', chart: 'Data!Sales', name: 'Summary', position: 1 },
    { edit: 'deleteShapes', shapes: ['Other!Sales'] },
  )
  const came = written(other.reader).bytes
  let i = 0
  const result = cameBack({
    mine,
    gave,
    came,
    name: 'Sales.xlsx',
    now: '2026-12-22T00:00:00Z',
    ids: { next: () => 'return' + ++i },
  })
  expect(result).toMatchObject({ refused: 'invalid' })
  expect(file.reader.sheets.map((s) => s.parts.drawings.length)).toEqual([1, 1])
})
