import { it, expect } from 'vitest'
import { made, doing, bothClash } from '../changing/trying-edits.ts'
import { written, opened } from '../file/made-file.ts'
import { editedInExcel } from './trying-uploads.ts'

const move = { edit: 'moveChartToSheet', chart: 'Data!Sales', name: 'Summary', position: 1 }
function workbook() {
  return doing(made({ Data: { A1: 'Month', B1: 'Net', A2: 'May', B2: 3, A3: 'June', B3: 4 } }), {
    edit: 'addChart',
    name: 'Sales',
    kind: 'line',
    on: 'Data!E1',
    data: { range: 'Data!A1:B3' },
  })
}
it('H14 S09 F11 keeps the same chart ID when an Excel edit moves the chart onto a new tab [cap:SH-57]', () => {
  const file = workbook(),
    original = file.reader.sheetNamed('Data')?.parts.drawings[0]?.id
  expect(original).toBeDefined()
  const { after, told } = editedInExcel(file, [move])
  expect(told.notes).toEqual([])
  expect(after.reader.sheetNamed('Summary')?.parts.chartTab).toBe(true)
  expect(after.reader.sheetNamed('Summary')?.parts.drawings[0]?.id).toBe(original)
  expect(after.reader.sheetNamed('Data')?.parts.drawings).toHaveLength(0)
  expect(opened(written(after.reader).bytes).sheets.map((s) => s.name)).toEqual(['Summary', 'Data'])
})
it('H14 S09 distinguishes a competing chart edit from a concurrent edit to the source cells [cap:SH-57]', () => {
  const file = workbook()
  expect(bothClash(file, move, { edit: 'setChartText', chart: move.chart, title: 'Latest' })).toEqual([true, true])
  expect(bothClash(file, move, { edit: 'setCells', at: 'Data!B2', values: [[21]] })).toEqual([false, false])
})
