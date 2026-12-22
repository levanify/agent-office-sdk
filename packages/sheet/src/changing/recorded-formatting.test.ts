import { expect, it } from 'vitest'
import { writtenWorkbook } from '../calculator/written-workbook.ts'
import { again, atNine, calculated, contextOf, done, openSheet, shown, type OpenSheet } from './on-the-rich-workbook.ts'
import { locate } from './where.ts'
import { isRefusal } from '@office/core'

const start = () =>
  openSheet(calculated(writtenWorkbook({ sheets: { Plan: { A1: 5 }, 'Profit & loss': { C4: 7, D4: 8, D5: 9 } } })))
const replay = {
  edit: 'recordOperations',
  action: 'replay',
  steps: [
    { edit: 'setStyle', range: 'A1:B1', font: { bold: true } },
    { edit: 'setStyle', range: 'B1:B2', numberFormat: '0.00' },
  ],
  parameters: { target: "'Profit & loss'!C4" },
}
function look(file: OpenSheet, cell: string) {
  const found = locate(file.reader, "'Profit & loss'!" + cell)
  if (isRefusal(found)) throw new Error(found.message)
  const style = file.reader.style(found.sheet.cell(found.area.fromRow, found.area.fromColumn)?.style ?? 0)
  return [style.font.bold, style.numberFormat]
}
it('S07 replays overlapping relative formats on a second sheet and reverses the complete sequence once [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const file = start()
  const before = look(file, 'D4')
  const attempt = file.request([replay], contextOf(), atNine)
  expect('refusal' in attempt).toBe(false)
  const change = done(attempt)
  const restored = openSheet(file.save())
  for (const copy of [file, restored, again(file)]) {
    expect(look(copy, 'D4')).toEqual([true, '0.00'])
    expect(look(copy, 'D5')).toEqual([false, '0.00'])
    expect(look(copy, 'C4')).toEqual([true, before[1]])
    expect(look(copy, 'C5')).toEqual(before)
    expect(shown(copy, 'Plan!A1')).toEqual([5])
  }
  const undone = done(restored.accept(change.undo, atNine, {}, 'undo', [change.resultsBefore]))
  for (const target of ['C4', 'D4', 'D5']) expect(look(restored, target)).toEqual(before)
  done(restored.accept(undone.undo, atNine, {}, 'undo', [undone.resultsBefore]))
  expect(look(restored, 'D4')).toEqual([true, '0.00'])
})
it('S07 S18 rejects the entire recorded sequence on a protected destination [cap:SH-82] [cap:CMD-SPREADSHEET-RECORD-OPERATIONS]', () => {
  const file = start()
  done(file.request([{ edit: 'protectSheet', sheet: 'Profit & loss', on: true }], contextOf(), atNine))
  const before = file.save()
  expect(file.request([replay], contextOf(), atNine)).toMatchObject({ refusal: { refused: 'not_allowed' } })
  expect(file.save()).toEqual(before)
})
