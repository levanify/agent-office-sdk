import { shelfContext } from '@office/draw'
import { expect, it } from 'vitest'
import { workbooks } from '../../public.ts'

it('S14 a cell that moves to another sheet takes its inline trend along, and undo brings it back [cap:CMD-SPREADSHEET-MOVE-CELLS]', () => {
  const book = workbooks.create('Trends', { context: shelfContext })
  const trends = (sheet: string): readonly string[] => {
    const found = book.objects(sheet + '!A1:H9')
    return 'refused' in found
      ? [found.refused]
      : found.objects.flatMap((one) =>
          one.kind === 'cell' && one.cell.sparkline !== undefined ? [`${one.place} ${one.cell.sparkline.source}`] : [],
        )
  }
  expect(
    book.edit([
      { edit: 'addSheet', name: 'Two' },
      { edit: 'setCells', at: 'Sheet1!A1', values: [[1, 2, 3]] },
    ]),
  ).not.toHaveProperty('refused')
  expect(
    book.edit([{ edit: 'setSparkline', target: 'Sheet1!E1', source: 'Sheet1!A1:C1', shared: true }]),
  ).not.toHaveProperty('refused')
  expect(book.edit([{ edit: 'moveCells', from: 'Sheet1!E1', to: 'Two!B2' }])).not.toHaveProperty('refused')
  expect([trends('Sheet1'), trends('Two')]).toEqual([[], ['Two!B2 Sheet1!A1:C1']])
  expect(book.undo()).not.toHaveProperty('refused')
  expect([trends('Sheet1'), trends('Two')]).toEqual([['Sheet1!E1 Sheet1!A1:C1'], []])
})
