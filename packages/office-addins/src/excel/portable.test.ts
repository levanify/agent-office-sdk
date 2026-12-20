import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { workbooks } from '@office/sheet'
import { expect, test } from 'vitest'
import { nativeCharts } from '../public.ts'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}

test('H09 reopens the matching Draw line chart and signed data from a real XLSX [cap:HOST-2214]', () => {
  const kind = nativeCharts.Line.kind
  expect(kind).toBe('line')
  const host = { context: shelfContext }, book = workbooks.create('Line source', host)
  try {
    accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [['Period', 'Growth'], ['May', -1], ['June', 2]] }]))
    accepted(book.edit([{ edit: 'addChart', on: 'Sheet1!D3', name: 'Trend', title: 'Growth', kind, data: { range: 'Sheet1!A1:B3' } }]))
    const before = accepted(book.outline('Sheet1!Trend')).outline[0]?.title
    expect(before).toMatch(/line/i)
    const file = accepted(book.exportOffice())
    const returned = accepted(workbooks.importOffice(file.bytes, 'Trend.xlsx', host))
    try {
      expect(accepted(returned.outline('Sheet1!Trend')).outline[0]?.title).toEqual(before)
      expect(accepted(returned.objects('Sheet1!B2:B3')).objects.map((entry) => entry.cell?.value)).toEqual([-1, 2])
    } finally {
      returned.dispose()
    }
  } finally {
    book.dispose()
  }
})
