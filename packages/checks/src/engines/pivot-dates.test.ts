import { isRefusal, type Refusal } from '@office/core'
import { packFiles, unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function value<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw new Error(result.message)
  return result
}
function host() {
  let count = 0
  return { context: () => ({ now: '2026-12-20T11:00:00.000Z', author: 'owner', ids: { next: () => 'row' + ++count }, linked: () => undefined, upload: () => undefined }) }
}

it('S11 follows date serials in a 1904 workbook for grouping, linked date windows, drill and undo', () => {
  const blank = workbooks.create('Dates', host())
  const files = unpackFiles(value(blank.exportOffice()).bytes)
  const bytes = packFiles([...files].map(([path, original]) => {
    if (path !== 'xl/workbook.xml') return { path, bytes: original, squeeze: true }
    const xml = new TextDecoder().decode(original)
    const next = xml.includes('<workbookPr') ? xml.replace('<workbookPr', '<workbookPr date1904="1"') : xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>')
    return { path, bytes: new TextEncoder().encode(next), squeeze: true }
  }))
  const book = value(workbooks.importOffice(bytes, 'Dates.xlsx', host()))
  const rows = [['Team', 'Date', 'Sales'], ['East', 44194, 8], ['East', 44195, 10], ['East', 44196.9, 14], ['East', 44197, 18]]
  value(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: rows }]))
  const pivot = { edit: 'setPivot', at: 'Sheet1!F2', source: 'Sheet1!A1:C5', rows: 'Team', columns: 'Date', columnDates: 'quarter', values: 'Sales' } as const
  value(book.edit([pivot, { ...pivot, at: 'Sheet1!L2', aggregate: 'count', filtersFrom: pivot.at }]))
  const dateWindow = { field: 'Date', from: '2024-12-31', through: '2025-01-01' }
  value(book.edit([{ edit: 'setPivot', at: pivot.at, dateWindow }]))
  const read = (at: string) => value(value(book.range(at)).read()).cells[0]?.map((c) => c.value)
  expect(read('Sheet1!G3:H3')).toEqual(['2024 Q4', '2025 Q1'])
  expect(read('Sheet1!I5')).toEqual([24])
  expect(read('Sheet1!O5')).toEqual([2])
  expect(value(book.pivotRows('Sheet1!I5')).rows.map((r) => r.place)).toEqual(['Sheet1!C3', 'Sheet1!C4'])
  value(book.undo())
  expect(read('Sheet1!I5')).toEqual([50])
  expect(read('Sheet1!O5')).toEqual([4])
})
