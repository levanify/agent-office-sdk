import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage, checkPackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'

function accepted<T>(result: T | Refusal): T {
  if (isRefusal(result)) throw Error(result.message)
  return result
}
it('S11 includes leap day, upper date limits and fractional times in both workbook calendars [cap:SH-53] [cap:CMD-SPREADSHEET-SET-PIVOT]', () => {
  const context = shelfContext(),
    host = { context: () => context }
  const base = workbooks.create('Orders', host)
  try {
    for (const offset of [0, 1462]) {
      const pack = OfficePackage.open(accepted(base.exportOffice()).bytes)
      if (offset !== 0) {
        const xml = pack.text('xl/workbook.xml')
        if (xml === undefined) throw Error('Missing workbook')
        pack.setBytes(
          'xl/workbook.xml',
          new TextEncoder().encode(
            xml.includes('<workbookPr')
              ? xml.replace('<workbookPr', '<workbookPr date1904="1"')
              : xml.replace('<sheets>', '<workbookPr date1904="1"/><sheets>'),
          ),
        )
      }
      const book = accepted(workbooks.importOffice(pack.save(1), 'Calendar.xlsx', host))
      try {
        const at = 'Sheet1!F2'
        const rows = [
          ['Group', 'Date', 'Sales'],
          ['A', 45321.99 - offset, 1],
          ['A', 45323 - offset, 2],
          ['A', 45351.9 - offset, 4],
          ['A', 45352 - offset, 8],
          ['A', 45657.9 - offset, 16],
          ['A', 45658.5 - offset, 32],
          ['A', 2958465.9 - offset, 64],
        ]
        const change = { edit: 'setPivot', at } as const
        const original = { field: 'Date', from: '2024-02-12', through: '2024-02-13', granularity: 'month' } as const
        const initial = book.edit([
          { edit: 'setCells', at: 'Sheet1!A1', values: rows },
          {
            ...change,
            rows: 'Group',
            values: 'Sales',
            columns: 'Date',
            columnDates: 'year',
            source: 'Sheet1!A1:C8',
            dateWindow: original,
          },
        ])
        expect(isRefusal(initial)).toBe(false)
        const value = (address: string) =>
          accepted(accepted(book.range('Sheet1!' + address)).read()).cells[0]?.[0]?.value
        expect(value('H5')).toBe(6)
        expect(accepted(book.pivots())[0]?.dateWindow).toEqual({
          ...original,
          from: '2024-02-01',
          through: '2024-02-29',
        })
        const changeDates = (from: string, through: string, granularity: 'day' | 'month' | 'quarter' | 'year') =>
          book.edit([{ ...change, dateWindow: { field: 'Date', from, through, granularity } }])
        expect(changeDates('2024-02-29', '2024-02-01', 'month')).toMatchObject({ refused: 'invalid' })
        expect(isRefusal(changeDates('2023-02-29', '2024-02-01', 'month'))).toBe(true)
        accepted(changeDates('2024-02-29', '2024-02-29', 'day'))
        expect(value('H5')).toBe(4)
        accepted(changeDates('2024-12-31', '2025-01-01', 'quarter'))
        expect(value('I5')).toBe(48)
        expect(accepted(book.pivotRows('Sheet1!I5')).rows.map((item) => item.place)).toEqual(['Sheet1!C6', 'Sheet1!C7'])
        accepted(changeDates('9999-01-02', '9999-11-21', 'year'))
        expect(value('H5')).toBe(64)
        const copy = workbooks.open(accepted(book.save()), host)
        try {
          expect(accepted(copy.pivots())[0]?.dateWindow).toEqual({
            field: 'Date',
            from: '9999-01-01',
            through: '9999-12-31',
            granularity: 'year',
          })
          expect(copy.exportOffice()).toMatchObject({ refused: 'unsupported' })
          const fixed = accepted(copy.exportOffice('numbers')).bytes
          expect(checkPackage(OfficePackage.open(fixed))).toEqual([])
          const back = accepted(workbooks.importOffice(fixed, 'Numbers.xlsx', host))
          try {
            expect(accepted(accepted(back.range('Sheet1!H5')).read()).cells[0]?.[0]?.value).toBe(64)
          } finally {
            back.dispose()
          }
        } finally {
          copy.dispose()
        }
        accepted(book.undo())
        expect(value('I5')).toBe(48)
        accepted(book.redo())
        expect(value('H5')).toBe(64)
      } finally {
        book.dispose()
      }
    }
  } finally {
    base.dispose()
  }
})
