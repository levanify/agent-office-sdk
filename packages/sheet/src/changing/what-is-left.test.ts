import { expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from './on-the-rich-workbook.ts'
import { richWorkbook } from './rich-workbook.ts'
import { whatIsLeft } from './what-is-left.ts'

const lines = (sheet: string, from: number, to: number) => ({ edit: 'deleteRows', rows: `${sheet}!${from}:${to}` })
it('E14 deletes only the rows that nobody deleted meanwhile', () => {
  const keys = (file: OpenSheet) => [7, 8, 9, 10].map((n) => file.reader.sheetNamed('Revenue')?.rows.keyAt(n))
  const mine = openSheet(calculated(richWorkbook())),
    theirs = openSheet(calculated(richWorkbook()))
  const before = keys(mine)
  const [edit] = done(mine.request([lines('Revenue', 9, 11)], contextOf(), atNine)).edits
  if (edit === undefined) throw new Error('Nothing was recorded')
  expect(whatIsLeft(theirs.reader, edit)).toBeUndefined()
  done(theirs.request([lines('Revenue', 10, 10)], contextOf(), atNine))
  expect(theirs.accept([edit], atNine)).toMatchObject({ refusal: { refused: 'deleted' } })
  const left = whatIsLeft(theirs.reader, edit)
  if (left === undefined) throw new Error('Two rows are left')
  done(theirs.accept([left], atNine))
  expect(keys(theirs)).toEqual(keys(mine))
  expect(keys(theirs)).not.toEqual(before)
})
