import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { emptyWorkbook } from '../file/empty-workbook.ts'
import { readFormula } from './formula-text.ts'

const brackets = 'There can be 256 brackets and signs inside each other',
  sheetOnly = 'A cell, a range or a name is missing after the name of a sheet',
  constants = 'Only numbers, text, TRUE, FALSE and errors can stand between { and }'
it.each([
  ['', 'The formula is empty'],
  ['9'.repeat(8_193), 'Excel allows 8192 characters in a formula'],
  ['1~2', 'This cannot be read: ~2'],
  ['T[a', 'A bracket [ is not closed'],
  ['S!', sheetOnly],
  ['S!+1', sheetOnly],
  ['#REF!S!A1', 'A sheet cannot follow an error'],
  ['T[[a][[b]]]', 'Too many brackets in a reference to a table'],
  ['T[[a]b]', 'A column is missing its brackets'],
  ['T[@[#All]]', 'The sign @ already says which row'],
  ['T[[a],[b]]', 'A reference to a table takes one column, or two with : between them'],
  ['[a]', 'Name the table. Only a formula inside a table can leave its name out'],
  ['ZZZ9:A1', 'ZZZ9:A1 is outside the sheet'],
  ['1 2', 'This is not expected here: 2'],
  ['1+', 'Something is missing before the end'],
  ['1+*2', 'Something is missing before *'],
  ['SUM(1', ') is missing before the end'],
  ['(1 A1', ') is missing before a cell'],
  ['-'.repeat(257), brackets],
  [`${'ABS('.repeat(65)}1${')'.repeat(65)}`, 'Excel allows 64 functions inside each other'],
  [`SUM(${'1,'.repeat(255)}1)`, 'Excel allows 255 inputs in a function'],
  ['{1,2;3}', 'Every row between { and } needs the same number of values'],
  ['{A1}', constants],
])('N02 says why %j is not a formula', (text, message) => {
  const book = emptyWorkbook('Plan'),
    [sheet] = book.sheets,
    read = sheet === undefined ? undefined : readFormula(`=${text}`, { book, sheet })
  expect(isRefusal(read) ? [read.refused, read.message] : 'read').toEqual(['invalid', message])
})
