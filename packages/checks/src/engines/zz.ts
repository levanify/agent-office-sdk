import { readFileSync } from 'node:fs'
import { readWorkbook } from '../../../sheet/src/file/read-workbook.ts'
const { book } = readWorkbook(new Uint8Array(readFileSync('./reference/apache-poi/test-data/spreadsheet/47804.xlsx')), { title: 'x', zone: 'UTC' })
console.log(book.sheets.map((s) => [s.parts.standardWidth, [...s.columnSizes.values()].map((x) => x.size)]))
