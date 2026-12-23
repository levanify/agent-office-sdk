import { isRefusal } from '@office/core'
import { expect, it } from 'vitest'
import { formulaAt, madeFile, opened, partIn, pathsIn, put, valueAt } from './made-file.ts'
import { leaveAsOffice } from './office-file.ts'

const rows =
  '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>[1]Plan!B2*2</f><v>10</v></c>' +
  '<c r="C1"><f>[2]Plan!B2</f><v>7</v></c><c r="D1"><f>A1+1</f><v>6</v></c></row>'
const linked = (cells = rows): Uint8Array =>
  madeFile({
    sheets: [{ rows: cells }],
    workbook: {
      after: '<externalReferences><externalReference r:id="x1"/></externalReferences>',
      relations:
        '<Relationship Id="x1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>',
    },
    types:
      '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>',
    parts: {
      'xl/externalLinks/externalLink1.xml':
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Plan"/></sheetNames></externalBook></externalLink>',
      'xl/externalLinks/_rels/externalLink1.xml.rels':
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Budget.xlsx" TargetMode="External"/>',
    },
  })
function left(bytes: Uint8Array, copy: 'full' | 'clean' | 'numbers') {
  const out = leaveAsOffice(opened(bytes), copy, '2026-12-19T00:00:00Z')
  if (isRefusal(out)) throw new Error(out.message)
  const sheet = pathsIn(out.bytes).find((path) => /worksheets\/sheet\d+\.xml$/.test(path)) ?? '',
    text = partIn(out.bytes, sheet)
  return {
    formulas: [...text.matchAll(/<f>(.*?)<\/f>/g)].map((m) => m[1]),
    values: [...text.matchAll(/<v>(.*?)<\/v>/g)].map((m) => m[1]),
    notes: out.notes,
  }
}
const note = (cells: string): string =>
  `This file has no link to the other workbook that ${cells} used. This copy holds the last values instead of the formulas.`

it('F05 keeps the last value of a formula whose link to another workbook is missing, and names the cell [cap:SH-73]', () => {
  const bare = madeFile({ sheets: [{ rows }] }),
    values = ['5', '10', '7', '6']
  expect(left(bare, 'full')).toEqual({ formulas: ['A1+1'], values, notes: [note('Sheet1!B1, Sheet1!C1')] })
  expect(left(bare, 'clean')).toEqual({ formulas: ['A1+1'], values, notes: [note('Sheet1!B1, Sheet1!C1')] })
  expect(left(bare, 'numbers')).toEqual({ formulas: [], values, notes: [note('Sheet1!B1, Sheet1!C1')] })
})
it('F05 leaves a formula alone when its link to another workbook is there [cap:SH-73]', () => {
  expect(left(linked(), 'full')).toEqual({
    formulas: ['[1]Plan!B2*2', 'A1+1'],
    values: ['5', '10', '7', '6'],
    notes: [note('Sheet1!C1')],
  })
})
it('F05 leaves a formula alone that names its own workbook as number 0 [cap:SH-73]', () => {
  const own = '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>[0]Sheet1!A1*2</f><v>10</v></c></row>'
  expect(left(madeFile({ sheets: [{ rows: own }] }), 'full')).toEqual({
    formulas: ['[0]Sheet1!A1*2'],
    values: ['5', '10'],
    notes: undefined,
  })
})
it('F05 names at most 20 cells whose link is missing and counts the others [cap:SH-73]', () => {
  const many = Array.from(
      { length: 23 },
      (_, i) => `<row r="${i + 1}"><c r="A${i + 1}"><f>[1]Plan!B2</f><v>1</v></c></row>`,
    ),
    cells = Array.from({ length: 20 }, (_, i) => `Sheet1!A${i + 1}`)
  expect(left(madeFile({ sheets: [{ rows: many.join('') }] }), 'full').notes).toEqual([
    note(cells.join(', ') + ' and 3 more cells'),
  ])
})
it('F05 gives a workbook without other workbooks back unchanged and without a note [cap:SH-73]', () => {
  const plain = madeFile({ sheets: [{ rows: '<row r="1"><c r="A1"><v>5</v></c></row>' }] }),
    out = leaveAsOffice(opened(plain), 'full', '2026-12-19T00:00:00Z')
  expect(out).not.toHaveProperty('notes')
  expect(out).toHaveProperty('bytes', plain)
})
it('F05 keeps the last value also after another cell was edited [cap:SH-73]', () => {
  const book = opened(madeFile({ sheets: [{ rows }] }))
  put(book, 'A1', { typed: 9 })
  const out = leaveAsOffice(book, 'full', '2026-12-19T00:00:00Z')
  if (isRefusal(out)) throw new Error(out.message)
  expect(partIn(out.bytes, 'xl/worksheets/sheet1.xml')).not.toContain('[1]')
  expect(out.notes).toEqual([note('Sheet1!B1, Sheet1!C1')])
})
it('F05 keeps every formula of a workbook whose link is there after another cell was edited [cap:SH-73]', () => {
  const both =
      '<row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>[1]Plan!B2</f><v>7</v></c>' +
      '<c r="C1"><f>[1]Plan!B2*A1</f><v>21</v></c><c r="D1"><f>B1+1</f><v>8</v></c><c r="E1"><v>1</v></c></row>',
    book = opened(linked(both))
  put(book, 'E1', { typed: 9 })
  const out = leaveAsOffice(book, 'full', '2026-12-19T00:00:00Z')
  if (isRefusal(out)) throw new Error(out.message)
  const again = opened(out.bytes)
  expect(['B1', 'C1', 'D1'].map((at) => [formulaAt(again, at), valueAt(again, at)])).toEqual([
    ['[1]Plan!B2', 7],
    ['[1]Plan!B2*A1', 21],
    ['B1+1', 8],
  ])
  expect(valueAt(again, 'E1')).toBe(9)
  expect(partIn(out.bytes, 'xl/externalLinks/_rels/externalLink1.xml.rels')).toContain('Budget.xlsx')
  expect(out.notes).toBeUndefined()
})
