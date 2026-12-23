import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { textOfBytes, unpackFiles } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { odsInput } from './ods-input.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
const open = (bytes: Uint8Array) => accepted(workbooks.importOffice(bytes, 'Plan.ods', host))
type Book = ReturnType<typeof open>
const part = (bytes: Uint8Array, path: string) => textOfBytes(unpackFiles(bytes).get(path) ?? new Uint8Array())
const values = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.value))
const attribute = (tag: string, name: string) => new RegExp(` ${name}="([^"]*)"`).exec(tag)?.[1]
function layout(book: Book) {
  const xml = part(accepted(book.exportOffice()).bytes, 'xl/worksheets/sheet1.xml'),
    tags = (name: string) => [...xml.matchAll(new RegExp(`<${name} [^>]*>`, 'g'))].map(([tag]) => tag)
  return {
    merges: tags('mergeCell').map((tag) => attribute(tag, 'ref')),
    columns: tags('col').map((tag) => ['min', 'max', 'width'].map((name) => Number(attribute(tag, name)))),
    hiddenRows: tags('row').flatMap((tag) => (attribute(tag, 'hidden') === '1' ? [Number(attribute(tag, 'r'))] : [])),
    hiddenColumns: tags('col').flatMap((tag) =>
      attribute(tag, 'hidden') === '1' ? [[Number(attribute(tag, 'min')), Number(attribute(tag, 'max'))]] : [],
    ),
    rows: tags('row').flatMap((tag) => {
      const height = attribute(tag, 'ht')
      return height === undefined ? [] : [[Number(attribute(tag, 'r')), Number(height)]]
    }),
  }
}
it('F01 S03 keeps column widths, row heights and merged cells through ODS, with every value in its place [cap:SH-79]', () => {
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          ['Costs', null, null, 'Next'],
          [1234567.89, 2, 3, 4],
          [null, null, null, 5],
        ],
      },
      { edit: 'setCells', at: 'Sheet1!F6', values: [['Below']] },
      { edit: 'mergeCells', range: 'Sheet1!A1:C1', how: 'merge' },
      { edit: 'mergeCells', range: 'Sheet1!B3:C5', how: 'merge' },
      { edit: 'setSize', columns: 'Sheet1!A:B', size: 90 },
      { edit: 'setSize', columns: 'Sheet1!D:D', size: 30 },
      { edit: 'setSize', rows: 'Sheet1!2:3', size: 30 },
      { edit: 'setSize', rows: 'Sheet1!9:9', size: 40.5 },
    ]),
  )
  const before = layout(book),
    output = accepted(book.exportOds()),
    text = part(output.bytes, 'content.xml')
  expect(before.merges).toEqual(['A1:C1', 'B3:C5'])
  expect(output.notes?.join(' ')).not.toContain('anyone who opens it')
  expect(before.rows).toEqual([
    [2, 30],
    [3, 30],
    [9, 40.5],
  ])
  expect(text).toContain('table:number-columns-spanned="3" table:number-rows-spanned="1"')
  expect(text).toContain('table:number-columns-spanned="2" table:number-rows-spanned="3"')
  expect(text.match(/<table:covered-table-cell table:number-columns-repeated="2"\/>/g)).toHaveLength(2)
  expect(text).toContain('style:column-width="1.25in"')
  expect(text).toContain('style:column-width="0.4167in"')
  expect(text).toContain('style:row-height="40.5pt"')
  const again = open(output.bytes),
    after = layout(again)
  expect(after.merges).toEqual(before.merges)
  expect(after.rows).toEqual(before.rows)
  const sized = after.columns.filter(([, , width]) => Math.abs((width ?? 0) - 9.14) > 0.05)
  expect(sized.map(([from, to]) => [from, to])).toEqual([
    [1, 2],
    [4, 4],
  ])
  for (const [i, [, , width]] of sized.entries()) expect(width).toBeCloseTo(before.columns[i]?.[2] ?? 0, 1)
  expect(values(again, 'Sheet1!A1:F6')).toEqual(
    values(accepted(workbooks.importOffice(accepted(book.exportOffice()).bytes, 'Plan.xlsx', host)), 'Sheet1!A1:F6'),
  )
  expect(values(again, 'Sheet1!A2:D2')).toEqual([[1234567.89, 2, 3, 4]])
  expect(part(accepted(again.exportOds()).bytes, 'content.xml')).toBe(text)
  book.dispose()
  again.dispose()
})
const property = (name: string, family: string, value: string) =>
  `<style:style style:name="${name}" style:family="table-${family}"><style:table-${family}-properties ${value}/></style:style>`
const number = (value: number, more = '', tag = 'table-cell') =>
  `<table:${tag}${more} office:value-type="float" office:value="${value}"/>`
const spanned = (columns: number, rows: number) =>
  ` table:number-columns-spanned="${columns}" table:number-rows-spanned="${rows}"`

it('F02 S03 reads sizes in the units of another program and keeps a value under merged cells [cap:SH-79]', () => {
  const book = open(
    odsInput({
      automatic:
        property('Wide', 'column', 'style:column-width="5.08cm"') +
        property('Rest', 'column', 'style:column-width="2.258cm"') +
        property('Tall', 'row', 'style:row-height="0.5in" style:use-optimal-row-height="false"') +
        property('Fitted', 'row', 'style:row-height="0.9in" style:use-optimal-row-height="true"'),
      tables: `<table:table table:name="Plan"><table:table-column table:style-name="Wide"/><table:table-column table:style-name="Rest" table:number-columns-repeated="16383"/><table:table-row table:style-name="Tall">${number(1, spanned(2, 2))}${number(7, '', 'covered-table-cell')}</table:table-row><table:table-row table:style-name="Fitted"><table:covered-table-cell table:number-columns-repeated="2"/>${number(9)}</table:table-row><table:table-row table:style-name="Tall" table:number-rows-repeated="1048574"><table:table-cell/></table:table-row></table:table>`,
    }),
  )
  expect(layout(book)).toMatchObject({ merges: ['A1:B2'], rows: [[1, 36]] })
  expect(layout(book).columns[0]).toEqual([1, 1, expect.closeTo(192 / 7, 1)])
  expect(values(book, 'Plan!A1:C2')).toEqual([
    [1, 7, undefined],
    [undefined, undefined, 9],
  ])
  const again = open(accepted(book.exportOds()).bytes)
  expect(values(again, 'Plan!A1:C2')).toEqual(values(book, 'Plan!A1:C2'))
  expect(layout(again)).toEqual(layout(book))
  book.dispose()
  again.dispose()
})
it.each([
  ['Merged cells overlap', `${number(1, spanned(2, 1))}${number(2, spanned(2, 1))}`],
  ['Merged cells leave the sheet', number(1, spanned(16385, 1))],
  ['Merged cells leave the sheet', number(1, spanned(0, 1))],
  ['Merged cells leave the sheet', number(1, spanned(1.5, 1))],
])('F03 S03 refuses an ODS file with broken merged cells: %s [cap:SH-79]', (why, row) => {
  const result = workbooks.importOffice(
    odsInput({ tables: `<table:table table:name="Plan"><table:table-row>${row}</table:table-row></table:table>` }),
    'Plan.ods',
    host,
  )
  expect(isRefusal(result) && result.message).toContain(why)
})
it('F01 S03 keeps the merged cells of a long report through ODS [cap:SH-79]', () => {
  const lines = 30_000,
    row = (i: number) =>
      `<table:table-row>${number(i, spanned(2, 1))}<table:covered-table-cell/>${number(-i)}</table:table-row>`,
    book = open(
      odsInput({
        tables: `<table:table table:name="Plan">${Array.from({ length: lines }, (_, i) => row(i + 1)).join('')}</table:table>`,
      }),
    ),
    again = open(accepted(book.exportOds()).bytes),
    { merges } = layout(again)
  expect(merges).toHaveLength(lines)
  expect(merges.at(-1)).toBe(`A${lines}:B${lines}`)
  expect(values(again, `Plan!A${lines}:C${lines}`)).toEqual([[lines, undefined, -lines]])
  book.dispose()
  again.dispose()
})
const kept =
  'Hidden rows, columns or sheets stay in the file with their content, and anyone who opens it can show them.'
const states = (book: Book) =>
  [...part(accepted(book.exportOffice()).bytes, 'xl/workbook.xml').matchAll(/<sheet [^>]*>/g)].map(([tag]) => [
    attribute(tag, 'name'),
    attribute(tag, 'state'),
  ])
it('F01 S08 keeps rows, columns and sheets hidden through ODS and never shows them [cap:SH-79]', () => {
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      {
        edit: 'setCells',
        at: 'Sheet1!A1',
        values: [
          [1, 2, 3],
          [4, 5, 6],
          [7, 8, '=SUM(A1:B2)'],
        ],
      },
      { edit: 'addSheet', name: 'Salaries' },
      { edit: 'setCells', at: 'Salaries!A1', values: [[5000]] },
      { edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true },
      { edit: 'setHidden', rows: 'Sheet1!8:9', hidden: true },
      { edit: 'setHidden', columns: 'Sheet1!B:B', hidden: true },
      { edit: 'setSheetView', sheet: 'Salaries', hidden: true },
    ]),
  )
  const output = accepted(book.exportOds()),
    text = part(output.bytes, 'content.xml'),
    again = open(output.bytes)
  expect(output.notes).toContain(kept)
  expect(again.notes).toContain(kept)
  expect(text.match(/table:visibility="collapse"/g)).toHaveLength(3)
  expect(text).toContain('table:display="false"')
  const fitted =
    /<style:style style:name="(RO\d+)" style:family="table-row"><style:table-row-properties style:row-height="[\d.]+pt" style:use-optimal-row-height="true"\/>/.exec(
      text,
    )?.[1]
  expect(
    [...text.matchAll(/<table:table-row [^>]*collapse[^>]*>/g)].map(([tag]) => attribute(tag, 'table:style-name')),
  ).toEqual([fitted, fitted])
  expect(fitted).toBeDefined()
  const master = /<style:master-page style:name="([^"]*)" style:page-layout-name="([^"]*)"\/>/.exec(
      part(output.bytes, 'styles.xml'),
    ),
    look = /<table:table table:name="Salaries" table:style-name="([^"]*)">/.exec(text)?.[1]
  expect(part(output.bytes, 'styles.xml')).toContain(`<style:page-layout style:name="${master?.[2]}"/>`)
  expect(text).toContain(
    `<style:style style:name="${look}" style:family="table" style:master-page-name="${master?.[1]}"><style:table-properties table:display="false"/></style:style>`,
  )
  expect(layout(again)).toMatchObject({ hiddenRows: [2, 8, 9], hiddenColumns: [[2, 2]] })
  expect(states(again)).toEqual([
    ['Sheet1', undefined],
    ['Salaries', 'hidden'],
  ])
  expect(values(again, 'Sheet1!A1:C3')).toEqual([
    [1, 2, 3],
    [4, 5, 6],
    [7, 8, 12],
  ])
  expect(values(again, 'Salaries!A1')).toEqual([[5000]])
  accepted(again.edit([{ edit: 'setHidden', rows: 'Sheet1!2:2', hidden: false }]))
  expect(layout(again).hiddenRows).toEqual([8, 9])
  book.dispose()
  again.dispose()
})
it('F02 S08 opens rows that another program filtered or folded and a file that hides every sheet [cap:SH-79]', () => {
  const line = (value: number, more = '') => `<table:table-row${more}>${number(value)}</table:table-row>`,
    book = open(
      odsInput({
        automatic:
          '<style:style style:name="Gone" style:family="table"><style:table-properties table:display="false"/></style:style>',
        tables: `<table:table table:name="Plan" table:style-name="Gone"><table:table-column/><table:table-column-group table:display="false"><table:table-column table:number-columns-repeated="2"/></table:table-column-group>${line(1)}${line(2, ' table:visibility="filter"')}<table:table-row-group table:display="false">${line(3)}${line(4)}</table:table-row-group>${line(5)}<table:table-row table:visibility="collapse" table:number-rows-repeated="1048571"><table:table-cell/></table:table-row></table:table>`,
      }),
    )
  expect(layout(book)).toMatchObject({ hiddenRows: [2, 3, 4], hiddenColumns: [[2, 3]] })
  expect(book.notes).toContain('More than 100,000 hidden rows in a row are shown.')
  expect(book.notes).toContain(kept)
  expect(states(book)).toEqual([['Plan', undefined]])
  expect(values(book, 'Plan!A1:A5')).toEqual([[1], [2], [3], [4], [5]])
  book.dispose()
})
