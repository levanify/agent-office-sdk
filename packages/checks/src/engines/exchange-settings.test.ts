import { isRefusal, type Refusal } from '@office/core'
import { shelfContext } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { workbooks } from '@office/sheet'
import { expect, it } from 'vitest'
import { changedPackage, partOf } from './changed-package.ts'
import { double, legacyFile, legacyStream, number, record, words } from './legacy-stream.ts'
import { streamsIn } from './old-workbook.ts'

function accepted<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}
const host = { context: shelfContext }
const open = (bytes: Uint8Array, name: string) => accepted(workbooks.importOffice(bytes, name, host))
type Book = ReturnType<typeof open>
const read = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.error ?? cell.value))
const formulas = (book: Book, at: string) =>
  accepted(accepted(book.range(at)).read()).cells.map((row) => row.map((cell) => cell.formula))
function circle(): Book {
  const book = workbooks.create('Loan', host)
  accepted(
    book.edit([
      { edit: 'setCalculation', loops: true, loopCount: 40, loopChange: 0.0001, inExcel: 'manual' },
      { edit: 'setCells', at: 'Sheet1!A1', values: [[100, '=A1+C1', '=B1*0.1']] },
    ]),
  )
  return book
}
const settings = (book: Book) => {
  const xml = OfficePackage.open(accepted(book.exportOffice()).bytes).text('xl/workbook.xml') ?? '',
    tag = /<calcPr\b[^>]*>/.exec(xml)?.[0] ?? ''
  return ['calcMode', 'iterate', 'iterateCount', 'iterateDelta', 'fullPrecision'].map(
    (name) => new RegExp(` ${name}="([^"]+)"`).exec(tag)?.[1],
  )
}
const records = (bytes: Uint8Array) => {
  const stream = Buffer.from(streamsIn(bytes)?.get('Workbook') ?? []),
    found: { readonly kind: number; readonly body: Buffer }[] = []
  for (let at = 0; at + 4 <= stream.length;) {
    const end = at + 4 + stream.readUInt16LE(at + 2)
    found.push({ kind: stream.readUInt16LE(at), body: stream.subarray(at + 4, end) })
    at = end
  }
  return found
}
const contentOf = (bytes: Uint8Array): string => partOf(bytes, 'content.xml')
const rate = (book: Book) => Number(read(book, 'Sheet1!C1')[0]?.[0])

it('F01 N10 keeps a circular model working through XLS, with its limits and calculation mode [cap:SH-45][cap:SH-75]', () => {
  const book = circle()
  expect(rate(book)).toBeCloseTo(11.111, 3)
  const file = accepted(book.exportXls()).bytes,
    all = records(file)
  expect(all.filter((r) => r.kind === 0x11).map((r) => r.body.readUInt16LE(0))).toEqual([1])
  expect(all.filter((r) => r.kind === 0x0c).map((r) => r.body.readUInt16LE(0))).toEqual([40])
  expect(all.filter((r) => r.kind === 0x10).map((r) => r.body.readDoubleLE(0))).toEqual([0.0001])
  expect(all.filter((r) => r.kind === 0x0d).map((r) => r.body.readUInt16LE(0))).toEqual([0])
  const copy = open(file, 'Loan.xls')
  expect(settings(copy)).toEqual(['manual', '1', '40', '0.0001', undefined])
  accepted(accepted(copy.range('Sheet1!A1')).set([[200]]))
  expect(rate(copy)).toBeCloseTo(22.222, 3)
  expect(formulas(copy, 'Sheet1!B1:C1')).toEqual([['=A1+C1', '=B1*0.1']])
  book.dispose()
  copy.dispose()
})
it('F02 N10 reads calculation limits and precision that another program stored in XLS [cap:SH-45][cap:SH-74]', () => {
  const stream = legacyStream(
    [
      {
        name: 'Plan',
        records: [
          record(0x0d, words(0xffff)),
          record(0x0c, words(7)),
          record(0x11, words(1)),
          record(0x10, double(0.25)),
          number(0, 0, 3),
        ],
      },
      { name: 'Next', records: [number(0, 0, 4)] },
    ],
    [record(0x0e, words(0))],
  )
  const book = open(legacyFile(stream), 'Plan.xls')
  expect(settings(book)).toEqual(['autoNoTable', '1', '7', '0.25', '0'])
  const again = open(accepted(book.exportXls()).bytes, 'Plan.xls')
  expect(settings(again)).toEqual(['autoNoTable', '1', '7', '0.25', '0'])
  book.dispose()
  again.dispose()
})
it('F01 N10 keeps a circular model working through ODS, with its limits [cap:SH-45][cap:SH-79]', () => {
  const book = circle(),
    file = accepted(book.exportOds()).bytes
  expect(contentOf(file)).toMatch(
    /<office:spreadsheet><table:calculation-settings table:use-regular-expressions="false"><table:iteration table:status="enable" table:steps="40" table:maximum-difference="0.0001"\/><\/table:calculation-settings><table:table /,
  )
  const copy = open(file, 'Loan.ods')
  expect(settings(copy)).toEqual([undefined, '1', '40', '0.0001', undefined])
  accepted(accepted(copy.range('Sheet1!A1')).set([[200]]))
  expect(rate(copy)).toBeCloseTo(22.222, 3)
  book.dispose()
  copy.dispose()
})
it('F02 N10 reads the calculation settings that another program stored in ODS and refuses broken ones [cap:SH-45][cap:SH-79]', () => {
  const source = workbooks.create('Plan', host)
  accepted(source.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[3]] }]))
  const withSettings = (xml: string) =>
    changedPackage(accepted(source.exportOds()).bytes, {
      'content.xml': (text) => text.replace('<office:spreadsheet>', '<office:spreadsheet>' + xml),
    })
  const book = open(
    withSettings(
      '<table:calculation-settings table:precision-as-shown="true" table:case-sensitive="false"><table:iteration table:status="enable" table:steps="9"/></table:calculation-settings>',
    ),
    'Plan.ods',
  )
  expect(settings(book)).toEqual([undefined, '1', '9', undefined, '0'])
  expect(contentOf(accepted(book.exportOds()).bytes)).toContain('table:precision-as-shown="true"')
  const broken =
    '<table:calculation-settings><table:iteration table:status="enable" table:steps="-4"/></table:calculation-settings>'
  expect(workbooks.importOffice(withSettings(broken), 'Plan.ods', host)).toMatchObject({ refused: 'invalid' })
  source.dispose()
  book.dispose()
})
it('F01 reads the same formulas back after repeated XLS exchange [cap:SH-74][cap:SH-75]', () => {
  const book = workbooks.create('Terms', host),
    terms = ['=A1+B1', '=(A1+B1)*2', '=A1-(B1-1)', '=-2^2', '=2^(3^2)', '=(A1+B1)%', '=IF(A1/12>1,A1&"x"&B1,-(A1+1))']
  accepted(book.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[36, 2, ...terms]] }]))
  const before = read(book, 'Sheet1!C1:I1')
  let copy = open(accepted(book.exportXls()).bytes, 'Terms.xls')
  expect(formulas(copy, 'Sheet1!C1:I1')).toEqual([terms])
  const next = open(accepted(copy.exportXls()).bytes, 'Terms.xls')
  copy.dispose()
  copy = next
  expect(formulas(copy, 'Sheet1!C1:I1')).toEqual([terms])
  accepted(copy.recalculate())
  expect(read(copy, 'Sheet1!C1:I1')).toEqual(before)
  book.dispose()
  copy.dispose()
})
it('F01 writes the code of every currency and accounting format, so that a region cannot replace it [cap:SH-73][cap:SH-75]', () => {
  const codes: readonly (readonly [number, string])[] = [
      [5, '"$"#,##0_);\\("$"#,##0\\)'],
      [8, '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)'],
      [43, '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'],
      [44, '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)'],
    ],
    book = workbooks.create('Prices', host)
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: codes.map(() => [12.5]) },
      ...codes.map(([, format], i) => ({ edit: 'setStyle' as const, range: `Sheet1!A${i + 1}`, numberFormat: format })),
    ]),
  )
  const old = records(accepted(book.exportXls()).bytes)
    .filter((r) => r.kind === 0x41e)
    .map(({ body }) => [body.readUInt16LE(0), body.toString('utf16le', 5)])
  expect(old).toEqual(expect.arrayContaining(codes.map((c) => [...c])))
  const styles = OfficePackage.open(accepted(book.exportOffice()).bytes).text('xl/styles.xml') ?? ''
  for (const [id] of codes) expect(styles).toMatch(new RegExp(`<numFmt numFmtId="${id}" formatCode="`))
  book.dispose()
})
it('F01 refuses a copy whose sheet name could not be opened again and works after a new name [cap:SH-75][cap:SH-79]', () => {
  const name = 'Forecast of all regions for 2027 and later',
    source = workbooks.create('Plan', host)
  accepted(source.edit([{ edit: 'setCells', at: 'Sheet1!A1', values: [[5]] }]))
  const book = open(
    changedPackage(accepted(source.exportOffice()).bytes, {
      'xl/workbook.xml': (xml) => xml.replace('name="Sheet1"', `name="${name}"`),
    }),
    'Plan.xlsx',
  )
  const copies = () => [
    { left: book.exportXls(), file: 'Plan.xls' },
    { left: book.exportOds(), file: 'Plan.ods' },
  ]
  for (const { left } of copies()) {
    expect(left).toMatchObject({ refused: 'unsupported' })
    expect(isRefusal(left) ? left.message : '').toContain('Rename')
  }
  accepted(book.edit([{ edit: 'renameSheet', sheet: name, name: 'Forecast' }]))
  for (const { left, file } of copies()) {
    const copy = open(accepted(left).bytes, file)
    expect(read(copy, 'Forecast!A1')).toEqual([[5]])
    copy.dispose()
  }
  source.dispose()
  book.dispose()
})
