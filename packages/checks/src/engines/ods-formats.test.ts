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
type Book = ReturnType<typeof workbooks.create>
const cells = (book: Book, at: string) => accepted(accepted(book.range(at)).read()).cells
const shown = (book: Book, at: string) => cells(book, at).map((row) => row.map((cell) => cell.shown ?? cell.value))
const open = (bytes: Uint8Array) => accepted(workbooks.importOffice(bytes, 'Plan.ods', host))
const content = (bytes: Uint8Array) => textOfBytes(unpackFiles(bytes).get('content.xml') ?? new Uint8Array())

const looks: readonly (readonly [code: string, value: number | string, shown: string])[] = [
  ['0.0%', 0.1234, '12.3%'],
  ['#,##0.00', 8182539.17, '8,182,539.17'],
  ['"$"#,##0_);[Red]\\("$"#,##0\\)', -1250, '($1,250)'],
  ['_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)', 1250.5, '$1,250.50'],
  ['#,##0,"K"', 12500, '13K'],
  ['0.00E+00', 12345, '1.23E+04'],
  ['# ?/?', 1.5, '1 1/2'],
  ['000-0000', 5551234, '555-1234'],
  ['dd/mm/yyyy', 45351, '29/02/2024'],
  ['mmm d, yyyy;@', 45351, 'Feb 29, 2024'],
  ['dddd, d mmmm yy', 45351, 'Thursday, 29 February 24'],
  ['d mmm yyyy h:mm AM/PM', 45351.75, '29 Feb 2024 6:00 PM'],
  ['h:mm:ss', 0.5, '12:00:00'],
  ['[h]:mm', 1.25, '30:00'],
  ['[>999999]0.0,,"M";[>999]0.0,"K";0', 2500, '2.5K'],
  ['0" units";-0" units";"none"', 0, 'none'],
  ['0;-0;0;"Note: "@', 'late', 'late'],
]
it('F01 S02 keeps the number format of every cell through ODS, with its sections, dates and colours [cap:SH-79]', () => {
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: looks.map(([, value]) => [value]) },
      ...looks.map(([numberFormat], i) => ({ edit: 'setStyle' as const, range: `Sheet1!A${i + 1}`, numberFormat })),
    ]),
  )
  const at = `Sheet1!A1:A${looks.length}`,
    expected = looks.map((look) => [look[2]])
  const trimmed = (rows: readonly (readonly unknown[])[]) => rows.map((row) => row.map((text) => String(text).trim()))
  expect(trimmed(shown(book, at))).toEqual(expected)
  const output = accepted(book.exportOds()),
    text = content(output.bytes)
  expect(output.notes?.join(' ')).not.toContain('number format')
  expect(text).toMatch(/<number:percentage-style [^>]*><number:number [^>]*number:decimal-places="1"/)
  expect(text).toContain('fo:color="#FF0000"')
  expect(text).toContain('style:condition="value()&gt;=0"')
  expect(text).toMatch(/office:value-type="date" office:date-value="2024-02-29"><text:p>29\/02\/2024<\/text:p>/)
  expect(text).toContain('number:truncate-on-overflow="false"')
  expect(text).toMatch(/<number:text-style [^>]*><number:text>Note: <\/number:text><number:text-content\/>/)
  const again = open(output.bytes)
  expect(trimmed(shown(again, at))).toEqual(expected)
  expect(cells(again, at).map((row) => row[0]?.value)).toEqual(looks.map((look) => look[1]))
  expect(content(accepted(again.exportOds()).bytes)).toBe(text)
  book.dispose()
  again.dispose()
})
it('F02 S02 reads formats that another program gave a column, a row or a parent style, and times of day [cap:SH-79]', () => {
  const cell = (kind: string, value: string, style = '') =>
      `<table:table-cell${style === '' ? '' : ` table:style-name="${style}"`} office:value-type="${kind}" office:${kind === 'date' ? 'date-value' : kind === 'time' ? 'time-value' : 'value'}="${value}"/>`,
    book = open(
      odsInput({
        shared:
          '<number:currency-style style:name="N9"><number:currency-symbol number:language="de" number:country="DE">€</number:currency-symbol><number:text> </number:text><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style><style:style style:name="Money" style:family="table-cell" style:data-style-name="N9"/>',
        automatic:
          '<number:percentage-style style:name="N1"><number:number number:decimal-places="1" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style><number:date-style style:name="N2"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>.</number:text><number:year/></number:date-style><number:time-style style:name="N3"><number:hours/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style><style:style style:name="Share" style:family="table-cell" style:data-style-name="N1"/><style:style style:name="Day" style:family="table-cell" style:data-style-name="N2"/><style:style style:name="Clock" style:family="table-cell" style:data-style-name="N3"/><style:style style:name="Mine" style:family="table-cell" style:parent-style-name="Money"/>',
        tables: `<table:table table:name="Plan"><table:table-column table:default-cell-style-name="Share"/><table:table-column table:number-columns-repeated="2" table:default-cell-style-name="Mine"/><table:table-row>${cell('float', '0.256')}${cell('currency', '1234.5')}${cell('date', '2024-02-29', 'Day')}</table:table-row><table:table-row table:default-cell-style-name="Clock">${cell('time', 'PT13H05M00S')}${cell('time', 'PT36H15M30.5S')}${cell('time', '-PT1H30M', 'Mine')}</table:table-row></table:table>`,
      }),
    )
  expect(shown(book, 'Plan!A1:C1')).toEqual([['25.6%', '€ 1,234.50', '29.02.24']])
  expect(cells(book, 'Plan!A2:C2').map((row) => row.map((one) => one.value))).toEqual([
    [expect.closeTo(785 / 1440, 12), expect.closeTo(1 + (12 * 3600 + 930.5) / 86_400, 12), -0.0625],
  ])
  expect(shown(book, 'Plan!A2')).toEqual([['13:05']])
  const broken = odsInput({
    tables: `<table:table table:name="Plan"><table:table-row>${cell('time', '13:05')}</table:table-row></table:table>`,
  })
  expect(workbooks.importOffice(broken, 'Broken.ods', host)).toMatchObject({ refused: 'invalid' })
  book.dispose()
})
it('F06 says when a number format has no form in the other file and keeps the value [cap:SH-79]', () => {
  const made = open(
    odsInput({
      automatic:
        '<number:date-style style:name="N1"><number:quarter/></number:date-style><style:style style:name="Quarter" style:family="table-cell" style:data-style-name="N1"/>',
      tables:
        '<table:table table:name="Plan"><table:table-row><table:table-cell table:style-name="Quarter" office:value-type="date" office:date-value="2024-02-29"/></table:table-row></table:table>',
    }),
  )
  expect(made.notes.join(' ')).toContain('Some number formats')
  expect(shown(made, 'Plan!A1')).toEqual([['2024-02-29']])
  const book = workbooks.create('Plan', host)
  accepted(
    book.edit([
      { edit: 'setCells', at: 'Sheet1!A1', values: [[45351, 0.5]] },
      { edit: 'setStyle', range: 'Sheet1!A1', numberFormat: 'bbbb' },
    ]),
  )
  const output = accepted(book.exportOds())
  expect(output.notes?.join(' ')).toContain('Some number formats')
  expect(cells(open(output.bytes), 'Sheet1!A1:B1').map((row) => row.map((one) => one.value))).toEqual([[45351, 0.5]])
  made.dispose()
  book.dispose()
})
