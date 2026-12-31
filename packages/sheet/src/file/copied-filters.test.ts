import { expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet } from '../changing/on-the-rich-workbook.ts'
import { faultsIn, madeFile, opened, related, reopened, typed, written } from './made-file.ts'

const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
  newer =
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"',
  filter = (ref: string): string =>
    `<autoFilter ref="${ref}" xr:uid="{F10770DE-874D-4639-BA35-6E90B9C2F544}"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>`,
  rows =
    '<row r="1"><c r="A1" t="str"><v>One</v></c><c r="B1" t="str"><v>Two</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row>'
const withTable = {
  types: typed('xl/tables/table1.xml', 'table'),
  parts: {
    'xl/tables/table1.xml': `<table ${main} ${newer} id="1" name="Sums" displayName="Sums" ref="A1:B2">${filter('A1:B2')}<tableColumns count="2"><tableColumn id="1" name="One"/><tableColumn id="2" name="Two"/></tableColumns></table>`,
  },
}
const cases = [
  [
    'a table',
    {
      after: '<tableParts count="1"><tablePart r:id="t1"/></tableParts>',
      relations: related('t1', 'table', '../tables/table1.xml'),
    },
  ],
  ['a sheet', { after: filter('A1:B2') }],
] as const

it.each(cases)(
  'S13 F04 saves a file that Excel can open after a copy of %s with a filter from a newer Excel',
  (what, sheet) => {
    const file = openSheet(
      calculated(
        opened(
          madeFile({
            sheets: [{ name: 'S', open: `<worksheet ${main} ${newer}>`, rows, ...sheet }],
            ...(what === 'a table' ? withTable : {}),
          }),
        ),
      ),
    )
    expect(faultsIn(written(file.reader).bytes)).toEqual([])
    done(file.request([{ edit: 'copySheet', sheet: 'S', name: 'T' }], contextOf(), atNine))
    expect(faultsIn(written(file.reader).bytes)).toEqual([])
    const [first, second] = reopened(file.reader).sheets.map(({ parts }) =>
      [parts.filter, ...parts.tables.map((t) => t.filter)].map((f) => f?.columns.length ?? 0),
    )
    expect(first?.some((n) => n === 1)).toBe(true)
    expect(second).toEqual(first)
  },
)
