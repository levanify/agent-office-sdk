import { describe, expect, it } from 'vitest'
import { atNine, calculated, contextOf, done, openSheet, type OpenSheet } from '../changing/on-the-rich-workbook.ts'
import { faultsIn, madeFile, opened, related, reopened, rewritten, written } from './made-file.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  declared = ` xmlns:r="${office}"`
const declaredWhereUsed = (text: string): string =>
  /<(workbook|worksheet) /.test(text) ? text.replace(declared, '').replace(/ (r:id=)/g, `${declared} $1`) : text
const loaded = (): OpenSheet =>
  openSheet(
    calculated(
      opened(
        rewritten(
          madeFile({
            sheets: [
              {
                name: 'S',
                rows: '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row>',
                after: '<hyperlinks><hyperlink ref="A1" r:id="rId9"/></hyperlinks>',
                relations: related('rId9', 'hyperlink', 'https://example.com/').replace(
                  '/>',
                  ' TargetMode="External"/>',
                ),
              },
              { name: 'T', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
            ],
          }),
          declaredWhereUsed,
        ),
      ),
    ),
  )
const edits = [
  ['a new sheet', [{ edit: 'addSheet', name: 'New' }]],
  ['a link that moved', [{ edit: 'insertRows', before: 'S!1', count: 1 }]],
  ['a table', [{ edit: 'setTable', range: 'S!A1:B2', name: 'Sums' }]],
  ['a chart', [{ edit: 'addChart', on: 'S!D1', kind: 'column', data: { range: 'S!A1:B2' } }]],
] as const

describe('files that declare a prefix on each element that uses it', () => {
  for (const [says, asked] of edits)
    it(`F04 stay valid with ${says}`, () => {
      const file = loaded()
      done(file.request([...asked], contextOf(), atNine))
      const { bytes } = written(file.reader)
      expect(faultsIn(bytes)).toEqual([])
      expect(reopened(file.reader).sheets.map((s) => s.name)).toEqual(file.reader.sheets.map((s) => s.name))
    })
})
