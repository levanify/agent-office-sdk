import { Schema } from 'effect'
import { ArtifactId, isRefusal, type RawEdit } from '@office/core'
import { textOfBytes, unpackFiles } from '@office/ooxml'
import { describe, expect, it } from 'vitest'
import { related, typed, type FileText } from '../file/made-file.ts'
import { leaveAsOffice } from '../file/office-file.ts'
import { openSnapshot } from '../file/snapshot.ts'
import { shownValue } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { copyOf, snapshotFor } from '../read/for-role.ts'
import { atNine, contextOf, done, fromFile, type OpenSheet } from './on-the-rich-workbook.ts'

const folder = 'C:\\Users\\SECRET\\Deals\\',
  where = `${folder}[Book.xlsx]Sheet1`,
  textCell = (at: string, formula: string, value: string): string =>
    `<c r="${at}" t="str"><f>${formula.replaceAll('&', '&amp;').replaceAll('"', '&quot;')}</f><v>${value}</v></c>`
const rowOf = (...cells: readonly string[]): FileText => ({ sheets: [{ rows: `<row r="1">${cells.join('')}</row>` }] })
const everyTextIn = (bytes: Uint8Array): string =>
  bytes[0] === 0x50 && bytes[1] === 0x4b
    ? [...unpackFiles(bytes)].map(([, its]) => everyTextIn(its)).join('\n')
    : textOfBytes(bytes)
const valueAt = (book: WorkbookReader, column: number): unknown => {
  const sheet = book.sheets[0],
    row = sheet?.rows.keyAt(1),
    key = sheet?.columns.keyAt(column)
  return row === undefined || key === undefined ? undefined : shownValue(sheet?.cell(row, key))
}
function leaks({ reader }: OpenSheet): readonly string[] {
  const office = (copy: 'clean' | 'numbers'): string => {
    const left = leaveAsOffice(reader, copy, '2026-12-19T00:00:00Z')
    return isRefusal(left) ? left.message : everyTextIn(left.bytes)
  }
  const all = {
    snapshot: everyTextIn(snapshotFor(reader, 'viewer')),
    clean: office('clean'),
    numbers: office('numbers'),
    copy: everyTextIn(copyOf(reader, { role: 'viewer', from: Schema.decodeUnknownSync(ArtifactId)('a_copy') })),
    reopened: everyTextIn(openAgain(reader)),
  }
  return Object.entries(all).flatMap(([name, text]) => (/SECRET/.test(text) ? [name] : []))
}
const openAgain = (reader: WorkbookReader): Uint8Array =>
  snapshotFor(openSnapshot(snapshotFor(reader, 'editor')), 'viewer')

describe('what the results of formulas tell of the computer', () => {
  it.each<readonly [string, FileText]>([
    ['the place of the file', rowOf(textCell('A1', 'CELL("filename",A1)', where))],
    ['the place of the file without a cell', rowOf(textCell('A1', 'CELL("filename")', where))],
    [
      'a place asked for in another cell',
      rowOf('<c r="A1" t="inlineStr"><is><t>filename</t></is></c>', textCell('B1', 'CELL(A1,A1)', where)),
    ],
    [
      'a part of the path',
      rowOf(textCell('A1', 'CELL("filename",A1)', where), textCell('B1', 'LEFT(A1,FIND("[",A1)-1)', folder)),
    ],
    [
      'a part of the path that only Excel can take',
      rowOf(textCell('A1', 'CELL("filename",A1)', where), textCell('B1', 'FILTERXML(A1,"//a")', 'SECRET')),
    ],
    [
      'a folder in one formula that only Excel can work out',
      rowOf(textCell('A1', 'FILTERXML(CELL("filename",A1),"//a")', 'SECRET')),
    ],
    ['the folder of the program', rowOf(textCell('A1', 'INFO("directory")', folder))],
    [
      'the formula of a cell that reads another file',
      rowOf(textCell('A1', 'FORMULATEXT(B1)', `=&apos;${folder}[Other.xlsx]S&apos;!A1`), '<c r="B1"><v>1</v></c>'),
    ],
    [
      'a name that asks for the place',
      {
        ...rowOf(textCell('A1', 'Place', where), textCell('B1', 'Old', where)),
        workbook: {
          after:
            '<definedNames><definedName name="Old" hidden="1">GET.DOCUMENT(1)</definedName><definedName name="Place">CELL("filename",Sheet1!$A$1)</definedName></definedNames>',
        },
      },
    ],
  ])('P11 P08 keeps %s out of everything that others get', (_what, text) => {
    expect(leaks(fromFile(text))).toEqual([])
  })
  it('P08 C01 gives the title of this file and the name of the sheet, and follows both', () => {
    const name = 'MID(CELL("filename",A1),FIND("]",CELL("filename",A1))+1,31)',
      file = fromFile(
        rowOf(
          textCell('A1', 'CELL("filename",A1)', where),
          textCell('B1', name, 'Sheet1'),
          textCell('C1', 'CELL("address",A1)', '$A$1'),
        ),
      )
    expect([1, 2, 3].map((c) => valueAt(file.reader, c))).toEqual([
      `[${file.reader.title}.xlsx]Sheet1`,
      'Sheet1',
      '$A$1',
    ])
    const does = (edit: RawEdit): void => {
      done(file.request([edit], contextOf(), atNine))
    }
    does({ edit: 'rename', title: 'Plan' })
    does({ edit: 'renameSheet', sheet: 'Sheet1', name: 'Costs' })
    expect([1, 2].map((c) => valueAt(file.reader, c))).toEqual(['[Plan.xlsx]Costs', 'Costs'])
  })
  it('P08 does not take the other results of a file for wrong because the place is another one', () => {
    const other = textCell('C1', 'FILTERXML("<a>7</a>","//a")', '7'),
      stateOf = (file: OpenSheet): unknown => {
        const [sheet] = file.reader.sheets,
          row = sheet?.rows.keyAt(1),
          column = sheet?.columns.keyAt(3)
        return row === undefined || column === undefined ? undefined : sheet?.cell(row, column)?.result?.state
      }
    expect(
      stateOf(fromFile(rowOf(textCell('A1', 'CELL("filename",A1)', where), textCell('B1', 'LEN(A1)', '40'), other))),
    ).toBe(stateOf(fromFile(rowOf(other))))
  })
  it.each(['CELL("filename",A1)', 'INFO("directory")'])(
    'P11 P08 keeps the path out of the numbers that a chart remembers (%s)',
    (formula) => {
      const anchor =
        '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
      const chart = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>${where}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:f>Sheet1!$B$1</c:f><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
      const drawing = `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${anchor}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="c"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
      const file = fromFile({
        sheets: [
          {
            rows: `<row r="1">${textCell('A1', formula, where)}<c r="B1"><v>1</v></c></row>`,
            after: '<drawing r:id="d"/>',
            relations: related('d', 'drawing', '../drawings/drawing1.xml'),
          },
        ],
        types: `${typed('xl/drawings/drawing1.xml', 'drawing')}${typed('xl/charts/chart1.xml', 'chart')}`,
        parts: {
          'xl/drawings/drawing1.xml': drawing,
          'xl/drawings/_rels/drawing1.xml.rels': related('c', 'chart', '../charts/chart1.xml'),
          'xl/charts/chart1.xml': chart,
        },
      })
      expect(file.reader.sheets[0]?.parts.drawings.map((d) => [d.kind, d.chart?.includes('barChart')])).toEqual([
        ['chart', true],
      ])
      expect(leaks(file)).toEqual([])
    },
  )
})
