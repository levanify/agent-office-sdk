import { Result, Schema } from 'effect'
import { describe, expect, it } from 'vitest'
import { passesErrorsOn } from '../calculator/error-flow.ts'
import type { Workbook } from '../model/open-workbook.ts'
import { SheetId } from '../model/ids.ts'
import { emptyParts } from '../model/sheet-parts.ts'
import { DrawingId } from '../model/ids.ts'
import { Sheet } from '../model/workbook.ts'
import { FormulaReads } from './formula-reads.ts'
import { writeCsv } from './csv.ts'
import {
  cellAt,
  faultsIn,
  formulaAt,
  madeFile,
  opened,
  partIn,
  pathsIn,
  put,
  putFormula,
  related,
  reopened,
  typed,
  valueAt,
  written,
} from './made-file.ts'

const numbers = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>',
  missing = { error: '#N/A' }
const empty = (): Workbook => opened(madeFile({ sheets: [{ rows: numbers }, { name: 'Two' }] }))
const current = (value: number) => ({ state: 'calculated', value }) as const,
  old = (lastKnown: number) => ({ state: 'out_of_date', lastKnown }) as const
function withAddIn(): Workbook {
  const book = empty()
  putFormula(book, 'A2', '=PRICEOF("price",A1)', old(50))
  putFormula(book, 'A3', '=A2*2', current(100))
  putFormula(book, 'A4', '=IFERROR(A3,0)', current(100))
  putFormula(book, 'A5', '=A4+1', current(101))
  putFormula(book, 'A6', '=COUNT(A1:A3)', current(3))
  putFormula(book, 'A7', '=IF(B1>5,A2,B1)', current(2))
  putFormula(book, 'A8', '=B1+1', current(3))
  putFormula(book, 'Two!A1', '=SUM(Sheet1!A2:A3)', current(150))
  return book
}

describe('numbers that are not current', () => {
  it('F11 writes a missing number for each of them, and for each total that depends on one', () => {
    const { bytes, notCurrent } = written(withAddIn()),
      book = opened(bytes)
    expect(['A2', 'A3', 'A4', 'A5', 'A6', 'A7', 'Two!A1'].map((a) => valueAt(book, a))).toEqual(
      Array.from({ length: 7 }, () => missing),
    )
    expect(valueAt(book, 'A8')).toBe(3)
    expect(notCurrent.map((n) => n.place)).toEqual([
      'Sheet1!A2',
      'Sheet1!A3',
      'Sheet1!A4',
      'Sheet1!A5',
      'Sheet1!A6',
      'Sheet1!A7',
      'Two!A1',
    ])
    expect(partIn(bytes, 'xl/workbook.xml')).not.toContain('fullCalcOnLoad')
    expect(faultsIn(bytes)).toEqual([])
  })
  it('F11 leaves out only the formulas that could hide the missing number', () => {
    const { bytes, notCurrent } = written(withAddIn()),
      book = opened(bytes)
    expect(['A2', 'A3', 'A4', 'A5', 'A6', 'A8'].map((a) => formulaAt(book, a) !== undefined)).toEqual([
      true,
      true,
      false,
      true,
      false,
      true,
    ])
    expect(notCurrent.filter((n) => n.formulaRemoved).map((n) => n.place)).toEqual(['Sheet1!A4', 'Sheet1!A6'])
  })
  it('F11 tells the last number in a note, and leaves the note of somebody else alone', () => {
    const book = withAddIn(),
      [sheet] = book.sheets,
      at = book.find('Sheet1!A3')?.area
    if (sheet === undefined || at === undefined) throw new Error('The sheet is there')
    book.putPart(sheet.id, 'notes', [
      {
        row: at.fromRow,
        column: at.fromColumn,
        text: sheet.parts.view.tabColour === undefined ? book.theme.major : book.theme.minor,
        by: book.theme.major,
      },
    ])
    const { bytes, notCurrent } = written(book),
      again = opened(bytes),
      notes = again.sheets[0]?.parts.notes ?? []
    expect(notes.find((n) => n.row === 2)?.text).toContain('50')
    expect(notes.filter((n) => n.ours === true).map((n) => n.row)).toEqual([2, 4, 5, 6, 7])
    expect(notes.find((n) => n.row === 3)?.text).toBe(book.theme.major)
    expect(notCurrent.find((n) => n.place === 'Sheet1!A3')?.noted).toBe(false)
  })
  it('F11 keeps every formula and asks Excel to calculate when Excel can', () => {
    const book = empty()
    putFormula(book, 'A2', '=A1*2', old(9))
    putFormula(book, 'A3', '=IFERROR(A2,0)', current(9))
    const { bytes } = written(book),
      again = opened(bytes)
    expect(['A2', 'A3'].map((a) => [formulaAt(again, a), valueAt(again, a)])).toEqual([
      ['A1*2', missing],
      ['IFERROR(A2,0)', missing],
    ])
    expect(partIn(bytes, 'xl/workbook.xml')).toContain('fullCalcOnLoad="1"')
  })
  it('F11 keeps every formula in a copy that somebody refreshes', () => {
    expect(formulaAt(reopened(withAddIn(), 'refresh'), 'A4')).toBe('IFERROR(A3,0)')
  })
  it('F11 marks the last number in a copy without formulas and in a CSV', () => {
    const book = withAddIn(),
      copy = reopened(book, 'numbers')
    put(book, 'C1', { typed: '=1+1' })
    putFormula(book, 'B2', '=B1', { state: 'missing' })
    expect([valueAt(copy, 'A2'), valueAt(copy, 'A8'), formulaAt(copy, 'A8')]).toEqual([
      '50 (out of date)',
      3,
      undefined,
    ])
    const [sheet] = book.sheets
    expect(sheet === undefined ? '' : Result.getOrThrow(writeCsv(book, sheet.id)).split('\r\n').slice(0, 2)).toEqual([
      "1,2,'=1+1",
      '50 (out of date),#N/A,',
    ])
  })
  it('F11 knows the same formulas as the calculator that pass a missing number on', () => {
    const book = empty(),
      formulas = [
        '=A1+1',
        '=SUM(A1:B2)',
        '=IFERROR(A1,0)',
        '=COUNT(A1:A9)',
        '=IF(A1,1,2)',
        '=VLOOKUP(1,A1:B2,2,FALSE)',
        '=SUMIF(A1:A3,">1")',
        '=ROUND(A1,2)',
        '=ISERROR(A1)',
        '=MAX(A1,B1)',
        '=INDEX(A1:B2,1,1)',
        '=AGGREGATE(9,6,A1:A3)',
        '=A1&"x"',
        '=NPV(0.1,A1:A3)',
      ]
    const [sheet] = book.sheets,
      reads = new FormulaReads(book)
    if (sheet === undefined) throw new Error('The sheet is there')
    for (const text of formulas) {
      putFormula(book, 'D1', text, current(1))
      const formula = cellAt(book, 'D1')?.formula
      if (formula === undefined) throw new Error('The formula was put there')
      expect([text, reads.of(formula, sheet).swallows]).toEqual([text, !passesErrorsOn(formula, book, sheet.id)])
    }
  })
})

describe('a clean copy', () => {
  const chart =
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:layout/><c:pieChart><c:varyColors val="1"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$A$1:$B$1</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>8</c:v></c:pt><c:pt idx="1"><c:v>9</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:pieChart></c:plotArea></c:chart><c:externalData r:id="rId9"/></c:chartSpace>'
  const anchor =
    '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
  const drawing = `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor>${anchor}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`
  const secret = 'Secret',
    file = madeFile({
      sheets: [
        { rows: numbers, after: '<drawing r:id="d"/>', relations: related('d', 'drawing', '../drawings/drawing1.xml') },
      ],
      workbook: {
        after: '<definedNames><definedName name="Unused" hidden="1">Sheet1!$A$1</definedName></definedNames>',
        relations:
          '<Relationship Id="x" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>',
      },
      roots: related('core', 'coreProperties', 'docProps/core.xml'),
      types:
        typed('xl/drawings/drawing1.xml', 'drawing') +
        typed('xl/charts/chart1.xml', 'chart') +
        typed('docProps/core.xml', 'coreProperties'),
      parts: {
        'xl/drawings/drawing1.xml': drawing,
        'xl/drawings/_rels/drawing1.xml.rels': related('rId1', 'chart', '../charts/chart1.xml'),
        'xl/charts/chart1.xml': chart,
        'xl/charts/_rels/chart1.xml.rels':
          '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/book.bin"/>',
        'xl/embeddings/book.bin': secret,
        'customXml/item1.xml': `<a>${secret}</a>`,
        'docProps/core.xml': `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>${secret}</dc:creator></cp:coreProperties>`,
      },
    })
  it('F11 holds only what may be in it', () => {
    const { bytes } = written(opened(file), 'clean'),
      paths = pathsIn(bytes)
    expect(paths.some((p) => /embeddings|customXml/.test(p))).toBe(false)
    expect(paths.some((p) => partIn(bytes, p).includes(secret))).toBe(false)
    expect(opened(bytes).names).toEqual([])
    expect(paths.filter((p) => p.startsWith('xl/charts/chart'))).toHaveLength(1)
    expect(faultsIn(bytes)).toEqual([])
  })
  it('F11 gives a chart the numbers that leave with the copy', () => {
    const chartIn = (bytes: Uint8Array): string =>
        partIn(bytes, pathsIn(bytes).find((p) => p.startsWith('xl/charts/chart')) ?? ''),
      book = opened(file)
    expect(chartIn(written(book, 'clean').bytes)).toContain('<c:v>1</c:v>')
    put(book, 'A1', { typed: 77 })
    expect(chartIn(written(book).bytes)).toContain('<c:v>77</c:v>')
    expect(chartIn(written(book).bytes)).not.toContain('<c:v>8</c:v>')
  })
  it('F05 keeps all of it in the full copy', () => {
    const book = opened(file)
    put(book, 'C1', { typed: 1 })
    const { bytes } = written(book)
    expect(partIn(bytes, 'xl/charts/chart1.xml')).toBe(partIn(file, 'xl/charts/chart1.xml'))
    expect([...pathsIn(bytes)].sort()).toEqual([...pathsIn(file)].sort())
    expect(faultsIn(bytes, file)).toEqual([])
  })
  it('S09 copies a chart with its sheet, and takes it along when its sheet is deleted', () => {
    const book = opened(file),
      [sheet] = book.sheets,
      drawn = sheet?.parts.drawings[0]
    if (sheet === undefined || drawn === undefined) throw new Error('The file has a chart')
    expect(drawn).toMatchObject({ kind: 'chart', name: 'Chart 1', part: 'xl/charts/chart1.xml' })
    const copy = new Sheet(Schema.decodeUnknownSync(SheetId)('w_copy'), 'Copy', {
      ...emptyParts(),
      drawings: [{ ...drawn, id: Schema.decodeUnknownSync(DrawingId)('g_copy') }],
    })
    book.putSheets([sheet, copy])
    const both = written(book).bytes
    expect(pathsIn(both).filter((p) => /charts\/chart/.test(p))).toEqual([
      'xl/charts/chart1.xml',
      'xl/charts/chart2.xml',
    ])
    expect(opened(both).sheets.map((s) => s.parts.drawings.length)).toEqual([1, 1])
    expect(faultsIn(both, file)).toEqual([])
    book.putSheets([copy])
    copy.putPart('drawings', [])
    const none = written(book).bytes
    expect(pathsIn(none).filter((p) => /chart|drawing|embed/.test(p))).toEqual([])
    expect(faultsIn(none)).toEqual([])
  })
})
