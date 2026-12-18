import { describe, expect, it } from 'vitest'
import type { Workbook } from '../model/open-workbook.ts'
import { rowKey, columnKey } from '../model/ids.ts'
import type { SheetParts } from '../model/sheet-parts.ts'
import type { Sheet } from '../model/workbook.ts'
import { faultsIn, madeFile, opened, partIn, pathsIn, put, related, reopened, sameFile, typed, valueAt, written } from './made-file.ts'

const first = (book: Workbook): Sheet => { const [sheet] = book.sheets; if (sheet === undefined) throw new Error('A workbook has a sheet'); return sheet }
const partsOf = (book: Workbook): SheetParts => first(book).parts
function pushedDown(book: Workbook): void {
  const { id, rows } = first(book), top = rows.keyAt(1)
  if (top === undefined) throw new Error('A sheet has a first row')
  book.insertRows(id, top, [{ first: rowKey(2_000_001), count: rowKey(2) }])
  book.moved()
}
const heading = (text: string): string => `<row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c><c r="B1" t="inlineStr"><is><t>Net</t></is></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><v>4</v></c></row>`
const x14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'

describe('what belongs to a sheet', () => {
  const after = `<sheetProtection sheet="1" objects="1" password="CC1A" formatCells="0"/><autoFilter ref="A1:B3"><filterColumn colId="1"><filters blank="1"><filter val="2"/></filters></filterColumn></autoFilter><mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells>
<conditionalFormatting sqref="A1:A3 C1"><cfRule type="cellIs" dxfId="0" priority="2" operator="between" stopIfTrue="1"><formula>1</formula><formula>$B$2</formula></cfRule></conditionalFormatting>
<conditionalFormatting sqref="B1:B3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext ${x14} uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>{00000000-0001-0000-0000-000000000001}</x14:id></ext></extLst></cfRule></conditionalFormatting>
<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="No" error="Not this &amp; that" sqref="B2:B3"><formula1>"a,b"</formula1></dataValidation></dataValidations>
<hyperlinks><hyperlink ref="A2" r:id="web" tooltip="tip"/><hyperlink ref="A3" location="'It''s'!A1"/></hyperlinks><printOptions horizontalCentered="1" gridLines="1"/><pageMargins left="0.5" right="0.5" top="1" bottom="1" header="0.3" footer="0.3"/><pageSetup paperSize="8" orientation="landscape" fitToHeight="0"/><headerFooter><oddHeader>&amp;L&amp;"Arial,Bold"Title&amp;R&amp;P / &amp;N</oddHeader></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="2" max="16383" man="1"/></rowBreaks>
<extLst><ext ${x14} uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{00000000-0001-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100" gradient="0"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>B1:B3</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="3" id="{00000000-0001-0000-0000-000000000002}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>
<ext ${x14} uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>'It''s'!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A2</xm:sqref></x14:dataValidation></x14:dataValidations></ext>
<ext ${x14} uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups><x14:sparklineGroup type="column" displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"/><x14:sparklines><x14:sparkline><xm:f>Sheet1!A2:B2</xm:f><xm:sqref>C2</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`
  const before = '<sheetPr transitionEvaluation="1"><tabColor rgb="FF00FF00"/><outlinePr summaryBelow="0"/><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:B3"/><sheetViews><sheetView showGridLines="0" zoomScale="85" zoomScaleNormal="85" workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="B3" sqref="B3"/></sheetView></sheetViews><sheetFormatPr baseColWidth="10" defaultRowHeight="14.5"/><cols><col min="1" max="2" width="20.7109375" customWidth="1"/><col min="3" max="3" width="0" hidden="1" customWidth="1" outlineLevel="2" collapsed="1"/></cols>'
  const styles = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf xfId="0"/></cellXfs><dxfs count="1"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'
  const names = '<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Sheet1!$A$1:$B$3</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Sheet1!$A$1:$B$3</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">Sheet1!$A:$A,Sheet1!$1:$2</definedName><definedName name="Rate">0.1</definedName><definedName name="Local" localSheetId="1" comment="why">\'It\'\'s\'!$A$1</definedName></definedNames>'
  const file = madeFile({ sheets: [{ rows: heading('Region'), before, after, relations: '<Relationship Id="web" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"/>' }, { name: "It's", state: 'hidden' }], styles, workbook: { after: names } }), book = opened(file), parts = partsOf(book)
  it('S14 reads rules for looks, with the newer data bars and icons', () => {
    expect(parts.formatRules.map((r) => [r.kind, r.priority, r.areas.length])).toEqual(expect.arrayContaining([['cellIs', 2, 2], ['dataBar', 1, 1], ['iconSet', 3, 1]]))
    expect(parts.formatRules.find((r) => r.kind === 'cellIs')).toMatchObject({ stop: true, compare: 'between', style: { font: { bold: true, colour: '#9C0006' }, fill: { pattern: 'solid' } } })
    expect(parts.sparklines).toMatchObject([{ kind: 'column' }])
  })
  it('S25 reads limits on typing, also those that name another sheet', () => { expect(parts.inputRules.map((r) => [r.kind, r.errorText, r.areas.length])).toEqual([['list', 'Not this & that', 1], ['list', undefined, 1]]) })
  it('S08 reads widths, hidden columns and groups', () => {
    expect(first(book).columnSizes.get(columnKey(1))?.size).toBeCloseTo(20, 1)
    expect(first(book).columnSizes.get(columnKey(3))).toMatchObject({ hidden: true, level: 2, folded: true })
  })
  it('S16 reads the page, its areas, titles, breaks and header', () => {
    expect(parts.page).toMatchObject({ landscape: true, paper: 8, fitWide: 1, header: '&L&"Arial,Bold"Title&R&P / &N', centredAcross: true, gridLines: true, printAreas: [{ fromRow: 1, toRow: 3 }], repeatRows: { fromRow: 1, toRow: 2 }, repeatColumns: { fromColumn: 1, toColumn: 1 } })
    expect(parts.page.rowBreaks).toHaveLength(1)
  })
  it('S10 reads names for the workbook and for one sheet', () => { expect(book.names.filter((n) => !n.name.startsWith('_')).map((n) => [n.name, n.sheet, n.note])).toEqual([['Rate', undefined, undefined], ['Local', book.sheets[1]?.id, 'why']]) })
  it('S15 keeps the old rules for formulas of a sheet', () => {
    expect([parts.oldFormulaRules, book.sheets[1]?.parts.oldFormulaRules]).toEqual([true, undefined])
    const now = opened(file)
    now.putPart(first(now).id, 'view', { ...partsOf(now).view, tabColour: undefined })
    expect(partsOf(reopened(now)).oldFormulaRules).toBe(true)
    expect(partsOf(reopened(now, 'clean')).oldFormulaRules).toBe(true)
  })
  it('F02 keeps all of it when one cell changes', () => {
    const now = opened(file)
    put(now, 'B2', { typed: 9 })
    const saved = written(now).bytes, strip = (text: string): string => text.replace(/<sheetData>.*<\/sheetData>/s, '')
    expect(strip(partIn(saved, 'xl/worksheets/sheet1.xml'))).toBe(strip(partIn(file, 'xl/worksheets/sheet1.xml')))
    expect(partIn(saved, 'xl/workbook.xml')).toBe(partIn(file, 'xl/workbook.xml'))
    expect(faultsIn(saved, file)).toEqual([])
  })
  it('S04 moves everything down when two rows go in at the top', () => {
    const now = opened(file)
    pushedDown(now)
    const saved = written(now).bytes, sheet = partIn(saved, 'xl/worksheets/sheet1.xml')
    for (const ref of ['<mergeCell ref="D3:E4"/>', 'sqref="A3:A5 C3"', '<xm:sqref>B3:B5</xm:sqref>', '<xm:f>Sheet1!A4:B4</xm:f>', '<autoFilter ref="A3:B5">', '<brk id="4"', 'ref="A4"', '$B$4']) expect(sheet).toContain(ref)
    expect(partIn(saved, 'xl/workbook.xml')).toContain('Sheet1!$A$3:$B$5')
    expect(partsOf(opened(saved)).inputRules).toHaveLength(2)
    expect(faultsIn(saved, file)).toEqual([])
    expect(sameFile(written(opened(saved)).bytes, saved)).toBe(true)
  })
  it('S09 renames a sheet everywhere, adds one, and deletes one with its names', () => {
    const now = opened(file), [one, two] = now.sheets
    if (one === undefined || two === undefined) throw new Error('The file has two sheets')
    two.rename(`"New" & it's`)
    now.moved()
    const renamed = written(now).bytes
    expect(opened(renamed).sheets.map((s) => s.name)).toEqual(['Sheet1', `"New" & it's`])
    expect(partIn(renamed, 'xl/worksheets/sheet1.xml')).toContain(`'"New" &amp; it''s'!$A$1:$A$3`)
    expect(faultsIn(renamed, file)).toEqual([])
    now.putSheets([two])
    two.show('visible')
    now.putNames(now.names.filter((n) => n.sheet !== one.id))
    const less = written(now).bytes
    expect(pathsIn(less)).not.toContain('xl/worksheets/sheet1.xml')
    expect(pathsIn(less)).not.toContain('xl/worksheets/_rels/sheet1.xml.rels')
    expect(faultsIn(less, file)).toEqual([])
    expect(opened(less).names.map((n) => n.name)).toEqual(['Rate', 'Local'])
  })
})

describe('tables', () => {
  const table = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="3" name="Sales" displayName="Sales" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Net" dataDxfId="0"><calculatedColumnFormula>Sales[[#This Row],[Region]]*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>'
  const file = madeFile({ sheets: [{ rows: heading('Region'), after: '<tableParts count="1"><tablePart r:id="t"/></tableParts>', relations: related('t', 'table', '../tables/table1.xml') }], parts: { 'xl/tables/table1.xml': table }, types: typed('xl/tables/table1.xml', 'table') })
  it('S11 reads a table and moves it with its rows', () => {
    const book = opened(file)
    expect(partsOf(book).tables).toMatchObject([{ name: 'Sales', headings: true, totals: false, look: 'TableStyleMedium2', rowStripes: true, columns: [{ name: 'Region' }, { name: 'Net' }] }])
    pushedDown(book)
    const saved = written(book).bytes
    expect(partIn(saved, 'xl/tables/table1.xml')).toContain('ref="A3:B5"')
    expect(faultsIn(saved)).toEqual([])
  })
  it('S11 gives a heading that was typed over the same name in the table', () => {
    const book = opened(file)
    put(book, 'A1', { typed: 'Land\nand sea' })
    const saved = written(book).bytes
    expect(partsOf(opened(saved)).tables[0]?.columns.map((c) => c.name)).toEqual([valueAt(opened(saved), 'A1'), 'Net'])
    expect(faultsIn(saved)).toEqual([])
  })
  it('S11 takes the part of a deleted table along', () => {
    const book = opened(file)
    book.putPart(first(book).id, 'tables', [])
    const saved = written(book).bytes
    expect(pathsIn(saved).filter((p) => p.includes('table'))).toEqual([])
    expect(faultsIn(saved)).toEqual([])
  })
})

describe('notes and comments', () => {
  const guid = '{11111111-2222-3333-4444-555555555555}', person = '{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}'
  const comments = `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Ann</author><author>tc=${guid}</author></authors><commentList><comment ref="A2" authorId="0"><text><r><rPr><b/></rPr><t xml:space="preserve">Ann: </t></r><r><t>check this</t></r></text></comment><comment ref="B2" authorId="1"><text><t>[Threaded comment] hello</t></text></comment></commentList></comments>`
  const threads = `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="B2" dT="2026-01-02T03:04:05.00" personId="${person}" id="${guid}"><text>hello</text></threadedComment><threadedComment ref="B2" dT="2026-01-03T03:04:05.00" personId="${person}" id="{22222222-2222-3333-4444-555555555555}" parentId="${guid}"><text>answer</text></threadedComment></ThreadedComments>`
  const people = `<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Bo" id="${person}" userId="bo" providerId="None"/></personList>`
  const shape = (row: number, column: number): string => `<v:shape id="_x0000_s102${column}" type="#_x0000_t202" style="visibility:hidden"><v:textbox/><x:ClientData ObjectType="Note"><x:Anchor>1, 1, 0, 1, 3, 1, 4, 1</x:Anchor><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`
  const vml = `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"/>${shape(1, 0)}${shape(1, 1)}</xml>`
  const file = madeFile({
    sheets: [{ rows: heading('Region'), after: '<legacyDrawing r:id="v"/>', relations: related('c', 'comments', '../comments1.xml') + related('v', 'vmlDrawing', '../drawings/vmlDrawing1.vml') + related('h', 'threadedComment', '../threadedComments/threadedComment1.xml') }],
    parts: { 'xl/comments1.xml': comments, 'xl/drawings/vmlDrawing1.vml': vml, 'xl/threadedComments/threadedComment1.xml': threads, 'xl/persons/person.xml': people }, workbook: { relations: related('p', 'person', 'persons/person.xml') },
    types: typed('xl/comments1.xml', 'comments') + typed('xl/threadedComments/threadedComment1.xml', 'threadedComment') + typed('xl/persons/person.xml', 'person'),
  })
  it('S26 keeps old notes and newer comments apart', () => {
    const book = opened(file)
    expect(partsOf(book).notes).toMatchObject([{ text: 'Ann: check this', by: 'Ann' }])
    expect(book.margin.comments).toMatchObject([{ byName: 'Bo', text: 'hello', open: true, replies: [{ text: 'answer' }] }])
    expect(faultsIn(file)).toEqual([])
  })
  it('S26 writes a new note, and an answer to a comment', () => {
    const book = opened(file), [thread] = book.margin.comments, [note] = partsOf(book).notes
    if (thread === undefined || note === undefined) throw new Error('The file has both')
    book.putPart(first(book).id, 'notes', [note, { ...note, row: rowKey(3), text: note.text }])
    const reply = thread.replies[0]
    if (reply === undefined) throw new Error('The comment has an answer')
    book.margin.putComment(thread.id, { ...thread, open: false, replies: [reply, { ...reply, id: thread.id, text: reply.text }] })
    const saved = written(book).bytes, again = opened(saved)
    expect(partsOf(again).notes.map((n) => n.row)).toEqual([2, 3])
    expect(again.margin.comments).toMatchObject([{ open: false, replies: [{ text: 'answer' }, { text: 'answer' }] }])
    expect(faultsIn(saved)).toEqual([])
  })
  it('S26 moves both with their rows, and takes the parts along when both are gone', () => {
    const book = opened(file)
    pushedDown(book)
    const moved = written(book).bytes
    expect(partIn(moved, 'xl/comments1.xml')).toContain('ref="A4"')
    expect(partIn(moved, 'xl/threadedComments/threadedComment1.xml')).toContain('ref="B4"')
    expect(partIn(moved, 'xl/drawings/vmlDrawing1.vml')).toContain('<x:Row>3</x:Row>')
    expect(faultsIn(moved)).toEqual([])
    const [thread] = book.margin.comments
    if (thread === undefined) throw new Error('The file has a comment')
    book.margin.putComment(thread.id, undefined)
    book.putPart(first(book).id, 'notes', [])
    const none = written(book).bytes
    expect(pathsIn(none).filter((p) => /omment|vml/.test(p))).toEqual([])
    expect(faultsIn(none)).toEqual([])
  })
})
