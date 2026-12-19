import { describe, expect, it } from 'vitest'
import { bytesOfText } from '../xml/encoding.ts'
import { OfficePackage } from '../package/office-package.ts'
import { checkPackage } from './check-package.ts'

const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', kinds = 'application/vnd.openxmlformats-officedocument.', main = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${office}"`
const rel = (id: string, kind: string, target: string): string => `<Relationship Id="${id}" Type="${office}/${kind}" Target="${target}"/>`, rels = (items: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
const type = (path: string, kind: string): string => `<Override PartName="/${path}" ContentType="${kinds}${kind}+xml"/>`
const axis = (name: string, id: number, cross: number, at: string): string => `<c:${name}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${at}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/></c:${name}>`
const series = (n: number): string => `<c:ser><c:idx val="${n}"/><c:order val="${n}"/><c:val><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>`
const title = '<c:title><c:overlay val="0"/></c:title>'
const chart = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${title}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series(0)}${series(1)}<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>${axis('catAx', 1, 2, 'b')}${axis('valAx', 2, 1, 'l')}</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`
const drawing = `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9" cy="9"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${office}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`
const styles = `<styleSheet ${main}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>`
const whole: Readonly<Record<string, string>> = {
  '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>${type('xl/workbook.xml', 'spreadsheetml.sheet.main')}${type('xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet')}${type('xl/worksheets/sheet2.xml', 'spreadsheetml.worksheet')}${type('xl/styles.xml', 'spreadsheetml.styles')}${type('xl/sharedStrings.xml', 'spreadsheetml.sharedStrings')}${type('xl/tables/table1.xml', 'spreadsheetml.table')}${type('xl/drawings/drawing1.xml', 'drawing')}${type('xl/charts/chart1.xml', 'drawingml.chart')}</Types>`,
  '_rels/.rels': rels(rel('rId1', 'officeDocument', 'xl/workbook.xml')),
  'xl/workbook.xml': `<workbook ${main}><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/><sheet name="Sheet2" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Rate">0.1</definedName></definedNames></workbook>`,
  'xl/_rels/workbook.xml.rels': rels(rel('rId1', 'worksheet', 'worksheets/sheet1.xml') + rel('rId2', 'worksheet', 'worksheets/sheet2.xml') + rel('rId3', 'styles', 'styles.xml') + rel('rId4', 'sharedStrings', 'sharedStrings.xml')),
  'xl/worksheets/sheet1.xml': `<worksheet ${main}><dimension ref="A1:B2"/><cols><col min="1" max="2" width="9"/></cols><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2"><f>A2*2</f><v>2</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/><drawing r:id="rId1"/><tableParts count="1"><tablePart r:id="rId2"/></tableParts></worksheet>`,
  'xl/worksheets/_rels/sheet1.xml.rels': rels(rel('rId1', 'drawing', '../drawings/drawing1.xml') + rel('rId2', 'table', '../tables/table1.xml')),
  'xl/worksheets/sheet2.xml': `<worksheet ${main}><sheetData/></worksheet>`, 'xl/styles.xml': styles, 'xl/sharedStrings.xml': `<sst ${main} count="2" uniqueCount="2"><si><t>Region</t></si><si><t>Net</t></si></sst>`,
  'xl/tables/table1.xml': `<table ${main} id="1" name="T" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Net"/></tableColumns></table>`,
  'xl/drawings/drawing1.xml': drawing, 'xl/drawings/_rels/drawing1.xml.rels': rels(rel('rId1', 'chart', '../charts/chart1.xml')), 'xl/charts/chart1.xml': chart,
}
const packed = (parts: Readonly<Record<string, string | undefined>>): OfficePackage => new OfficePackage(new Map(Object.entries(parts).flatMap(([path, text]): readonly (readonly [string, Uint8Array])[] => (text === undefined ? [] : [[path, bytesOfText(text)]]))))
function broken(path: string, from: string | RegExp, to: string): readonly string[] {
  const text = whole[path] ?? '', next = text.replace(from, to)
  expect(next).not.toBe(text)
  return [...new Set(checkPackage(packed({ ...whole, [path]: next })).map((f) => f.kind))]
}

describe('our own check of an Office file', () => {
  it('F09 finds nothing in a good file', () => { expect(checkPackage(packed(whole))).toEqual([]) })
  it.each<readonly [string, string | RegExp, string, string]>([
    ['xl/worksheets/sheet1.xml', /(<mergeCells.*<\/mergeCells>)(<pageMargins[^>]*>)/, '$2$1', 'wrong order'],
    ['xl/worksheets/sheet1.xml', '<drawing r:id="rId1"/>', '<drawing/>', 'missing attribute'],
    ['xl/worksheets/sheet1.xml', '<drawing r:id="rId1"/>', '<drawing r:id="rId1"/><drawing r:id="rId1"/>', 'too many'],
    ['xl/worksheets/sheet1.xml', '<drawing r:id="rId1"/>', '<picture2/><drawing r:id="rId1"/>', 'unknown element'],
    ['xl/worksheets/sheet1.xml', '<mergeCell ref', '<mergeCell wide="1" ref', 'unknown attribute'],
    ['xl/worksheets/sheet1.xml', '<drawing r:id="rId1"/>', '<drawing r:id="rId7"/>', 'relation without target'],
    ['xl/worksheets/sheet1.xml', 'r="A2"><v>1', 'r="A2" s="4"><v>1', 'number out of range'],
    ['xl/worksheets/sheet1.xml', '<v>1</v></c></row>', '<v>9</v></c></row>', 'number out of range'],
    ['xl/worksheets/sheet1.xml', 'r="A2"', 'r="C2"', 'wrong order'],
    ['xl/worksheets/sheet1.xml', '<row r="2">', '<row r="1">', 'wrong order'],
    ['xl/worksheets/sheet1.xml', '<mergeCells count="1">', '<mergeCells count="2"><mergeCell ref="E2:F3"/>', 'bad place'],
    ['xl/worksheets/sheet1.xml', '<f>A2*2</f>', '<f t="shared" si="0"/>', 'number out of range'],
    ['xl/worksheets/sheet1.xml', '<v>1</v></c><c r="B2"', '<v>one</v></c><c r="B2"', 'bad place'],
    ['xl/worksheets/sheet1.xml', '</worksheet>', '', 'broken xml'],
    ['xl/workbook.xml', 'name="Sheet2"', 'name="SHEET1"', 'same name'],
    ['xl/workbook.xml', 'sheetId="2"', 'sheetId="1"', 'same id'],
    ['xl/workbook.xml', 'name="Sheet2"', 'name="a/b"', 'bad name'],
    ['xl/workbook.xml', '</definedNames>', '<definedName name="rate">2</definedName></definedNames>', 'same name'],
    ['xl/workbook.xml', 'name="Rate"', 'name="Rate" localSheetId="7"', 'number out of range'],
    ['xl/workbook.xml', 'name="Rate"', 'name="t"', 'same name'],
    ['xl/_rels/workbook.xml.rels', 'worksheets/sheet2.xml', 'worksheets/sheet9.xml', 'relation without target'],
    ['xl/_rels/workbook.xml.rels', 'Id="rId3"', 'Id="rId4"', 'same relation id'],
    ['xl/styles.xml', 'fontId="0" fillId="0" borderId="0" xfId="0"', 'fontId="3" fillId="0" borderId="0" xfId="0"', 'number out of range'],
    ['xl/styles.xml', '<cellXfs count="1">', '<cellXfs count="5">', 'facts disagree'],
    ['xl/sharedStrings.xml', 'uniqueCount="2"', 'uniqueCount="3"', 'facts disagree'],
    ['xl/tables/table1.xml', 'name="Net"', 'name="Gross"', 'facts disagree'],
    ['xl/tables/table1.xml', 'name="Net"', 'name="region"', 'same name'],
    ['xl/tables/table1.xml', 'ref="A1:B2"><auto', 'ref="A1:C2"><auto', 'facts disagree'],
    ['[Content_Types].xml', /<Override PartName="\/xl\/styles.xml"[^>]*>/, '', 'no content type'],
    ['[Content_Types].xml', 'spreadsheetml.styles+xml"/>', 'spreadsheetml.styles+xml"/><Override PartName="/xl/gone.xml" ContentType="a/b"/>', 'content type without part'],
    ['[Content_Types].xml', 'spreadsheetml.table+xml', 'spreadsheetml.comments+xml', 'wrong content type'],
  ])('F09 finds what is wrong in %s: %s', (path, from, to, kind) => { expect(broken(path, from, to)).toContain(kind) })
  it.each<readonly [string, string | RegExp, string, string]>([
    ['a title after the plot', /(<c:title>.*?<\/c:title>)(.*<\/c:plotArea>)/, '$2$1', 'wrong order'],
    ['a closing tag that is missing', '</c:legend>', '', 'broken xml'],
    ['two series with one number', '<c:idx val="1"/><c:order val="1"/>', '<c:idx val="0"/><c:order val="0"/>', 'chart'],
    ['an axis that is not there', '<c:axId val="2"/></c:barChart>', '<c:axId val="999"/></c:barChart>', 'chart'],
    ['a blank number format', 'formatCode="General"', 'formatCode=""', 'chart'],
    ['a wrong number of points', '<c:ptCount val="2"/>', '<c:ptCount val="1"/>', 'chart'],
    ['a series without values', /<c:val>.*?<\/c:val>/, '', 'chart'],
  ])('F09 finds in a chart: %s', (_what, from, to, kind) => { expect(broken('xl/charts/chart1.xml', from, to)).toContain(kind) })
  it.each([['0', []], ['7', ['The axis 7 is not there']]] as const)('F09 knows that a third axis of a solid chart is 0 when it has none: %s', (id, faults) => {
    const solid = chart.replaceAll('c:barChart>', 'c:bar3DChart>').replace('</c:bar3DChart>', `<c:axId val="${id}"/></c:bar3DChart>`)
    expect(checkPackage(packed({ ...whole, 'xl/charts/chart1.xml': solid })).filter((f) => f.kind === 'chart').map((f) => f.message)).toEqual(faults)
  })
  it('F09 finds a part that nothing leads to', () => { expect(checkPackage(packed({ ...whole, 'xl/extra.bin': 'x' })).map((f) => f.kind).sort()).toEqual(['no content type', 'unused part']) })
  it('F07 allows a fault that the original already had, and no new one', () => {
    const faulty = { ...whole, 'xl/styles.xml': styles.replace('<cellXfs count="1">', '<cellXfs count="5">') }, changed = { ...faulty, 'xl/worksheets/sheet2.xml': `<worksheet ${main}><sheetData/><cols/></worksheet>` }
    expect(checkPackage(packed(faulty), packed(faulty))).toEqual([])
    expect(checkPackage(packed(changed), packed(faulty)).every((f) => f.part === 'xl/worksheets/sheet2.xml')).toBe(true)
    expect(checkPackage(packed(changed), packed(faulty)).length).toBeGreaterThan(0)
  })
  it('F09 sees one more fault of a kind that the same part already had, and one that went to another part', () => {
    const merged = (n: number): string => `<mergeCells count="${n + 1}"><mergeCell ref="D1:E2"/>${'<mergeCell wide="1" ref="G7:H8"/>'.repeat(n)}`, sheet = whole['xl/worksheets/sheet1.xml'] ?? '', other = `<worksheet ${main}><sheetData/><mergeCells count="1"><mergeCell wide="1" ref="G7:H8"/></mergeCells></worksheet>`
    const having = (n: number): Readonly<Record<string, string>> => ({ ...whole, 'xl/worksheets/sheet1.xml': sheet.replace('<mergeCells count="1"><mergeCell ref="D1:E2"/>', merged(n).replace('</mergeCells>', '')) })
    const gained = (now: Readonly<Record<string, string>>, before: Readonly<Record<string, string>>): readonly string[] => checkPackage(packed(now), packed(before)).filter((f) => f.kind === 'unknown attribute').map((f) => f.part)
    expect([gained(having(1), having(1)), gained(having(2), having(1)), gained({ ...whole, 'xl/worksheets/sheet2.xml': other }, having(1))]).toEqual([[], ['xl/worksheets/sheet1.xml'], ['xl/worksheets/sheet2.xml']])
  })
})
