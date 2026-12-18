import { bytesOfText } from '@office/ooxml'
import { writeCell } from '../calculator/written-workbook.ts'
import { Workbook } from '../model/open-workbook.ts'
import { StyleTable } from '../model/style.ts'
import { Sheet } from '../model/workbook.ts'

const page = 'xl/worksheets/notes.xml'
const pivot: Readonly<Record<string, string>> = {
  'xl/worksheets/_rels/notes.xml.rels': '<Relationships><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>',
  'xl/pivotTables/pivotTable1.xml': '<pivotTableDefinition><location ref="F2:G4"/></pivotTableDefinition>',
  'xl/pivotCache/pivotCacheDefinition1.xml': '<pivotCacheDefinition><cacheSource type="worksheet"><worksheetSource ref="A1:D4" sheet="Deals"/></cacheSource></pivotCacheDefinition>',
}
export function workbookWith(more: 'pivot' | 'unknown', book: Workbook): Workbook {
  const { title, names, calculation, outside, theme, margin, changedHere, originalDoubt } = book, sheets = book.sheets.map((s) => new Sheet(s.id, s.name, s.parts, { rows: s.rows, columns: s.columns }, s.name === 'Q1 Notes' ? page : undefined))
  const next = new Workbook({
    title, names, calculation, outside, theme, margin, changedHere, originalDoubt, sheets, styles: new StyleTable([...book.styles]), unknownParts: more === 'unknown' ? ['xl/unknown/part1.xml'] : [],
    kept: new Map(more === 'pivot' ? Object.entries(pivot).map(([path, xml]) => [path, bytesOfText(xml)] as const) : []),
  })
  for (const { id, filledRows } of book.sheets) for (const [row, line] of filledRows) for (const [column, cell] of line) next.putCell(id, row, column, cell)
  if (more === 'pivot') for (const address of ['F2', 'G2', 'F3', 'G3', 'F4', 'G4']) writeCell(next, 'Q1 Notes', address, address)
  return next
}
