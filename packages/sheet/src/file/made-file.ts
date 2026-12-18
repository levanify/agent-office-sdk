import { isRefusal } from '@office/core'
import { bytesOfText, checkPackage, OfficePackage } from '@office/ooxml'
import { readFormula } from '../calculator/formula-text.ts'
import { shownValue, type Cell, type Result, type Scalar } from '../model/cell.ts'
import type { Found, Workbook } from '../model/open-workbook.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { contentTypes, relationKinds } from './part-kinds.data.ts'
import { formulaText } from './read-formulas.ts'
import { readWorkbook } from './read-workbook.ts'
import type { Copy } from './what-leaves.ts'
import { writeWorkbook, type Written } from './write-workbook.ts'

export interface SheetText { readonly name?: string; readonly before?: string; readonly rows?: string; readonly after?: string; readonly state?: string; readonly relations?: string; readonly open?: string }
export interface FileText { readonly sheets: readonly SheetText[]; readonly workbook?: { readonly type?: string; readonly before?: string; readonly after?: string; readonly relations?: string }; readonly styles?: string | undefined; readonly texts?: string; readonly parts?: Readonly<Record<string, string | Uint8Array>>; readonly types?: string; readonly roots?: string }
const main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"', head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
export const plainStyles = `<styleSheet ${main}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
const listed = (items: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
export const related = (id: string, kind: keyof typeof relationKinds, target: string): string => `<Relationship Id="${id}" Type="${relationKinds[kind]}" Target="${target}"/>`
export const typed = (path: string, kind: keyof typeof contentTypes): string => `<Override PartName="/${path}" ContentType="${contentTypes[kind]}"/>`

export function madeFile({ sheets, workbook = {}, styles = plainStyles, texts, parts = {}, types = '', roots = '' }: FileText): Uint8Array {
  const files = new Map<string, string | Uint8Array>(), entries = sheets.map((s, i) => `<sheet name="${s.name ?? `Sheet${i + 1}`}" sheetId="${i + 1}"${s.state === undefined ? '' : ` state="${s.state}"`} r:id="s${i + 1}"/>`).join('')
  files.set('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="${contentTypes.relations}"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="${contentTypes.vmlDrawing}"/><Default Extension="bin" ContentType="application/octet-stream"/><Override PartName="/xl/workbook.xml" ContentType="${workbook.type ?? contentTypes.workbook}"/>${sheets.map((_, i) => typed(`xl/worksheets/sheet${i + 1}.xml`, 'worksheet')).join('')}${styles === '' ? '' : typed('xl/styles.xml', 'styles')}${texts === undefined ? '' : typed('xl/sharedStrings.xml', 'sharedStrings')}${types}</Types>`)
  files.set('_rels/.rels', listed(related('rId1', 'workbook', 'xl/workbook.xml') + roots))
  files.set('xl/workbook.xml', `<workbook ${main}>${workbook.before ?? ''}<sheets>${entries}</sheets>${workbook.after ?? ''}</workbook>`)
  files.set('xl/_rels/workbook.xml.rels', listed(sheets.map((_, i) => related(`s${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`)).join('') + (styles === '' ? '' : related('st', 'styles', 'styles.xml')) + (texts === undefined ? '' : related('tx', 'sharedStrings', 'sharedStrings.xml')) + (workbook.relations ?? '')))
  for (const [i, s] of sheets.entries()) {
    files.set(`xl/worksheets/sheet${i + 1}.xml`, `${s.open ?? `<worksheet ${main}>`}${s.before ?? ''}<sheetData>${s.rows ?? ''}</sheetData>${s.after ?? ''}</worksheet>`)
    if (s.relations !== undefined) files.set(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, listed(s.relations))
  }
  if (styles !== '') files.set('xl/styles.xml', styles)
  if (texts !== undefined) files.set('xl/sharedStrings.xml', `<sst ${main}>${texts}</sst>`)
  for (const [path, content] of Object.entries(parts)) files.set(path, path.endsWith('.rels') && typeof content === 'string' ? listed(content) : content)
  return new OfficePackage(new Map([...files].map(([path, content]): readonly [string, Uint8Array] => [path, typeof content === 'string' ? bytesOfText(content.startsWith('\uFEFF') || path.endsWith('.vml') ? content : head + content) : content]))).save(1)
}

export const opened = (bytes: Uint8Array): Workbook => readWorkbook(bytes, { title: 'Book', zone: 'UTC' }).book
export const written = (book: WorkbookReader, copy: Copy = 'full'): Written => writeWorkbook(book, { copy, now: '2026-12-19T00:00:00Z' })
export const reopened = (book: WorkbookReader, copy: Copy = 'full'): Workbook => opened(written(book, copy).bytes)
export const partIn = (bytes: Uint8Array, path: string): string => OfficePackage.open(bytes).text(path) ?? ''
export const pathsIn = (bytes: Uint8Array): readonly string[] => OfficePackage.open(bytes).paths
export function rewritten(bytes: Uint8Array, change: (text: string) => string): Uint8Array {
  const before = OfficePackage.open(bytes)
  return new OfficePackage(new Map(before.paths.map((path) => [path, /\.(xml|rels)$/.test(path) ? bytesOfText(change(before.text(path) ?? '')) : before.bytes(path) ?? new Uint8Array()]))).save(1)
}
export const faultsIn = (bytes: Uint8Array, before?: Uint8Array): readonly string[] => checkPackage(OfficePackage.open(bytes), before === undefined ? undefined : OfficePackage.open(before)).map((f) => `${f.part} ${f.kind} ${f.place}: ${f.message}`)
export const sameFile = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((n, i) => n === b[i])

const placed = (book: Workbook, address: string): Found => {
  const found = book.find(address.includes('!') ? address : `'${(book.sheets[0]?.name ?? '').replaceAll("'", "''")}'!${address}`)
  if (found === undefined) throw new Error(`There is no ${address}`)
  return found
}
export function cellAt(book: Workbook, address: string): Cell | undefined { const { sheet, area } = placed(book, address); return sheet.cell(area.fromRow, area.fromColumn) }
export const valueAt = (book: Workbook, address: string): Scalar => { const cell = cellAt(book, address); return cell === undefined ? null : shownValue(cell) }
export function formulaAt(book: Workbook, address: string): string | undefined {
  const { sheet, box } = placed(book, address), formula = cellAt(book, address)?.formula
  return formula === undefined ? undefined : formulaText(formula, { book, sheet, row: box.fromRow, column: box.fromColumn })
}
export function put(book: Workbook, address: string, next: Partial<Cell> | undefined): void {
  const { sheet, area } = placed(book, address), before = sheet.cell(area.fromRow, area.fromColumn) ?? { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style: 0 }
  book.putCell(sheet.id, area.fromRow, area.fromColumn, next === undefined ? undefined : { ...before, ...next })
}
export function putFormula(book: Workbook, address: string, text: string, result: Result): void {
  const { sheet, box } = placed(book, address), formula = readFormula(text, { book, sheet, row: box.fromRow, column: box.fromColumn })
  if (isRefusal(formula)) throw new Error(formula.message)
  put(book, address, { typed: null, rich: undefined, formula, result })
}
