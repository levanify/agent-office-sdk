import { attribute, child, childrenOf, element, elementsOf, OfficePackage, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { cellsIn, cellsOf, type NewCell } from './workbook-cells.ts'
import { cellsIn as cornerOf } from './table-place.ts'
import type { Column, TableSource } from './table-layout.ts'

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', kinds = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
const noun = (name: string, count: number, children: readonly Element[]): Element => element(name, { count }, children)

const emptyStyles = (): Element => element('styleSheet', { xmlns: main }, [
  noun('fonts', 1, [element('font', {}, [element('sz', { val: 11 }), element('name', { val: 'Calibri' }), element('family', { val: 2 })])]),
  noun('fills', 2, [element('fill', {}, [element('patternFill', { patternType: 'none' })]), element('fill', {}, [element('patternFill', { patternType: 'gray125' })])]),
  noun('borders', 1, [element('border', {}, ['left', 'right', 'top', 'bottom', 'diagonal'].map((side) => element(side)))]),
  noun('cellStyleXfs', 1, [element('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 })]), noun('cellXfs', 1, [element('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 })]),
  noun('cellStyles', 1, [element('cellStyle', { name: 'Normal', xfId: 0, builtinId: 0 })]),
])
class Styles {
  #tree: Element
  #changed = false
  readonly #known = new Map<string, string>()
  constructor(tree: Element) { this.#tree = tree }
  get tree(): Element { return this.#tree }
  get changed(): boolean { return this.#changed }
  styleOf(format: string): string {
    const known = this.#known.get(format)
    if (known !== undefined) return known
    const formats = child(this.#tree, 'numFmts'), own = childrenOf(formats, 'numFmt'), same = own.find((f) => attribute(f, 'formatCode') === format)
    const id = same === undefined ? String(Math.max(163, ...own.map((f) => Number(attribute(f, 'numFmtId') ?? 0))) + 1) : attribute(same, 'numFmtId') ?? '164'
    const xfs = child(this.#tree, 'cellXfs') ?? noun('cellXfs', 0, []), all = [...childrenOf(xfs, 'xf'), element('xf', { numFmtId: id, fontId: 0, fillId: 0, borderId: 0, xfId: 0, applyNumberFormat: true })]
    const formatted = same === undefined ? noun('numFmts', own.length + 1, [...own, element('numFmt', { numFmtId: id, formatCode: format })]) : formats
    this.#tree = withChildren(this.#tree, [...(formatted === undefined ? [] : [formatted]), ...elementsOf(this.#tree).filter((e) => e.name !== 'numFmts').map((e) => (e.name === 'cellXfs' ? withChildren(withAttributes(e, { count: all.length }), all) : e))])
    this.#changed = true
    const style = String(all.length - 1)
    this.#known.set(format, style)
    return style
  }
}
const emptySheet = (): Element => element('worksheet', { xmlns: main, 'xmlns:r': relation }, [element('sheetData')])
function emptyBook(): OfficePackage {
  const book = new OfficePackage(new Map())
  book.setXml('[Content_Types].xml', element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, [element('Default', { Extension: 'rels', ContentType: 'application/vnd.openxmlformats-package.relationships+xml' }), element('Default', { Extension: 'xml', ContentType: 'application/xml' })]))
  book.setRelations('', [{ id: 'rId1', type: `${relation}/officeDocument`, target: 'xl/workbook.xml', external: false }])
  book.setXml('xl/workbook.xml', element('workbook', { xmlns: main, 'xmlns:r': relation }, [element('sheets')]), `${kinds}sheet.main+xml`)
  book.setXml('xl/styles.xml', emptyStyles(), `${kinds}styles+xml`)
  book.relate('xl/workbook.xml', `${relation}/styles`, 'xl/styles.xml')
  return book
}
const bookPath = (book: OfficePackage): string => book.relations('').find((r) => r.type.endsWith('/officeDocument'))?.target ?? 'xl/workbook.xml'
const sheetsIn = (book: OfficePackage): readonly { readonly name: string; readonly path: string | undefined }[] => {
  const path = bookPath(book), relations = new Map(book.relations(path).map((r) => [r.id, r.target]))
  return childrenOf(child(book.xml(path), 'sheets'), 'sheet').map((s) => ({ name: attribute(s, 'name') ?? '', path: relations.get(attribute(s, 'r:id') ?? '') }))
}
function addSheet(book: OfficePackage, name: string): string {
  const path = bookPath(book), tree = book.xml(path) ?? element('workbook', { xmlns: main }), sheets = child(tree, 'sheets') ?? element('sheets'), target = book.freePath('xl/worksheets/sheet#.xml')
  book.setXml(target, emptySheet(), `${kinds}worksheet+xml`)
  const id = book.relate(path, `${relation}/worksheet`, target), sheetId = Math.max(0, ...childrenOf(sheets, 'sheet').map((s) => Number(attribute(s, 'sheetId') ?? 0))) + 1
  const next = withChildren(sheets, [...sheets.children, element('sheet', { name, sheetId, 'r:id': id })])
  book.setXml(path, withAttributes(withChildren(tree, tree.children.map((c) => (typeof c !== 'string' && c.name === 'sheets' ? next : c))), { 'xmlns:r': relation }))
  return target
}
const stringsIn = (book: OfficePackage): readonly string[] => {
  const path = book.relations(bookPath(book)).find((r) => r.type.endsWith('/sharedStrings'))?.target, tree = path === undefined ? undefined : book.xml(path)
  return childrenOf(tree, 'si').map((si) => elementsOf(si).filter((e) => e.name === 't' || e.name === 'r').map((e) => (e.name === 't' ? textOf(e) : textOf(child(e, 't')))).join(''))
}
function write(book: OfficePackage, path: string, cells: readonly NewCell[], cleared: readonly { readonly row: number; readonly column: number }[]): void {
  const sheet = book.xml(path), stylesPath = book.relations(bookPath(book)).find((r) => r.type.endsWith('/styles'))?.target ?? 'xl/styles.xml'
  if (sheet === undefined) return
  const styles = new Styles(book.xml(stylesPath) ?? emptyStyles()), done = cellsIn(sheet, stringsIn(book)).put(cells, cleared, (format) => styles.styleOf(format))
  if (!done.changed) return
  book.setXml(path, done.sheet)
  if (styles.changed) { book.setXml(stylesPath, styles.tree, `${kinds}styles+xml`); book.relate(bookPath(book), `${relation}/styles`, stylesPath) }
  const chain = book.relations(bookPath(book)).find((r) => r.type.endsWith('/calcChain'))
  if (done.lostFormula && chain !== undefined) { book.setRelations(bookPath(book), book.relations(bookPath(book)).filter((r) => r !== chain)); book.remove(chain.target) }
  dropTables(book, path, cells)
}
function dropTables(book: OfficePackage, path: string, cells: readonly NewCell[]): void {
  const sheet = book.xml(path), tables = book.relations(path).filter((r) => r.type.endsWith('/table')), row = cells[0]?.row ?? 0, headings = cells.filter((c) => c.row === row), last = Math.max(0, ...cells.map((c) => c.row)), far = Math.max(0, ...cells.map((c) => c.column))
  for (const t of tables) {
    const tree = book.xml(t.target), area = cornerOf(`x!${attribute(tree, 'ref') ?? ''}`)
    if (tree === undefined || area === undefined || sheet === undefined || area.row > last || area.lastRow < row || area.column > far || area.lastColumn < (cells[0]?.column ?? 0)) continue
    const names = childrenOf(child(tree, 'tableColumns'), 'tableColumn').map((c) => attribute(c, 'name')?.trim() ?? '')
    if (area.row === row && area.lastRow === last && names.every((name, i) => name === '' || /^Column\d+$/.test(name) || headings.some((h) => h.column === area.column + i && h.value === name))) continue
    const parts = child(sheet, 'tableParts'), kept = childrenOf(parts, 'tablePart').filter((p) => attribute(p, 'r:id') !== t.id)
    book.setXml(path, withChildren(sheet, elementsOf(sheet).flatMap((e) => (e.name !== 'tableParts' ? [e] : kept.length === 0 ? [] : [noun('tableParts', kept.length, kept)]))))
    book.setRelations(path, book.relations(path).filter((r) => r.id !== t.id))
    book.remove(t.target)
  }
}
const calculateAgain = (book: OfficePackage): void => {
  const path = bookPath(book), tree = book.xml(path), calc = child(tree, 'calcPr')
  if (tree === undefined || calc === undefined) return
  book.setXml(path, withChildren(tree, tree.children.map((c) => (c === calc ? withAttributes(calc, { fullCalcOnLoad: true }) : c))))
}

export interface Region { readonly rows: number; readonly columns: number }
export const regionOf = (columns: readonly Column[]): Region => ({ columns: columns.length, rows: 1 + Math.max(0, ...columns.map((c) => c.values.length)) })
export function newWorkbook(columns: readonly Column[], source: TableSource): Uint8Array {
  const book = emptyBook()
  write(book, addSheet(book, source.sheet), cellsOf(columns, source), [])
  return book.save()
}
export const roomFor = (bytes: Uint8Array, source: TableSource, next: Region, before: Region | undefined): boolean => {
  const book = OfficePackage.open(bytes), sheet = sheetsIn(book).find((s) => s.name.toLowerCase() === source.sheet.toLowerCase()), tree = sheet?.path === undefined ? undefined : book.xml(sheet.path)
  if (tree === undefined) return false
  const cells = cellsIn(tree, stringsIn(book))
  for (let r = 0; r < next.rows; r++) for (let c = 0; c < next.columns; c++) if ((before === undefined || r >= before.rows || c >= before.columns) && cells.filled(source.row + r, source.column + c)) return false
  return true
}
export const freeSheetName = (bytes: Uint8Array, wanted: string): string => {
  const names = new Set(sheetsIn(OfficePackage.open(bytes)).map((s) => s.name.toLowerCase()))
  let name = wanted, n = 2
  while (names.has(name.toLowerCase())) name = `${wanted} ${n++}`
  return name
}
export function changedWorkbook(bytes: Uint8Array, columns: readonly Column[], source: TableSource, before: Region | undefined): Uint8Array {
  const book = OfficePackage.open(bytes), path = sheetsIn(book).find((s) => s.name.toLowerCase() === source.sheet.toLowerCase())?.path ?? addSheet(book, source.sheet), next = regionOf(columns)
  const cleared = before === undefined ? [] : Array.from({ length: before.rows }, (_, r) => r).flatMap((r) => Array.from({ length: before.columns }, (_, c) => ({ row: source.row + r, column: source.column + c, gone: r >= next.rows || c >= next.columns }))).filter((x) => x.gone)
  write(book, path, cellsOf(columns, source), cleared)
  calculateAgain(book)
  return book.save()
}
export interface ReadCell { readonly value: string | number | null }
export function readWorkbook(bytes: Uint8Array): (sheet: string, row: number, column: number) => string | number | null {
  const book = OfficePackage.open(bytes), strings = stringsIn(book), sheets = new Map(sheetsIn(book).map((s) => [s.name.toLowerCase(), s.path === undefined ? undefined : book.xml(s.path)]))
  const cells = new Map([...sheets].map(([name, tree]) => [name, new Map(childrenOf(child(tree, 'sheetData'), 'row').flatMap((r) => childrenOf(r, 'c').map((c): readonly [string, Element] => [attribute(c, 'r') ?? '', c])))]))
  return (sheet, row, column) => {
    let name = '', n = column
    while (n > 0) { name = String.fromCharCode(65 + ((n - 1) % 26)) + name; n = Math.floor((n - 1) / 26) }
    const c = cells.get(sheet.toLowerCase())?.get(`${name}${row}`), v = textOf(child(c, 'v')), type = attribute(c, 't')
    return c === undefined ? null : type === 'inlineStr' ? textOf(child(c, 'is')) : type === 's' ? strings[Number(v)] ?? '' : v === '' ? null : type === undefined || type === 'n' ? Number(v) : v
  }
}
