import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  OfficePackage,
  textOf,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { Result } from 'effect'
import { cellChanges, type CellChange } from './cells-to-change.ts'
import type { Value } from './chart-spec.ts'
import { namedInFormulas, tableAfter, tablesIn, touches } from './tables-in-workbook.ts'
import { cellsIn as cornerOf, type Corner } from './table-place.ts'
import { letters, sheetInFormula, type Column, type TableSource } from './table-layout.ts'
import { cellsIn, type SheetCells } from './workbook-cells.ts'

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  relation = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  kinds = 'application/vnd.openxmlformats-officedocument.spreadsheetml.'
const noun = (name: string, count: number, children: readonly Element[]): Element => element(name, { count }, children)

const emptyStyles = (): Element =>
  element('styleSheet', { xmlns: main }, [
    noun('fonts', 1, [
      element('font', {}, [
        element('sz', { val: 11 }),
        element('name', { val: 'Calibri' }),
        element('family', { val: 2 }),
      ]),
    ]),
    noun('fills', 2, [
      element('fill', {}, [element('patternFill', { patternType: 'none' })]),
      element('fill', {}, [element('patternFill', { patternType: 'gray125' })]),
    ]),
    noun('borders', 1, [
      element(
        'border',
        {},
        ['left', 'right', 'top', 'bottom', 'diagonal'].map((side) => element(side)),
      ),
    ]),
    noun('cellStyleXfs', 1, [element('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 })]),
    noun('cellXfs', 1, [element('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 })]),
    noun('cellStyles', 1, [element('cellStyle', { name: 'Normal', xfId: 0, builtinId: 0 })]),
  ])
class Styles {
  #tree: Element
  #changed = false
  readonly #known = new Map<string, string>()
  constructor(tree: Element) {
    this.#tree = tree
  }
  get tree(): Element {
    return this.#tree
  }
  get changed(): boolean {
    return this.#changed
  }
  readonly styleOf = (format: string | undefined, like: string | undefined): string => {
    const key = `${like ?? ''}|${format ?? ''}`,
      known = this.#known.get(key)
    if (known !== undefined) return known
    const id = format === undefined ? '0' : this.#formatNamed(format),
      xfs = child(this.#tree, 'cellXfs') ?? noun('cellXfs', 0, []),
      own = childrenOf(xfs, 'xf'),
      base = own[Number(like ?? 0)] ?? element('xf', { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 })
    const all = [...own, withAttributes(base, { numFmtId: id, applyNumberFormat: true })]
    this.#tree = withChildren(
      this.#tree,
      elementsOf(this.#tree).map((e) =>
        e.name === 'cellXfs' ? withChildren(withAttributes(e, { count: all.length }), all) : e,
      ),
    )
    this.#changed = true
    const style = String(all.length - 1)
    this.#known.set(key, style)
    return style
  }
  #formatNamed(code: string): string {
    const own = childrenOf(child(this.#tree, 'numFmts'), 'numFmt'),
      same = own.find((f) => attribute(f, 'formatCode') === code)
    if (same !== undefined) return attribute(same, 'numFmtId') ?? '0'
    const id = String(own.reduce((most, f) => Math.max(most, Number(attribute(f, 'numFmtId') ?? 0)), 163) + 1)
    this.#tree = withChildren(this.#tree, [
      noun('numFmts', own.length + 1, [...own, element('numFmt', { numFmtId: id, formatCode: code })]),
      ...elementsOf(this.#tree).filter((e) => e.name !== 'numFmts'),
    ])
    return id
  }
}
const emptySheet = (): Element => element('worksheet', { xmlns: main, 'xmlns:r': relation }, [element('sheetData')])
function emptyBook(): OfficePackage {
  const book = new OfficePackage(new Map())
  book.setXml(
    '[Content_Types].xml',
    element('Types', { xmlns: 'http://schemas.openxmlformats.org/package/2006/content-types' }, [
      element('Default', {
        Extension: 'rels',
        ContentType: 'application/vnd.openxmlformats-package.relationships+xml',
      }),
      element('Default', { Extension: 'xml', ContentType: 'application/xml' }),
    ]),
  )
  book.setRelations('', [
    { id: 'rId1', type: `${relation}/officeDocument`, target: 'xl/workbook.xml', external: false },
  ])
  book.setXml(
    'xl/workbook.xml',
    element('workbook', { xmlns: main, 'xmlns:r': relation }, [element('sheets')]),
    `${kinds}sheet.main+xml`,
  )
  book.setXml('xl/styles.xml', emptyStyles(), `${kinds}styles+xml`)
  book.relate('xl/workbook.xml', `${relation}/styles`, 'xl/styles.xml')
  return book
}
const bookPath = (book: OfficePackage): string =>
  book.relations('').find((r) => r.type.endsWith('/officeDocument'))?.target ?? 'xl/workbook.xml'
const sheetsIn = (book: OfficePackage): readonly { readonly name: string; readonly path: string | undefined }[] => {
  const path = bookPath(book),
    relations = new Map(book.relations(path).map((r) => [r.id, r.target]))
  return childrenOf(child(book.xml(path), 'sheets'), 'sheet').map((s) => ({
    name: attribute(s, 'name') ?? '',
    path: relations.get(attribute(s, 'r:id') ?? ''),
  }))
}
function addSheet(book: OfficePackage, name: string): string {
  const path = bookPath(book),
    tree = book.xml(path) ?? element('workbook', { xmlns: main }),
    sheets = child(tree, 'sheets') ?? element('sheets'),
    target = book.freePath('xl/worksheets/sheet#.xml')
  book.setXml(target, emptySheet(), `${kinds}worksheet+xml`)
  const id = book.relate(path, `${relation}/worksheet`, target),
    sheetId =
      childrenOf(sheets, 'sheet').reduce((most, s) => Math.max(most, Number(attribute(s, 'sheetId') ?? 0)), 0) + 1
  const next = withChildren(sheets, [...sheets.children, element('sheet', { name, sheetId, 'r:id': id })])
  book.setXml(
    path,
    withAttributes(
      withChildren(
        tree,
        tree.children.map((c) => (typeof c !== 'string' && c.name === 'sheets' ? next : c)),
      ),
      { 'xmlns:r': relation },
    ),
  )
  return target
}
const stringsIn = (book: OfficePackage): readonly string[] => {
  const path = book.relations(bookPath(book)).find((r) => r.type.endsWith('/sharedStrings'))?.target,
    tree = path === undefined ? undefined : book.xml(path)
  return childrenOf(tree, 'si').map((si) =>
    elementsOf(si)
      .filter((e) => e.name === 't' || e.name === 'r')
      .map((e) => (e.name === 't' ? textOf(e) : textOf(child(e, 't'))))
      .join(''),
  )
}
function sheetAt(
  book: OfficePackage,
  name: string,
): { readonly path: string; readonly cells: SheetCells; readonly tree: Element } | undefined {
  const path = sheetsIn(book).find((s) => s.name.toLowerCase() === name.toLowerCase())?.path,
    tree = path === undefined ? undefined : book.xml(path)
  return path === undefined || tree === undefined ? undefined : { path, tree, cells: cellsIn(tree, stringsIn(book)) }
}
function write(book: OfficePackage, path: string, sheet: SheetCells, changes: readonly CellChange[]): void {
  const main = bookPath(book),
    stylesPath = book.relations(main).find((r) => r.type.endsWith('/styles'))?.target ?? 'xl/styles.xml',
    styles = new Styles(book.xml(stylesPath) ?? emptyStyles()),
    done = sheet.put(changes, styles.styleOf)
  const tables = tablesIn(book, path).map((t) => ({ ...t, next: tableAfter(t, changes) }))
  for (const { path: at, tree, next } of tables) if (next !== undefined && next !== tree) book.setXml(at, next)
  const gone = new Set(tables.flatMap((t) => (t.next === undefined ? [t.id] : [])))
  book.setXml(
    path,
    gone.size === 0
      ? done.sheet
      : withChildren(
          done.sheet,
          elementsOf(done.sheet).flatMap((e) => {
            if (e.name !== 'tableParts') return [e]
            const kept = childrenOf(e, 'tablePart').filter((p) => !gone.has(attribute(p, 'r:id') ?? ''))
            return kept.length === 0 ? [] : [noun('tableParts', kept.length, kept)]
          }),
        ),
  )
  if (gone.size > 0) {
    book.setRelations(
      path,
      book.relations(path).filter((r) => !gone.has(r.id)),
    )
    for (const t of tables) if (gone.has(t.id)) book.remove(t.path)
  }
  if (styles.changed) {
    book.setXml(stylesPath, styles.tree, `${kinds}styles+xml`)
    book.relate(main, `${relation}/styles`, stylesPath)
  }
  const chain = book.relations(main).find((r) => r.type.endsWith('/calcChain'))
  if (done.lostFormula && chain !== undefined) {
    book.setRelations(
      main,
      book.relations(main).filter((r) => r !== chain),
    )
    book.remove(chain.target)
  }
}
const calculateAgain = (book: OfficePackage): void => {
  const path = bookPath(book),
    tree = book.xml(path),
    calc = child(tree, 'calcPr')
  if (tree === undefined || calc === undefined) return
  book.setXml(
    path,
    withChildren(
      tree,
      tree.children.map((c) => (c === calc ? withAttributes(calc, { fullCalcOnLoad: true }) : c)),
    ),
  )
}

export function openWorkbook(bytes: Uint8Array): OfficePackage | undefined {
  const book = Result.getOrUndefined(OfficePackage.from(bytes))
  return book === undefined || sheetsIn(book).length === 0 ? undefined : book
}
export function newWorkbook(columns: readonly Column[], source: TableSource): Uint8Array {
  const book = emptyBook(),
    path = addSheet(book, source.sheet)
  write(book, path, cellsIn(emptySheet(), []), cellChanges(columns, undefined, source))
  return book.save()
}
export function withOwnSheet(
  book: OfficePackage,
  columns: readonly Column[],
): { readonly workbook: Uint8Array; readonly source: TableSource } {
  const names = new Set(sheetsIn(book).map((s) => s.name.toLowerCase())),
    wanted = 'Chart data'
  let name = wanted,
    n = 2
  while (names.has(name.toLowerCase())) name = `${wanted} ${n++}`
  const source: TableSource = { kind: 'table', sheet: name, row: 1, column: 1 },
    path = addSheet(book, name)
  write(book, path, cellsIn(emptySheet(), []), cellChanges(columns, undefined, source))
  return { workbook: book.save(), source }
}

const cellName = (sheet: string, row: number, column: number): string =>
  `${sheetInFormula(sheet)}!${letters(column)}${row}`
const covers = (area: Corner, sheet: string, { row, column }: CellChange): boolean =>
  area.sheet.toLowerCase() === sheet.toLowerCase() &&
  row >= area.row &&
  row <= area.lastRow &&
  column >= area.column &&
  column <= area.lastColumn
export interface Disagreement {
  readonly cell: string
  readonly held: Value
  readonly shown: Value
}
const blank = (v: Value): boolean => v === null || v === ''
export const agree = (held: Value, shown: Value): boolean =>
  (blank(held) && blank(shown)) ||
  held === shown ||
  (typeof held === 'number' && typeof shown === 'number'
    ? Math.abs(held - shown) <= Math.abs(shown) * 1e-12
    : String(held) === String(shown))
export function changedInPlace(
  book: OfficePackage,
  source: TableSource,
  changes: readonly CellChange[],
  alsoRead: readonly string[],
):
  | { readonly kind: 'done'; readonly workbook: Uint8Array }
  | { readonly kind: 'needs_own_sheet' }
  | { readonly kind: 'disagrees'; readonly at: Disagreement } {
  const sheet = sheetAt(book, source.sheet),
    read = alsoRead.map(cornerOf),
    needed: CellChange[] = []
  let free = sheet !== undefined
  for (const change of changes) {
    const held = sheet?.cells.held(change.row, change.column) ?? { value: null, formula: 'none' as const }
    if (change.before !== undefined && !agree(held.value, change.before) && !agree(held.value, change.value))
      return {
        kind: 'disagrees',
        at: { cell: cellName(source.sheet, change.row, change.column), held: held.value, shown: change.before },
      }
    if (change.before === undefined && (!blank(held.value) || held.formula !== 'none')) free = false
    const same = agree(held.value, change.value)
    if (same && !change.reformat) continue
    if (
      (held.formula === 'own' && !change.typed && !same) ||
      (held.formula === 'shared' && !same) ||
      (!same && read.some((area) => area === undefined || covers(area, source.sheet, change)))
    )
      free = false
    needed.push(same ? { ...change, value: held.value } : change)
  }
  if (
    sheet === undefined ||
    !free ||
    tablesIn(book, sheet.path).some((t) => touches(t, needed) && namedInFormulas(book, t))
  )
    return { kind: 'needs_own_sheet' }
  if (needed.length > 0) {
    write(book, sheet.path, sheet.cells, needed)
    calculateAgain(book)
  }
  return { kind: 'done', workbook: book.save() }
}
export interface Shown {
  readonly from: string
  readonly values: readonly Value[]
}
export function disagreement(book: OfficePackage, all: readonly Shown[]): Disagreement | undefined {
  const sheets = new Map<string, SheetCells | undefined>()
  for (const { from, values } of all) {
    const area = cornerOf(from)
    if (area === undefined || (area.column !== area.lastColumn && area.row !== area.lastRow)) continue
    if (!sheets.has(area.sheet)) sheets.set(area.sheet, sheetAt(book, area.sheet)?.cells)
    const cells = sheets.get(area.sheet),
      across = area.column !== area.lastColumn
    if (cells !== undefined)
      for (const [i, shown] of values.entries()) {
        const row = area.row + (across ? 0 : i),
          column = area.column + (across ? i : 0),
          held = cells.held(row, column).value
        if (!agree(held, shown)) return { cell: cellName(area.sheet, row, column), held, shown }
      }
  }
  return undefined
}

export function readWorkbook(bytes: Uint8Array): (sheet: string, row: number, column: number) => Value {
  const book = OfficePackage.open(bytes),
    sheets = new Map<string, SheetCells | undefined>()
  return (sheet, row, column) => {
    if (!sheets.has(sheet)) sheets.set(sheet, sheetAt(book, sheet)?.cells)
    return sheets.get(sheet)?.held(row, column).value ?? null
  }
}
