import type { OfficePackage } from '../package/office-package.ts'
import { withoutChoices } from '../xml/choices.ts'
import { attribute, child, childrenOf, elementsOf, numberAt, textOf, type Element } from '../xml/element.ts'
import { found, type Fault, type Found } from './fault.ts'
import { lettersToNumber } from './sheet-rows.ts'
import { relationName } from './package-relations.ts'
import { checkCells, type SheetNumbers } from './worksheet-rules.ts'

type Read = (path: string) => { readonly tree: Element; readonly text: string } | undefined
const repeated = (all: readonly string[]): readonly string[] => [...new Set(all.filter((x, i) => all.indexOf(x) !== i))]
const twice = (kind: Found['kind'], what: string, all: readonly (string | undefined)[]): readonly Found[] => {
  const seen = new Set<string>(), again = new Set<string>()
  for (const x of all) { if (x === undefined) continue; if (seen.has(x)) again.add(x); seen.add(x) }
  return [...again].map((x) => found(kind, `${what} ${x}`, `Two have the same ${what}`))
}
const badSheetName = /[\\/?*[\]:]|^'|'$/
export function checkWorkbook(pkg: OfficePackage, path: string, read: Read, unchanged: (path: string) => boolean): readonly Fault[] {
  const book = read(path), faults: Fault[] = [], add = (part: string, list: readonly Found[]): void => { for (const f of list) faults.push({ ...f, part }) }
  if (book === undefined) return faults
  const relations = pkg.relations(path), one = (kind: string): string | undefined => relations.find((r) => relationName(r) === kind && !r.external)?.target, tree = (kind: string): Element | undefined => { const p = one(kind); return p === undefined ? undefined : read(p)?.tree }
  const styled = tree('styles'), styles = styled === undefined ? undefined : withoutChoices(styled), texts = tree('sharedStrings'), metadata = tree('sheetMetadata'), sheets = childrenOf(child(book.tree, 'sheets'), 'sheet'), stylesPath = one('styles'), chain = one('calcChain')
  const count = (parent: Element | undefined, list: string, item: string): number => childrenOf(child(parent, list), item).length
  const numbers: SheetNumbers = { styles: styles === undefined ? 1 : count(styles, 'cellXfs', 'xf'), looks: count(styles, 'dxfs', 'dxf'), texts: texts === undefined ? 0 : childrenOf(texts, 'si').length, marks: count(metadata, 'cellMetadata', 'bk') }
  add(path, bookFaults(book.tree, sheets))
  if (styles !== undefined && stylesPath !== undefined) add(stylesPath, styleFaults(styles))
  if (texts !== undefined) add(one('sharedStrings') ?? '', statedCounts(texts))
  const tables: { readonly part: string; readonly id: string | undefined; readonly name: string }[] = [], formulas = new Set<string>()
  for (const s of sheets) {
    const part = relations.find((r) => r.id === attribute(s, 'r:id'))?.target, sheet = part === undefined ? undefined : read(part)
    if (part === undefined || sheet === undefined) { add(path, [found('missing part', attribute(s, 'name') ?? '', 'This sheet has no part')]); continue }
    const result = checkCells(sheet.text, sheet.tree, numbers, unchanged(part))
    add(part, result.faults)
    if (chain !== undefined) for (const at of result.formulas) formulas.add(`${attribute(s, 'sheetId') ?? ''}!${at}`)
    for (const r of pkg.relations(part)) {
      if (relationName(r) !== 'table') continue
      const table = read(r.target)
      if (table === undefined) continue
      tables.push({ part: r.target, id: attribute(table.tree, 'id'), name: (attribute(table.tree, 'displayName') ?? '').toLowerCase() })
      add(r.target, tableFaults(table.tree, result.texts, (n) => { const si = texts === undefined ? undefined : childrenOf(texts, 'si')[n]; return si === undefined ? undefined : plainText(si) }))
    }
  }
  for (const id of repeated(tables.flatMap((t) => t.id ?? []))) add(tables.find((t) => t.id === id)?.part ?? '', [found('same id', `table ${id}`, 'Two tables have the same ID')])
  const names = childrenOf(child(book.tree, 'definedNames'), 'definedName').filter((n) => attribute(n, 'localSheetId') === undefined).map((n) => (attribute(n, 'name') ?? '').toLowerCase())
  for (const name of repeated([...tables.map((t) => t.name), ...names.filter((n) => tables.some((t) => t.name === n))])) add(tables.find((t) => t.name === name)?.part ?? '', [found('same name', 'table', 'Two tables or names have the same name')])
  if (chain !== undefined) add(chain, chainFaults(read(chain)?.tree, formulas))
  return faults
}
const plainText = (si: Element): string => { const runs = childrenOf(si, 'r'); return runs.length === 0 ? textOf(child(si, 't')) : runs.map((r) => textOf(child(r, 't'))).join('') }

function bookFaults(book: Element, sheets: readonly Element[]): readonly Found[] {
  const names = childrenOf(child(book, 'definedNames'), 'definedName'), views = childrenOf(child(book, 'bookViews'), 'workbookView')
  return [
    ...twice('same name', 'sheet name', sheets.map((s) => attribute(s, 'name')?.toLowerCase())), ...twice('same id', 'sheetId', sheets.map((s) => attribute(s, 'sheetId'))), ...twice('same relation id', 'r:id', sheets.map((s) => attribute(s, 'r:id'))),
    ...sheets.filter((s) => { const name = attribute(s, 'name') ?? ''; return name === '' || name.length > 31 || badSheetName.test(name) }).map((s) => found('bad name', `sheet ${attribute(s, 'sheetId') ?? ''}`, 'Excel does not allow this name for a sheet')),
    ...(sheets.some((s) => (attribute(s, 'state') ?? 'visible') === 'visible') ? [] : [found('missing element', 'sheets', 'A workbook needs one visible sheet')]),
    ...twice('same name', 'defined name', names.map((n) => `${(attribute(n, 'name') ?? '').toLowerCase()}|${attribute(n, 'localSheetId') ?? ''}`)),
    ...names.filter((n) => (numberAt(n, 'localSheetId') ?? 0) >= sheets.length).map(() => found('number out of range', 'localSheetId', 'This name belongs to a sheet that is not there')),
    ...names.filter((n) => textOf(n).trim() === '').map(() => found('missing element', 'definedName', 'This name means nothing')),
    ...views.filter((v) => Math.max(numberAt(v, 'activeTab') ?? 0, numberAt(v, 'firstSheet') ?? 0) >= sheets.length).map(() => found('number out of range', 'activeTab', 'The open sheet is not there')),
  ]
}
const statedCounts = (texts: Element): readonly Found[] => { const said = numberAt(texts, 'uniqueCount'), is = childrenOf(texts, 'si').length; return said === undefined || said === is ? [] : [found('facts disagree', 'uniqueCount', 'It says another number of texts than it has')] }
const firstOwnFormat = 164
function styleFaults(styles: Element): readonly Found[] {
  const list = (name: string, item: string): readonly Element[] => childrenOf(child(styles, name), item), formats = list('numFmts', 'numFmt'), sizes = { fontId: list('fonts', 'font').length, fillId: list('fills', 'fill').length, borderId: list('borders', 'border').length, xfId: list('cellStyleXfs', 'xf').length }
  const ids = new Set(formats.map((f) => numberAt(f, 'numFmtId'))), all = [...list('cellXfs', 'xf'), ...list('cellStyleXfs', 'xf')]
  return [
    ...twice('same id', 'numFmtId', formats.map((f) => attribute(f, 'numFmtId'))), ...twice('same name', 'cell style', list('cellStyles', 'cellStyle').map((s) => attribute(s, 'name'))),
    ...elementsOf(styles).filter((e) => attribute(e, 'count') !== undefined && numberAt(e, 'count') !== elementsOf(e).length).map((e) => found('facts disagree', e.name, 'It says another number than it has')),
    ...all.flatMap((xf, i) => Object.entries(sizes).filter(([name, size]) => (numberAt(xf, name) ?? 0) >= Math.max(1, size)).map(([name]) => found('number out of range', `${name} in xf ${i}`, 'It names something that is not there'))),
    ...all.filter((xf) => (numberAt(xf, 'numFmtId') ?? 0) >= firstOwnFormat && !ids.has(numberAt(xf, 'numFmtId'))).map(() => found('number out of range', 'numFmtId', 'It uses a number format that is not there')),
    ...(list('fills', 'fill').length === 1 ? [found('missing element', 'fills', 'The first two fills belong to Excel')] : []),
  ]
}
const unmarked = (name: string): string => name.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16))).replaceAll('\r\n', '\n')
function tableFaults(table: Element, texts: ReadonlyMap<string, string>, shared: (n: number) => string | undefined): readonly Found[] {
  const columns = childrenOf(child(table, 'tableColumns'), 'tableColumn'), m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(attribute(table, 'ref') ?? ''), filter = child(table, 'autoFilter'), names = columns.map((c) => attribute(c, 'name') ?? '')
  if (m === null) return [found('bad place', 'ref', 'A table needs a range')]
  const from = letters(m[1] ?? ''), to = letters(m[3] ?? ''), row = Number(m[2]), headings = (numberAt(table, 'headerRowCount') ?? 1) > 0
  return [
    ...twice('same name', 'column', names.map((n) => n.toLowerCase())), ...twice('same id', 'column ID', columns.map((c) => attribute(c, 'id'))),
    ...(to - from + 1 === columns.length ? [] : [found('facts disagree', 'tableColumns', 'The range has another number of columns')]), ...(numberAt(child(table, 'tableColumns'), 'count') === columns.length ? [] : [found('facts disagree', 'count', 'It says another number of columns than it has')]),
    ...(/^[A-Za-z_\\\u0080-\uffff][\w.\\\u0080-\uffff]*$/.test(attribute(table, 'displayName') ?? '') ? [] : [found('bad name', 'displayName', 'Excel does not allow this name for a table')]),
    ...(filter !== undefined && !(attribute(filter, 'ref') ?? '').startsWith(`${m[1] ?? ''}${m[2] ?? ''}`) ? [found('facts disagree', 'autoFilter', 'The filter stands somewhere else than the table')] : []),
    ...(headings ? names.filter((name, i) => { const said = texts.get(`${row}:${from + i}`), text = said?.startsWith('#') === true ? shared(Number(said.slice(1))) : said; return text === undefined || unmarked(text) !== unmarked(name) }).map(() => found('facts disagree', 'tableColumn', 'The heading in the cell is not the name of the column')) : []),
  ]
}
const letters = (text: string): number => lettersToNumber(text, 0, text.length)
function chainFaults(chain: Element | undefined, formulas: ReadonlySet<string>): readonly Found[] {
  let sheet = ''
  const missing = childrenOf(chain, 'c').filter((c) => { sheet = attribute(c, 'i') ?? sheet; return attribute(c, 'a') !== '1' && !formulas.has(`${sheet}!${attribute(c, 'r') ?? ''}`) })
  return missing.length === 0 ? [] : [found('facts disagree', 'calcChain', `${missing.length} cells in the order of calculation have no formula`)]
}
