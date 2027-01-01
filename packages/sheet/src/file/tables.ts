import { ownData } from '@office/core'
import { largest } from '../model/extremes.ts'
import {
  attribute,
  child,
  childrenOf,
  element,
  flagAt,
  numberAt,
  orderOf,
  textOf,
  withAttributes,
  withChild,
  without,
  type Element,
} from '@office/ooxml'
import { columnFormula } from '../calculator/column-formula.ts'
import { storeFormula } from '../calculator/formula-text.ts'
import { span } from '../model/boxes.ts'
import { tableBox } from '../model/table-area.ts'
import { columnKey } from '../model/ids.ts'
import { Table } from '../model/sheet-parts.ts'
import { readEscaped, writeEscapedName } from './escaped-text.ts'
import type { RuleLook } from './read-styles.ts'
import type { RuleLooks } from './format-rules.ts'
import { filterMeaning, readFilter, writeFilter } from './filters.ts'
import { areaIn, boxIn, refOf, type View } from './places.ts'
import { writtenFormula, type FormulaReader } from './read-formulas.ts'
import { given } from './sheet-source.ts'
import type { Sheet } from '../model/workbook.ts'
const ownTable = ownData(Table)

export function readTable(
  tree: Element,
  part: string,
  sheet: Sheet,
  formulas: FormulaReader,
  styles: readonly RuleLook[],
): Table | undefined {
  const area = areaIn(attribute(tree, 'ref')),
    look = child(tree, 'tableStyleInfo')
  if (area === undefined) return undefined
  const formula = (e: Element | undefined, at: number): unknown =>
    e === undefined
      ? undefined
      : formulas.stored(textOf(e), sheet, { ...area, fromColumn: columnKey(area.fromColumn + at) })
  const total = (c: Element): string | undefined => {
    const label = attribute(c, 'totalsRowLabel')
    return attribute(c, 'totalsRowFunction') ?? (label === undefined ? undefined : readEscaped(label))
  }
  const columns = childrenOf(child(tree, 'tableColumns'), 'tableColumn').map((c, i) => ({
    column: columnKey(area.fromColumn + i),
    name: readEscaped(attribute(c, 'name') ?? ''),
    ...given('total', total(c)),
    ...given('totalFormula', formula(child(c, 'totalsRowFormula'), i)),
    ...given('formula', formula(child(c, 'calculatedColumnFormula'), i)),
  }))
  return ownTable({
    id: `b_${numberAt(tree, 'id') ?? 0}`,
    name: readEscaped(attribute(tree, 'displayName') ?? attribute(tree, 'name') ?? ''),
    area,
    headings: (numberAt(tree, 'headerRowCount') ?? 1) > 0,
    totals: (numberAt(tree, 'totalsRowCount') ?? 0) > 0,
    columns,
    ...given('filter', readFilter(child(tree, 'autoFilter'), styles)),
    ...given('look', attribute(look, 'name')),
    firstColumn: flagAt(look, 'showFirstColumn') ?? false,
    lastColumn: flagAt(look, 'showLastColumn') ?? false,
    rowStripes: flagAt(look, 'showRowStripes') ?? false,
    columnStripes: flagAt(look, 'showColumnStripes') ?? false,
    part,
  })
}

const totalFunctions: ReadonlySet<string> = new Set([
  'none',
  'sum',
  'min',
  'max',
  'average',
  'count',
  'countNums',
  'stdDev',
  'var',
  'custom',
])
function calculated(view: View, table: Table, { column, formula }: Table['columns'][number]): string | undefined {
  if (formula !== undefined) return writtenFormula(formula, view)
  const here = tableBox(view.sheet, table),
    found =
      here === undefined ? undefined : columnFormula(view.book, view.sheet, column, span(here.firstData, here.lastData))
  return found === undefined ? undefined : writtenFormula(storeFormula(found.formula), view)
}
export const tableMeaning = (view: View, table: Table): unknown => ({
  ...table,
  id: undefined,
  part: undefined,
  area: refOf(view.sheet, table.area),
  names: headingNames(view, table),
  filter: table.filter === undefined ? undefined : filterMeaning(table.filter, view),
  columns: table.columns.map((c) => ({
    ...c,
    column: view.sheet.columns.positionOf(c.column),
    formula: calculated(view, table, c),
    totalFormula: writtenFormula(c.totalFormula, view),
  })),
})
export function headingNames({ sheet }: View, table: Table): readonly string[] {
  const used = new Set<string>()
  return table.columns.map((c, i) => {
    const cell = table.headings ? sheet.cell(table.area.fromRow, c.column) : undefined,
      shown = typeof cell?.typed === 'string' && cell.typed !== '' ? cell.typed : c.name
    let name = shown === '' ? `Column${i + 1}` : shown
    for (let n = 2; used.has(name.toLowerCase()); n++) name = `${shown}${n}`
    used.add(name.toLowerCase())
    return name
  })
}
const order = (): readonly string[] => orderOf('s:CT_Table'),
  columnOrder = (): readonly string[] => orderOf('s:CT_TableColumn')
function onlyDeclared(e: Element, outer: ReadonlySet<string>): Element {
  const names = Object.keys(e.attributes),
    known = new Set([...outer, ...names.flatMap((name) => (name.startsWith('xmlns:') ? [name.slice(6)] : []))]),
    isKnown = (name: string): boolean =>
      !name.includes(':') || name.startsWith('xmlns:') || known.has(name.slice(0, name.indexOf(':')))
  return {
    ...e,
    attributes: Object.fromEntries(Object.entries(e.attributes).filter(([name]) => isKnown(name))),
    children: e.children.map((c) => (typeof c === 'string' ? c : onlyDeclared(c, known))),
  }
}
export function writeTable(
  view: View,
  table: Table,
  old: Element | undefined,
  id: number,
  looks: RuleLooks,
): Element | undefined {
  const ref = refOf(view.sheet, table.area),
    box = boxIn(view.sheet, table.area)
  if (ref === undefined || box === undefined) return undefined
  const names = headingNames(view, table),
    was = childrenOf(child(old, 'tableColumns'), 'tableColumn'),
    byName = new Map(was.map((c): readonly [string, Element] => [readEscaped(attribute(c, 'name') ?? ''), c]))
  const used = new Set<number>(),
    oldIds = was.map((c) => numberAt(c, 'id') ?? 0)
  const columns = table.columns.map((c, i) => {
    const base =
      byName.get(names[i] ?? '') ?? byName.get(c.name) ?? (was.length === table.columns.length ? was[i] : undefined)
    let number = numberAt(base, 'id') ?? largest(oldIds, 0) + 1
    while (used.has(number)) number++
    used.add(number)
    const label = c.total === undefined || totalFunctions.has(c.total) ? undefined : c.total,
      formula = calculated(view, table, c),
      total = writtenFormula(c.totalFormula, view)
    const next = withAttributes(
      without(base ?? element('tableColumn'), 'calculatedColumnFormula', 'totalsRowFormula'),
      {
        id: number,
        name: writeEscapedName(names[i] ?? c.name),
        totalsRowLabel: label === undefined ? undefined : writeEscapedName(label),
        totalsRowFunction: label === undefined ? c.total : undefined,
      },
    )
    const withOwn =
      formula === undefined ? next : withChild(next, element('calculatedColumnFormula', {}, [formula]), columnOrder())
    return total === undefined ? withOwn : withChild(withOwn, element('totalsRowFormula', {}, [total]), columnOrder())
  })
  const xmlns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    filter = table.filter === undefined ? undefined : writeFilter(table.filter, view, looks)
  const base = withAttributes(without(old ?? element('table', { xmlns, id }), 'autoFilter'), {
    id,
    name: writeEscapedName(table.name),
    displayName: writeEscapedName(table.name),
    ref,
    headerRowCount: table.headings ? undefined : 0,
    totalsRowCount: table.totals ? 1 : undefined,
    totalsRowShown: table.totals ? undefined : false,
  })
  const listed = withChild(base, element('tableColumns', { count: columns.length }, columns), order())
  const look = element('tableStyleInfo', {
    name: table.look === '' ? undefined : table.look,
    showFirstColumn: table.firstColumn,
    showLastColumn: table.lastColumn,
    showRowStripes: table.rowStripes,
    showColumnStripes: table.columnStripes,
  })
  const styled =
    table.look === undefined && child(old, 'tableStyleInfo') === undefined ? listed : withChild(listed, look, order())
  if (filter === undefined) return styled
  return withChild(styled, old === undefined ? onlyDeclared(filter, new Set(['xml'])) : filter, order())
}
