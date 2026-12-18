import { attribute, child, childrenOf, elementsOf, withAttributes, withChildren, type Element, type OfficePackage } from '@office/ooxml'
import type { CellChange } from './cells-to-change.ts'
import { cellsIn as cornerOf, type Corner } from './table-place.ts'

export interface TableFound { readonly id: string; readonly path: string; readonly tree: Element; readonly area: Corner }
export const tablesIn = (book: OfficePackage, sheet: string): readonly TableFound[] => book.relations(sheet).filter((r) => r.type.endsWith('/table')).flatMap((r) => {
  const tree = book.xml(r.target), area = cornerOf(`x!${attribute(tree, 'ref') ?? ''}`)
  return tree === undefined || area === undefined ? [] : [{ id: r.id, path: r.target, tree, area }]
})
const isHeading = ({ tree, area }: TableFound, c: CellChange): boolean => attribute(tree, 'headerRowCount') !== '0' && c.row === area.row && c.column >= area.column && c.column <= area.lastColumn
export const touches = (table: TableFound, changes: readonly CellChange[]): boolean => changes.some((c) => isHeading(table, c))
export function namedInFormulas(book: OfficePackage, { tree }: TableFound): boolean {
  const name = `${attribute(tree, 'displayName') ?? attribute(tree, 'name') ?? ''}`.toLowerCase()
  return name !== '' && book.paths.some((p) => /(^|\/)(worksheets\/[^/]*|workbook|tables\/[^/]*)\.xml$/.test(p) && (book.text(p) ?? '').replace(/(?:displayName|name)="[^"]*"/g, '').toLowerCase().includes(name))
}
export function tableAfter(table: TableFound, changes: readonly CellChange[]): Element | undefined {
  const { tree, area } = table, said = new Map(changes.flatMap((c) => (isHeading(table, c) ? [[c.column - area.column, c.value === null ? '' : String(c.value)] as const] : [])))
  if (said.size === 0) return tree
  const columns = childrenOf(child(tree, 'tableColumns'), 'tableColumn').map((column, i) => (said.has(i) ? withAttributes(column, { name: said.get(i) }) : column)), names = columns.map((c) => attribute(c, 'name')?.toLowerCase() ?? '')
  return names.includes('') || new Set(names).size < names.length ? undefined : withChildren(tree, elementsOf(tree).map((e) => (e.name === 'tableColumns' ? withChildren(e, columns) : e)))
}
