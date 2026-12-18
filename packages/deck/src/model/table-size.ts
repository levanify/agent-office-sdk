import { child, childrenOf, isElement, numberAt, withAttributes, withChildren, type Element } from '@office/ooxml'
import { toPoints } from './ids.ts'

export function resizedTable(table: Element, across: number, down: number): Element {
  const scaled = (e: Element, name: string, by: number): Element => withAttributes(e, { [name]: Math.round((numberAt(e, name) ?? 0) * by) })
  return withChildren(table, table.children.map((c) => (!isElement(c) ? c : c.name === 'a:tr' ? scaled(c, 'h', down) : c.name !== 'a:tblGrid' ? c : withChildren(c, c.children.map((g) => (isElement(g) && g.name === 'a:gridCol' ? scaled(g, 'w', across) : g))))))
}
export const columnWidths = (table: Element): readonly number[] => childrenOf(child(table, 'a:tblGrid'), 'a:gridCol').map((g) => toPoints(numberAt(g, 'w') ?? 0))
export const rowHeights = (table: Element): readonly number[] => childrenOf(table, 'a:tr').map((r) => toPoints(numberAt(r, 'h') ?? 0))
