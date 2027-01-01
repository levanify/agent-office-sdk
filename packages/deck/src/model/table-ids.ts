import { Result } from 'effect'
import { readAs } from '@office/core'
import { at, childrenOf, elementsOf, isElement, withAttributes, type Element } from '@office/ooxml'
import { TableColumnId, TableRowId } from './ids.ts'
import { ownId } from './names.ts'

export const tableIn = (shape: Element | undefined): Element | undefined =>
  at(shape, 'a:graphic', 'a:graphicData', 'a:tbl')
export function changeTable(shape: Element, change: (table: Element) => Element): Element {
  const inside = (e: Element, path: readonly string[]): Element => ({
    ...e,
    children: e.children.map((c) =>
      !isElement(c) || c.name !== path[0] ? c : path.length === 1 ? change(c) : inside(c, path.slice(1)),
    ),
  })
  return inside(shape, ['a:graphic', 'a:graphicData', 'a:tbl'])
}
function officeNumber(e: Element, name: string): string | undefined {
  for (const ext of elementsOf(at(e, 'a:extLst') ?? { name: '', attributes: {}, children: [] }))
    for (const inside of elementsOf(ext))
      if (inside.name.endsWith(`:${name}`)) return inside.attributes['val']?.replace(/[^0-9A-Za-z]/g, '')
  return undefined
}
export interface KnownTable {
  readonly rows: readonly string[]
  readonly columns: readonly string[]
}
export function withTableIds(shape: Element, known: KnownTable | undefined): Element {
  const here = shape.name === 'p:graphicFrame' ? tableIn(shape) : undefined
  if (here === undefined) return shape
  const saved =
    known !== undefined &&
    known.rows.length === childrenOf(here, 'a:tr').length &&
    known.columns.length === childrenOf(at(here, 'a:tblGrid'), 'a:gridCol').length
      ? known
      : undefined
  const used = new Set<string>()
  const named = (e: Element, prefix: 'w_' | 'g_', number: number): Element => {
    const before = (prefix === 'w_' ? saved?.rows : saved?.columns)?.[number - 1],
      office = officeNumber(e, prefix === 'w_' ? 'rowId' : 'colId')
    let kept =
      before ??
      (office === undefined || office === '' || used.has(`${prefix}x${office}`)
        ? `${prefix}${number}`
        : `${prefix}x${office}`)
    while (used.has(kept)) kept = `${kept}b`
    used.add(kept)
    return withAttributes(e, { [ownId]: kept })
  }
  return changeTable(shape, (table) => {
    let row = 0
    return {
      ...table,
      children: table.children.map((c) => {
        if (!isElement(c)) return c
        if (c.name === 'a:tr') return named(c, 'w_', ++row)
        if (c.name !== 'a:tblGrid') return c
        let column = 0
        return {
          ...c,
          children: c.children.map((g) => (isElement(g) && g.name === 'a:gridCol' ? named(g, 'g_', ++column) : g)),
        }
      }),
    }
  })
}
export const rowIds = (table: Element): readonly TableRowId[] =>
  elementsOf(table).flatMap((e) => {
    const id = e.name === 'a:tr' ? readAs(TableRowId, e.attributes[ownId]) : undefined
    return id !== undefined && Result.isSuccess(id) ? [id.success] : []
  })
export const columnIds = (table: Element): readonly TableColumnId[] =>
  elementsOf(at(table, 'a:tblGrid') ?? table).flatMap((e) => {
    const id = e.name === 'a:gridCol' ? readAs(TableColumnId, e.attributes[ownId]) : undefined
    return id !== undefined && Result.isSuccess(id) ? [id.success] : []
  })
