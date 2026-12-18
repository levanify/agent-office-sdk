import { refuse, type Context, type Refusal } from '@office/core'
import { bytesOfText, child, childrenOf, element, elementsOf, flagAt, numberAt, withAttributes, withChildren, type Element } from '@office/ooxml'
import { contentMark } from './encoding.ts'
import { ownId } from './names.ts'

export const rowsOf = (table: Element): readonly Element[] => childrenOf(table, 'a:tr')
export const cellsOf = (row: Element): readonly Element[] => childrenOf(row, 'a:tc')
export const gridOf = (table: Element): readonly Element[] => childrenOf(child(table, 'a:tblGrid'), 'a:gridCol')
export const acrossOf = (cell: Element | undefined): number => numberAt(cell, 'gridSpan') ?? 1
export const downOf = (cell: Element | undefined): number => numberAt(cell, 'rowSpan') ?? 1
export const isCovered = (cell: Element | undefined): boolean => flagAt(cell, 'hMerge') === true || flagAt(cell, 'vMerge') === true

export interface CellRange { readonly top: number; readonly left: number; readonly bottom: number; readonly right: number }
export function rangeNamed(table: Element, name: string): CellRange | Refusal<'invalid'> {
  const rows = rowsOf(table).length, columns = gridOf(table).length
  if (name.trim().toLowerCase() === 'all') return { top: 0, left: 0, bottom: rows - 1, right: columns - 1 }
  const read = /^\s*([A-Za-z]{1,3})(\d{1,5})(?:\s*:\s*([A-Za-z]{1,3})(\d{1,5}))?\s*$/.exec(name)
  if (read === null) return refuse('invalid', `"${name}" is not a cell. Write B2, A1:C3 or all`)
  const letters = (text: string | undefined): number => Array.from((text ?? '').toUpperCase()).reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0) - 1
  const a = { row: Number(read[2]) - 1, column: letters(read[1]) }, b = read[3] === undefined ? a : { row: Number(read[4]) - 1, column: letters(read[3]) }
  const range = { top: Math.min(a.row, b.row), left: Math.min(a.column, b.column), bottom: Math.max(a.row, b.row), right: Math.max(a.column, b.column) }
  return range.top < 0 || range.bottom >= rows || range.right >= columns ? refuse('invalid', `"${name}" is outside this table, which has ${rows} rows and ${columns} columns`) : range
}
export function mapCells(table: Element, change: (cell: Element, row: number, column: number) => Element): Element {
  let row = -1
  return withChildren(table, table.children.map((r) => {
    if (typeof r === 'string' || r.name !== 'a:tr') return r
    row++
    let column = -1
    return withChildren(r, r.children.map((c) => { if (typeof c === 'string' || c.name !== 'a:tc') return c; column++; return change(c, row, column) }))
  }))
}
export function withRows(table: Element, rows: readonly Element[]): Element {
  const others = table.children.filter((c) => typeof c === 'string' || c.name !== 'a:tr')
  return withChildren(table, [...others, ...rows])
}
export function withGrid(table: Element, columns: readonly Element[]): Element {
  return withChildren(table, table.children.map((c) => (typeof c === 'string' || c.name !== 'a:tblGrid' ? c : withChildren(c, [...columns, ...c.children.filter((g) => typeof g === 'string' || g.name !== 'a:gridCol')]))))
}
const name16 = 'http://schemas.microsoft.com/office/drawing/2014/main'
function marked(e: Element, prefix: 'w_x' | 'g_x', context: Pick<Context, 'ids'>): Element {
  const value = String(Number.parseInt(contentMark(bytesOfText(context.ids.next())).slice(0, 8), 16)), column = prefix === 'g_x'
  const ext = element('a:extLst', {}, [element('a:ext', { uri: column ? '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}' : '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}' }, [element(column ? 'a16:colId' : 'a16:rowId', { 'xmlns:a16': name16, val: value })])])
  return withAttributes(withChildren(e, [...elementsOf(e).filter((c) => c.name !== 'a:extLst'), ext]), { [ownId]: `${prefix}${value}` })
}
export const newRow = (height: number, cells: readonly Element[], context: Pick<Context, 'ids'>): Element => marked(element('a:tr', { h: height }, cells), 'w_x', context)
export const newColumn = (width: number, context: Pick<Context, 'ids'>): Element => marked(element('a:gridCol', { w: width }), 'g_x', context)

export const bareCell = (like: Element | undefined): Element => {
  const body = child(like, 'a:txBody'), first = childrenOf(body, 'a:p')[0], run = first === undefined ? undefined : child(elementsOf(first).find((e) => e.name === 'a:r' || e.name === 'a:fld'), 'a:rPr'), end = run === undefined ? child(first, 'a:endParaRPr') : { ...run, name: 'a:endParaRPr' }
  const text = element('a:txBody', {}, [child(body, 'a:bodyPr') ?? element('a:bodyPr'), child(body, 'a:lstStyle') ?? element('a:lstStyle'), element('a:p', {}, [child(first, 'a:pPr'), end ?? element('a:endParaRPr', { lang: 'en-US' })])])
  return element('a:tc', {}, [text, child(like, 'a:tcPr') ?? element('a:tcPr')])
}
export const span = (cell: Element, across: number, down: number, hidden: { readonly across: boolean; readonly down: boolean }): Element => withAttributes(cell, { gridSpan: across > 1 ? across : undefined, rowSpan: down > 1 ? down : undefined, hMerge: hidden.across ? '1' : undefined, vMerge: hidden.down ? '1' : undefined })
