import { attribute, child, childrenOf, element, elementsOf, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { Value } from './chart-spec.ts'
import { letters, type Column, type TableSource } from './table-layout.ts'

export interface NewCell { readonly row: number; readonly column: number; readonly value: Value; readonly format: string | undefined }
export function cellsOf(columns: readonly Column[], at: Pick<TableSource, 'row' | 'column'>): readonly NewCell[] {
  return columns.flatMap((c, i) => [{ row: at.row, column: at.column + i, value: c.heading, format: undefined }, ...c.values.map((value, j) => ({ row: at.row + 1 + j, column: at.column + i, value, format: typeof value === 'number' ? new Map(c.formats ?? []).get(j) ?? c.format : undefined }))])
}
const inline = (text: string): readonly Element[] => [element('is', {}, [element('t', /^\s|\s$/.test(text) ? { 'xml:space': 'preserve' } : {}, [text])])]
export function cellElement(cell: NewCell, style: string | undefined): Element | undefined {
  const r = `${letters(cell.column)}${cell.row}`, { value } = cell
  if (value === null) return style === undefined ? undefined : element('c', { r, s: style })
  if (typeof value === 'number') return element('c', { r, s: style }, [element('v', {}, [String(value)])])
  return value.startsWith('#') && value.endsWith('!') ? element('c', { r, s: style, t: 'e' }, [element('v', {}, [value])]) : element('c', { r, s: style, t: 'inlineStr' }, inline(value))
}
const place = (r: string | undefined): { readonly row: number; readonly column: number } => {
  const read = /^([A-Z]+)(\d+)$/.exec(r ?? '')
  return { row: Number(read?.[2] ?? 0), column: Array.from(read?.[1] ?? '').reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0) }
}
export interface SheetCells { readonly filled: (row: number, column: number) => boolean; readonly put: (cells: readonly NewCell[], cleared: readonly { readonly row: number; readonly column: number }[], styleOf: (format: string) => string) => { readonly sheet: Element; readonly lostFormula: boolean; readonly changed: boolean } }

export function cellsIn(sheet: Element, strings: readonly string[]): SheetCells {
  const data = child(sheet, 'sheetData') ?? element('sheetData'), rows = new Map(childrenOf(data, 'row').map((row, i) => { const r = Number(attribute(row, 'r') ?? i + 1); return [r, { row, cells: new Map(childrenOf(row, 'c').map((c) => [place(attribute(c, 'r')).column, c])) }] }))
  const at = (row: number, column: number): Element | undefined => rows.get(row)?.cells.get(column)
  const read = (c: Element | undefined): Value => {
    if (c === undefined) return null
    const type = attribute(c, 't'), v = textOf(child(c, 'v'))
    if (type === 'inlineStr') return textOf(child(c, 'is'))
    if (type === 's') return strings[Number(v)] ?? ''
    return v === '' ? null : type === 'str' || type === 'e' || type === 'b' ? v : Number(v)
  }
  return {
    filled: (row, column) => { const c = at(row, column); return c !== undefined && (read(c) !== null || child(c, 'f') !== undefined) },
    put: (cells, cleared, styleOf) => {
      const next = new Map([...rows].map(([r, x]) => [r, { row: x.row, cells: new Map(x.cells) }]))
      let lostFormula = false, changed = false
      const lose = (c: Element | undefined): void => { if (child(c, 'f') !== undefined) lostFormula = true }
      for (const { row, column } of cleared) { const c = at(row, column); if (c === undefined) continue; lose(c); changed = true; next.get(row)?.cells.delete(column) }
      for (const cell of cells) {
        const before = at(cell.row, cell.column), same = read(before) === cell.value || ((read(before) ?? '') === '' && (cell.value ?? '') === '')
        if (same) continue
        lose(before)
        changed = true
        const own = attribute(before, 's'), written = cellElement(cell, own ?? (cell.format === undefined || cell.format === 'General' ? undefined : styleOf(cell.format))), line = next.get(cell.row) ?? { row: element('row', { r: cell.row }), cells: new Map<number, Element>() }
        next.set(cell.row, line)
        if (written === undefined) line.cells.delete(cell.column); else line.cells.set(cell.column, written)
      }
      const all = [...next].sort(([a], [b]) => a - b).map(([r, x]) => withChildren(withAttributes(x.row, { r, spans: undefined }), [...x.cells].sort(([a], [b]) => a - b).map(([, c]) => c)))
      const filled = withChildren(data, all)
      return { lostFormula, changed, sheet: withChildren(sheet, elementsOf(sheet).filter((e) => e.name !== 'dimension').map((e) => (e.name === 'sheetData' ? filled : e))) }
    },
  }
}
