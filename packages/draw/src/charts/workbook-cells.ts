import { attribute, child, childrenOf, element, elementsOf, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { errorTexts } from './chart-rules.data.ts'
import type { Value } from './chart-spec.ts'
import { letters } from './table-layout.ts'

export interface NewCell { readonly row: number; readonly column: number; readonly value: Value; readonly words: boolean; readonly format: string | undefined }
const inline = (text: string): readonly Element[] => [element('is', {}, [element('t', /^\s|\s$/.test(text) ? { 'xml:space': 'preserve' } : {}, [text])])]
function cellElement({ row, column, value, words }: NewCell, style: string | undefined): Element | undefined {
  const r = `${letters(column)}${row}`
  if (value === null) return style === undefined ? undefined : element('c', { r, s: style })
  if (typeof value === 'number') return element('c', { r, s: style }, [element('v', {}, [String(value)])])
  return !words && errorTexts.has(value) ? element('c', { r, s: style, t: 'e' }, [element('v', {}, [value])]) : element('c', { r, s: style, t: 'inlineStr' }, inline(value))
}
const place = (r: string | undefined): { readonly row: number; readonly column: number } => {
  const read = /^([A-Z]+)(\d+)$/.exec(r ?? '')
  return { row: Number(read?.[2] ?? 0), column: Array.from(read?.[1] ?? '').reduce((sum, c) => sum * 26 + c.charCodeAt(0) - 64, 0) }
}
export interface HeldCell { readonly value: Value; readonly formula: 'none' | 'own' | 'shared' }
export interface Put extends NewCell { readonly reformat: boolean; readonly gone: boolean }
export interface SheetCells {
  readonly held: (row: number, column: number) => HeldCell
  readonly put: (cells: readonly Put[], styleOf: (format: string | undefined, like: string | undefined) => string) => { readonly sheet: Element; readonly lostFormula: boolean }
}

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
    held: (row, column) => { const c = at(row, column), f = child(c, 'f'); return { value: read(c), formula: f === undefined ? 'none' : attribute(f, 't') === undefined || attribute(f, 't') === 'normal' ? 'own' : 'shared' } },
    put: (cells, styleOf) => {
      const next = new Map([...rows].map(([r, x]) => [r, { row: x.row, cells: new Map(x.cells) }]))
      let lostFormula = false
      for (const cell of cells) {
        const before = at(cell.row, cell.column), own = attribute(before, 's'), same = before !== undefined && !cell.gone && read(before) === cell.value, line = next.get(cell.row) ?? { row: element('row', { r: cell.row }), cells: new Map<number, Element>() }
        const style = cell.value === null || (!cell.reformat && before !== undefined) || (cell.format === undefined && own === undefined) ? own : styleOf(cell.format, own)
        if (!same && child(before, 'f') !== undefined) lostFormula = true
        const written = same ? withAttributes(before, { s: style }) : cell.gone ? undefined : cellElement(cell, style)
        if (written !== undefined) { line.cells.set(cell.column, written); next.set(cell.row, line) } else line.cells.delete(cell.column)
      }
      const all = [...next].sort(([a], [b]) => a - b).map(([r, x]) => withChildren(withAttributes(x.row, { r, spans: undefined }), [...x.cells].sort(([a], [b]) => a - b).map(([, c]) => c))), filled = withChildren(data, all)
      return { lostFormula, sheet: withChildren(sheet, elementsOf(sheet).filter((e) => e.name !== 'dimension').map((e) => (e.name === 'sheetData' ? filled : e))) }
    },
  }
}
