import { attribute, at, childrenOf, numberAt, readXml, SheetRows, type Element } from '@office/ooxml'
import type { Cell, Formula, Result, Scalar } from '../model/cell.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { Sheet, Theme } from '../model/workbook.ts'
import { errorIn, numberInDate } from './cell-values.ts'
import { readEscaped } from './escaped-text.ts'
import { areaOf, boxIn, sizeOf } from './places.ts'
import { readFormulaTag, tableText, type FormulaReader } from './read-formulas.ts'
import { readText, type FileText } from './rich-text.ts'

export interface CellSource { readonly texts: readonly FileText[]; readonly theme: Theme; readonly spilling: ReadonlySet<number>; readonly date1904: boolean; readonly formulas: FormulaReader }
export function spillingMarks(metadata: Element | undefined): ReadonlySet<number> {
  const kinds = childrenOf(at(metadata, 'metadataTypes'), 'metadataType').map((t) => attribute(t, 'name'))
  return new Set(childrenOf(at(metadata, 'cellMetadata'), 'bk').flatMap((bk, i) => (childrenOf(bk, 'rc').some((rc) => kinds[(numberAt(rc, 't') ?? 0) - 1] === 'XLDAPR') ? [i + 1] : [])))
}

const tagNumber = (tag: string, name: string): number | undefined => { const text = new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1], n = Number(text); return text === undefined || !Number.isFinite(n) ? undefined : n }
const tagFlag = (tag: string, name: string): boolean => new RegExp(`\\s${name}="(1|true)"`).test(tag)
export function readRowSize(tag: string): LineSize | undefined {
  const size = tagNumber(tag, 'ht'), hidden = tagFlag(tag, 'hidden'), level = tagNumber(tag, 'outlineLevel') ?? 0, folded = tagFlag(tag, 'collapsed'), style = tagFlag(tag, 'customFormat') ? tagNumber(tag, 's') : undefined
  if (size === undefined && !hidden && level === 0 && !folded && style === undefined) return undefined
  return LineSize.parse({ hidden, level, folded, ...(size === undefined ? {} : { size }), ...(style === undefined ? {} : { style }) })
}

interface Seen { readonly value: Scalar; readonly rich: FileText['rich'] }
function valueOf(rows: SheetRows, source: CellSource): Seen | undefined {
  const inline = rows.type === 'inlineStr' ? rows.inline : undefined
  if (inline !== undefined) { const t = readText(readXml(`<is>${inline}</is>`), source.theme); return { value: t.text, rich: t.rich } }
  const text = rows.value
  if (text === undefined) return undefined
  switch (rows.type) {
    case 's': { const t = source.texts[Number(text)]; return { value: t?.text ?? '', rich: t?.rich } }
    case 'str': case 'inlineStr': return { value: readEscaped(text), rich: undefined }
    case 'b': return { value: text.trim() === '1' || text.trim() === 'true', rich: undefined }
    case 'e': return { value: errorIn(text.trim()), rich: undefined }
    case 'd': return { value: numberInDate(text.trim(), source.date1904) ?? readEscaped(text), rich: undefined }
    default: {
      const n = text.trim() === '' ? Number.NaN : Number(text)
      return Number.isFinite(n) ? { value: n, rich: undefined } : undefined
    }
  }
}
interface Master { readonly formula: Formula; readonly row: number; readonly column: number }
interface Waiting { readonly group: string; readonly row: number; readonly column: number; readonly result: Result; readonly style: number }

export function readCells(text: string, sheet: Sheet, source: CellSource): void {
  const rows = new SheetRows(text), masters = new Map<string, Master>(), blanks: Cell[] = [], waiting: Waiting[] = [], blocks: Master[] = []
  const put = (row: number, column: number, cell: Cell): void => { sheet.putCell(rowKey(row), columnKey(column), cell) }
  const withFormula = (result: Result, style: number): void => {
    const { row, column } = rows, words = rows.formula ?? ''
    const keep = (formula: Formula): void => { put(row, column, { typed: null, rich: undefined, formula, result, spilledFrom: undefined, style }) }
    if (rows.plainFormula) { keep(source.formulas.read(words, sheet, row, column, 'plain')); return }
    const tag = readFormulaTag(rows.formulaTag ?? '')
    if (tag.table !== undefined || tag.kind === 'array') {
      const kind = tag.table !== undefined ? 'data_table' : source.spilling.has(rows.meta) ? 'dynamic' : 'array'
      const formula = source.formulas.read(tag.table === undefined ? words : tableText(tag.table), sheet, row, column, kind, tag.area ?? areaOf({ fromRow: row, toRow: row, fromColumn: column, toColumn: column }))
      blocks.push({ formula, row, column })
      keep(formula)
      return
    }
    const master = tag.group === undefined ? undefined : masters.get(tag.group)
    if (tag.group === undefined || words !== '') {
      const formula = source.formulas.read(words, sheet, row, column, 'plain')
      if (tag.group !== undefined && master === undefined) masters.set(tag.group, { formula, row, column })
      keep(formula)
    } else if (master === undefined) waiting.push({ group: tag.group, row, column, result, style })
    else keep(source.formulas.moved(master.formula, sheet, row - master.row, column - master.column))
  }
  for (let kind = rows.next(); kind !== 'end'; kind = rows.next()) {
    if (kind === 'row') {
      const size = readRowSize(rows.rowTag)
      if (size !== undefined) sheet.putRowSize(rowKey(rows.row), size)
      continue
    }
    const { style } = rows, seen = valueOf(rows, source)
    if (rows.hasFormula) withFormula(seen === undefined ? { state: 'missing' } : { state: 'saved', value: seen.value }, style)
    else if (seen === undefined) put(rows.row, rows.column, blanks[style] ??= { typed: null, rich: undefined, formula: undefined, result: undefined, spilledFrom: undefined, style })
    else put(rows.row, rows.column, { typed: seen.value, rich: seen.rich, formula: undefined, result: undefined, spilledFrom: undefined, style })
  }
  for (const { group, row, column, result, style } of waiting) {
    const master = masters.get(group)
    if (master !== undefined) put(row, column, { typed: null, rich: undefined, formula: source.formulas.moved(master.formula, sheet, row - master.row, column - master.column), result, spilledFrom: undefined, style })
  }
  for (const block of blocks) markSpilled(sheet, block)
}
function markSpilled(sheet: Sheet, { formula, row, column }: Master): void {
  const box = formula.area === undefined ? undefined : boxIn(sheet, formula.area)
  if (box === undefined || sizeOf(box) > 2_000_000) return
  for (let r = box.fromRow; r <= box.toRow; r++) {
    const cells = sheet.cellsIn(rowKey(r))
    if (cells === undefined) continue
    for (let c = box.fromColumn; c <= box.toColumn; c++) {
      const cell = cells.get(columnKey(c))
      if (cell === undefined || cell.formula !== undefined) continue
      sheet.putCell(rowKey(r), columnKey(c), { ...cell, typed: null, result: { state: 'saved', value: cell.typed }, spilledFrom: { row: rowKey(row), column: columnKey(column) } })
    }
  }
}
