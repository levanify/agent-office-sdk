import type { RawEdit } from '@office/core'
import type { HtmlCell } from '@office/draw/editor'
import { countedValue } from '../calculator/shown-digits.ts'
import { signs, worked, type Sum } from '../changing/copied.ts'
import { readTyped, type Reading, type Typed } from '../changing/typed-text.ts'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { compact } from '../model/boxes.ts'
import { addAll } from '../model/extremes.ts'
import type { Doubt } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { wordsOfCell } from './cell-words.ts'
import { changeOfCss } from './clipboard-styles.ts'
import { rowsOfText } from './clipboard-text.ts'
import { setCells, setStyle, type PasteHow, type StyleChange, type Written } from './raw-edits.ts'
import type { Spot } from './states/choosing.ts'

export interface Coming { readonly value: Written; readonly style?: StyleChange | undefined; readonly doubt?: Doubt | undefined; readonly shown: string }
export interface Landing { readonly edits: readonly RawEdit[]; readonly rows: number; readonly columns: number; readonly old: readonly string[]; readonly missing: number }
const nothing: { readonly value: { readonly kind: 'skip' }; readonly shown: string } = { value: { kind: 'skip' }, shown: '' }
const readAs = (text: string, reading: Reading, { what }: PasteHow): Typed => { const read = readTyped(text, reading); return what === 'values' && typeof read.value === 'string' && read.value.startsWith('=') ? { value: { kind: 'text', text } } : read }
const readsAsMore = (text: string): boolean => /^[='+-]/.test(text)

export const comingInText = (text: string, reading: Reading, how: PasteHow): readonly (readonly Coming[])[] =>
  rowsOfText(text).map((row) => row.map((shown) => { const { value, format } = readAs(shown, reading, how); return { value, shown, ...(format === undefined ? {} : { style: { numberFormat: format } }) } }))
export const comingInTable = (table: readonly (readonly (HtmlCell | undefined)[])[], reading: Reading, how: PasteHow): readonly (readonly Coming[])[] => table.map((row) => Array.from(row, (cell): Coming => {
  if (cell === undefined) return nothing
  const { text: shown, kept } = cell, known = kept?.value, { value, format } = readAs(shown, reading, how), change = changeOfCss(cell.style), code = kept?.format ?? change['numberFormat'] ?? format
  return { shown, doubt: kept?.state, value: typeof known === 'string' && readsAsMore(known) ? { kind: 'text', text: known } : known ?? value, style: code === undefined ? change : { ...change, numberFormat: code } }
}))

export function landingOf(book: WorkbookReader, sheet: SheetReader, target: Box, given: readonly (readonly Coming[])[], { what = 'everything', swap, skipBlanks, combine }: PasteHow): Landing | undefined {
  const width = given.reduce((most, row) => Math.max(most, row.length), 0), square = given.map((row) => Array.from({ length: width }, (_, i): Coming => row[i] ?? nothing))
  if (given.length === 0 || width === 0) return undefined
  const turned = swap === true ? Array.from({ length: width }, (_, c) => square.map((row): Coming => row[c] ?? nothing)) : square, [first = []] = turned, only: Coming = first[0] ?? nothing, one = turned.length === 1 && first.length === 1
  const cells = (one ? Array.from({ length: target.toRow - target.fromRow + 1 }, () => Array.from({ length: target.toColumn - target.fromColumn + 1 }, () => only)) : turned).map((row) => row.map((cell): Coming => (skipBlanks === true && isBlank(cell) ? nothing : cell)))
  const name = (box: Box): string => `${quotedSheet(sheet.name)}!${writeBox(box)}`, edits: RawEdit[] = []
  if (what !== 'formats') edits.push(setCells(name({ ...target, toRow: target.fromRow, toColumn: target.fromColumn }), cells.map((row, r) => row.map(({ value }, c) => (combine === undefined ? value : workedInto(book, sheet, { row: target.fromRow + r, column: target.fromColumn + c }, value, combine)))), sheet.parts.inputRules.length > 0))
  if (what === 'everything' || what === 'formats') addAll(edits, stylesOf(cells, target, name))
  const doubted = what === 'formats' ? [] : (one ? [only] : turned.flat()).filter((cell) => cell.doubt !== undefined)
  return { edits, rows: cells.length, columns: cells[0]?.length ?? 1, old: doubted.flatMap((cell) => (cell.doubt === 'missing' ? [] : [cell.shown])), missing: doubted.filter((cell) => cell.doubt === 'missing').length }
}
const isBlank = ({ value, doubt }: Coming): boolean => doubt === undefined && (value === null || value === '')
function workedInto(book: WorkbookReader, sheet: SheetReader, spot: Spot, value: Written, by: Sum): Written {
  const coming = value === null || value === '' ? 0 : value, operand = typeof coming === 'number' ? (coming < 0 ? `(${coming})` : String(coming)) : typeof coming === 'string' && coming.startsWith('=') ? `(${coming.slice(1)})` : undefined
  const row = sheet.rows.keyAt(spot.row), column = sheet.columns.keyAt(spot.column), there = row === undefined || column === undefined ? undefined : sheet.cell(row, column), base = countedValue(book, there) ?? 0
  if (operand === undefined) return { kind: 'skip' }
  if (there?.formula !== undefined) return `=(${wordsOfCell(book, sheet, spot).slice(1)})${signs[by]}${operand}`
  if (typeof base !== 'number') return { kind: 'skip' }
  const result = typeof coming === 'number' ? worked(base, coming, by) : undefined
  return typeof result === 'number' ? result : `=${base}${signs[by]}${operand}`
}
function stylesOf(cells: readonly (readonly Coming[])[], at: Box, name: (box: Box) => string): readonly RawEdit[] {
  const styles = new Map<string, StyleChange>(), boxes = new Map<string, Box[]>()
  for (const [r, row] of cells.entries()) for (const [c, { style }] of row.entries()) {
    if (style === undefined || Object.keys(style).length === 0) continue
    const key = JSON.stringify(style), spot = { fromRow: at.fromRow + r, toRow: at.fromRow + r, fromColumn: at.fromColumn + c, toColumn: at.fromColumn + c }, known = boxes.get(key)
    if (known === undefined) { styles.set(key, style); boxes.set(key, [spot]) } else known.push(spot)
  }
  return [...styles].flatMap(([key, style]) => compact(boxes.get(key) ?? []).map((box) => setStyle(name(box), style)))
}
