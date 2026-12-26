import { bytesOfText, readXml, tagEnd, withAttributes, writeXml, type Element } from '@office/ooxml'
import { columnLetters } from '../model/address.ts'
import { pictureIn, shownValue, type Cell, type CellPicture } from '../model/cell.ts'
import { columnKey, rowKey, type ColumnKey, type RowKey, type SheetId } from '../model/ids.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import { sameSize } from './column-sizes.ts'
import { OldCells, type OldRow } from './old-cells.ts'
import type { View } from './places.ts'
import { sameCell } from './same-cells.ts'
import type { SharedTexts } from './shared-texts.ts'
import { FormulaWriter } from './write-formula.ts'
import { valueOf } from './write-value.ts'

export interface CellWriting {
  readonly texts: SharedTexts
  readonly styleNumber: (n: number) => number
  readonly calculationMark: () => number
  readonly blockedMark: (row: number, column: number) => number | undefined
  readonly spillMark: () => number
  readonly pictureMark: (picture: CellPicture) => number | undefined
  readonly leaving: (sheet: SheetId, row: number, column: number, cell: Cell) => Cell
}
const mostPieces = 4_096
class Pieces {
  readonly #text: string
  readonly #joined: Uint8Array[] = []
  #done: string[] = []
  #from = 0
  #to = 0
  constructor(text: string) {
    this.#text = text
  }
  keep(from: number, to: number): void {
    if (from === this.#to) {
      this.#to = to
      return
    }
    this.#flush()
    this.#from = from
    this.#to = to
  }
  write(text: string): void {
    this.#flush()
    this.#add(text)
  }
  #add(text: string): void {
    this.#done.push(text)
    if (this.#done.length >= mostPieces) this.#join()
  }
  #join(): void {
    if (this.#done.length > 0) this.#joined.push(bytesOfText(this.#done.join('')))
    this.#done = []
  }
  #flush(): void {
    if (this.#to > this.#from) this.#add(this.#text.slice(this.#from, this.#to))
    this.#from = 0
    this.#to = 0
  }
  joined(): readonly Uint8Array[] {
    this.#flush()
    this.#join()
    return this.#joined
  }
}

const placed = (tag: string, ref: string | number): string =>
  /\sr="[^"]*"/.test(tag) ? tag.replace(/\sr="[^"]*"/, ` r="${ref}"`) : tag.replace(/^<(row|c)/, `<$1 r="${ref}"`)
function withSize(row: Element, size: LineSize | undefined, style: (n: number) => number): Element {
  const own = size?.style === undefined ? undefined : style(size.style)
  return withAttributes(row, {
    ht: size?.size,
    customHeight: size?.size === undefined || size.measured === true ? undefined : true,
    hidden: size?.hidden === true ? true : undefined,
    outlineLevel: size === undefined || size.level === 0 ? undefined : size.level,
    collapsed: size?.folded === true ? true : undefined,
    s: own,
    customFormat: own === undefined ? undefined : true,
  })
}
function rowTag(
  position: number,
  size: LineSize | undefined,
  old: string | undefined,
  sameSizes: boolean,
  style: (n: number) => number,
): string {
  const base =
    old === undefined
      ? { name: 'row', attributes: { r: String(position) }, children: [] }
      : readXml(`${old.replace(/(?<!\s)\s*\/?>$/, '').replace(/\sspans="[^"]*"/, '')}/>`)
  return placed(writeXml(sameSizes ? base : withSize(base, size, style), false), position)
}

interface PlacedCell {
  readonly at: number
  readonly column: ColumnKey
  readonly index: number
}
interface PlacedRow {
  readonly position: number
  readonly key: RowKey
  readonly old: OldRow | undefined
  readonly size: LineSize | undefined
  readonly cells: readonly PlacedCell[]
  readonly again: (() => readonly PlacedCell[]) | undefined
  readonly same: boolean
  readonly formulasMoved: boolean
}
export interface WrittenCells {
  readonly bytes: readonly Uint8Array[]
  readonly from: number
  readonly to: number
  readonly dimension: string
  readonly formulasMoved: boolean
}

export function writeCells(now: View, before: View, text: string, writing: CellWriting): WrittenCells | undefined {
  const old = new OldCells(text),
    out = new Pieces(text),
    formulas = new FormulaWriter(now, writing.spillMark),
    { rows, formulasMoved, same } = placedRows(now, before, old, writing)
  if (same) return undefined
  for (const row of rows)
    writeRow(
      row,
      text,
      old,
      out,
      (column, at) => {
        const cell = now.sheet.cell(row.key, column)
        return cell === undefined
          ? ''
          : writeOne(
              `${columnLetters(at)}${row.position}`,
              row.position,
              at,
              writing.leaving(now.sheet.id, row.position, at, cell),
              writing,
              formulas,
            )
      },
      before,
      writing.styleNumber,
    )
  return { bytes: out.joined(), from: old.start, to: old.end, dimension: dimensionOf(rows), formulasMoved }
}

function placedRows(
  now: View,
  before: View,
  old: OldCells,
  writing: CellWriting,
): { readonly rows: readonly PlacedRow[]; readonly formulasMoved: boolean; readonly same: boolean } {
  const { sheet } = now,
    positions = new Map<number, RowKey>(),
    kept = new Set<number>(),
    columnAt = new Map<ColumnKey, number>()
  for (const key of new Set([
    ...sheet.filledRows.keys(),
    ...sheet.rowSizes.keys(),
    ...[...old.rows.keys()].map(rowKey),
  ])) {
    const at = sheet.rows.positionOf(key)
    if (at !== undefined) positions.set(at, key)
  }
  const positionOf = (key: ColumnKey): number => {
    if (sheet.columns.untouched) return key
    const known = columnAt.get(key) ?? sheet.columns.positionOf(key) ?? 0
    columnAt.set(key, known)
    return known
  }
  const groupKept = (index: number, still: boolean): boolean => {
    const master = old.master(index)
    return !old.shared(index) || (still && master !== undefined && (master === index || kept.has(master)))
  }
  const rows = [...positions]
    .sort(([a], [b]) => a - b)
    .flatMap(([position, key]): readonly PlacedRow[] => {
      const here = old.rows.get(key),
        was = here === undefined ? undefined : before.sheet.cellsIn(key),
        size = sheet.rowSizes.get(key),
        unsorted: PlacedCell[] = []
      if (here !== undefined && was !== undefined && position === key && sheet.columns.untouched)
        if (was === sheet.cellsIn(key) && sameSize(size, before.sheet.rowSizes.get(key)) && hasNumber(old, here)) {
          const ends = lentEnds(
            was,
            here,
            old,
            (column, cell) => writing.leaving(sheet.id, position, column, cell) === cell,
          )
          if (ends !== undefined)
            return [{ position, key, old: here, size, cells: ends, again: undefined, same: true, formulasMoved: false }]
        }
      let formulasHere = 0,
        formulasMoved = false
      for (const [column, stands] of sheet.cellsIn(key) ?? []) {
        const at = positionOf(column)
        if (at === 0) continue
        const cell = writing.leaving(sheet.id, position, at, stands),
          index = here === undefined ? -1 : old.find(here, column),
          then = index < 0 ? undefined : was?.get(column),
          still = position === key && at === column
        const equal = then !== undefined && sameCell(cell, then, now, before)
        if (cell.formula !== undefined) {
          formulasHere++
          if (!still || then?.formula === undefined) formulasMoved = true
        }
        const stays = equal && groupKept(index, still) && sameErrorMark(old, index, cell, position, at, writing)
        if (stays && still) kept.add(index)
        unsorted.push({ at, column, index: stays ? index : -1 })
      }
      const cells = inOrder(unsorted)
      if (here === undefined && cells.length === 0 && size === undefined) return []
      let formulasThen = 0
      for (const cell of was?.values() ?? []) if (cell.formula !== undefined) formulasThen++
      if (formulasThen !== formulasHere) formulasMoved = true
      const whole =
        here !== undefined &&
        position === key &&
        sameSize(size, before.sheet.rowSizes.get(key)) &&
        cells.length === here.last - here.first &&
        cells.every((c, n) => c.index === here.first + n && c.at === old.column(c.index))
      const isCopied = whole && hasNumber(old, here)
      const again =
        here === undefined && cells.length > 2
          ? (): readonly PlacedCell[] =>
              inOrder(
                [...(sheet.cellsIn(key)?.keys() ?? [])].flatMap((column) => {
                  const at = positionOf(column)
                  return at === 0 ? [] : [{ at, column, index: -1 }]
                }),
              )
          : undefined
      const held = isCopied || again !== undefined ? endsOf(cells) : cells
      return [{ position, key, old: here, size, cells: held, again, same: whole, formulasMoved }]
    })
  const dropped = [...old.rows.keys()].some(
    (n) =>
      sheet.rows.positionOf(rowKey(n)) === undefined &&
      [...(before.sheet.cellsIn(rowKey(n))?.values() ?? [])].some((c) => c.formula !== undefined),
  )
  return {
    rows,
    formulasMoved: dropped || rows.some((r) => r.formulasMoved),
    same: rows.length === old.rows.size && rows.every((r) => r.same),
  }
}

const hasNumber = ({ text }: OldCells, { from, tagTo }: OldRow): boolean => /\sr="/.test(text.slice(from, tagTo))
function lentEnds(
  cells: ReadonlyMap<ColumnKey, Cell>,
  { first, last }: OldRow,
  old: OldCells,
  stays: (column: number, cell: Cell) => boolean,
): readonly PlacedCell[] | undefined {
  if (cells.size !== last - first) return undefined
  for (let index = first; index < last; index++) {
    const column = old.column(index),
      cell = cells.get(columnKey(column))
    if (cell === undefined || cell.formula !== undefined || !stays(column, cell)) return undefined
  }
  return [first, last - 1].flatMap((index) => {
    const column = columnKey(old.column(index)),
      cell = cells.get(column)
    return cell === undefined ? [] : [{ at: column, column, index }]
  })
}
function inOrder(cells: readonly PlacedCell[]): readonly PlacedCell[] {
  return cells.some((c, i) => i > 0 && c.at < (cells[i - 1]?.at ?? 0)) ? cells.toSorted((a, b) => a.at - b.at) : cells
}
const endsOf = (cells: readonly PlacedCell[]): readonly PlacedCell[] =>
  cells.filter((_, i) => i === 0 || i === cells.length - 1)
function writeRow(
  { position, key, old: here, size, cells, again, same }: PlacedRow,
  text: string,
  old: OldCells,
  out: Pieces,
  fresh: (column: ColumnKey, at: number) => string,
  before: View,
  style: (n: number) => number,
): void {
  if (same && here !== undefined && hasNumber(old, here)) {
    out.keep(here.from, here.to)
    return
  }
  const tag = rowTag(
    position,
    size,
    here === undefined ? undefined : text.slice(here.from, here.tagTo),
    here !== undefined && sameSize(size, before.sheet.rowSizes.get(key)),
    style,
  )
  const extra = here?.extra ?? ''
  if (cells.length === 0 && extra === '') {
    out.write(tag)
    return
  }
  out.write(`${tag.slice(0, -2)}>`)
  for (const { at, column, index } of again?.() ?? cells) {
    const start = old.from(index)
    if (index < 0) out.write(fresh(column, at))
    else if (position === key && at === column && text.startsWith(' r=', start + 2)) out.keep(start, old.to(index))
    else {
      const inside = tagEnd(text, start)
      out.write(
        placed(text.slice(start, inside), `${columnLetters(at)}${position}`) + text.slice(inside, old.to(index)),
      )
    }
  }
  out.write(`${extra}</row>`)
}
function dimensionOf(rows: readonly PlacedRow[]): string {
  let top = 0,
    bottom = 0,
    left = Infinity,
    right = 0
  for (const { position, cells } of rows) {
    const first = cells[0],
      last = cells.at(-1)
    if (first === undefined || last === undefined) continue
    if (top === 0) top = position
    bottom = position
    left = Math.min(left, first.at)
    right = Math.max(right, last.at)
  }
  if (bottom === 0) return 'A1'
  return top === bottom && left === right
    ? `${columnLetters(left)}${top}`
    : `${columnLetters(left)}${top}:${columnLetters(right)}${bottom}`
}
function errorMark(cell: Cell, row: number, column: number, writing: CellWriting): number | undefined {
  if (cell.formula?.kind !== 'dynamic') return undefined
  const value = shownValue(cell)
  return typeof value === 'object' && value?.error === '#SPILL!' ? writing.blockedMark(row, column) : undefined
}

function sameErrorMark(
  old: OldCells,
  index: number,
  cell: Cell,
  row: number,
  column: number,
  writing: CellWriting,
): boolean {
  const mark = errorMark(cell, row, column, writing)
  if (mark === undefined) return true
  const start = old.from(index),
    tag = old.text.slice(start, tagEnd(old.text, start))
  return /\svm="([0-9]+)"/.exec(tag)?.[1] === String(mark)
}

function writeOne(
  ref: string,
  row: number,
  column: number,
  cell: Cell,
  writing: CellWriting,
  formulas: FormulaWriter,
): string {
  const formula = cell.formula === undefined ? undefined : formulas.written(cell.formula, row, column),
    { type, value } = valueOf(cell, writing.texts),
    style = writing.styleNumber(cell.style)
  const displayed = shownValue(cell),
    picture = pictureIn(cell)
  const mark =
    picture !== undefined
      ? writing.pictureMark(picture)
      : typeof displayed === 'object' && displayed?.error === '#CALC!'
        ? writing.calculationMark()
        : errorMark(cell, row, column, writing)
  const head = `<c r="${ref}"${style === 0 ? '' : ` s="${style}"`}${type === undefined ? '' : ` t="${type}"`}${formula?.mark === undefined ? '' : ` cm="${formula.mark}"`}${mark === undefined ? '' : ` vm="${mark}"`}`
  const inside = `${formula === undefined ? '' : formula.text}${value === undefined ? '' : `<v>${value}</v>`}`
  return inside === '' ? `${head}/>` : `${head}>${inside}</c>`
}
