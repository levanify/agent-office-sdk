import {
  CellPicture,
  errorCodes,
  formulaKinds,
  RichText,
  type Area,
  type Cell,
  type Formula,
  type FormulaPart,
  type Reference,
  type Result,
  type Typed,
} from '../model/cell.ts'
import { columnKey, rowKey } from '../model/ids.ts'
import type { Sheet, SheetReader } from '../model/workbook.ts'
import { NumberReader, type NumberWriter } from './packed-numbers.ts'

const shapes = ['cell', 'range', 'rows', 'columns'] as const,
  states = ['calculated', 'saved', 'may_be_old', 'out_of_date', 'missing'] as const
const has = { rich: 8, formula: 16, result: 32, spilled: 64, style: 128 } as const
export class Texts {
  readonly #known = new Map<string, number>()
  readonly numberOf = (text: string): number => {
    const known = this.#known.get(text)
    if (known !== undefined) return known
    this.#known.set(text, this.#known.size)
    return this.#known.size - 1
  }
  get all(): readonly string[] {
    return [...this.#known.keys()]
  }
}
const whole = (n: number): boolean => Number.isInteger(n) && Math.abs(n) < 1_000_000_000_000 && !Object.is(n, -0)
function tagOf(value: Typed): number {
  if (value === null) return 0
  if (typeof value === 'number') return whole(value) ? 1 : 2
  if (typeof value === 'string') return 3
  return typeof value === 'boolean' ? (value ? 4 : 5) : 'picture' in value ? 7 : 6
}
function writeScalar(out: NumberWriter, value: Typed, texts: Texts): void {
  if (typeof value === 'number') {
    if (whole(value)) out.step(value)
    else out.real(value)
  } else if (typeof value === 'string') out.count(texts.numberOf(value))
  else if (typeof value === 'object' && value !== null && 'picture' in value)
    out.count(texts.numberOf(JSON.stringify(value.picture)))
  else if (typeof value === 'object' && value !== null) out.byte(errorCodes.indexOf(value.error))
}
function readScalar(tag: number, from: NumberReader, texts: readonly string[]): Typed {
  switch (tag) {
    case 0:
      return null
    case 1:
      return from.step()
    case 2:
      return from.real()
    case 3:
      return texts[from.count()] ?? ''
    case 4:
      return true
    case 5:
      return false
    case 7:
      return { error: '#VALUE!', picture: CellPicture.parse(JSON.parse(texts[from.count()] ?? '')) }
    default:
      return { error: errorCodes[from.byte()] ?? '#VALUE!' }
  }
}
interface Here {
  readonly row: number
  readonly column: number
}
function writeArea(out: NumberWriter, area: Area, here: Here): void {
  out.step(area.fromRow - here.row)
  out.step(area.fromColumn - here.column)
  out.step(area.toRow - area.fromRow)
  out.step(area.toColumn - area.fromColumn)
}
function readArea(from: NumberReader, here: Here): Area {
  const fromRow = from.step() + here.row,
    fromColumn = from.step() + here.column,
    toRow = from.step() + fromRow,
    toColumn = from.step() + fromColumn
  return {
    fromRow: rowKey(fromRow),
    fromColumn: columnKey(fromColumn),
    toRow: rowKey(toRow),
    toColumn: columnKey(toColumn),
  }
}
function writePart(out: NumberWriter, part: FormulaPart, here: Here, texts: Texts): void {
  if (typeof part === 'string') {
    out.byte(0)
    out.count(texts.numberOf(part))
    return
  }
  const { fixed } = part
  out.byte(
    1 + shapes.indexOf(part.shape) + (part.sheet === undefined ? 0 : 8) + (part.lastSheet === undefined ? 0 : 16),
  )
  out.byte((fixed.fromRow ? 1 : 0) + (fixed.fromColumn ? 2 : 0) + (fixed.toRow ? 4 : 0) + (fixed.toColumn ? 8 : 0))
  if (part.sheet !== undefined) out.count(texts.numberOf(part.sheet))
  if (part.lastSheet !== undefined) out.count(texts.numberOf(part.lastSheet))
  writeArea(out, part.area, here)
}
function readPart(
  from: NumberReader,
  here: Here,
  texts: readonly string[],
  sheetNamed: (text: string) => Reference['sheet'],
): FormulaPart {
  const kind = from.byte()
  if (kind === 0) return texts[from.count()] ?? ''
  const marks = from.byte(),
    sheet = (kind & 8) === 0 ? undefined : sheetNamed(texts[from.count()] ?? ''),
    lastSheet = (kind & 16) === 0 ? undefined : sheetNamed(texts[from.count()] ?? '')
  return {
    sheet,
    lastSheet,
    shape: shapes[(kind & 7) - 1] ?? 'cell',
    area: readArea(from, here),
    fixed: { fromRow: (marks & 1) > 0, fromColumn: (marks & 2) > 0, toRow: (marks & 4) > 0, toColumn: (marks & 8) > 0 },
  }
}

export function packCells(sheet: SheetReader, out: NumberWriter, texts: Texts): void {
  const rows = [...sheet.filledRows].sort(([a], [b]) => a - b)
  let lastRow = 0,
    style = 0
  out.count(rows.length)
  for (const [row, cells] of rows) {
    let lastColumn = 0
    out.count(row - lastRow)
    out.count(cells.size)
    lastRow = row
    for (const [column, cell] of [...cells].sort(([a], [b]) => a - b)) {
      const here = { row, column },
        { typed, rich, formula, result, spilledFrom } = cell
      out.byte(
        tagOf(typed) +
          (rich === undefined ? 0 : has.rich) +
          (formula === undefined ? 0 : has.formula) +
          (result === undefined ? 0 : has.result) +
          (spilledFrom === undefined ? 0 : has.spilled) +
          (cell.style === style ? 0 : has.style),
      )
      out.count(column - lastColumn)
      lastColumn = column
      if (cell.style !== style) out.count(cell.style)
      ;({ style } = cell)
      writeScalar(out, typed, texts)
      if (rich !== undefined) out.count(texts.numberOf(JSON.stringify(rich)))
      if (formula !== undefined) packFormula(out, formula, here, texts)
      if (result !== undefined) packResult(out, result, texts)
      if (spilledFrom !== undefined) {
        out.step(spilledFrom.row - row)
        out.step(spilledFrom.column - column)
      }
    }
  }
}
function packFormula(out: NumberWriter, formula: Formula, here: Here, texts: Texts): void {
  out.byte(formulaKinds.indexOf(formula.kind) + (formula.area === undefined ? 0 : 8))
  if (formula.area !== undefined) writeArea(out, formula.area, here)
  out.count(formula.parts.length)
  for (const part of formula.parts) writePart(out, part, here, texts)
}
function packResult(out: NumberWriter, result: Result, texts: Texts): void {
  const value = result.state === 'missing' ? null : 'value' in result ? result.value : result.lastKnown
  out.byte(states.indexOf(result.state) * 8 + tagOf(value))
  writeScalar(out, value, texts)
}

class Riches {
  readonly #texts: readonly string[]
  readonly #known = new Map<number, RichText>()
  constructor(texts: readonly string[]) {
    this.#texts = texts
  }
  at(number: number): RichText {
    const before = this.#known.get(number),
      rich = before ?? RichText.parse(JSON.parse(this.#texts[number] ?? '[]'))
    if (before === undefined) this.#known.set(number, rich)
    return rich
  }
}
export function unpackCells(
  sheet: Sheet,
  from: NumberReader,
  texts: readonly string[],
  sheetNamed: (text: string) => Reference['sheet'],
): void {
  const riches = new Riches(texts),
    blanks: Cell[] = []
  let row = 0,
    style = 0,
    owner: Cell['spilledFrom']
  for (let rows = from.count(); rows > 0; rows--) {
    row += from.count()
    let column = 0
    for (let cells = from.count(); cells > 0; cells--) {
      const marks = from.byte()
      column += from.count()
      if ((marks & has.style) > 0) style = from.count()
      const typed = readScalar(marks & 7, from, texts),
        r = rowKey(row),
        c = columnKey(column)
      if (marks % 128 === 0) {
        sheet.putCell(
          r,
          c,
          (blanks[style] ??= {
            typed: null,
            rich: undefined,
            formula: undefined,
            result: undefined,
            spilledFrom: undefined,
            style,
          }),
        )
        continue
      }
      const rich = (marks & has.rich) === 0 ? undefined : riches.at(from.count()),
        formula = (marks & has.formula) === 0 ? undefined : unpackFormula(from, { row, column }, texts, sheetNamed),
        result = (marks & has.result) === 0 ? undefined : unpackResult(from, texts)
      let spilledFrom: Cell['spilledFrom']
      if ((marks & has.spilled) > 0) {
        const ownerRow = rowKey(from.step() + row),
          ownerColumn = columnKey(from.step() + column)
        if (owner?.row !== ownerRow || owner.column !== ownerColumn) owner = { row: ownerRow, column: ownerColumn }
        spilledFrom = owner
      }
      sheet.putCell(r, c, { typed, rich, formula, result, spilledFrom, style })
    }
  }
}
function unpackFormula(
  from: NumberReader,
  here: Here,
  texts: readonly string[],
  sheetNamed: (text: string) => Reference['sheet'],
): Formula {
  const kind = from.byte(),
    area = (kind & 8) === 0 ? undefined : readArea(from, here),
    parts: FormulaPart[] = []
  for (let left = from.count(); left > 0; left--) parts.push(readPart(from, here, texts, sheetNamed))
  return { kind: formulaKinds[kind & 7] ?? 'plain', parts, area }
}
function unpackResult(from: NumberReader, texts: readonly string[]): Result {
  const byte = from.byte(),
    state = states[byte >> 3] ?? 'missing',
    value = readScalar(byte & 7, from, texts)
  return state === 'missing'
    ? { state }
    : state === 'calculated' || state === 'saved'
      ? { state, value }
      : { state, lastKnown: value }
}

export interface Tally {
  readonly cells: number
  readonly texts: number
  readonly formulas: number
  readonly parts: number
}
export function tallyCells(packed: Uint8Array): Tally {
  const from = new NumberReader(packed)
  let cells = 0,
    texts = 0,
    formulas = 0,
    parts = 0
  while (from.hasMore)
    for (let rows = from.count(); rows > 0; rows--) {
      from.count()
      for (let left = from.count(); left > 0; left--) {
        const marks = from.byte()
        from.count()
        if ((marks & has.style) > 0) from.count()
        passScalar(marks & 7, from)
        cells++
        if ((marks & 7) === 3) texts++
        if ((marks & has.rich) > 0) from.count()
        if ((marks & has.formula) > 0) {
          formulas++
          parts += passFormula(from)
        }
        if ((marks & has.result) > 0) passScalar(from.byte() & 7, from)
        if ((marks & has.spilled) > 0) pass(from, 2)
      }
    }
  return { cells, texts, formulas, parts }
}
function pass(from: NumberReader, numbers: number): void {
  for (let left = numbers; left > 0; left--) from.count()
}
function passScalar(tag: number, from: NumberReader): void {
  if (tag === 1 || tag === 3 || tag === 7) from.count()
  else if (tag === 2) from.real()
  else if (tag === 6) from.byte()
}
function passFormula(from: NumberReader): number {
  if ((from.byte() & 8) > 0) pass(from, 4)
  const parts = from.count()
  for (let left = parts; left > 0; left--) {
    const kind = from.byte()
    if (kind === 0) from.count()
    else {
      from.byte()
      pass(from, ((kind & 8) > 0 ? 1 : 0) + ((kind & 16) > 0 ? 1 : 0) + 4)
    }
  }
  return parts
}
