import { calculatorOf } from '../calculator/calculate.ts'
import { columnLetters, quotedSheet } from '../model/address.ts'
import { readerOfLoads } from '../calculator/excel-loads.ts'
import { loadFormula } from '../calculator/formula-text.ts'
import { doubtWords, shownValue, type Cell, type Doubt, type Formula, type Result, type Scalar } from '../model/cell.ts'
import { savedBy, vendorsIn } from '../calculator/vendor-functions.ts'
import type { ColumnKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { affectedCells, cellAt, notCurrent, type Affected, type FormulaCell } from './affected-cells.ts'
import { FormulaReads } from './formula-reads.ts'
import { originalFile } from './read-workbook.ts'

export const picturesLeftOut = 'Pictures inside cells were left out. Each such cell holds #VALUE! instead.'
export type Copy = 'full' | 'clean' | 'numbers' | 'refresh'
export interface NotCurrent {
  readonly sheet: SheetId
  readonly place: string
  readonly state: Doubt
  readonly lastKnown: Scalar | undefined
  readonly formulaRemoved: boolean
  readonly noted: boolean
  readonly confirmable?: true
}
export interface CellNote {
  readonly row: number
  readonly column: number
  readonly text: string
}
export interface Leaving {
  readonly cell: (sheet: SheetId, row: number, column: number, cell: Cell) => Cell
  readonly notes: ReadonlyMap<SheetId, readonly CellNote[]>
  readonly notCurrent: readonly NotCurrent[]
  readonly recalculate: boolean
  readonly replaced: readonly Replaced[]
}
interface Replaced {
  readonly sheet: SheetId
  readonly place: string
  readonly why: 'lost link' | 'not loaded'
}
export const mostNotes = 2_000
const mostNamed = 20
function listing(places: readonly string[], one: string, several: string): string {
  const more = places.length - mostNamed
  return places.slice(0, mostNamed).join(', ') + (more > 0 ? ` and ${more} more ${more === 1 ? one : several}` : '')
}
export function replacedNotes(
  replaced: Leaving['replaced'],
  {
    sheets,
    others = [],
  }: { readonly sheets: readonly { readonly id: SheetId }[]; readonly others?: readonly string[] },
): readonly string[] {
  const wanted = new Set(sheets.map((s) => s.id)),
    placed = (why: Replaced['why']): string =>
      listing(
        replaced.flatMap((r) => (r.why === why && wanted.has(r.sheet) ? [r.place] : [])),
        'cell',
        'cells',
      )
  const lost = placed('lost link'),
    refused = placed('not loaded'),
    cause =
      'because a function has the wrong number of arguments or a calculation where it needs cells, or a number is too large'
  return [
    ...(lost === ''
      ? []
      : [
          `This file has no link to the other workbook that ${lost} used. This copy holds the last values instead of the formulas.`,
        ]),
    ...(refused === ''
      ? []
      : [`Excel cannot load the formula in ${refused}, ${cause}. This copy holds the last values instead.`]),
    ...(others.length === 0
      ? []
      : [
          `Excel cannot load the formula of ${listing(others, 'place', 'places')}, ${cause}. This copy holds an error value in place of that part.`,
        ]),
  ]
}

export function removedNotes({ notCurrent }: Pick<Leaving, 'notCurrent'>): readonly string[] {
  const removed = notCurrent.flatMap((one) => (one.formulaRemoved ? [one.place] : []))
  return removed.length === 0
    ? []
    : [
        `This copy holds #N/A in place of the formulas in ${listing(removed, 'cell', 'cells')}. They use numbers that only an add-in or another workbook can give, and they could hide that such a number is missing. The file here still has these formulas.`,
      ]
}

const missing = { error: '#N/A' } as const
const hasNumber = ({ result }: Cell): boolean => result !== undefined && result.state !== 'missing'
const doubtOf = (result: Result | undefined): Doubt =>
  result === undefined || result.state === 'calculated' || result.state === 'saved' ? 'may_be_old' : result.state
export const shownText = (value: Scalar): string =>
  value === null
    ? ''
    : typeof value === 'object'
      ? value.error
      : typeof value === 'boolean'
        ? value
          ? 'TRUE'
          : 'FALSE'
        : String(value)
export function markedValue(cell: Cell): Scalar {
  if (!notCurrent(cell)) return shownValue(cell)
  const doubt = doubtOf(cell.result)
  return doubt === 'missing' ? missing : `${shownText(shownValue(cell))} (${doubtWords[doubt]})`
}
const valueOnly = (cell: Cell, value: Scalar): Cell => ({
  ...cell,
  typed: value,
  formula: undefined,
  result: undefined,
  spilledFrom: undefined,
})
const failed = (cell: Cell): Cell => ({
  ...cell,
  typed: null,
  rich: undefined,
  result: { state: 'saved', value: missing },
})
const lastSaved = (cell: Cell): Cell => {
  const value = shownValue(cell)
  return { ...cell, typed: null, rich: undefined, result: { state: 'saved', value } }
}
const place = (book: WorkbookReader, sheet: SheetId, row: number, column: number): string =>
  `${quotedSheet(book.sheet(sheet)?.name ?? '')}!${columnLetters(column)}${row}`

export function whatLeaves(book: WorkbookReader, copy: Copy, ownFunctions?: ReadonlySet<string>): Leaving {
  const lost = readersOfOthers(book, linkedBooks(book)),
    refused = notLoaded(book),
    replaced = [...lost.values(), ...refused.values()]
  if (copy === 'numbers') return { ...onlyNumbers(book), replaced }
  const found = affectedCells(book, ownFunctions),
    outside = new Set([...(copy === 'clean' ? readersOfOthers(book, new Set()) : lost).keys(), ...refused.keys()])
  if (found === undefined)
    return {
      cell: (sheet, row, column, cell) =>
        outside.size > 0 && outside.has(cellAt(sheet, row, column)) ? valueOnly(cell, shownValue(cell)) : cell,
      notes: new Map(),
      notCurrent: [],
      recalculate: false,
      replaced,
    }
  const vendors = new Map<string, string>(),
    needing = [...found.formulas].filter(([key, { reads }]) => !outside.has(key) && (reads.addIn || reads.outside)),
    stuck = [...outside].filter((key) => found.affected.has(key))
  let others = false
  for (const [key, { cell }] of needing) {
    const sources = cell.formula === undefined ? [] : vendorsIn(cell.formula)
    if (sources.length === 0) others = true
    else if (hasNumber(cell)) vendors.set(key, savedBy(sources))
  }
  const alone = needing.length === 0,
    hiding = others ? found.affected : found.affectedBy(stuck),
    fixed = new Set([
      ...stuck,
      ...(copy === 'refresh' ? [] : hidingCells(found, hiding).filter((key) => !vendors.has(key))),
    ])
  const list = listOf(book, found, fixed, vendors)
  return {
    ...list,
    replaced: [...lost.values(), ...[...refused].flatMap(([key, one]) => (found.affected.has(key) ? [] : [one]))],
    recalculate: alone,
    cell: (sheet, row, column, cell) => {
      const key = cellAt(sheet, row, column)
      if (!found.affected.has(key)) return outside.has(key) ? valueOnly(cell, shownValue(cell)) : cell
      return fixed.has(key) ? valueOnly(cell, missing) : vendors.has(key) ? lastSaved(cell) : failed(cell)
    },
  }
}
const hidingCells = ({ formulas }: Affected, cells: ReadonlySet<string>): readonly string[] =>
  [...cells].filter((key) => {
    const reads = formulas.get(key)?.reads
    return reads !== undefined && (reads.swallows || reads.outside)
  })
const mayLeave = (formula: Formula): boolean =>
  formula.parts.some((part) => typeof part === 'string' && part.includes('['))
const linkedBooks = (book: WorkbookReader): ReadonlySet<string> =>
  new Set([
    '0',
    ...(book.keptPart(originalFile) === undefined ? [] : book.outside)
      .filter((one) => one.part !== undefined)
      .map((one) => String(one.number)),
  ])
function readersOfOthers(book: WorkbookReader, linked: ReadonlySet<string>): ReadonlyMap<string, Replaced> {
  const reads = new FormulaReads(book, linked),
    byName = book.names.some((one) => mayLeave(loadFormula(one.means)))
  return formulasWhere(
    book,
    'lost link',
    (formula, sheet) => (byName || mayLeave(formula)) && reads.of(formula, sheet).outside,
  )
}
function notLoaded(book: WorkbookReader): ReadonlyMap<string, Replaced> {
  const loads = readerOfLoads()
  return formulasWhere(book, 'not loaded', (formula) => !loads(formula))
}
function hasFormulas(cells: ReadonlyMap<ColumnKey, Cell>): boolean {
  for (const cell of cells.values()) if (cell.formula !== undefined) return true
  return false
}
function formulasWhere(
  book: WorkbookReader,
  why: Replaced['why'],
  wanted: (formula: Formula, sheet: SheetReader) => boolean,
): ReadonlyMap<string, Replaced> {
  const found = new Map<string, Replaced>()
  for (const sheet of book.sheets)
    for (const [rowKey, cells] of sheet.filledRows) {
      if (!hasFormulas(cells)) continue
      for (const [columnKey, cell] of cells) {
        if (cell.formula === undefined || !wanted(cell.formula, sheet)) continue
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row !== undefined && column !== undefined)
          found.set(cellAt(sheet.id, row, column), { sheet: sheet.id, place: place(book, sheet.id, row, column), why })
      }
    }
  return found
}
function listOf(
  book: WorkbookReader,
  { affected, formulas }: Affected,
  fixed: ReadonlySet<string>,
  vendors: ReadonlyMap<string, string>,
): Pick<Leaving, 'notes' | 'notCurrent'> {
  const notes = new Map<SheetId, CellNote[]>(),
    list: NotCurrent[] = []
  const inputs = new Set((calculatorOf(book)?.onlyExcel() ?? []).map((at) => cellAt(at.sheet, at.row, at.column)))
  let written = 0
  for (const sheet of book.sheets) {
    const taken = new Set([...sheet.parts.notes.map((n) => `${n.row}:${n.column}`), ...commented(book, sheet.id)]),
      own: CellNote[] = []
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || !affected.has(cellAt(sheet.id, row, column))) continue
        const key = cellAt(sheet.id, row, column),
          state = doubtOf(cell.result),
          lastKnown = state === 'missing' ? undefined : shownValue(cell),
          formulaRemoved = fixed.has(key) && cell.formula !== undefined,
          noted = written < mostNotes && cell.formula !== undefined && !taken.has(`${rowKey}:${columnKey}`)
        if (noted) {
          own.push({
            row,
            column,
            text: noteText({
              state,
              lastKnown,
              removed: formulaRemoved,
              at: formulas.get(key),
              vendor: vendors.get(key),
            }),
          })
          written++
        }
        const confirmable =
          (cell.result?.state === 'out_of_date' || cell.result?.state === 'may_be_old') &&
          inputs.has(cellAt(sheet.id, rowKey, columnKey))
        list.push({
          ...(confirmable ? { confirmable: true } : {}),
          sheet: sheet.id,
          place: place(book, sheet.id, row, column),
          state,
          lastKnown,
          formulaRemoved,
          noted,
        })
      }
    if (own.length > 0) notes.set(sheet.id, own)
  }
  return { notes, notCurrent: list }
}
function commented(book: WorkbookReader, sheet: SheetId): readonly string[] {
  return book.margin.comments.flatMap((c) => {
    const m = /^([^/]+)\/r_([0-9a-z]+):[^/]*\/c_([0-9a-z]+):/.exec(c.at)
    return m === null || m[1] !== sheet ? [] : [`${Number.parseInt(m[2] ?? '', 36)}:${Number.parseInt(m[3] ?? '', 36)}`]
  })
}
interface Noted {
  readonly state: Doubt
  readonly lastKnown: Scalar | undefined
  readonly removed: boolean
  readonly at: FormulaCell | undefined
  readonly vendor: string | undefined
}
function noteText({ state, lastKnown, removed, at, vendor }: Noted): string {
  if (vendor !== undefined)
    return `${vendor}, last saved value. Something it uses has changed since, so refresh it in Excel before you rely on it.`
  const said =
    lastKnown === undefined
      ? 'This cell has no result yet.'
      : `The last result was ${shownText(lastKnown)}. It ${state === 'may_be_old' ? 'may be old' : 'is out of date'}.`
  return removed
    ? `${said} Its formula was left out of this copy, because ${at?.reads.outside === true ? 'it reads another workbook' : 'it could hide the missing number'}.`
    : `${said} It shows #N/A until it is calculated again.`
}
function onlyNumbers(book: WorkbookReader): Omit<Leaving, 'replaced'> {
  const list: NotCurrent[] = []
  for (const sheet of book.sheets)
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        const row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || !notCurrent(cell)) continue
        const state = doubtOf(cell.result)
        list.push({
          sheet: sheet.id,
          place: place(book, sheet.id, row, column),
          state,
          lastKnown: state === 'missing' ? undefined : shownValue(cell),
          formulaRemoved: false,
          noted: false,
        })
      }
  return {
    cell: (_sheet, _row, _column, cell) =>
      cell.formula === undefined && cell.spilledFrom === undefined ? cell : valueOnly(cell, markedValue(cell)),
    notes: new Map(),
    notCurrent: list,
    recalculate: false,
  }
}
