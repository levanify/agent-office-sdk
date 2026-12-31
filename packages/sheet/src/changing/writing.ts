import { lockedCell } from '../model/inherited-style.ts'
import type { OldNumber } from '@office/core'
import { loadFormula, writeFormula } from '../calculator/formula-text.ts'
import { quotedSheet, writeBox, type Box } from '../model/address.ts'
import { around, boxesCrossing, boxIn, cellsIn, contains, crosses } from '../model/boxes.ts'
import type { Area } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import { holdsCells, noCellsText } from '../model/holds-cells.ts'
import type { Protection } from '../model/sheet-parts.ts'
import type { Pivot } from '../model/pivot-parts.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxAt } from '../model/source-pieces.ts'
import { mustStay, type MayGo } from './links-may-go.ts'
import { pivotBoxes } from './pivots.ts'
import { same } from './same.ts'
import type { Content } from './step.ts'

export type WriteReason =
  'deleted' | 'not_allowed' | 'part_of_array' | 'part_of_sensitivity' | 'covered' | 'pivot' | 'linked'
export const pasteReasons = [
  'deleted',
  'not_allowed',
  'part_of_array',
  'part_of_sensitivity',
  'covered',
  'pivot',
  'linked',
  'unsupported',
  'unconfirmed',
  'missing_number',
  'in_the_way',
] as const
export const writeReasons = [
  'deleted',
  'not_allowed',
  'part_of_array',
  'part_of_sensitivity',
  'covered',
  'pivot',
  'linked',
  'unsupported',
  'unconfirmed',
  'missing_number',
] as const
export interface WhyNot<R extends string = WriteReason> {
  readonly reason: R
  readonly message: string
  readonly old?: readonly OldNumber[]
}
export interface Spot {
  readonly row: RowKey
  readonly column: ColumnKey
}

export const nameOf = (sheet: SheetReader, box: Box): string => `${quotedSheet(sheet.name)}!${writeBox(box)}`
export const spotName = (sheet: SheetReader, { row, column }: Spot): string => {
  const box = boxIn(sheet, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
  return box === undefined ? 'A deleted cell' : nameOf(sheet, box)
}
export function whyLocked(
  book: WorkbookReader,
  sheet: SheetReader,
  spots: Iterable<Spot>,
  allowed?: Protection['allowed'][number],
): WhyNot<'not_allowed'> | undefined {
  const { protection } = sheet.parts
  if (protection === null || (allowed !== undefined && protection.allowed.includes(allowed))) return undefined
  for (const spot of spots) {
    if (lockedCell(book, sheet, spot.row, spot.column))
      return {
        reason: 'not_allowed',
        message: `${spotName(sheet, spot)} is locked, because the sheet is protected. Somebody who knows the password can take the protection off with protectSheet`,
      }
  }
  return undefined
}
export const whyProtected = (
  sheet: SheetReader,
  allowed: Protection['allowed'][number],
  doing: string,
): WhyNot<'not_allowed'> | undefined =>
  sheet.parts.protection === null || sheet.parts.protection.allowed.includes(allowed)
    ? undefined
    : {
        reason: 'not_allowed',
        message: `The sheet ${sheet.name} is protected, and it does not allow ${doing}. Take the protection off with protectSheet first`,
      }

export const whyGuarded = (sheet: SheetReader, doing: string): WhyNot<'not_allowed'> | undefined =>
  sheet.parts.protection === null
    ? undefined
    : {
        reason: 'not_allowed',
        message: `The sheet ${sheet.name} is protected, and Excel does not allow ${doing} there. Take the protection off with protectSheet first`,
      }

export const whyNoCells = (book: WorkbookReader, sheet: SheetReader): WhyNot<'not_allowed'> | undefined =>
  holdsCells(book, sheet) ? undefined : { reason: 'not_allowed', message: noCellsText(sheet) }
const longestText = 32_767,
  longestFormula = 8_192,
  surelyShort = 800,
  longestReference = 80
function whyTooLong(
  book: WorkbookReader,
  sheet: SheetReader,
  spot: Spot & { readonly content?: Content | undefined },
): WhyNot<'not_allowed'> | undefined {
  const { typed, formula } = spot.content ?? {}
  if (typeof typed === 'string' && typed.length > longestText)
    return {
      reason: 'not_allowed',
      message: `A cell holds at most ${longestText} characters, and the text for ${spotName(sheet, spot)} has ${typed.length}. Split it over several cells`,
    }
  const size =
    formula === undefined || formula.text.length <= surelyShort
      ? 0
      : writeFormula(loadFormula(formula), { book, sheet }).replace(/^=/, '').length
  return size <= longestFormula
    ? undefined
    : {
        reason: 'not_allowed',
        message: `Excel allows ${longestFormula} characters in a formula, and the one for ${spotName(sheet, spot)} would have ${size}. Split it over several cells`,
      }
}

export function whyNameTooLong(
  book: WorkbookReader,
  renamed: SheetReader,
  name: string,
): WhyNot<'bad_name'> | undefined {
  const longer = quotedSheet(name).length - quotedSheet(renamed.name).length
  if (longer <= 0) return undefined
  for (const sheet of book.sheets)
    for (const [row, line] of sheet.filledRows)
      for (const [column, { formula }] of line) {
        const uses = formula?.parts.filter((p) => typeof p !== 'string' && p.sheet === renamed.id).length ?? 0
        if (
          formula === undefined ||
          uses === 0 ||
          formula.parts.reduce((n, p) => n + (typeof p === 'string' ? p.length : longestReference), uses * longer) <=
            longestFormula
        )
          continue
        const size = writeFormula(formula, { book, sheet }).replace(/^=/, '').length + uses * longer
        if (size > longestFormula)
          return {
            reason: 'bad_name',
            message: `With this name, the formula in ${spotName(sheet, { row, column })} would have ${size} characters, and Excel allows ${longestFormula}. Choose a shorter name`,
          }
      }
  return undefined
}

export interface WriteRules {
  readonly formats?: readonly Spot[] | undefined
  readonly replacing?: Pivot | undefined
  readonly linksMayGo?: MayGo | undefined
}
export const missingSheet: Readonly<WhyNot<'deleted'>> = {
  reason: 'deleted',
  message: 'That sheet is not there any more. Read the file again',
}
export function whyNotWrite(
  book: WorkbookReader,
  id: SheetId,
  writes: readonly (Spot & { readonly content?: Content | undefined })[],
  { replacing, linksMayGo = false, formats = [] }: WriteRules = {},
): WhyNot | undefined {
  const sheet = book.sheet(id)
  if (sheet === undefined) return missingSheet
  const boxes: Box[] = [],
    keys = new Set<string>(),
    none = whyNoCells(book, sheet)
  if (none !== undefined) return none
  const spots: readonly (Spot & { readonly content?: Content | undefined })[] =
    formats.length === 0 ? writes : [...writes, ...formats]
  for (const spot of spots) {
    const long = whyTooLong(book, sheet, spot)
    if (long !== undefined) return long
    const row = sheet.rows.positionOf(spot.row),
      column = sheet.columns.positionOf(spot.column)
    if (row === undefined || column === undefined)
      return { reason: 'deleted', message: 'A cell is not there any more. Read the sheet again' }
    boxes.push({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    keys.add(`${row}/${column}`)
  }
  const locked =
    whyLocked(book, sheet, writes) ??
    (formats.length === 0 ? undefined : whyProtected(sheet, 'formatCells', 'pasting cell formats'))
  if (locked !== undefined) return locked
  const merges = boxes.length === 0 ? [] : boxesCrossing(sheet, sheet.parts.merges, around(boxes)),
    pivots = pivotBoxes(book, sheet, replacing)
  for (const [i, box] of boxes.entries()) {
    const merge = merges.find((m) => contains(m, box)),
      spot = spots[i]
    if (merge !== undefined && (merge.fromRow !== box.fromRow || merge.fromColumn !== box.fromColumn))
      return {
        reason: 'covered',
        message: `${nameOf(sheet, box)} is covered by a merged cell. Write to ${nameOf(sheet, { ...merge, toRow: merge.fromRow, toColumn: merge.fromColumn })}, which is the one that shows`,
      }
    if (pivots.some((p) => contains(p, box))) {
      const ours = sheet.parts.pivots?.some((pivot) => {
        const target = boxIn(sheet, pivot.area)
        return target !== undefined && contains(target, box)
      })
      return {
        reason: 'pivot',
        message: `${nameOf(sheet, box)} is inside a pivot table${ours ? '. Change its source or refresh the pivot table' : ', which only Excel can change'}`,
      }
    }
    const block = spot === undefined ? undefined : blockOf(sheet, spot)
    if (
      block !== undefined &&
      !allIn(block.box, keys) &&
      !(spot?.content?.formula?.kind === block.kind && same(spot.content.formula.area, block.area))
    )
      return block.kind === 'data_table'
        ? {
            reason: 'part_of_sensitivity',
            message: `${nameOf(sheet, box)} is a result of the sensitivity table ${nameOf(sheet, block.box)}. Change the whole table with setSensitivityTable`,
          }
        : {
            reason: 'part_of_array',
            message: `${nameOf(sheet, box)} belongs to the array formula in ${nameOf(sheet, block.box)}. Change all of its cells together`,
          }
  }
  return whyLinked(book, sheet, boxes, linksMayGo)
}
export function blockOf(
  sheet: SheetReader,
  { row, column }: Spot,
): { readonly kind: 'array' | 'data_table'; readonly box: Box; readonly area: Area } | undefined {
  if (sheet.hasFixedBlocks?.() === false) return undefined
  const here = sheet.cell(row, column),
    first = here?.spilledFrom === undefined ? here : sheet.cell(here.spilledFrom.row, here.spilledFrom.column),
    formula = first?.formula
  if (formula?.area === undefined || (formula.kind !== 'array' && formula.kind !== 'data_table')) return undefined
  const box = boxIn(sheet, formula.area)
  return box === undefined ? undefined : { kind: formula.kind, box, area: formula.area }
}
function allIn(box: Box, keys: ReadonlySet<string>): boolean {
  if (cellsIn(box) > keys.size) return false
  for (let row = box.fromRow; row <= box.toRow; row++)
    for (let column = box.fromColumn; column <= box.toColumn; column++) if (!keys.has(`${row}/${column}`)) return false
  return true
}
export function whyLinked(
  book: WorkbookReader,
  sheet: SheetReader,
  written: readonly Box[],
  may: MayGo = false,
): WhyNot | undefined {
  const boxes = mustStay(sheet, written, may)
  for (const { at } of [...book.margin.links, ...book.margin.sources]) {
    const box = boxAt(sheet, at),
      hit = box === undefined ? undefined : boxes.find((b) => crosses(b, box))
    if (hit !== undefined)
      return {
        reason: 'linked',
        message: `${nameOf(sheet, hit)} holds a linked number or a source. Name where the new number comes from in the same call, with citeSource or linkTo behind this edit, or add "linksMayGo": true if it may go`,
      }
  }
  return undefined
}
