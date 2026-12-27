import { isRefusal, refuse, type Refusal } from '@office/core'
import { readFormula } from '../calculator/formula-text.ts'
import { sheetMeant } from '../calculator/named-in.ts'
import { columnLetters, quotedSheet, readSpot, type Box, type Spot } from '../model/address.ts'
import type { Area, Formula } from '../model/cell.ts'
import type { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { Made, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { boxIn } from '../model/boxes.ts'
import { withTablesNow } from './table-words.ts'
import { asSeen } from './view.ts'
import { whyNoCells } from './writing.ts'

export interface Located {
  readonly sheet: SheetReader
  readonly area: Area
  readonly box: Box
  readonly whole: Spot['whole']
}
export type Own = Pick<Made, 'as' | 'kind' | 'sheet' | 'id' | 'row' | 'column'>
type Wrong = Refusal<'invalid' | 'deleted' | 'not_allowed'>

const constants: readonly string[] = ['TRUE', 'FALSE']
export function withNames(
  text: string,
  book: WorkbookReader,
  seen: WorkbookReader,
  own?: Own,
): string | Refusal<'invalid'> {
  let wrong: string | undefined
  const out = text.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'|\{([A-Za-z_][\w.-]*)\}/g, (all, name: string | undefined) => {
    if (name === undefined) return all
    const made = own?.as === name ? own : book.seen?.made.find((m) => m.as === name),
      sheet = made?.sheet === undefined ? undefined : seen.sheet(made.sheet)
    if (made === undefined) {
      if (!constants.includes(name.toUpperCase())) wrong ??= name
      return all
    }
    if (made.kind === 'sheet') return sheet === undefined ? all : quotedSheet(sheet.name)
    if (made.row !== undefined && sheet !== undefined) return String(sheet.rows.positionOf(made.row) ?? all)
    if (made.column !== undefined && sheet !== undefined) {
      const at = sheet.columns.positionOf(made.column)
      return at === undefined ? all : columnLetters(at)
    }
    return made.id
  })
  return wrong === undefined
    ? out
    : refuse(
        'invalid',
        `Nothing in this batch is called {${wrong}}. Give the edit that makes it "as": "${wrong}", and send it before this one`,
      )
}

export function locate(book: WorkbookReader, address: string): Located | Wrong {
  const seen = asSeen(book),
    text = withNames(address, book, seen)
  if (isRefusal(text)) return text
  const spot =
    readSpot(text) ??
    (seen.sheetNamed(text) === undefined ? undefined : { sheet: text, box: undefined, whole: 'sheet' as const })
  if (spot === undefined)
    return refuse(
      'invalid',
      `"${address}" is not an address. Write it like Revenue!C12, Revenue!A1:F20, Revenue!5:7 or Revenue!B:C`,
    )
  const named = spot.sheet ?? (seen.sheetNamed(text) === undefined ? undefined : text),
    then = named === undefined ? onlySheet(seen) : seen.sheetNamed(named)
  if (then === undefined)
    return refuse(
      'invalid',
      named === undefined
        ? `Name the sheet as well, such as ${quotedSheet(seen.sheets[0]?.name ?? 'Sheet1')}!${text}`
        : `There is no sheet called "${named}". The sheets are: ${seen.sheets
            .slice(0, 20)
            .map((s) => s.name)
            .join(', ')}. To add one in the same call, put addSheet before this edit`,
    )
  const sheet = book.sheet(then.id),
    used = spot.box === undefined ? then.used : { rows: 1, columns: 1 }
  const box = spot.box ?? {
    fromRow: 1,
    fromColumn: 1,
    toRow: Math.max(1, used.rows),
    toColumn: Math.max(1, used.columns),
  }
  const fromRow = then.rows.keyAt(box.fromRow),
    toRow = then.rows.keyAt(box.toRow),
    fromColumn = then.columns.keyAt(box.fromColumn),
    toColumn = then.columns.keyAt(box.toColumn)
  if (
    sheet === undefined ||
    fromRow === undefined ||
    toRow === undefined ||
    fromColumn === undefined ||
    toColumn === undefined
  )
    return refuse('deleted', `"${address}" is not there any more`)
  const none = whyNoCells(book, sheet),
    now = boxIn(sheet, { fromRow, fromColumn, toRow, toColumn })
  if (none !== undefined) return refuse(none.reason, none.message)
  if (now === undefined) return refuse('deleted', `"${address}" was deleted`)
  const upright = {
    fromRow: Math.min(now.fromRow, now.toRow),
    toRow: Math.max(now.fromRow, now.toRow),
    fromColumn: Math.min(now.fromColumn, now.toColumn),
    toColumn: Math.max(now.fromColumn, now.toColumn),
  }
  const turned = now.fromRow > now.toRow,
    across = now.fromColumn > now.toColumn
  return {
    sheet,
    whole: spot.whole,
    box: upright,
    area: {
      fromRow: turned ? toRow : fromRow,
      toRow: turned ? fromRow : toRow,
      fromColumn: across ? toColumn : fromColumn,
      toColumn: across ? fromColumn : toColumn,
    },
  }
}
const onlySheet = (book: WorkbookReader): SheetReader | undefined =>
  book.sheets.length === 1 ? book.sheets[0] : undefined

export function locateCell(book: WorkbookReader, address: string): Located | Wrong {
  const found = locate(book, address)
  if (isRefusal(found)) return found
  return found.whole !== 'cells' || found.box.fromRow !== found.box.toRow || found.box.fromColumn !== found.box.toColumn
    ? refuse('invalid', `Name one cell, such as Revenue!C12, and not "${address}"`)
    : found
}
export function locateSheet(book: WorkbookReader, name: string): SheetReader | Refusal<'invalid'> {
  const seen = asSeen(book),
    text = withNames(name, book, seen)
  if (isRefusal(text)) return text
  const spot = readSpot(text),
    then =
      seen.sheetNamed(text) ??
      seen.sheets.find((s) => s.id === text) ??
      (spot?.sheet === undefined ? undefined : seen.sheetNamed(spot.sheet)),
    sheet = then === undefined ? undefined : book.sheet(then.id)
  return (
    sheet ??
    refuse(
      'invalid',
      `There is no sheet called "${name}". The sheets are: ${seen.sheets
        .slice(0, 20)
        .map((s) => s.name)
        .join(', ')}. To add one in the same call, put addSheet before this edit`,
    )
  )
}

export interface FormulaPlace {
  readonly sheet: SheetId
  readonly row?: RowKey | undefined
  readonly column?: ColumnKey | undefined
  readonly own?: Own | undefined
  readonly seen?: WorkbookReader | undefined
}
export function formulaFrom(
  book: WorkbookReader,
  text: string,
  at: FormulaPlace,
): Formula | Refusal<'invalid' | 'deleted'> {
  const seen = at.seen ?? asSeen(book),
    plain = withNames(text, book, seen, at.own),
    sheet = seen.sheet(at.sheet)
  if (isRefusal(plain)) return plain
  if (sheet === undefined) return refuse('deleted', 'That sheet is not there any more')
  const row = at.row === undefined ? undefined : sheet.rows.positionOf(at.row),
    column = at.column === undefined ? undefined : sheet.columns.positionOf(at.column)
  const formula = readFormula(plain, {
    book: seen,
    sheet,
    typed: true,
    ...(row === undefined ? {} : { row }),
    ...(column === undefined ? {} : { column }),
  })
  const unknown = isRefusal(formula) ? undefined : unknownSheet(formula, seen)
  if (unknown !== undefined)
    return refuse(
      'invalid',
      `The formula ${text} names the sheet "${unknown}", which is not there. The sheets are: ${seen.sheets.map((s) => s.name).join(', ')}. To add one in the same call, put addSheet before this edit`,
    )
  if (isRefusal(formula)) return formula
  const read = withTablesNow(book, formula)
  return seen === book ? read : standing(book, read, at.sheet, text)
}
function unknownSheet({ parts }: Formula, book: WorkbookReader): string | undefined {
  const words = parts
      .filter((p) => typeof p === 'string')
      .join(' ')
      .replaceAll(/"(?:[^"]|"")*"|#DIV\/0!/gi, '""'),
    named = [...words.matchAll(/(?<![#\]'\p{L}\p{N}_.])(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!/gu)].map(
      ([, quoted, plain]) => quoted?.replaceAll("''", "'") ?? plain ?? '',
    )
  return named.find((name) => !name.includes('[') && name.split(':').some((one) => sheetMeant(book, one) === undefined))
}
function standing(book: WorkbookReader, formula: Formula, home: SheetId, text: string): Formula | Refusal<'deleted'> {
  const gone = formula.parts.some(
    (part) => typeof part !== 'string' && at(book.sheet(part.sheet ?? home), part.shape, part.area),
  )
  const parts = formula.parts.map((part) => {
    if (typeof part === 'string') return part
    const sheet = book.sheet(part.sheet ?? home),
      { area } = part,
      box = sheet === undefined ? undefined : boxIn(sheet, area)
    if (box === undefined) return part
    const turned = box.fromRow > box.toRow,
      across = box.fromColumn > box.toColumn
    if (!turned && !across) return part
    const { fixed } = part
    return {
      ...part,
      fixed: {
        fromRow: turned ? fixed.toRow : fixed.fromRow,
        toRow: turned ? fixed.fromRow : fixed.toRow,
        fromColumn: across ? fixed.toColumn : fixed.fromColumn,
        toColumn: across ? fixed.fromColumn : fixed.toColumn,
      },
      area: {
        fromRow: turned ? area.toRow : area.fromRow,
        toRow: turned ? area.fromRow : area.toRow,
        fromColumn: across ? area.toColumn : area.fromColumn,
        toColumn: across ? area.fromColumn : area.toColumn,
      },
    }
  })
  return gone
    ? refuse('deleted', `The formula ${text} uses a cell that was deleted earlier in this batch`)
    : { ...formula, parts }
}
function at(sheet: SheetReader | undefined, shape: 'cell' | 'range' | 'rows' | 'columns', area: Area): boolean {
  if (sheet === undefined) return true
  const rows = [area.fromRow, area.toRow].some(
      (k) => sheet.rows.positionOf(k) === undefined && sheet.rows.orderOf(k) !== undefined,
    ),
    columns = [area.fromColumn, area.toColumn].some(
      (k) => sheet.columns.positionOf(k) === undefined && sheet.columns.orderOf(k) !== undefined,
    )
  return shape === 'columns' ? columns : shape === 'rows' ? rows : rows || columns
}
