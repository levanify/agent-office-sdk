import {
  taking,
  defineEdit,
  isRefusal,
  listOf,
  placeFrom,
  record,
  refuse,
  type NonEmpty,
  type Touch,
} from '@office/core'
import { signedNote, Source } from '@office/draw'
import { Schema } from 'effect'
import { calculatorOf } from '../../calculator/calculate.ts'
import { filledIn } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { lastingScalar, words } from '../../changing/lasting.ts'
import { same } from '../../changing/same.ts'
import { locate } from '../../changing/where.ts'
import { spotName } from '../../changing/writing.ts'
import { Scalar, shownValue, type Cell } from '../../model/cell.ts'
import { ColumnKey, RowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfCell } from '../../model/place.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Confirmed = record({
  sheets: listOf(
    record({
      sheet: SheetId,
      cells: listOf(
        record({ row: RowKey, column: ColumnKey, value: Scalar, given: Schema.optional(Schema.Literal(true)) }),
      ),
    }),
  ),
  sources: listOf(Source),
})
interface Found {
  readonly sheet: SheetReader
  readonly row: RowKey
  readonly column: ColumnKey
  readonly cell: Cell
}
const stillHolds = 'that this number still holds',
  wasGiven = 'as what Excel shows now',
  isOld = (cell: Cell | undefined): boolean =>
    cell?.result?.state === 'may_be_old' || cell?.result?.state === 'out_of_date'
const inWords = (value: ReturnType<typeof shownValue>): string =>
  typeof value === 'object' ? (value?.error ?? '') : String(value)
const nameOf = ({ sheet, row, column }: Found): string => spotName(sheet, { row, column }),
  keyOf = (sheet: string, { row, column }: Pick<Found, 'row' | 'column'>): string => `${sheet}/${row}/${column}`
const formulasIn = (sheet: SheetReader, spots: Iterable<Pick<Found, 'row' | 'column'>>): readonly Found[] =>
  [...spots].flatMap(({ row, column }) => {
    const cell = sheet.cell(row, column)
    return cell?.formula === undefined ? [] : [{ sheet, row, column, cell }]
  })
export const confirmResults = defineEdit<WorkbookReader, Workbook>()({
  name: 'confirmResults',
  version: 1,
  role: 'editor',
  says: 'Let results that only Excel can work out, and that may be old, count as saved numbers, because a person says that they still hold',
  input: taking({
    range: Schema.optional(
      RangeAddress.annotate({ description: 'The cells, such as Revenue!B3:B9. Left out, all of them in the file' }),
    ),
    reviewed: Schema.optional(
      Schema.Array(
        taking({
          place: RangeAddress,
          value: Schema.Union([Schema.Finite, Schema.String, Schema.Boolean, Schema.Null]),
        }),
      )
        .check(Schema.isMinLength(1), Schema.isMaxLength(500))
        .annotate({ description: 'Exact single cells and values seen at the base revision. Use instead of range' }),
    ),
    values: Schema.optional(
      Schema.Array(taking({ place: RangeAddress, value: Schema.Union([Schema.Finite, Schema.String, Schema.Boolean]) }))
        .check(Schema.isMinLength(1), Schema.isMaxLength(5_000))
        .annotate({
          description:
            'New values from a person or a file refreshed in Excel, never made up. The formulas stay, such as =BDP(...). Use instead of range and reviewed',
        }),
    ),
    oldIsFine: Schema.optional(
      Schema.Boolean.annotate({ description: 'Say true only when a person said that these numbers still hold' }),
    ),
  }),
  stored: Confirmed,
  refuses: ['deleted', 'missing_number', 'not_allowed', 'unconfirmed'],
  resolve: (book, { range, reviewed, values, oldIsFine }, context) => {
    const calculator = calculatorOf(book),
      found = range === undefined ? undefined : locate(book, range),
      signature = (f: Found, why: 'holds' | 'given' = 'holds'): Source | undefined =>
        signedNote(context, words(placeOfCell(f.sheet.id, f.row, f.column)), ({ byName, when }) =>
          why === 'given'
            ? `${byName} gave this value on ${when.slice(0, 10)} ${wasGiven}`
            : `${byName} said on ${when.slice(0, 10)} ${stillHolds}`,
        )
    if (isRefusal(found)) return found
    if (calculator === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'The numbers are still being calculated. Try again in a moment')
    }
    const apart = new Set(calculator.onlyExcel().map((at) => keyOf(at.sheet, at)))
    const picked = new Map<string, Found>()
    if (values !== undefined) {
      if (reviewed !== undefined || range !== undefined)
        return refuse('invalid', 'Send new values without a range or reviewed cells')
      const given = new Map<string, Found & { readonly value: ReturnType<typeof lastingScalar> }>()
      for (const { place, value } of values) {
        const spot = locate(book, place)
        if (isRefusal(spot)) return spot
        const { sheet, box, area } = spot,
          row = area.fromRow,
          column = area.fromColumn,
          key = keyOf(sheet.id, { row, column }),
          cell = sheet.cell(row, column)
        if (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || given.has(key))
          return refuse('invalid', 'Name each cell with a new value once, by itself')
        if (cell?.formula === undefined || !apart.has(key))
          return refuse(
            'invalid',
            `${spotName(sheet, { row, column })} has no formula that only Excel can work out. Write to it with setCells`,
          )
        if (cell.formula.kind !== 'plain')
          return refuse(
            'invalid',
            `The formula in ${spotName(sheet, { row, column })} fills several cells, so its values have to come from Excel. Refresh the file there and upload it again`,
          )
        given.set(key, {
          sheet,
          row,
          column,
          cell,
          value: lastingScalar(typeof value === 'string' ? words(value) : value),
        })
      }
      return {
        sheets: [...Map.groupBy(given.values(), (f) => f.sheet.id)].map(([sheet, cells]) => ({
          sheet,
          cells: cells.map(({ row, column, value }) => ({ row, column, value, given: true as const })),
        })),
        sources: [...given.values()].flatMap((f) => signature(f, 'given') ?? []),
      }
    }
    if (reviewed !== undefined && range !== undefined) return refuse('invalid', 'Use either reviewed cells or a range')
    for (const { place, value } of reviewed ?? []) {
      const spot = locate(book, place)
      if (isRefusal(spot)) return spot
      const { sheet, box, area } = spot,
        row = area.fromRow,
        column = area.fromColumn,
        key = keyOf(sheet.id, { row, column })
      if (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || picked.has(key))
        return refuse('invalid', 'Name each reviewed cell once, by itself')
      const cell = sheet.cell(row, column)
      if (cell?.formula === undefined || !isOld(cell) || !apart.has(key))
        return refuse(
          'deleted',
          `${spotName(sheet, { row, column })} holds no old number that waits for a yes. Its number is up to date, or its formula is gone. Check the list again`,
        )
      const actual = shownValue(cell)
      if (!same(actual !== null && typeof actual === 'object' ? actual.error : actual, value))
        return refuse('deleted', 'A reviewed value has changed. Check the list again')
      picked.set(key, { sheet, row, column, cell })
    }
    const all =
      reviewed !== undefined
        ? [...picked.values()]
        : found === undefined
          ? book.sheets.flatMap((sheet) =>
              formulasIn(
                sheet,
                [...sheet.filledRows].flatMap(([row, cells]) => [...cells.keys()].map((column) => ({ row, column }))),
              ),
            )
          : formulasIn(found.sheet, filledIn(found.sheet, found.box))
    const missing = all.find(
        (f) => (f.cell.result === undefined || f.cell.result.state === 'missing') && apart.has(keyOf(f.sheet.id, f)),
      ),
      unsure = all.filter(({ cell }) => isOld(cell)),
      held = unsure.filter((f) => apart.has(keyOf(f.sheet.id, f))),
      [first] = held,
      [worked] = unsure
    if (first === undefined && missing !== undefined)
      return refuse(
        'missing_number',
        `${nameOf(missing)} has no number yet, so nobody can say that it still holds. Calculate it in Excel, or type a number`,
      )
    if (first === undefined)
      return refuse(
        'invalid',
        worked === undefined
          ? 'None of these numbers is old'
          : `${nameOf(worked)} is worked out from other numbers that may be old. Confirm those, and it is calculated again`,
      )
    const old = held.map((f) => ({ place: nameOf(f), value: inWords(shownValue(f.cell)) }))
    if (oldIsFine !== true)
      return refuse(
        'unconfirmed',
        `Only a person can say that the number in ${nameOf(first)} still holds. Ask one, and then add "oldIsFine": true`,
        undefined,
        old,
      )
    const sources = held.flatMap((f) => signature(f) ?? [])
    if (sources.length < held.length) return refuse('invalid', 'Only a person who is signed in can do this')
    for (const one of old) context.letStand?.(one)
    return {
      sheets: [...Map.groupBy(held, (f) => f.sheet.id)].map(([sheet, cells]) => ({
        sheet,
        cells: cells.map(({ row, column, cell }) => ({ row, column, value: lastingScalar(shownValue(cell)) })),
      })),
      sources,
    }
  },
  check: (book, { sheets }) => {
    for (const { sheet, cells } of sheets)
      for (const { row, column, value, given } of cells) {
        const cell = book.sheet(sheet)?.cell(row, column)
        if (cell?.formula === undefined || (given !== true && (!isOld(cell) || !same(shownValue(cell), value))))
          return refuse(
            'deleted',
            'One of these numbers has changed since, or it is not there any more. Look at them again',
          )
      }
    return undefined
  },
  touches: (_book, { sheets }): NonEmpty<Touch> => {
    const [first = { uses: placeFrom('calculation/moment'), what: 'existence' }, ...rest] = sheets.flatMap(
      ({ sheet, cells }) =>
        cells.map(({ row, column }): Touch => ({ writes: placeOfCell(sheet, row, column), what: 'content' })),
    )
    return [first, ...rest]
  },
  apply: (book, { sheets, sources }) =>
    undoable(book, (to) => {
      const places = new Set<string>(sources.map((s) => s.at)),
        before = book.margin.sources.filter(
          (s) => (s.note?.endsWith(stillHolds) === true || s.note?.endsWith(wasGiven) === true) && places.has(s.at),
        )
      for (const { sheet, cells } of sheets)
        to.results(
          sheet,
          cells.map(({ row, column, value }) => ({ row, column, value })),
        )
      to.sources([...before.map((s) => [s.id, undefined] as const), ...sources.map((s) => [s.id, s] as const)])
    }),
  example: { range: 'Revenue!B3:B9', oldIsFine: true },
})
