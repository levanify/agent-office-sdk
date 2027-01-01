import { type Asked } from '../model/host-call.ts'
import type { NativeObject } from './ownership.ts'
import type { Shapes } from './shapes.ts'
import type { NativeType } from '../model/native-chart.ts'
import { fieldsOf } from '../model/fields.ts'
import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import type { Rectangle, Value, Cell } from '../model/selection.ts'
import { Effect, Result, Schema } from 'effect'

type Loadable = { readonly load: (fields: string) => void }
export interface SelectedRange extends Loadable {
  readonly getTables?: (fullyContained: boolean) => Loadable & {
    readonly items: readonly { readonly getRange: () => SelectedRange }[]
  }
  readonly worksheet: Loadable & {
    readonly id: unknown
    readonly name: unknown
    readonly shapes?: Shapes
    readonly charts?: {
      readonly load?: (properties: string) => void
      readonly items?: readonly NativeObject[]
      readonly add: (
        type: NativeType,
        source: SelectedRange,
        by: 'Auto' | 'Columns',
      ) => Loadable & { readonly name: unknown; readonly chartType: unknown }
    }
  }
  readonly address: unknown
  readonly rowCount: unknown
  readonly columnCount: unknown
  readonly rowIndex: unknown
  readonly columnIndex: unknown
  readonly values: unknown
  readonly text: unknown
  readonly formulas: unknown
  readonly valueTypes: unknown
  readonly numberFormat: unknown
  readonly getRow: (index: number) => Loadable & { readonly rowHidden: unknown }
  readonly getColumn: (index: number) => Loadable & { readonly columnHidden: unknown }
}

function valueOf(type: string | undefined, raw: unknown): Value | undefined {
  switch (type) {
    case undefined:
      return undefined
    case 'Double':
    case 'Integer':
      return typeof raw === 'number' && Number.isFinite(raw) ? { kind: 'number', value: raw } : undefined
    case 'String':
    case 'Error':
      return typeof raw === 'string' ? { kind: type === 'Error' ? 'error' : 'text', value: raw } : undefined
    case 'Boolean':
      return typeof raw === 'boolean' ? { kind: 'boolean', value: raw } : undefined
    case 'Empty':
      return raw === '' || raw === null ? { kind: 'empty', value: null } : undefined
    default:
      return undefined
  }
}

export function readRange(range: SelectedRange, sync: () => Asked<unknown>): Asked<Rectangle | Refusal> {
  return Effect.gen(function* () {
    const sheet = range.worksheet
    const locate = () => {
      range.load('address,rowIndex,columnIndex,rowCount,columnCount')
      sheet.load('id,name')
    }
    locate()
    const bounds = yield* sync()
    if (isRefusal(bounds)) return bounds
    const dimensions = readAs(
      Schema.Struct({
        rowCount: Schema.Int.check(Schema.isGreaterThan(0)),
        columnCount: Schema.Int.check(Schema.isGreaterThan(0)),
        rowIndex: Schema.Natural,
        columnIndex: Schema.Natural,
        address: Schema.String.check(Schema.isMinLength(1)),
      }),
      range,
    )
    const invalid = refuse('invalid', 'Select one complete rectangle in a worksheet.')
    if (
      Result.isFailure(dimensions) ||
      typeof sheet.id !== 'string' ||
      sheet.id === '' ||
      typeof sheet.name !== 'string' ||
      sheet.name === ''
    )
      return invalid
    const { rowCount, columnCount, rowIndex, columnIndex, address } = dimensions.success
    const sheetId = sheet.id,
      sheetName = sheet.name
    if (rowIndex + rowCount > 1048576 || columnIndex + columnCount > 16384) return invalid
    if (rowCount * columnCount > 10000) return refuse('unsupported', 'Select at most 10,000 cells.')
    if (typeof range.getRow !== 'function' || typeof range.getColumn !== 'function')
      return refuse('unsupported', 'Excel cannot inspect hidden cells.')
    const rows = Array.from({ length: rowCount }, (_, i) => range.getRow(i))
    const columns = Array.from({ length: columnCount }, (_, i) => range.getColumn(i))
    for (const row of rows) row.load('rowHidden')
    for (const column of columns) column.load('columnHidden')
    locate()
    range.load('values,text,numberFormat,formulas,valueTypes')
    const contents = yield* sync()
    if (isRefusal(contents)) return contents
    if (
      sheet.id !== sheetId ||
      sheet.name !== sheetName ||
      range.address !== address ||
      range.rowIndex !== rowIndex ||
      range.columnIndex !== columnIndex ||
      range.rowCount !== rowCount ||
      range.columnCount !== columnCount
    ) {
      return refuse('changed_since', 'The worksheet or range changed during the read. Review it again.')
    }
    const matrix = <T>(item: Schema.Codec<T, unknown>) =>
      Schema.Array(Schema.Array(item).check(Schema.isBetweenLength(columnCount, columnCount))).check(
        Schema.isBetweenLength(rowCount, rowCount),
      )
    const scalar = Schema.Union([Schema.String, Schema.Finite, Schema.Boolean, Schema.Null])
    const data = readAs(
      Schema.Struct({
        values: matrix(scalar),
        formulas: matrix(scalar),
        valueTypes: matrix(Schema.String),
        text: matrix(Schema.String),
        numberFormat: matrix(Schema.String),
      }),
      range,
    )
    const hiddenRows = readAs(
      Schema.Array(Schema.Boolean),
      rows.map((row) => row.rowHidden),
    )
    const hiddenColumns = readAs(
      Schema.Array(Schema.Boolean),
      columns.map((column) => column.columnHidden),
    )
    if (Result.isFailure(data) || Result.isFailure(hiddenRows) || Result.isFailure(hiddenColumns)) return invalid
    const { values, formulas, valueTypes, text, numberFormat } = data.success
    const cells: Cell[][] = []
    for (const [r, line] of values.entries()) {
      const result: Cell[] = []
      for (const [c, raw] of line.entries()) {
        const value = valueOf(valueTypes[r]?.[c], raw),
          expression = formulas[r]?.[c],
          shown = text[r]?.[c]
        if (value === undefined || shown === undefined) return invalid
        const formula =
          typeof expression === 'string' && expression.startsWith('=') && expression !== raw ? expression : undefined
        result.push({ ...value, formula, text: shown, format: numberFormat[r]?.[c] })
      }
      cells.push(result)
    }
    return frozen({
      sheetId,
      sheetName,
      address,
      row: rowIndex,
      column: columnIndex,
      dateSystem: 'unknown',
      fields: fieldsOf(cells),
      rows: cells,
      shown: text,
      hiddenRows: hiddenRows.success,
      hiddenColumns: hiddenColumns.success,
    })
  })
}

const tableText = Schema.String.check(
  Schema.isMinLength(1),
  Schema.isMaxLength(255),
  Schema.makeFilter((value) => value === value.trim()),
)
const table = Schema.Struct({
  id: tableText,
  name: tableText,
  showHeaders: Schema.Boolean,
  showTotals: Schema.Boolean,
})

export function tableAt(selection: SelectedRange, sync: () => Asked<unknown>) {
  return Effect.gen(function* () {
    const missing = refuse('unsupported', 'Read a plain selection. Whole tables require ExcelApi 1.9.')
    if (typeof selection.getTables !== 'function') return missing
    const tables = selection.getTables(false)
    const load = () =>
      Effect.gen(function* () {
        tables.load('items/id,items/name,items/showHeaders,items/showTotals')
        yield* sync()
      })
    yield* load()
    const match = tables.items[0]
    if (!match || tables.items.length !== 1) return refuse('invalid', 'Select cells in exactly one table.')
    const parsed = readAs(table, match)
    if (Result.isFailure(parsed)) return refuse('invalid', 'Excel could not confirm the table identity.')
    const { id, name, showHeaders, showTotals } = parsed.success
    if (!showHeaders || showTotals)
      return refuse('unsupported', 'Select a plain range with headers and without the totals row.')
    if (typeof match.getRange !== 'function') return missing
    const verify = () =>
      Effect.gen(function* () {
        yield* load()
        const now = readAs(table, tables.items[0])
        if (
          tables.items.length !== 1 ||
          Result.isFailure(now) ||
          now.success.id !== id ||
          now.success.name !== name ||
          !now.success.showHeaders ||
          now.success.showTotals
        ) {
          return refuse('changed_since', 'The table changed during the read. Review it again.')
        }
        return undefined
      })
    return { range: match.getRange(), identity: { table: { id, name } }, verify }
  })
}

export const rangeRequired = () =>
  refuse('unsupported', 'Read the exact range directly for a saved binding or managed worksheet drawing.')
