import { taking, defineEdit, isRefusal, placeFrom, record, type Touch, ownData } from '@office/core'
import { Schema } from 'effect'
import { hereOf } from '../../changing/edit-parts.ts'
import { filterPlace, spansOf, whyNotFilter } from '../../changing/filter-place.ts'
import { hides } from '../../calculator/filtered-rows.ts'
import { FilterAsk } from '@office/core'
import { columnsFrom } from '../../calculator/filtering.ts'
import { keepDrawings } from '../../changing/geometry.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { filterSize, keptSize, plainSize } from '../../changing/kept-size.ts'
import { rowRuns, rowsIn } from '../../changing/new-keys.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { hiddenByFilters, judgedAgain } from '../../changing/released-rows.ts'
import { RowRuns } from '../../changing/runs.ts'
import { boxIn } from '../../model/boxes.ts'
import { largest, smallest } from '../../model/extremes.ts'
import { Area } from '../../model/cell.ts'
import { SheetId, TableId, type RowKey } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfArea, placeOfRows, placeOfTable } from '../../model/place.ts'
import { Filter, type LineSize } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
const readFilter = ownData(Filter)

function othersJudge(
  book: WorkbookReader,
  id: SheetId,
  table: TableId | undefined,
  show: typeof RowRuns.Type,
): readonly Touch[] {
  const sheet = book.sheet(id),
    at = rowsIn(show).flatMap((row) => sheet?.rows.positionOf(row) ?? [])
  return sheet === undefined || at.length === 0
    ? []
    : judgedAgain(sheet, { fromRow: smallest(at, 1), toRow: largest(at, 1), fromColumn: 1, toColumn: 1 }, table)
}
export const setFilter = defineEdit<WorkbookReader, Workbook>()({
  name: 'setFilter',
  version: 1,
  role: 'editor',
  says: 'Filter rows by value or displayed fill or font colour, or clear the filter. One per table and one for the rest of a sheet',
  input: taking({
    range: RangeAddress.annotate({
      description: 'The name of a table, or a range with its headings, such as Deals!A1:D20',
    }),
    columns: Schema.NullOr(Schema.Array(FilterAsk).check(Schema.isMaxLength(100))).annotate({
      description: '[] shows all rows and keeps the buttons. null takes the filter away',
    }),
    replace: Schema.optional(Schema.Boolean).annotate({
      description: 'Say true when the filter of the sheet may move here from somewhere else',
    }),
  }),
  stored: record({
    sheet: SheetId,
    table: Schema.optional(TableId),
    area: Area,
    filter: Schema.NullOr(Filter),
    hide: RowRuns,
    show: RowRuns,
    independent: Schema.optional(Schema.Literal(true)),
    replace: Schema.optional(Schema.Boolean),
  }),
  refuses: ['deleted', 'not_allowed', 'elsewhere', 'in_the_way'],
  resolve: (book, { range, columns, replace }) => {
    const found = filterPlace(book, range)
    if (isRefusal(found)) return found
    const { sheet, box, table, area, data } = found,
      asked = columns === null ? [] : columnsFrom(book, sheet, box, columns)
    if (isRefusal(asked)) return asked
    const filter = columns === null ? null : readFilter({ area, columns: asked }),
      hidden = hides(book, sheet, { data, columns: filter?.columns ?? [] }),
      rows = Array.from({ length: data.toRow - data.fromRow + 1 }, (_, i) => data.fromRow + i)
    const other =
        sheet.parts.filter === null || table !== undefined ? undefined : boxIn(sheet, sheet.parts.filter.area),
      freed =
        other === undefined
          ? []
          : Array.from({ length: other.toRow - other.fromRow }, (_, i) => other.fromRow + 1 + i).filter(
              (r) => r < data.fromRow || r > data.toRow,
            )
    const sizeOf = (row: number): LineSize | undefined => {
        const key = sheet.rows.keyAt(row)
        return key === undefined ? undefined : sheet.rowSizes.get(key)
      },
      isFiltered = (row: number): boolean => sizeOf(row)?.filtered === true
    return {
      sheet: sheet.id,
      independent: true as const,
      ...(table === undefined ? {} : { table: table.id }),
      area,
      filter,
      hide: rowRuns(sheet.rows, spansOf(rows.filter(hidden))),
      show: rowRuns(
        sheet.rows,
        spansOf(
          [...rows.filter((r) => !hidden(r) && isFiltered(r)), ...freed.filter(isFiltered)].sort((a, b) => a - b),
        ),
      ),
      ...(replace === true ? { replace } : {}),
    }
  },
  check: (book, { sheet: id, table, area, replace }) => {
    const here = hereOf(book, id, area)
    return here === undefined || (table !== undefined && !here.sheet.parts.tables.some((t) => t.id === table))
      ? missing('That range')
      : saysNo(whyNotFilter(here, table, replace === true))
  },
  touches: (book, { sheet, table, area, hide, show, filter, independent }) => [
    { writes: placeFrom(`${sheet}/filter/${table ?? 'sheet'}`), what: 'content' },
    ...(independent === true && filter?.columns.some((c) => c.fill !== undefined || c.font !== undefined) === true
      ? [
          { uses: placeOfArea(sheet, area), what: 'format' } as const,
          { uses: placeOfArea(sheet, area), what: 'content' } as const,
        ]
      : []),
    { uses: placeOfArea(sheet, area), what: 'existence' },
    ...(table === undefined ? [] : [{ uses: placeOfTable(sheet, table), what: 'existence' } as const]),
    ...[...hide, ...show].map((run) => ({
      writes: placeOfRows(sheet, run.first, rowsIn([run]).at(-1) ?? run.first),
      what: 'format' as const,
    })),
    ...othersJudge(book, sheet, table, show),
  ],
  apply: (book, { sheet: id, table, filter, hide, show, independent }) =>
    undoable(book, (to) => {
      const sheet = to.sheet(id),
        sized =
          (hidden: boolean) =>
          (key: RowKey): readonly [RowKey, LineSize | undefined] => [
            key,
            independent === true
              ? filterSize(sheet.rowSizes.get(key), hidden)
              : keptSize({ ...(sheet.rowSizes.get(key) ?? plainSize()), hidden, filtered: hidden }),
          ]
      if (table === undefined) to.part(id, 'filter', filter)
      else
        to.part(
          id,
          'tables',
          sheet.parts.tables.map((t) => {
            const { filter: _old, ...rest } = t
            return t.id !== table ? t : filter === null ? rest : { ...rest, filter }
          }),
        )
      const stays = hiddenByFilters(book, to.sheet(id), { table }),
        shown = rowsIn(show).filter((key) => {
          const at = sheet.rows.positionOf(key)
          return at !== undefined && !stays(at)
        })
      keepDrawings(to, id, () => {
        to.rowSizes(id, new Map([...rowsIn(hide).map(sized(true)), ...shown.map(sized(false))]))
      })
    }),
  example: { range: 'Deals', columns: [{ column: 'Price', conditions: [{ is: 'greaterThan', value: 4 }] }] },
})
