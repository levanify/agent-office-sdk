import { taking, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { hereOf, spotsIn } from '../../changing/edit-parts.ts'
import { CellAddress, LinksMayGo, RangeAddress } from '../../changing/inputs.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { partsArrive, whyTwoRemarks } from '../../changing/parts-arrive.ts'
import { linksGo } from '../../changing/links-go.ts'
import { moveWay, shiftCells } from '../../changing/shift-cells.ts'
import { moveTouches, whyNotMoveCells } from '../../changing/shift-checks.ts'
import { locate, locateCell } from '../../changing/where.ts'
import { whyLocked, whyNotWrite } from '../../changing/writing.ts'
import { contains, minus, shifted, sizeOf } from '../../model/boxes.ts'
import { Area } from '../../model/cell.ts'
import { ColumnKey, RowKey, SheetId, mostColumns, mostRows } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const moveCells = defineEdit<WorkbookReader, Workbook>()({
  name: 'moveCells',
  version: 1,
  role: 'editor',
  says: 'Move cells, as cut and paste does. Formulas that use them follow them',
  input: taking({ from: RangeAddress, to: CellAddress, linksMayGo: LinksMayGo }),
  stored: record({
    from: SheetId,
    area: Area,
    to: SheetId,
    row: RowKey,
    column: ColumnKey,
    linksMayGo: Schema.optional(MayGo),
  }),
  refuses: [
    'deleted',
    'not_allowed',
    'unsupported',
    'falls_off',
    'would_split',
    'heading',
    'pivot',
    'everything',
    'part_of_array',
    'part_of_sensitivity',
    'covered',
    'linked',
    'unconfirmed',
    'missing_number',
    'in_the_way',
  ],
  resolve: (book, { from, to, linksMayGo }, { later }) => {
    const source = locate(book, from),
      target = locateCell(book, to)
    if (isRefusal(source)) return source
    if (isRefusal(target)) return target
    if (source.whole !== 'cells' && source.whole !== 'sheet')
      return refuse(
        'invalid',
        'Name the cells to move, such as Revenue!A1:C9. To move whole rows, insert empty ones, move the cells and delete the old rows',
      )
    const { rows, columns } = sizeOf(source.box),
      end = { row: target.box.fromRow + rows - 1, column: target.box.fromColumn + columns - 1 }
    if (end.row > mostRows || end.column > mostColumns) return refuse('invalid', 'The cells do not fit there')
    return {
      from: source.sheet.id,
      area: source.area,
      to: target.sheet.id,
      row: target.area.fromRow,
      column: target.area.fromColumn,
      ...mayGo(
        book,
        linksMayGo,
        [
          {
            sheet: target.sheet,
            box: {
              fromRow: target.box.fromRow,
              fromColumn: target.box.fromColumn,
              toRow: end.row,
              toColumn: end.column,
            },
          },
        ],
        later,
      ),
    }
  },
  check: (book, { from, area, to, row, column, linksMayGo }) => {
    const here = hereOf(book, from, area),
      there = hereOf(book, to, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    if (here === undefined || there === undefined) return missing('A cell of this move')
    const rows = there.box.fromRow - here.box.fromRow,
      columns = there.box.fromColumn - here.box.fromColumn,
      target = shifted(here.box, rows, columns),
      way = moveWay(here.box, rows, columns, from !== to)
    const own = (at: { readonly row: RowKey; readonly column: ColumnKey }): boolean =>
      from === to &&
      contains(here.box, {
        fromRow: here.sheet.rows.positionOf(at.row) ?? 0,
        toRow: here.sheet.rows.positionOf(at.row) ?? 0,
        fromColumn: here.sheet.columns.positionOf(at.column) ?? 0,
        toColumn: here.sheet.columns.positionOf(at.column) ?? 0,
      })
    return saysNo(
      (from === to ? undefined : whyTwoRemarks(book, here, there.sheet, rows, columns)) ??
        whyNotMoveCells(book, here.sheet, there.sheet, here.box, way, target) ??
        whyLocked(book, here.sheet, spotsIn(here.sheet, here.box)) ??
        whyNotWrite(
          book,
          to,
          spotsIn(there.sheet, target).filter((s) => !own(s)),
          { linksMayGo },
        ),
    )
  },
  touches: (book, { from, area, to, row, column }) => {
    const here = hereOf(book, from, area),
      there = hereOf(book, to, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    return here === undefined || there === undefined
      ? [{ uses: placeFrom(from), what: 'existence' }]
      : moveTouches(
          book,
          here.sheet,
          there.sheet,
          here.box,
          there.box.fromRow - here.box.fromRow,
          there.box.fromColumn - here.box.fromColumn,
        )
  },
  apply: (book, { from, area, to: onto, row, column }) =>
    undoable(book, (to) => {
      const here = hereOf(book, from, area),
        there = hereOf(book, onto, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
      if (here === undefined || there === undefined) return
      const rows = there.box.fromRow - here.box.fromRow,
        columns = there.box.fromColumn - here.box.fromColumn
      linksGo(
        to,
        onto,
        from === onto ? minus(shifted(here.box, rows, columns), here.box) : [shifted(here.box, rows, columns)],
      )
      if (from !== onto) partsArrive(to, { from, to: onto, source: here.box, rows, columns, moves: true })
      shiftCells(to, { from, to: onto, way: moveWay(here.box, rows, columns, from !== onto) })
    }),
  example: { from: 'Revenue!A3:C4', to: 'Revenue!F3' },
})
