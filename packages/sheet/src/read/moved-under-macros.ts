import { giving, readAs, namesInShort, type Recorded } from '@office/core'
import { Result, Schema } from 'effect'
import type { Words } from '../file/macro-letters.ts'
import { macroPart, macrosIn, type MacrosHere } from '../file/macros-in.ts'
import { readSpot } from '../model/address.ts'
import { runsOf } from '../model/axis.ts'
import { ColumnKey, RowKey, SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { touchName } from './macro-replies.ts'

type Touch = MacrosHere['touches'][number]
interface Shift {
  readonly sheet: SheetId
  readonly fromRow: number
  readonly fromColumn: number
}
const On = giving({ sheet: SheetId }),
  NewRows = giving({ sheet: SheetId, before: RowKey, rows: Schema.suspend(() => runsOf(RowKey)) }),
  NewColumns = giving({ sheet: SheetId, before: ColumnKey, columns: Schema.suspend(() => runsOf(ColumnKey)) }),
  Moved = giving({ from: SheetId, to: SheetId })
const counted = (runs: readonly { readonly count: number }[]): number => runs.reduce((n, { count }) => n + count, 0)
const shifting: ReadonlySet<string> = new Set([
    'deleteRows',
    'deleteColumns',
    'insertCells',
    'deleteCells',
    'moveAxes',
    'sort',
  ]),
  renaming: ReadonlySet<string> = new Set(['renameSheet', 'deleteSheet', 'setName', 'deleteName'])
function shiftsOf(book: WorkbookReader, { edits }: Recorded): readonly Shift[] {
  const whole = (sheet: SheetId): Shift => ({ sheet, fromRow: 1, fromColumn: 1 }),
    on = (id: SheetId, see: (sheet: SheetReader) => Partial<Shift>): readonly Shift[] => {
      const sheet = book.sheet(id)
      return sheet === undefined ? [] : [{ ...whole(id), ...see(sheet) }]
    }
  return edits.flatMap(({ edit, recorded }): readonly Shift[] => {
    if (edit === 'insertRows') {
      const data = Result.getOrUndefined(readAs(NewRows, recorded))
      return data === undefined
        ? []
        : on(data.sheet, ({ rows }) => ({ fromRow: (rows.positionOf(data.before) ?? 1) - counted(data.rows) }))
    }
    if (edit === 'insertColumns') {
      const data = Result.getOrUndefined(readAs(NewColumns, recorded))
      return data === undefined
        ? []
        : on(data.sheet, ({ columns }) => ({
            fromColumn: (columns.positionOf(data.before) ?? 1) - counted(data.columns),
          }))
    }
    if (edit === 'moveCells') {
      const data = Result.getOrUndefined(readAs(Moved, recorded))
      return data === undefined ? [] : [...new Set([data.from, data.to])].map(whole)
    }
    const data = shifting.has(edit) ? Result.getOrUndefined(readAs(On, recorded)) : undefined
    return data === undefined ? [] : [whole(data.sheet)]
  })
}
const isMoved = (touch: Touch, shifts: readonly Shift[]): boolean => {
  const box = touch.kind === 'cells' ? readSpot(touch.at)?.box : undefined
  return (
    box !== undefined &&
    shifts.some(
      (s) =>
        (touch.on === undefined ? touch.sheet === undefined : touch.on === s.sheet) &&
        box.toRow >= s.fromRow &&
        box.toColumn >= s.fromColumn,
    )
  )
}
const whose = (touches: readonly Touch[]): string =>
  namesInShort([...new Set(touches.map((t) => (t.procedure === undefined ? t.module : `${t.module}.${t.procedure}`)))])
export function underMacros(book: WorkbookReader, recorded: Recorded, words: Words): readonly string[] {
  const shifts = shiftsOf(book, recorded),
    renames = recorded.edits.some(({ edit }) => renaming.has(edit))
  if ((shifts.length === 0 && !renames) || macroPart(book) === undefined) return []
  const here = macrosIn(book, words)
  if (here === undefined) return []
  if (here === 'cannot be read')
    return ['This workbook has macros that we cannot read. They may use cells that moved, so check them in Excel']
  const moved = here.touches.filter((t) => isMoved(t, shifts)),
    sheets = new Set(book.sheets.map((s) => s.name.toLowerCase())),
    names = new Set([
      ...book.names.map((n) => n.name.toLowerCase()),
      ...book.sheets.flatMap((s) => s.parts.tables.map((t) => t.name.toLowerCase())),
    ]),
    gone = renames
      ? here.touches.filter(
          (t) =>
            (t.kind === 'sheet' && !sheets.has(t.at.toLowerCase())) ||
            (t.kind === 'name' && !names.has(t.at.replace(/\[.*$/, '').toLowerCase())),
        )
      : []
  return [
    ...(moved.length === 0
      ? []
      : [
          `Macros use cells that may have moved: ${namesInShort([...new Set(moved.map(touchName))])} in ${whose(moved)}. A macro does not follow moved cells, so somebody has to check its code before it runs again`,
        ]),
    ...(gone.length === 0
      ? []
      : [
          `Macros use names that are not in this workbook now: ${namesInShort([...new Set(gone.map((t) => t.at))])} in ${whose(gone)}. Rename them in the macro too, or it will stop there`,
        ]),
  ]
}
