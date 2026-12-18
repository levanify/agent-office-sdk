import { z } from 'zod'
import { Amount, Position, UserText, defineEdit, defineInverse, defineType, each, lastingId, neverHappens, nonEmpty, placeOf, record, refuse, someOf, undoWith, type Edit, type Inverse, type NonEmpty, type Place } from './core.ts'

export const RowId = lastingId('RowId', 'r_')
export type RowId = z.infer<typeof RowId>
export const ColumnId = lastingId('ColumnId', 'c_')
export type ColumnId = z.infer<typeof ColumnId>

/** What a cell holds. The kind must be checked before the value can be used. */
export const CellValue = z.discriminatedUnion('kind', [
  record({ kind: z.literal('number'), number: Amount }),
  record({ kind: z.literal('text'), text: UserText }),
  record({ kind: z.literal('empty') }),
])
export type CellValue = z.infer<typeof CellValue>
/** A result says how far it can be trusted. `may_be_old`: an outside source gave it, and may say something else today. `out_of_date`: something it depends on has changed. Both give it another name, so nobody takes it for a current number by mistake. `missing` has no number at all. */
export type CellResult =
  | { readonly state: 'calculated'; readonly value: CellValue }
  | { readonly state: 'saved'; readonly value: CellValue }
  | { readonly state: 'may_be_old'; readonly lastKnown: CellValue }
  | { readonly state: 'out_of_date'; readonly lastKnown: CellValue }
  | { readonly state: 'missing' }

/** A row taken out of the sheet, with what is needed to put it back. */
const RemovedRow = record({ row: RowId, after: z.union([RowId, z.literal('start')]), cells: z.array(record({ column: ColumnId, value: CellValue })).readonly() })
type RemovedRow = z.infer<typeof RemovedRow>

export interface SheetReader {
  readonly kind: 'sheet'
  readonly cell: (row: RowId, column: ColumnId) => CellValue
  readonly result: (row: RowId, column: ColumnId) => CellResult
  readonly rowAt: (position: Position) => RowId | undefined
  readonly has: (row: RowId) => boolean
  readonly rowBefore: (row: RowId) => Place | 'start'
  readonly rowCount: number
  readonly unknownParts: readonly string[]
}
export interface SheetWriter extends SheetReader {
  readonly setCell: (row: RowId, column: ColumnId, value: CellValue) => CellValue
  readonly insertRows: (before: RowId, rows: NonEmpty<RowId>) => void
  /** Gives back what it removed, so nobody can delete a row and lose its content. */
  readonly removeRows: (rows: NonEmpty<RowId>) => NonEmpty<RemovedRow>
  readonly putBack: (rows: NonEmpty<RemovedRow>) => void
}

const rows = record({ rows: someOf(RowId) })
const removed = record({ removed: nonEmpty(RemovedRow) })
const existence = (row: RowId) => ({ writes: placeOf(row), what: 'existence' as const })

export const deleteRows: Edit<SheetReader, SheetWriter, 'deleteRows', z.infer<typeof rows>, z.infer<typeof rows>> = defineEdit<SheetReader, SheetWriter>()({
  name: 'deleteRows', version: 1, role: 'editor', input: rows, stored: rows,
  refuses: ['deleted', 'last_one', 'unsupported'],
  resolve: (_state, input) => input,
  check: (state, edit) => {
    if (!edit.rows.every((row) => state.has(row))) return refuse('deleted', 'A row is not there any more')
    if (edit.rows.length >= state.rowCount) return refuse('last_one', 'A sheet needs at least one row')
    if (state.unknownParts.length > 0) return refuse('unsupported', `May hold positions: ${state.unknownParts.join(', ')}`)
    return undefined
  },
  touches: (_state, edit) => each(edit.rows, existence),
  apply: (state, edit) => undoWith(restoreRows, { removed: state.removeRows(edit.rows) }),
  example: { rows: [RowId.parse('r_1')] },
})

/** Puts rows back with everything they held. Its place must still be there, and the rows must not be. */
export const restoreRows: Inverse<SheetReader, SheetWriter, 'restoreRows', z.infer<typeof removed>> = defineInverse<SheetReader, SheetWriter>()({
  name: 'restoreRows', version: 1, stored: removed, refuses: ['exists', 'deleted'],
  check: (state, edit) => {
    const back = edit.removed.map((r) => r.row)
    if (new Set(back).size < back.length || back.some((row) => state.has(row))) return refuse('exists', 'A row is there already')
    if (edit.removed.some((r) => r.after !== 'start' && !state.has(r.after) && !back.includes(r.after))) return refuse('deleted', 'The row above it has gone')
    return undefined
  },
  touches: (_state, edit) => each(edit.removed, (r) => existence(r.row)),
  apply: (state, edit) => { state.putBack(edit.removed); return undoWith(deleteRows, { rows: each(edit.removed, (r) => r.row) }) },
})

const askInsert = record({ before: Position, count: z.number().int().positive() })
const newRows = record({ before: RowId, rows: someOf(RowId) })
export const insertRows: Edit<SheetReader, SheetWriter, 'insertRows', z.infer<typeof askInsert>, z.infer<typeof newRows>> = defineEdit<SheetReader, SheetWriter>()({
  name: 'insertRows', version: 1, role: 'editor', input: askInsert, stored: newRows,
  refuses: ['deleted', 'exists', 'unsupported'],
  resolve: (state, input, { ids }) => {
    const before = state.rowAt(input.before), id = () => RowId.parse(ids.next())
    if (before === undefined) return refuse('invalid', 'No such row')
    return { before, rows: [id(), ...Array.from({ length: input.count - 1 }, id)] }
  },
  check: (state, edit) => !state.has(edit.before) ? refuse('deleted', 'The row below it has gone')
    : edit.rows.some((row) => state.has(row)) ? refuse('exists', 'A row is there already')
    : state.unknownParts.length > 0 ? refuse('unsupported', 'May hold positions') : undefined,
  touches: (state, edit) => [{ opens: [state.rowBefore(edit.before), placeOf(edit.before)] }],   // any range across this gap has grown
  apply: (state, edit) => { state.insertRows(edit.before, edit.rows); return undoWith(deleteRows, { rows: edit.rows }) },
  example: { before: Position.parse(14), count: 1 },
})

export function describe(value: CellValue): string {
  switch (value.kind) {
    case 'number': return value.number.toFixed(2)
    case 'text': return value.text
    case 'empty': return ''
    default: return neverHappens(value)
  }
}

export const sheet = defineType<SheetReader, SheetWriter>()({
  name: 'sheet', edits: [insertRows, deleteRows], inverses: [restoreRows],
  open: () => { throw new Error('not built') }, save: () => new Uint8Array(),
  overlaps: () => true,
})
