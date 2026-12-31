import { taking, Amount, defineEdit, isRefusal, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { calculatorOf } from '../../calculator/calculate.ts'
import { hereOf, within } from '../../changing/edit-parts.ts'
import { CellAddress, LinksMayGo } from '../../changing/inputs.ts'
import { amount } from '../../changing/lasting.ts'
import { mayGo } from '../../changing/cited-again.ts'
import { MayGo } from '../../changing/links-may-go.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { seekZero } from '../../changing/seeking.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locateCell } from '../../changing/where.ts'
import { nameOf, spotName, whyNotWrite } from '../../changing/writing.ts'
import { placeOfCell } from '../../model/place.ts'
import { shownValue } from '../../model/cell.ts'
import { ColumnKey, RowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const Cell = record({ sheet: SheetId, row: RowKey, column: ColumnKey })
const areaOf = ({
  row,
  column,
}: Pick<typeof Cell.Type, 'row' | 'column'>): {
  readonly fromRow: RowKey
  readonly toRow: RowKey
  readonly fromColumn: ColumnKey
  readonly toColumn: ColumnKey
} => ({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })
export const goalSeek = defineEdit<WorkbookReader, Workbook>()({
  name: 'goalSeek',
  version: 1,
  role: 'editor',
  says: 'Find the number for one input that gives a result the wanted value, and write it there',
  input: taking({
    result: CellAddress.annotate({ description: 'The cell with the formula, such as Revenue!B12' }),
    wanted: Schema.Finite,
    input: CellAddress.annotate({ description: 'The cell whose number may change, such as Revenue!B3' }),
    close: Schema.optional(
      Schema.Finite.check(Schema.isGreaterThan(0)).annotate({
        description: 'How far from the wanted value is still fine. Left out, a millionth of it',
      }),
    ),
    from: Schema.optional(Schema.Finite.annotate({ description: 'The lowest number to try' })),
    to: Schema.optional(Schema.Finite.annotate({ description: 'The highest number to try' })),
    tries: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_000)).annotate({
        description: 'Left out, 200',
      }),
    ),
    linksMayGo: LinksMayGo,
  }),
  stored: record({ input: Cell, found: Amount, result: Cell, wanted: Amount, linksMayGo: Schema.optional(MayGo) }),
  refuses: [
    'deleted',
    'not_allowed',
    'part_of_array',
    'part_of_sensitivity',
    'covered',
    'pivot',
    'linked',
    'not_connected',
    'unknown_number',
    'not_found',
  ],
  resolve: (
    book,
    {
      result,
      wanted,
      input,
      close = Math.max(1e-9, Math.abs(wanted) * 1e-6),
      from = Number.NEGATIVE_INFINITY,
      to = Number.POSITIVE_INFINITY,
      tries = 200,
      linksMayGo,
    },
    { leaveToServer, later },
  ) => {
    const goal = locateCell(book, result),
      source = locateCell(book, input),
      calculator = calculatorOf(book)
    if (isRefusal(goal)) return goal
    if (isRefusal(source)) return source
    if (calculator === undefined) leaveToServer?.()
    if (calculator?.settled !== true)
      return refuse('invalid', 'goalSeek starts from the numbers as they are, and some of them are not calculated yet')
    const at = { sheet: goal.sheet.id, row: goal.area.fromRow, column: goal.area.fromColumn },
      into = { sheet: source.sheet.id, row: source.area.fromRow, column: source.area.fromColumn }
    const here = goal.sheet.cell(at.row, at.column),
      there = source.sheet.cell(into.row, into.column),
      start = shownValue(there) ?? 0,
      name = nameOf(goal.sheet, goal.box)
    if (here?.formula === undefined) return refuse('invalid', `${name} holds no formula, so nothing moves it`)
    if (there?.formula !== undefined || there?.spilledFrom !== undefined)
      return refuse('invalid', `${spotName(source.sheet, into)} holds a formula. The input has to be a typed number`)
    if (typeof start !== 'number')
      return refuse('invalid', `${spotName(source.sheet, into)} holds no number to start from`)
    if (from > to) return refuse('invalid', '"from" is higher than "to"')
    const unknown = new Set<string>()
    const sought = calculator.seek(into, at, (attempt) =>
      seekZero(
        (x) => {
          const after = attempt(x)
          if (after?.state !== 'calculated') {
            unknown.add(after?.state ?? 'missing')
            return undefined
          }
          return typeof after.value === 'number' ? after.value - wanted : undefined
        },
        { start, from, to, close, most: tries },
      ),
    )
    if (sought === 'apart')
      return refuse(
        'not_connected',
        `${name} does not use ${spotName(source.sheet, into)}, so changing that cell changes nothing`,
      )
    if (!sought.found && unknown.size > 0)
      return refuse(
        'unknown_number',
        `${name} needs a cell that is out of date, may be old, or has no number yet. Such numbers have to be calculated first, in Excel or with recalculate`,
      )
    if (!sought.found)
      return refuse(
        'not_found',
        Number.isFinite(sought.gap)
          ? `After ${sought.tries} tries the closest is ${sought.input}, which gives ${sought.gap + wanted} and not ${wanted}. That does not prove that there is no answer. Try another start, or set "from" and "to"`
          : `None of ${sought.tries} tries gave a number. That does not prove that there is no answer. Start from another number, or set "from" and "to"`,
      )
    return {
      input: into,
      found: amount(sought.input === 0 ? 0 : sought.input),
      result: at,
      wanted: amount(wanted),
      ...mayGo(book, linksMayGo, [source], later),
    }
  },
  check: (book, { input, linksMayGo }) =>
    within(hereOf(book, input.sheet, areaOf(input)), 'The input', () =>
      saysNo(whyNotWrite(book, input.sheet, [input], { linksMayGo })),
    ),
  touches: (book, { input, found, result }) => {
    const touches = new Touches(book)
    touches.contents(input.sheet, [coming(input.row, input.column, { typed: found })])
    touches.uses(placeOfCell(result.sheet, result.row, result.column), 'meaning')
    return touches.done({ uses: placeOfCell(result.sheet, result.row, result.column), what: 'existence' })
  },
  apply: (book, { input, found }) =>
    undoable(book, (to) => {
      putWrites(to, input.sheet, [{ row: input.row, column: input.column, content: { typed: found } }])
    }),
  example: { result: 'Revenue!B12', wanted: 250, input: 'Revenue!B3' },
})
