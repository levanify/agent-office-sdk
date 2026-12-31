import { taking, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { isInsideSign } from '@office/draw'
import { Schema, Struct } from 'effect'
import { hereOf, spotsIn, within, type Here } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { saysNo } from '../../changing/refusing.ts'
import { Touches } from '../../changing/touching.ts'
import { locateCell } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import { Area, FontChange, type RichText } from '../../model/cell.ts'
import { Index, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const font = taking(
  Struct.map(
    taking({
      name: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(31)),
      size: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(409)),
      bold: Schema.Boolean,
      italic: Schema.Boolean,
      strike: Schema.Boolean,
      underline: Schema.Literals(['none', 'single', 'double']),
      colour: Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)),
      raised: Schema.Literals(['none', 'superscript', 'subscript']),
    }).fields,
    Schema.optional,
  ),
)
const offset = Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(32767))
const target = (here: Here) => {
  const [spot] = spotsIn(here.sheet, here.box)
  if (spot === undefined) return undefined
  const cell = here.sheet.cell(spot.row, spot.column)
  if (cell?.formula !== undefined || cell?.spilledFrom !== undefined || typeof cell?.typed !== 'string')
    return undefined
  return { ...spot, text: cell.typed, rich: cell.rich }
}

function styled(
  text: string,
  rich: RichText | undefined,
  from: number,
  to: number,
  change: FontChange | null,
): RichText | undefined {
  const result: RichText[number][] = []
  let at = 0
  const add = (s: string, face: FontChange | undefined) => {
    if (s === '') return
    const last = result.at(-1)
    if (last !== undefined && JSON.stringify(last.font) === JSON.stringify(face))
      result[result.length - 1] = { ...last, text: words(last.text + s) }
    else result.push(face === undefined ? { text: words(s) } : { text: words(s), font: face })
  }
  for (const run of rich ?? [{ text: words(text) }]) {
    const first = Math.max(0, from - at),
      end = Math.max(0, to - at)
    add(run.text.slice(0, first), run.font)
    add(
      run.text.slice(first, end),
      change === null ? undefined : Schema.decodeUnknownSync(FontChange)({ ...run.font, ...change }),
    )
    add(run.text.slice(end), run.font)
    at += run.text.length
  }
  return result.some((r) => r.font !== undefined) ? result : undefined
}

export const setTextStyle = defineEdit<WorkbookReader, Workbook>()({
  name: 'setTextStyle',
  role: 'editor',
  version: 1,
  refuses: ['deleted', 'not_allowed', 'invalid'],
  says: 'Style part of a text cell. Select zero-based UTF-16 offsets from inclusive to exclusive. Omitted font properties stay. Null clears the selected run formatting.',
  input: taking({ at: RangeAddress, from: offset, to: offset, font: Schema.NullOr(font) }),
  stored: record({ sheet: SheetId, area: Area, from: Index, to: Index, font: Schema.NullOr(FontChange) }),
  resolve: (book, { at, from, to, font: face }) => {
    const found = locateCell(book, at)
    if (isRefusal(found)) return found
    if (face !== null && Object.keys(face).length === 0) return refuse('invalid', 'Choose one or more font properties')
    return {
      sheet: found.sheet.id,
      area: found.area,
      from: Schema.decodeUnknownSync(Index)(from),
      to: Schema.decodeUnknownSync(Index)(to),
      font:
        face === null
          ? null
          : Schema.decodeUnknownSync(FontChange)({
              ...face,
              ...(face.colour === undefined ? {} : { colour: face.colour.toUpperCase() }),
            }),
    }
  },
  check: (book, { sheet, area, from, to }) =>
    within(hereOf(book, sheet, area), 'That cell', (here) => {
      const protectedCell = saysNo(whyProtected(here.sheet, 'formatCells', 'styling part of a cell'))
      if (protectedCell !== undefined) return protectedCell
      const cell = target(here)
      if (
        cell === undefined ||
        from >= to ||
        to > cell.text.length ||
        isInsideSign(cell.text, from) ||
        isInsideSign(cell.text, to)
      )
        return refuse('invalid', 'Select complete characters in a cell containing plain or styled text')
      return undefined
    }),
  touches: (book, { sheet, area }) => {
    const touches = new Touches(book),
      here = hereOf(book, sheet, area)
    if (here !== undefined) {
      touches.boxes(here.sheet, [here.box], 'uses', 'content')
      touches.boxes(here.sheet, [here.box], 'writes', 'format')
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, from, to, font: face }) =>
    undoable(book, (recording) => {
      const here = hereOf(book, sheet, area),
        cell = here === undefined ? undefined : target(here)
      if (cell !== undefined)
        recording.content(sheet, cell.row, cell.column, {
          typed: cell.text,
          rich: styled(cell.text, cell.rich, from, to, face),
        })
    }),
  example: { at: 'Revenue!A1', from: 0, to: 3, font: { bold: true, colour: '#174664' } },
})
