import { taking, defineEdit, isRefusal, placeFrom, record, refuse, UserText, type Touch } from '@office/core'
import { base64, uploadedPicture } from '@office/draw'
import { Schema } from 'effect'
import { CellAddress } from '../../changing/inputs.ts'
import { cornerAt, drawingAt, freeName, units } from '../../changing/placing-drawings.ts'
import { PictureBytes } from '../../changing/step.ts'
import { saysNo } from '../../changing/refusing.ts'
import { whyNotWrite, whyProtected } from '../../changing/writing.ts'
import { growTables, putWrites } from '../../changing/put-writes.ts'
import { Arriving } from '../../changing/table-growth.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locateCell } from '../../changing/where.ts'
import { Writes } from '../../changing/writes.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Drawing } from '../../model/sheet-parts.ts'
import { DrawingId } from '../../model/ids.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const size = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(4), Schema.isLessThanOrEqualTo(20_000)))
const OverCells = record({
  sheet: SheetId,
  path: UserText,
  bytes: PictureBytes,
  drawing: Drawing,
  replacing: Schema.Boolean,
  automatic: Schema.Boolean,
})
const InCell = record({ sheet: SheetId, path: UserText, bytes: PictureBytes, writes: Writes })
export const addPicture = defineEdit<WorkbookReader, Workbook>()({
  name: 'addPicture',
  version: 1,
  role: 'editor',
  says: 'Add an uploaded PNG, JPEG, GIF or BMP over or inside a cell, or replace an existing picture at the same size and position',
  input: taking({
    at: Schema.optional(CellAddress).annotate({ description: 'Top left cell for a new picture' }),
    replace: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000))).annotate({
      description: 'An existing picture name or ID instead of at',
    }),
    upload: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)),
    description: Schema.String.check(Schema.isMaxLength(10_000)),
    name: Schema.optional(Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(255))),
    width: size.annotate({ description: 'Points. Omit one dimension to preserve the aspect ratio' }),
    height: size,
    inCell: Schema.optional(Schema.Boolean).annotate({
      description: 'Put it inside the cell, so that it moves and sorts with it',
    }),
  }),
  stored: Schema.Union([OverCells, InCell]),
  refuses: ['deleted', 'not_allowed', 'exists'],
  resolve: (book, input, context) => {
    const { upload, at, replace } = input
    if ((at === undefined) === (replace === undefined))
      return refuse('invalid', 'Choose a cell for a new picture or an existing picture to replace')
    if (replace !== undefined && (input.width !== undefined || input.height !== undefined))
      return refuse('invalid', 'Use placeOnSheet to resize the replacement')
    if (
      input.inCell === true &&
      (replace !== undefined || input.name !== undefined || input.width !== undefined || input.height !== undefined)
    )
      return refuse(
        'invalid',
        'A picture inside a cell takes the size of the cell and has no name. Leave out replace, name, width and height',
      )
    const target =
      replace === undefined
        ? cornerAt(book, at ?? '')
        : drawingAt(book, replace, (d) => d.kind === 'picture', 'picture')
    if (isRefusal(target)) return target
    const only = input.inCell === true ? locateCell(book, at ?? '') : undefined
    if (isRefusal(only)) return only
    const { sheet } = target,
      old = 'drawing' in target ? target.drawing : undefined
    const natural = uploadedPicture(context, upload)
    if (isRefusal(natural)) return natural
    const { bytes } = natural,
      kind = natural.type.slice(6)
    const token = context.ids.next().replace(/[^0-9A-Za-z]/g, ''),
      id = old?.id ?? Schema.decodeUnknownSync(DrawingId)(`g_${token}`)
    const path = Schema.decodeUnknownSync(UserText)(`xl/media/picture${token}.${kind}`),
      about = Schema.decodeUnknownSync(UserText)(input.description)
    if (input.inCell === true && 'from' in target) {
      const inside: typeof InCell.Type = {
        sheet: sheet.id,
        writes: [
          {
            row: target.from.row,
            column: target.from.column,
            content: { typed: { error: '#VALUE!', picture: { part: path, about } } },
          },
        ],
        path,
        bytes: Schema.decodeUnknownSync(PictureBytes)(base64(bytes)),
      }
      return inside
    }
    const name =
      input.name === undefined
        ? (old?.name ?? freeName(sheet, 'Picture'))
        : Schema.decodeUnknownSync(UserText)(input.name)
    const width = input.width ?? Math.max(4, ((input.height ?? natural.height) * natural.width) / natural.height)
    const height = input.height ?? Math.max(4, (width * natural.height) / natural.width)
    if (width > 20_000 || height > 20_000) return refuse('invalid', 'Set a smaller picture size in points')
    const anchor =
      'from' in target
        ? { from: target.from, width: units(width), height: units(height), follows: 'place' as const }
        : target.drawing.anchor
    const drawing: Drawing = { kind: 'picture', name, anchor, id, about, part: path }
    const over: typeof OverCells.Type = {
      sheet: sheet.id,
      drawing,
      replacing: old !== undefined,
      automatic: input.name === undefined && old === undefined,
      path,
      bytes: Schema.decodeUnknownSync(PictureBytes)(base64(bytes)),
    }
    return over
  },
  check: (book, recorded) => {
    if ('writes' in recorded) {
      if (book.keptPart(recorded.path) !== undefined) return refuse('exists', 'Upload this picture again')
      const why = whyNotWrite(book, recorded.sheet, recorded.writes, {})
      if (why === undefined) return undefined
      const { reason, message, old } = why
      return refuse(reason === 'deleted' || reason === 'not_allowed' ? reason : 'exists', message, undefined, old)
    }
    const { sheet: id, path, drawing, replacing, automatic } = recorded,
      sheet = book.sheet(id),
      { from } = drawing.anchor
    if (
      sheet === undefined ||
      sheet.rows.positionOf(from.row) === undefined ||
      sheet.columns.positionOf(from.column) === undefined
    )
      return refuse('deleted', 'The cell for this picture has been deleted')
    if (replacing && !sheet.parts.drawings.some((d) => d.id === drawing.id && d.kind === 'picture'))
      return refuse('deleted', 'The picture has been deleted')
    if (
      book.keptPart(path) !== undefined ||
      sheet.parts.drawings.some((d) =>
        d.id === drawing.id ? !replacing : !automatic && d.name.toLowerCase() === drawing.name.toLowerCase(),
      )
    )
      return refuse('exists', 'Choose another name for this picture')
    return saysNo(whyProtected(sheet, 'objects', 'adding pictures'))
  },
  touches: (book, recorded) => {
    const { sheet, path } = recorded,
      kept: Touch = { writes: placeFrom(`kept/${path}`), what: 'content' }
    if ('writes' in recorded) {
      const touches = new Touches(book)
      touches.contents(
        sheet,
        recorded.writes.map((w) => coming(w.row, w.column, w.content)),
        'may grow',
      )
      touches.take([kept])
      return touches.done(kept)
    }
    return [
      { uses: placeFrom(sheet), what: 'existence' },
      { writes: placeFrom(recorded.drawing.id), what: 'existence' },
      kept,
    ]
  },
  apply: (book, recorded) =>
    undoable(book, (to) => {
      const { sheet, path, bytes } = recorded
      if ('writes' in recorded) {
        const arriving = Arriving.of(to.sheet(sheet), recorded.writes)
        to.picture(path, bytes)
        putWrites(to, sheet, recorded.writes)
        growTables(to, sheet, arriving)
        return
      }
      const { drawing, replacing, automatic } = recorded
      const target = to.sheet(sheet),
        current = target.parts.drawings
      const addition = automatic ? { ...drawing, name: freeName(target, 'Picture') } : drawing
      to.picture(path, bytes)
      to.part(
        sheet,
        'drawings',
        replacing ? current.map((d) => (d.id === drawing.id ? drawing : d)) : [...current, addition],
      )
    }),
  example: { at: 'Revenue!B2', upload: 'u_logo', description: 'Company logo', width: 120 },
})
