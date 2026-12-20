import { defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { base64, uploadedPicture } from '@office/draw'
import { z } from 'zod'
import { CellAddress } from '../../changing/inputs.ts'
import { cornerAt, drawingAt, freeName, units } from '../../changing/placing-drawings.ts'
import { PictureBytes } from '../../changing/step.ts'
import { saysNo } from '../../changing/refusing.ts'
import { whyProtected } from '../../changing/writing.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Drawing, DrawingId } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const size = z.number().min(4).max(20_000).optional()
export const addPicture = defineEdit<WorkbookReader, Workbook>()({
  name: 'addPicture', version: 1, role: 'editor', says: 'Add an uploaded PNG, JPEG, GIF or BMP over a cell or replace an existing picture at the same size and position',
  input: z.strictObject({
    at: CellAddress.optional().describe('Top left cell for a new picture'), replace: z.string().min(1).max(2_000).optional().describe('An existing picture name or ID instead of at'),
    upload: z.string().min(1).max(2_000), description: z.string().max(10_000), name: z.string().trim().min(1).max(255).optional(),
    width: size.describe('Points. Omit one dimension to preserve the aspect ratio'), height: size,
  }),
  stored: record({ sheet: SheetId, drawing: Drawing, replacing: z.boolean(), automatic: z.boolean(), path: UserText, bytes: PictureBytes }),
  refuses: ['deleted', 'not_allowed', 'exists'],
  resolve: (book, input, context) => {
    const { upload, at, replace } = input
    if ((at === undefined) === (replace === undefined)) return refuse('invalid', 'Choose a cell for a new picture or an existing picture to replace')
    if (replace !== undefined && (input.width !== undefined || input.height !== undefined)) return refuse('invalid', 'Use placeOnSheet to resize the replacement')
    const target = replace === undefined ? cornerAt(book, at ?? '') : drawingAt(book, replace, (d) => d.kind === 'picture', 'picture')
    if (isRefusal(target)) return target
    const { sheet } = target, old = 'drawing' in target ? target.drawing : undefined
    const natural = uploadedPicture(context, upload)
    if (isRefusal(natural)) return natural
    const { bytes } = natural, kind = natural.type.slice(6)
    const name = input.name === undefined ? old?.name ?? freeName(sheet, 'Picture') : UserText.parse(input.name)
    const width = input.width ?? Math.max(4, (input.height ?? natural.height) * natural.width / natural.height)
    const height = input.height ?? Math.max(4, width * natural.height / natural.width)
    if (width > 20_000 || height > 20_000) return refuse('invalid', 'Set a smaller picture size in points')
    const anchor = 'from' in target ? { from: target.from, width: units(width), height: units(height), follows: 'place' as const } : target.drawing.anchor
    const token = context.ids.next().replace(/[^0-9A-Za-z]/g, ''), id = old?.id ?? DrawingId.parse(`g_${token}`)
    const path = UserText.parse(`xl/media/picture${token}.${kind}`)
    const drawing: Drawing = { kind: 'picture', name, anchor, id, about: UserText.parse(input.description), part: path }
    return { sheet: sheet.id, drawing, replacing: old !== undefined, automatic: input.name === undefined && old === undefined, path, bytes: PictureBytes.parse(base64(bytes)) }
  },
  check: (book, { sheet: id, path, drawing, replacing, automatic }) => {
    const sheet = book.sheet(id), { from } = drawing.anchor
    if (sheet === undefined || sheet.rows.positionOf(from.row) === undefined || sheet.columns.positionOf(from.column) === undefined) return refuse('deleted', 'The cell for this picture has been deleted')
    if (replacing && !sheet.parts.drawings.some((d) => d.id === drawing.id && d.kind === 'picture')) return refuse('deleted', 'The picture has been deleted')
    if (book.keptPart(path) !== undefined || sheet.parts.drawings.some((d) => d.id === drawing.id ? !replacing : !automatic && d.name.toLowerCase() === drawing.name.toLowerCase())) return refuse('exists', 'Choose another name for this picture')
    return saysNo(whyProtected(sheet, 'objects', 'adding pictures'))
  },
  touches: (_book, { sheet, drawing, path }) => [
    { uses: placeFrom(sheet), what: 'existence' }, { writes: placeFrom(drawing.id), what: 'existence' }, { writes: placeFrom(`kept/${path}`), what: 'content' },
  ],
  apply: (book, { sheet, drawing, replacing, automatic, path, bytes }) => undoable(book, (to) => {
    const target = to.sheet(sheet), current = target.parts.drawings
    const addition = automatic ? { ...drawing, name: freeName(target, 'Picture') } : drawing
    to.picture(path, bytes)
    to.part(sheet, 'drawings', replacing ? current.map((d) => d.id === drawing.id ? drawing : d) : [...current, addition])
  }),
  example: { at: 'Sheet1!B2', upload: 'u_logo', name: 'Logo', description: 'Company logo', width: 120 },
})
