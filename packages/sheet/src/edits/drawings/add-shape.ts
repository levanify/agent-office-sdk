import { defineEdit, isRefusal, listOf, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { CellAddress } from '../../changing/inputs.ts'
import { cornerAt, drawingAt, freeName, units } from '../../changing/placing-drawings.ts'
import { saysNo } from '../../changing/refusing.ts'
import { connector, ownShape, shapeXml } from '../../changing/sheet-shapes.ts'
import { whyProtected } from '../../changing/writing.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Drawing, DrawingId } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const size = z.number().min(4).max(20_000).optional(), name = z.string().trim().min(1).max(200).optional()
const endpoint = z.string().min(1).max(2_000)
export const addShape = defineEdit<WorkbookReader, Workbook>()({
  name: 'addShape', version: 1, role: 'editor', says: 'Add a shape with text over a cell, or connect the right of one shape to the left of another on the same sheet',
  input: z.discriminatedUnion('kind', [
    z.strictObject({ kind: z.enum(['rect', 'roundRect', 'ellipse', 'diamond']), at: CellAddress, width: size, height: size, text: z.string().max(10_000).optional(), name }),
    z.strictObject({ kind: z.literal('connector'), from: endpoint, to: endpoint, name }),
  ]),
  stored: record({ sheet: SheetId, drawing: Drawing, automatic: z.boolean(), ends: listOf(DrawingId) }),
  refuses: ['deleted', 'not_allowed', 'exists'],
  resolve: (book, input, context) => {
    const id = DrawingId.parse(`g_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`), kind = 'kept' as const
    if (input.kind === 'connector') {
      const start = drawingAt(book, input.from, (d) => d.kind === 'kept', 'shape')
      if (isRefusal(start)) return start
      const end = drawingAt(book, input.to, (d) => d.kind === 'kept', 'shape')
      if (isRefusal(end)) return end
      const { sheet } = start
      if (sheet.id !== end.sheet.id) return refuse('invalid', 'Connect shapes on the same sheet')
      const title = input.name === undefined ? freeName(sheet, 'Connector') : UserText.parse(input.name)
      const line = connector(book, sheet, title, start.drawing, end.drawing)
      if (line === undefined) return refuse('invalid', 'Choose two different rectangles, ellipses or diamonds')
      return { sheet: sheet.id, automatic: input.name === undefined, ends: [start.drawing.id, end.drawing.id], drawing: { id, kind, name: title, ...line } }
    }
    const corner = cornerAt(book, input.at)
    if (isRefusal(corner)) return corner
    const { from, sheet } = corner, title = input.name === undefined ? freeName(sheet, 'Shape') : UserText.parse(input.name)
    const anchor = { from, width: units(input.width ?? 120), height: units(input.height ?? 54), follows: 'place' as const }
    return { sheet: sheet.id, automatic: input.name === undefined, ends: [], drawing: { kind, name: title, id, anchor, kept: shapeXml(sheet, title, input.kind, input.text ?? '') } }
  },
  check: (book, { sheet: id, drawing, ends, automatic }) => {
    const sheet = book.sheet(id), { from } = drawing.anchor
    if (sheet === undefined || sheet.rows.positionOf(from.row) === undefined || sheet.columns.positionOf(from.column) === undefined || ends.some((end) => !sheet.parts.drawings.some((d) => d.id === end))) return refuse('deleted', 'The cell or shape has been deleted')
    if (sheet.parts.drawings.some((d) => d.id === drawing.id || !automatic && d.name.toLowerCase() === drawing.name.toLowerCase())) return refuse('exists', 'Choose another name for the shape')
    return saysNo(whyProtected(sheet, 'objects', 'adding shapes'))
  },
  touches: (_book, { sheet, drawing, ends }) => [
    { uses: placeFrom(sheet), what: 'existence' }, { writes: placeFrom(drawing.id), what: 'existence' },
    ...ends.map((end) => ({ uses: placeFrom(end), what: 'format' } as const)),
  ],
  apply: (book, { sheet, drawing, ends, automatic }) => undoable(book, (to) => {
    const target = to.sheet(sheet), title = automatic ? freeName(target, ends.length === 0 ? 'Shape' : 'Connector') : drawing.name
    to.part(sheet, 'drawings', [...target.parts.drawings, ownShape(target, drawing, title)])
  }),
  example: { kind: 'rect', name: 'Start', text: 'Take order', at: 'Revenue!B2' },
})
