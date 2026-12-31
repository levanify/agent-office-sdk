import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, UserText } from '@office/core'
import { presetShape } from '@office/draw'
import { Schema } from 'effect'
import { CellAddress } from '../../changing/inputs.ts'
import { cornerAt, drawingAt, freeName, units } from '../../changing/placing-drawings.ts'
import { saysNo } from '../../changing/refusing.ts'
import { ShapeLook, tooThin } from '../../changing/shape-look.ts'
import { routes, sides } from '../../changing/shape-routes.ts'
import { connector, ownShape, shapeXml } from '../../changing/sheet-shapes.ts'
import { whyProtected } from '../../changing/writing.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { Drawing } from '../../model/sheet-parts.ts'
import { DrawingId } from '../../model/ids.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const size = Schema.optional(
    Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(20_000)),
  ).annotate({
    description: 'Points',
  }),
  name = Schema.optional(Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(200)))
const offset = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(5_000)))
const Preset = Schema.String.check(
  Schema.isPattern(/^[a-z][A-Za-z0-9]{1,40}$/),
  Schema.makeFilter((kind) => kind !== 'connector' && presetShape(kind) !== undefined, {
    message: 'There is no shape of that kind',
  }),
).annotate({
  description:
    'rect, roundRect, ellipse, diamond, line or another preset of Excel, such as rightArrow, chevron or flowChartDecision',
})
const endpoint = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000))
export const addShape = defineEdit<WorkbookReader, Workbook>()({
  name: 'addShape',
  version: 1,
  role: 'editor',
  says: 'Add a shape with text over a cell, or connect the right of one shape to the left of another on the same sheet',
  input: Schema.Union([
    taking({
      kind: Schema.Literal('connector'),
      from: endpoint,
      to: endpoint,
      fromSide: Schema.optional(Schema.Literals(sides)),
      toSide: Schema.optional(Schema.Literals(sides)),
      route: Schema.optional(Schema.Literals(routes)),
      name,
      look: Schema.optional(ShapeLook),
    }),
    taking({
      kind: Preset,
      at: CellAddress,
      right: offset.annotate({ description: 'Points from the left of the cell' }),
      down: offset,
      width: size,
      height: size,
      text: Schema.optional(Schema.String.check(Schema.isMaxLength(10_000))),
      name,
      look: Schema.optional(ShapeLook),
    }),
  ]),
  stored: record({ sheet: SheetId, drawing: Drawing, automatic: Schema.Boolean, ends: listOf(DrawingId) }),
  refuses: ['deleted', 'not_allowed', 'exists'],
  resolve: (book, input, context) => {
    const id = Schema.decodeUnknownSync(DrawingId)(`g_${context.ids.next().replace(/[^0-9A-Za-z]/g, '')}`),
      kind = 'kept' as const
    if ('from' in input) {
      const start = drawingAt(book, input.from, (d) => d.kind === 'kept', 'shape')
      if (isRefusal(start)) return start
      const end = drawingAt(book, input.to, (d) => d.kind === 'kept', 'shape')
      if (isRefusal(end)) return end
      const { sheet } = start
      if (sheet.id !== end.sheet.id) return refuse('invalid', 'Connect shapes on the same sheet')
      const title =
        input.name === undefined ? freeName(sheet, 'Connector') : Schema.decodeUnknownSync(UserText)(input.name)
      const line = connector(book, sheet, title, {
        start: start.drawing,
        end: end.drawing,
        fromSide: input.fromSide ?? 'right',
        toSide: input.toSide ?? 'left',
        route: input.route ?? 'straight',
        look: input.look,
      })
      if (line === undefined)
        return refuse('invalid', 'Choose two different shapes that have a point to connect on those sides')
      return {
        sheet: sheet.id,
        automatic: input.name === undefined,
        ends: [start.drawing.id, end.drawing.id],
        drawing: { id, kind, name: title, ...line },
      }
    }
    if (tooThin(input.kind, input.width, input.height))
      return refuse(
        'invalid',
        'A shape is at least 4 points wide and high. Only a line can be thinner in one direction',
      )
    const corner = cornerAt(book, input.at, input.right, input.down)
    if (isRefusal(corner)) return corner
    const { from, sheet } = corner,
      title = input.name === undefined ? freeName(sheet, 'Shape') : Schema.decodeUnknownSync(UserText)(input.name)
    const anchor = {
      from,
      width: units(input.width ?? 120),
      height: units(input.height ?? 54),
      follows: 'place' as const,
    }
    return {
      sheet: sheet.id,
      automatic: input.name === undefined,
      ends: [],
      drawing: {
        kind,
        name: title,
        id,
        anchor,
        kept: shapeXml(sheet, title, input.kind, input.text ?? '', input.look),
      },
    }
  },
  check: (book, { sheet: id, drawing, ends, automatic }) => {
    const sheet = book.sheet(id),
      { from } = drawing.anchor
    if (
      sheet === undefined ||
      sheet.rows.positionOf(from.row) === undefined ||
      sheet.columns.positionOf(from.column) === undefined ||
      ends.some((end) => !sheet.parts.drawings.some((d) => d.id === end))
    )
      return refuse('deleted', 'The cell or shape has been deleted')
    if (
      sheet.parts.drawings.some(
        (d) => d.id === drawing.id || (!automatic && d.name.toLowerCase() === drawing.name.toLowerCase()),
      )
    )
      return refuse('exists', 'Choose another name for the shape')
    return saysNo(whyProtected(sheet, 'objects', 'adding shapes'))
  },
  touches: (_book, { sheet, drawing, ends }) => [
    { uses: placeFrom(sheet), what: 'existence' },
    { writes: placeFrom(drawing.id), what: 'existence' },
    ...ends.map((end) => ({ uses: placeFrom(end), what: 'format' }) as const),
  ],
  apply: (book, { sheet, drawing, ends, automatic }) =>
    undoable(book, (to) => {
      const target = to.sheet(sheet),
        title = automatic ? freeName(target, ends.length === 0 ? 'Shape' : 'Connector') : drawing.name
      to.part(sheet, 'drawings', [...target.parts.drawings, ownShape(target, drawing, title)])
    }),
  example: { kind: 'rect', name: 'Start', text: 'Take order', at: 'Revenue!B2' },
})
