import { defineEdit, isRefusal, KeptXml, placeFrom, record, refuse, UserText } from '@office/core'
import { z } from 'zod'
import { sizeOfDrawing } from '../../changing/geometry.ts'
import { CellAddress } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { cornerAt, drawingAt, units, whyKeptAsItIs } from '../../changing/placing-drawings.ts'
import { textInShape } from '../../model/shape-text.ts'
import { ShapeLook, tooThin } from '../../changing/shape-look.ts'
import { attached, changeLook, changeText, isLine, isShape } from '../../changing/sheet-shapes.ts'
import { saysNo } from '../../changing/refusing.ts'
import { locate } from '../../changing/where.ts'
import { whyProtected } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { drawingWithId } from '../../model/drawing-place.ts'
import { cornerUnder } from '../../model/sheet-grid.ts'
import { Anchor, DrawingId } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const offset = z.number().min(0).max(5_000).optional(),
  size = z.number().min(0).max(20_000).optional()
export const placeOnSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'placeOnSheet',
  version: 1,
  role: 'editor',
  says: 'Moves or resizes a chart, picture or shape on its sheet, renames it, changes the look of a shape, or says whether it follows the cells under it',
  input: z.strictObject({
    shape: z.string().min(1).max(2_000).describe('A name such as "Revenue!Chart 1", or its ID'),
    at: CellAddress.optional().describe('The cell at its top left, or the range it covers'),
    right: offset.describe('Points from the left of that cell'),
    down: offset,
    width: size.describe('In points'),
    height: size,
    text: z.string().max(10_000).optional().describe('Replace the text of a simple shape'),
    look: ShapeLook.optional(),
    follows: z
      .enum(['both', 'place', 'nothing'])
      .optional()
      .describe('Moves and sizes with the cells, only moves with them, or neither'),
    name: z.string().min(1).max(200).optional(),
    description: z.string().max(10_000).optional().describe('What it shows, for people who cannot see it'),
  }),
  stored: record({
    shape: DrawingId,
    text: UserText.optional(),
    kept: KeptXml.optional(),
    anchor: Anchor,
    name: UserText,
    about: UserText.optional(),
  }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, input) => {
    const found = drawingAt(book, input.shape, () => true, 'drawing')
    if (isRefusal(found)) return found
    const { drawing, sheet } = found,
      { anchor } = drawing,
      area = input.at === undefined ? undefined : locate(book, input.at),
      corner = input.at === undefined ? undefined : cornerAt(book, input.at, input.right, input.down)
    if (isRefusal(area)) return area
    if (isRefusal(corner)) return corner
    if (corner !== undefined && corner.sheet.id !== sheet.id)
      return refuse(
        'invalid',
        `That cell is on ${corner.sheet.name}, and the drawing is on ${sheet.name}. A chart goes to another sheet with copyChart`,
      )
    if (input.at === undefined && (input.right !== undefined || input.down !== undefined))
      return refuse('invalid', 'Say with "at" which cell "right" and "down" are measured from')
    if (tooThin(isLine(drawing) ? 'line' : undefined, input.width, input.height))
      return refuse(
        'invalid',
        'A drawing is at least 4 points wide and high. Only a line can be thinner in one direction',
      )
    if (input.text !== undefined && textInShape(drawing) === undefined)
      return refuse('invalid', 'Choose a shape with editable text')
    const styled =
      input.look === undefined
        ? undefined
        : changeLook(input.text === undefined ? drawing : changeText(drawing, input.text), input.look)
    if (styled !== undefined && (styled.kept === undefined || !isShape(styled)))
      return refuse('invalid', 'Only a shape or a line takes a "look". Charts have setChartStyle')
    const follows = input.follows ?? anchor.follows,
      from = corner?.from ?? (follows === 'nothing' ? anchor.from : cornerUnder(book, sheet, drawing)),
      about = input.description ?? drawing.about,
      rest = {
        shape: drawing.id,
        ...(input.text === undefined ? {} : { text: words(input.text) }),
        ...(styled?.kept === undefined ? {} : { kept: styled.kept }),
        name: input.name === undefined ? drawing.name : words(input.name),
        ...(about === undefined ? {} : { about: words(about) }),
      },
      was = sizeOfDrawing(book, sheet, drawing)
    const covers =
      area !== undefined &&
      area.whole === 'cells' &&
      (area.box.fromRow !== area.box.toRow || area.box.fromColumn !== area.box.toColumn) &&
      input.width === undefined &&
      input.height === undefined
    const endRow = covers ? sheet.rows.keyAt(area.box.toRow + 1) : undefined,
      endColumn = covers ? sheet.columns.keyAt(area.box.toColumn + 1) : undefined
    if (endRow !== undefined && endColumn !== undefined)
      return {
        ...rest,
        anchor: {
          from,
          to: { row: endRow, column: endColumn, right: units(0), down: units(0) },
          follows: input.follows ?? 'both',
        },
      }
    if (corner === undefined && input.width === undefined && input.height === undefined)
      return {
        ...rest,
        anchor: { ...anchor, from, follows: anchor.to === undefined && follows === 'both' ? 'place' : follows },
      }
    return {
      ...rest,
      anchor: {
        from,
        width: input.width === undefined ? units(was.width / 12_700) : units(input.width),
        height: input.height === undefined ? units(was.height / 12_700) : units(input.height),
        follows: follows === 'both' ? 'place' : follows,
      },
    }
  },
  check: (book, { shape, anchor }) => {
    const found = drawingWithId(book, shape)
    if (
      found === undefined ||
      found.sheet.rows.positionOf(anchor.from.row) === undefined ||
      found.sheet.columns.positionOf(anchor.from.column) === undefined
    )
      return refuse('deleted', 'The drawing, or the cell for it, is not there any more')
    if (found.sheet.parts.chartTab === true)
      return refuse('not_allowed', 'A chart on its own tab fills the printable page')
    return whyKeptAsItIs(found.drawing) ?? saysNo(whyProtected(found.sheet, 'objects', 'moving drawings'))
  },
  touches: (_book, { shape }) => [{ writes: placeFrom(shape), what: 'format' }],
  apply: (book, { shape, anchor, name, about, text, kept }) =>
    undoable(book, (to) => {
      const found = drawingWithId(book, shape)
      if (found === undefined) return
      const { sheet, drawing } = found,
        looked = kept !== undefined ? { ...drawing, kept } : text === undefined ? drawing : changeText(drawing, text),
        moved = { ...looked, anchor, name, about }
      to.part(
        sheet.id,
        'drawings',
        attached(
          book,
          sheet,
          sheet.parts.drawings.map((d) => (d.id === shape ? moved : d)),
          moved,
        ),
      )
    }),
  example: { shape: 'Revenue!Logo', at: 'Revenue!H2', width: 120, height: 60 },
})
