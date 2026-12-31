import { taking, defineEdit, isRefusal, listOf, placeFrom, record, refuse, some } from '@office/core'
import { Schema } from 'effect'
import { withoutShapes } from '../../changing/sheet-shapes.ts'
import { drawingAt, whyKeptAsItIs } from '../../changing/placing-drawings.ts'
import { saysNo } from '../../changing/refusing.ts'
import { whyProtected } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { drawingWithId } from '../../model/drawing-place.ts'
import { DrawingId } from '../../model/sheet-parts.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const deleteShapes = defineEdit<WorkbookReader, Workbook>()({
  name: 'deleteShapes',
  version: 1,
  role: 'editor',
  says: 'Deletes charts, pictures and shapes from a sheet',
  input: taking({
    shapes: Schema.Array(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)))
      .check(Schema.isMinLength(1), Schema.isMaxLength(1_000))
      .annotate({ description: 'Names such as "Revenue!Chart 1", or IDs' }),
    sheet: Schema.optional(
      Schema.String.check(Schema.isMinLength(1)).annotate({ description: 'The sheet, when the names do not say it' }),
    ),
  }),
  stored: record({ shapes: listOf(DrawingId) }),
  refuses: ['deleted', 'not_allowed'],
  resolve: (book, { shapes, sheet }) => {
    const found = new Set<typeof DrawingId.Type>()
    for (const name of shapes) {
      const own = drawingAt(book, name, () => true, 'drawing'),
        on =
          isRefusal(own) && sheet !== undefined
            ? drawingAt(book, `'${sheet.replaceAll("'", "''")}'!${name}`, () => true, 'drawing')
            : own
      if (isRefusal(on)) return on
      if (found.has(on.drawing.id)) return refuse('invalid', `${name} is named twice`)
      found.add(on.drawing.id)
    }
    return { shapes: [...found] }
  },
  check: (book, { shapes }) => {
    for (const id of shapes) {
      if (book.sheets.some((s) => s.parts.pivots?.some((p) => p.chart === id)))
        return refuse('not_allowed', 'Detach this chart from the pivot before deleting it')
      const found = drawingWithId(book, id)
      if (found?.sheet.parts.chartTab === true)
        return refuse('not_allowed', 'Delete the chart tab instead of removing its only chart')
      const no =
        found === undefined
          ? refuse('deleted', 'A drawing is not there any more')
          : (whyKeptAsItIs(found.drawing) ?? saysNo(whyProtected(found.sheet, 'objects', 'deleting drawings')))
      if (no !== undefined) return no
    }
    return undefined
  },
  touches: (_book, { shapes }) =>
    some(shapes.map((id) => ({ writes: placeFrom(id), what: 'existence' }) as const)) ?? [
      { uses: placeFrom('drawings'), what: 'existence' },
    ],
  apply: (book, { shapes }) =>
    undoable(book, (to) => {
      const gone = new Set<string>(shapes)
      for (const { id, parts } of book.sheets)
        if (parts.drawings.some((d) => gone.has(d.id))) to.part(id, 'drawings', withoutShapes(parts.drawings, gone))
      to.citedLinks(book.margin.links.filter((l) => gone.has(l.at)).map((l) => [l.id, undefined]))
    }),
  example: { shapes: ['Revenue!Logo'] },
})
