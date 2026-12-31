import { taking, defineEdit, isRefusal, placeFrom, record, refuse, UserText } from '@office/core'
import { openChartOnSheet } from '@office/draw'
import { Schema } from 'effect'
import { heldChart } from '../../calculator/chart-cells.ts'
import { SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { drawingAt, units } from '../../changing/placing-drawings.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { afterPosition, newSheetId, Position } from '../../changing/sheet-inputs.ts'
import { whyNotName, whyStructure } from '../../changing/sheet-names.ts'
import { withoutShapes } from '../../changing/sheet-shapes.ts'
import { sheetComes } from '../../changing/sheet-spans.ts'
import { whyNoCells, whyProtected } from '../../changing/writing.ts'
import { drawingWithId, isHiddenDrawing } from '../../model/drawing-place.ts'
import { columnKey, rowKey, SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfName } from '../../model/place.ts'
import { emptyParts } from '../../model/sheet-parts.ts'
import { DrawingId } from '../../model/ids.ts'
import { Sheet, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const moveChartToSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'moveChartToSheet',
  version: 1,
  role: 'editor',
  says: 'Move an editable chart from a visible worksheet to a new printable chart tab. Its original source cells still supply the data.',
  input: taking({
    chart: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2000)).annotate({
      description: 'A chart ID or a name such as Revenue!Chart 1',
    }),
    name: SheetName,
    position: Position,
  }),
  stored: record({ chart: DrawingId, from: SheetId, id: SheetId, name: UserText, after: Schema.NullOr(SheetId) }),
  refuses: ['deleted', 'not_allowed', 'name_taken', 'bad_name', 'unsupported'],
  resolve: (book, { chart, name, position }, { ids }) => {
    const found = drawingAt(book, chart, (d) => d.kind === 'chart', 'chart')
    if (isRefusal(found)) return found
    const after = afterPosition(book, position)
    return isRefusal(after)
      ? after
      : { chart: found.drawing.id, from: found.sheet.id, id: newSheetId(ids), name: words(name), after }
  },
  check: (book, { from, chart, name, after }) => {
    const found = drawingWithId(book, chart)
    if (found === undefined || found.sheet.id !== from || (after !== null && book.sheet(after) === undefined))
      return missing('The chart or tab')
    const { sheet, drawing } = found
    if (isHiddenDrawing(drawing)) return refuse('not_allowed', 'Show the chart in Excel before moving it')
    if (sheet.visibility !== 'visible') return refuse('not_allowed', 'Show the source sheet before moving a chart')
    const blocked =
      whyStructure(book.structure, 'add') ??
      whyNoCells(book, sheet) ??
      whyProtected(sheet, 'objects', 'moving charts') ??
      whyNotName(book, name)
    if (blocked !== undefined) return saysNo(blocked)
    if (book.sheets.some((s) => s.parts.pivots?.some((p) => p.chart === chart)))
      return refuse('not_allowed', 'Detach this chart from its pivot before moving it')
    const files = heldChart(drawing)
    return files === undefined || openChartOnSheet(files).kind === 'kept'
      ? refuse('unsupported', 'Choose an editable chart')
      : undefined
  },
  touches: (book, { chart, from, name, after, id }) => [
    { writes: placeFrom(chart), what: 'existence' },
    { uses: placeFrom(from), what: 'existence' },
    { writes: placeFrom(id), what: 'existence' },
    { writes: placeOfName(name), what: 'content' },
    ...sheetComes(book, after),
  ],
  apply: (book, { chart, from, id, name, after }) =>
    undoable(book, (to) => {
      const parts = to.sheet(from).parts,
        drawing = parts.drawings.find((d) => d.id === chart)
      if (drawing === undefined) throw new Error('Missing checked chart')
      const empty = emptyParts(),
        page = { ...empty.page, landscape: true },
        { left, right, top, bottom } = page.margins
      const anchor = {
        from: { row: rowKey(1), column: columnKey(1), right: units(0), down: units(0) },
        width: units((297 / 25.4 - left - right) * 72),
        height: units((210 / 25.4 - top - bottom) * 72),
        follows: 'nothing',
      } as const
      to.part(from, 'drawings', withoutShapes(parts.drawings, new Set([chart])))
      to.addSheet(new Sheet(id, name, { ...empty, chartTab: true, page, drawings: [{ ...drawing, anchor }] }), after)
    }),
  example: { chart: 'Revenue!Chart 1', name: 'Dashboard', position: 2 },
})
