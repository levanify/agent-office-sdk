import { Schema } from 'effect'
import { taking, byDefault, defineEdit, isRefusal, refuse, type Context } from '@office/core'
import { numberColumns } from '@office/draw'
import { element } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { toUnits } from '../../model/ids.ts'
import { newTableFrame } from '../../model/new-shape.ts'
import { keptXml } from '../../model/parts.ts'
import { ShapeName } from '../../model/place-input.ts'
import { plain } from '../../model/position.ts'
import { freeName, numberFor, topOf } from '../../model/shape-tree.ts'
import { bareCell, mapCells, newColumn, newRow } from '../../model/table-cells.ts'
import { Texts, withCellStyle, writtenCells, type CellContent } from '../../model/table-edit.ts'
import { sourceCheck, tableContent, TableSource } from '../../model/table-source.ts'
import { measuresFor } from '../../model/table-measures.ts'
import { styleNamed, usualStyle } from '../../model/table-styles.ts'
import { At, changes, newShapeId, slideAt } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

function wordsOf(said: CellContent, context: Context): string {
  if (said === null || typeof said === 'string') return said ?? ''
  const range = 'linked' in said ? context.linked(said.linked.artifact, said.linked.address) : undefined
  return range === undefined || range === 'gone' ? '0' : (range.shown[0]?.[0] ?? '0')
}
const size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0.1), Schema.isLessThanOrEqualTo(100_000))
export const addTable = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'addTable',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Add a table with header row and right-aligned numeric columns.',
  input: taking({
    slide: At,
    position: taking({ x: Schema.Finite, y: Schema.Finite, width: size, height: Schema.optional(size) }).annotate({
      description: 'In points. Left out, the height and the size of the text follow the number of rows',
    }),
    rows: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(500))),
    columns: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(75))),
    content: Schema.optional(Texts),
    source: Schema.optional(TableSource),
    columnWidths: Schema.optional(
      Schema.Array(size)
        .check(Schema.isMinLength(1), Schema.isMaxLength(75))
        .annotate({ description: 'Shares of the width' }),
    ),
    style: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'Defaults to deck table style or dark header with thin lines.',
      }),
    ),
    headingRow: byDefault(Schema.Boolean, true),
    bandedRows: byDefault(Schema.Boolean, true),
    totalRow: byDefault(Schema.Boolean, false).annotate({
      description: 'The last row is a total and gets a line above it',
    }),
    firstColumn: byDefault(Schema.Boolean, false),
    name: Schema.optional(ShapeName),
    description: Schema.optional(Schema.String.check(Schema.isMaxLength(10_000))),
  }),
  resolve: (deck, input, context) => {
    const slide = slideAt(deck, input.slide)
    if (isRefusal(slide)) return slide
    const content = tableContent(input, input.rows, input.columns ?? input.columnWidths?.length)
    if (content !== undefined && isRefusal(content)) return content
    const rows = input.rows ?? content?.length ?? 0,
      columns = input.columns ?? input.columnWidths?.length ?? Math.max(0, ...(content ?? []).map((r) => r.length))
    if (rows === 0 || columns === 0)
      return refuse('invalid', 'A table needs at least one cell. Give content, or rows and columns')
    if (columns > 75) return refuse('invalid', 'A table has at most 75 columns')
    if ((content?.length ?? 0) > rows || (content ?? []).some((r) => r.length > columns))
      return refuse('invalid', `The content is larger than ${rows} rows and ${columns} columns`)
    if (input.columnWidths !== undefined && input.columnWidths.length !== columns)
      return refuse('invalid', `There are ${columns} columns and ${input.columnWidths.length} widths`)
    const style = styleNamed(deck, input.style ?? usualStyle(deck))
    if (isRefusal(style)) return style
    const shares = input.columnWidths ?? Array.from({ length: columns }, () => 1),
      all = shares.reduce((a, b) => a + b, 0),
      words = (content ?? []).map((row) => row.map((said) => wordsOf(said, context)))
    const widths = shares.map((s) => (input.position.width * s) / all),
      numbers = numberColumns(words, input.headingRow ? 1 : 0),
      { row, size: letters } = measuresFor({
        rows,
        top: input.position.y,
        slideHeight: deck.size.height,
        height: input.position.height,
        widths,
        words,
        numbers,
      })
    const cell = withCellStyle(bareCell(undefined), { anchor: 'middle', text: { size: letters } })
    const table = element('a:tbl', {}, [
      element(
        'a:tblPr',
        {
          firstRow: input.headingRow ? '1' : undefined,
          firstCol: input.firstColumn ? '1' : undefined,
          lastRow: input.totalRow ? '1' : undefined,
          bandRow: input.bandedRows ? '1' : undefined,
        },
        [element('a:tableStyleId', {}, [style.id])],
      ),
      element(
        'a:tblGrid',
        {},
        widths.map((width) => newColumn(toUnits(width), context)),
      ),
      ...Array.from({ length: rows }, () =>
        newRow(
          toUnits(row),
          Array.from({ length: columns }, () => cell),
          context,
        ),
      ),
    ])
    const tree = deck.tree(slide.path),
      id = newShapeId(context),
      written = writtenCells(
        deck,
        { slide, shape: { id }, table },
        { top: 0, left: 0, bottom: rows - 1, right: columns - 1 },
        content ?? [],
        context,
      )
    if (isRefusal(written)) return written
    const stale = sourceCheck(input.source, written.linked)
    if (stale !== undefined) return stale
    const filled = mapCells(written.table, (one, _row, column) =>
      numbers[column] === true ? withCellStyle(one, { paragraph: { align: 'right' } }) : one,
    )
    const frame = newTableFrame(
      {
        id,
        number: numberFor(id, tree),
        name: input.name ?? freeName(tree, 'Table'),
        description: input.description,
        position: plain({ ...input.position, height: row * rows }),
      },
      filled,
    )
    return changes(deck, [
      ...style.changes,
      { kind: 'addShape', slide: slide.id, after: topOf(tree), xml: keptXml(frame) },
      ...written.linked,
    ])
  },
  example: {
    slide: 'Slide 1',
    position: { x: 60, y: 140, width: 600 },
    content: [
      ['In millions', '2026'],
      ['Revenue', '120'],
    ],
    headingRow: true,
    bandedRows: true,
    totalRow: false,
    firstColumn: false,
  },
})
