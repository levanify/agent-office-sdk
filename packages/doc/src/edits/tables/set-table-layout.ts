import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { child, element, withAttributes } from '@office/ooxml'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { rowsOf } from '../../model/flow.ts'
import { BlockId } from '../../model/ids.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { mapRows, tableAt, widthsOf, withWidths } from '../../model/table-changes.ts'
import { TableSort, sortedTable } from '../../model/table-sort.ts'
import { moveGrid } from '../../model/table-moves.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { drop, put, setOrDrop, setting, twips, withProperties } from '../../model/tree.ts'
import { asSteps } from '../undo/put-back.ts'

const cellId: Schema.Codec<string, string> = BlockId
const sizes = Schema.optional(
  Schema.Array(
    Schema.NullOr(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1_584))),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(5_000)),
)
const flags = [
  ['headingRow', 'w:firstRow', 0x20, false],
  ['totalRow', 'w:lastRow', 0x40, false],
  ['firstColumn', 'w:firstColumn', 0x80, false],
  ['lastColumn', 'w:lastColumn', 0x100, false],
  ['bandedRows', 'w:noHBand', 0x200, true],
  ['bandedColumns', 'w:noVBand', 0x400, true],
] as const
export const setTableLayout = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setTableLayout',
  says: 'Changes the widths, the heights, the place and the style of a table, and which rows repeat on each page',
  input: taking({
    sort: Schema.optional(TableSort),
    move: Schema.optional(
      taking({
        axis: Schema.Literals(['row', 'column']),
        from: Schema.Union([Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)), cellId]),
        count: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1))),
        to: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)),
      }).annotate({
        description:
          'Move a block of rows or columns before applying formatting. From and to are one-based starting positions before and after the move. From may instead be a cell ID within this table. Count defaults to one. Move merged cells intact.',
      }),
    ),
    table: At,
    columnWidths: sizes.annotate({ description: 'In points. null leaves one as it is' }),
    rowHeights: sizes.annotate({ description: 'In points. A row still grows with its text. null leaves one as it is' }),
    headingRows: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(20)).annotate({
        description: 'How many rows from the top repeat on each page',
      }),
    ),
    style: Schema.optional(
      Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(200)).annotate({
        description: 'A table style of this document, such as "Table Grid"',
      }),
    ),
    align: Schema.optional(Schema.Literals(['left', 'centre', 'right'])),
    rowsMayBreak: Schema.optional(Schema.Boolean.annotate({ description: 'Whether a row may go on over two pages' })),
    headingRow: Schema.optional(Schema.Boolean),
    totalRow: Schema.optional(Schema.Boolean),
    firstColumn: Schema.optional(Schema.Boolean),
    lastColumn: Schema.optional(Schema.Boolean),
    bandedRows: Schema.optional(Schema.Boolean),
    bandedColumns: Schema.optional(Schema.Boolean),
    mayBeWider: Schema.optional(
      Schema.Boolean.annotate({ description: 'Yes if the table may be wider than the text' }),
    ),
  }),
  resolve: (doc, input, context) => {
    const at = tableAt(doc, input.table),
      making = new Making(doc, context)
    if (isRefusal(at)) return at
    if (input.sort !== undefined) {
      if (Object.keys(input).some((key) => key !== 'table' && key !== 'sort'))
        return refuse('invalid', 'Send the sort separately from layout changes or moves')
      const sorted = sortedTable(doc, at.element, input.sort)
      return isRefusal(sorted) ? sorted : making.steps(insteadOf(doc, [sorted]))
    }
    const reordered = input.move === undefined ? at.element : moveGrid(at.element, input.move)
    if (isRefusal(reordered)) return reordered
    const before = widthsOf(reordered),
      rows = rowsOf(reordered).length,
      style = input.style === undefined ? undefined : making.named(input.style, 'table')
    if (isRefusal(style)) return style
    if (
      (input.columnWidths?.length ?? 0) > before.length ||
      (input.rowHeights?.length ?? 0) > rows ||
      (input.headingRows ?? 0) > rows
    )
      return refuse('invalid', `That table has ${rows} rows and ${before.length} columns`)
    const widths = before.map((w, i) => input.columnWidths?.[i] ?? w),
      sum = widths.reduce((a, b) => a + b, 0),
      room = roomAt(doc, at.id).width
    if (
      input.columnWidths !== undefined &&
      input.mayBeWider !== true &&
      sum > room + 1 &&
      sum > before.reduce((a, b) => a + b, 0) + 0.1
    )
      return refuse(
        'invalid',
        `The table would be ${Math.round(sum)} points wide, and there is room for ${Math.round(room)}. Send "mayBeWider": true if it may`,
      )
    let next = input.columnWidths === undefined ? reordered : withWidths(reordered, widths, making.block)
    if (input.rowHeights !== undefined || input.headingRows !== undefined || input.rowsMayBreak !== undefined)
      next = mapRows(next, (row, r) => [
        withProperties(row, 'w:trPr', (p) => {
          const height = input.rowHeights?.[r],
            tall =
              typeof height === 'number'
                ? put(p, element('w:trHeight', { 'w:val': twips(height), 'w:hRule': 'atLeast' }))
                : p,
            whole =
              input.rowsMayBreak === undefined ? tall : setOrDrop(tall, 'w:cantSplit', input.rowsMayBreak ? null : true)
          return input.headingRows === undefined
            ? whole
            : r < input.headingRows
              ? put(whole, setting('w:tblHeader', true))
              : drop(whole, 'w:tblHeader')
        }),
      ])
    next = withProperties(next, 'w:tblPr', (p) => {
      const styled = style === undefined ? p : drop(put(p, setting('w:tblStyle', style)), 'w:tblBorders', 'w:shd'),
        placed =
          input.align === undefined
            ? styled
            : put(drop(styled, 'w:tblInd'), setting('w:jc', input.align === 'centre' ? 'center' : input.align)),
        fixed = input.columnWidths === undefined ? placed : put(placed, element('w:tblLayout', { 'w:type': 'fixed' }))
      if (!flags.some(([ours]) => input[ours] !== undefined)) return fixed
      let look = child(fixed, 'w:tblLook') ?? element('w:tblLook'),
        bits = Number.parseInt(look.attributes['w:val'] ?? '0000', 16)
      for (const [ours, name, bit, not] of flags) {
        const on = input[ours],
          now =
            look.attributes[name] === undefined
              ? (bits & bit) !== 0
              : look.attributes[name] === '1' || look.attributes[name] === 'true',
          set = on === undefined ? now : on !== not
        bits = set ? bits | bit : bits & ~bit
        look = withAttributes(look, { [name]: set ? '1' : '0' })
      }
      return put(fixed, withAttributes(look, { 'w:val': bits.toString(16).toUpperCase().padStart(4, '0') }))
    })
    return making.steps(insteadOf(doc, [next]))
  },
  example: { table: 'table 1', columnWidths: [160, 120], bandedRows: true, headingRows: 1 },
})
