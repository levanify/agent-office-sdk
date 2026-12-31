import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { linkedTable, sourceCheck, TableSource } from '@office/draw'
import { placed } from '../../model/block-steps.ts'
import { tableFor } from '../../model/content-blocks.ts'
import { TableInput, TableOptions } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { cellSeat, tableDepth } from '../../model/nested-tables.ts'
import { Conversion, convertTable } from '../../model/table-conversion.ts'
import { At, seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const placement = taking({
  where: Schema.Union([
    Where,
    taking({
      inside: At.annotate({
        description:
          'Append inside a cell by ID or address, such as table 1 A2. Name a child cell as table 1 A2 table 1 B3',
      }),
    }),
  ]),
  ...TableInput.fields,
})
const conversion = taking({ convert: Conversion })
const live = taking({
  where: placement.fields.where,
  ...TableOptions.fields,
  source: taking({
    ...TableSource.fields,
    sourceRevision: Schema.Natural.annotate({ description: 'Require the revision seen in preview' }),
  }),
})
export const addTable = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'addTable',
  says: 'Adds a table. Columns of numbers align right, and the heading rows repeat on each page',
  input: Schema.Union([placement, conversion, live]),
  resolve: (doc, request, context) => {
    if ('convert' in request) return convertTable(doc, request.convert, context)
    const { where, ...input } = request
    const inside = typeof where === 'object' && 'inside' in where
    const seat = inside ? cellSeat(doc, where.inside) : seatAt(doc, where)
    if (isRefusal(seat)) return seat
    const depth = tableDepth(doc, seat)
    if (depth !== undefined) return depth
    const source = 'source' in input ? input.source : undefined
    const content = 'source' in input ? linkedTable(input.source, undefined, input.columnWidths?.length) : input.content
    if (isRefusal(content)) return content
    if (source !== undefined && (content[0]?.length ?? 0) > 63)
      return refuse('invalid', 'A document table has at most 63 columns')
    const making = new Making(doc, context, doc.storyOf(seat.inside)?.path),
      table = tableFor(
        making,
        { ...input, content },
        roomAt(doc, inside ? seat.inside : (seat.after ?? (seat.inside === doc.body.id ? null : seat.inside))).width,
      )
    if (isRefusal(table)) return table
    const made = making.steps(placed(doc, seat, [table], making.block))
    return isRefusal(made) ? made : (sourceCheck(source, made.steps) ?? made)
  },
  example: {
    where: 'end',
    content: [
      ['Segment', '2025', '2026'],
      ['Retail', '48', '52'],
      ['Total', '120', '134'],
    ],
    headingRows: 1,
    totalRow: true,
  },
})
