import { defineEdit, isRefusal } from '@office/core'
import { z } from 'zod'
import { separated } from '../../model/block-steps.ts'
import { tableFor } from '../../model/content-blocks.ts'
import { TableInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { putting, seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const addTable = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'addTable',
  says: 'Puts a table into the document. Columns of numbers stand on the right, and the header rows repeat on each page',
  input: z.strictObject({ where: Where, ...TableInput.shape }),
  resolve: (doc, { where, ...input }, context) => {
    const seat = seatAt(doc, where)
    if (isRefusal(seat)) return seat
    const making = new Making(doc, context, doc.storyOf(seat.inside)?.path), table = tableFor(making, input, roomAt(doc, seat.after ?? (seat.inside === doc.body.id ? null : seat.inside)).width)
    return isRefusal(table) ? table : making.steps([putting(seat, separated(doc, seat, [table], making.block))])
  },
  example: { where: 'end', rows: [['Segment', '2025', '2026'], ['Retail', '48', '52'], ['Total', '120', '134']], headerRows: 1, totalRow: true },
})
