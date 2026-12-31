import { taking, defineEdit, isRefusal } from '@office/core'
import { Schema } from 'effect'
import { placed } from '../../model/block-steps.ts'
import { blocksFor } from '../../model/content-blocks.ts'
import { BlockInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { tableDepth } from '../../model/nested-tables.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const insertBlocks = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'insertBlocks',
  says: 'Puts paragraphs, tables and pictures into the document, in this order',
  input: taking({
    where: Where,
    blocks: Schema.Array(BlockInput).check(Schema.isMinLength(1), Schema.isMaxLength(5_000)),
  }),
  resolve: (doc, input, context) => {
    const seat = seatAt(doc, input.where)
    if (isRefusal(seat)) return seat
    const depth = input.blocks.some((block) => 'table' in block) ? tableDepth(doc, seat) : undefined
    if (depth !== undefined) return depth
    const making = new Making(doc, context, doc.storyOf(seat.inside)?.path),
      made = blocksFor(
        making,
        input.blocks,
        roomAt(doc, seat.after ?? (seat.inside === doc.body.id ? null : seat.inside)),
      )
    return isRefusal(made) ? made : making.steps(placed(doc, seat, made, making.block))
  },
  example: {
    where: 'end',
    blocks: [
      { paragraph: 'Outlook', named: 'Heading 1' },
      { paragraph: 'Margins should hold next year.' },
      {
        table: {
          content: [
            ['', '2025', '2026'],
            ['Revenue', '120', '134'],
            ['Costs', '(80)', '(86)'],
          ],
          headingRows: 1,
          totalRow: false,
        },
      },
    ],
  },
})
