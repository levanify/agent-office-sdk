import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import { checkFields, moving } from '../../model/block-steps.ts'
import { whyNotIn } from '../../model/blocks-fit.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { tableDepth } from '../../model/nested-tables.ts'
import { Making } from '../../model/making.ts'
import { idsIn } from '../../model/story.ts'
import { At, blocksAt, seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const moveBlocks = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'moveBlocks',
  says: 'Moves paragraphs and tables to another place, in their document order',
  input: taking({ blocks: Schema.Array(At).check(Schema.isMinLength(1), Schema.isMaxLength(5_000)), where: Where }),
  resolve: (doc, input, context) => {
    const blocks = blocksAt(doc, input.blocks),
      seat = seatAt(doc, input.where)
    if (isRefusal(blocks)) return blocks
    if (isRefusal(seat)) return seat
    const depth = tableDepth(
      doc,
      seat,
      blocks.map((b) => b.element),
    )
    if (depth !== undefined) return depth
    const wrong = checkFields(doc, blocks),
      making = new Making(doc, context),
      elsewhere = blocks.filter((b) => doc.storyOf(b.id) !== doc.storyOf(seat.inside))
    if (wrong !== undefined) return wrong
    if (blocks.some((b) => idsIn(b.element).includes(seat.inside)))
      return refuse('invalid', 'A block cannot move into itself')
    const why =
      elsewhere.length === 0
        ? undefined
        : whyNotIn(
            doc,
            elsewhere.map((b) => b.element),
            doc.storyOf(seat.inside)?.path ?? doc.main,
          )
    if (why !== undefined) return refuse('invalid', why)
    return making.steps(moving(doc, blocks, seat, making.block))
  },
  example: { blocks: ['paragraph 1'], where: 'end' },
})
