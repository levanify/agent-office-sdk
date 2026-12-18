import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import { checkFields, moving } from '../../model/block-steps.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { idsIn } from '../../model/story.ts'
import { At, blocksAt, seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const moveBlocks = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'moveBlocks',
  says: 'Moves paragraphs and tables to another place. They keep the order that they have in the document',
  input: z.strictObject({ blocks: z.array(At).min(1).max(5_000), where: Where }),
  resolve: (doc, input, context) => {
    const blocks = blocksAt(doc, input.blocks), seat = seatAt(doc, input.where)
    if (isRefusal(blocks)) return blocks
    if (isRefusal(seat)) return seat
    const wrong = checkFields(doc, blocks), making = new Making(doc, context), elsewhere = blocks.filter((b) => doc.storyOf(b.id) !== doc.storyOf(seat.inside))
    if (wrong !== undefined) return wrong
    if (blocks.some((b) => idsIn(b.element).includes(seat.inside))) return refuse('invalid', 'A block cannot move into itself')
    if (elsewhere.some((b) => /"r:(embed|id|link|pict)"/.test(JSON.stringify(b.element)))) return refuse('invalid', 'A block with a picture or a link cannot move between the text and a header. Add it there again')
    if (elsewhere.some((b) => doc.holds(b.element).notes)) return refuse('invalid', 'A block with a footnote cannot move out of the text')
    return making.steps(moving(doc, blocks, seat, making.block))
  },
  example: { blocks: ['paragraph 1'], where: 'end' },
})
