import { defineEdit, isRefusal } from '@office/core'
import { z } from 'zod'
import { placed } from '../../model/block-steps.ts'
import { blocksFor, pictureFor } from '../../model/content-blocks.ts'
import { PictureInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { insertAt } from '../../model/inline-tree.ts'
import { Making } from '../../model/making.ts'
import { roomAt } from '../../model/measures.ts'
import { At, insteadOf, paragraphAt, seatAt, stretchOf, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const addPicture = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'addPicture',
  says: 'Puts an uploaded PNG, JPEG or GIF picture into the document, in a paragraph of its own or between words',
  input: z.strictObject({ where: z.union([Where, z.strictObject({ in: At, behind: z.string().min(1).max(10_000).optional() }).describe('In this paragraph, behind these words or at its end')]), ...PictureInput.shape }),
  resolve: (doc, { where, ...picture }, context) => {
    if (typeof where === 'object' && 'in' in where) {
      const at = paragraphAt(doc, where.in)
      if (isRefusal(at)) return at
      const making = new Making(doc, context, doc.storyOf(at.id)?.path), { text } = doc.inline(at.element), words = where.behind === undefined ? { from: text.length, to: text.length } : stretchOf(text, { find: where.behind }), run = pictureFor(making, picture, roomAt(doc, at.id))
      if (isRefusal(words)) return words
      return isRefusal(run) ? run : making.steps(insteadOf(doc, [insertAt(at.element, words.to, [run])]))
    }
    const seat = seatAt(doc, where)
    if (isRefusal(seat)) return seat
    const making = new Making(doc, context, doc.storyOf(seat.inside)?.path), made = blocksFor(making, [{ picture }], roomAt(doc, seat.after ?? (seat.inside === doc.body.id ? null : seat.inside)))
    return isRefusal(made) ? made : making.steps(placed(doc, seat, made, making.block))
  },
  example: { where: 'end', upload: 'u_logo', description: 'The logo of the company', align: 'centre' },
})
