import { taking, defineEdit, isRefusal } from '@office/core'
import { Schema } from 'effect'
import { placed } from '../../model/block-steps.ts'
import { blocksFor, pictureFor } from '../../model/content-blocks.ts'
import { PictureInput } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { putAt } from '../../model/outside-revisions.ts'
import { roomAt } from '../../model/measures.ts'
import { At, Behind, insteadOf, offsetAt, paragraphAt, seatAt, Where } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const addPicture = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'addPicture',
  says: 'Adds an uploaded PNG, JPEG or GIF picture, in a paragraph of its own or between words',
  input: taking({
    where: Schema.Union([
      Where,
      taking({ in: At, behind: Schema.optional(Behind) }).annotate({
        description: 'In this paragraph, behind these words or at its end',
      }),
    ]),
    ...PictureInput.fields,
  }),
  resolve: (doc, { where, ...picture }, context) => {
    if (typeof where === 'object' && 'in' in where) {
      const at = paragraphAt(doc, where.in)
      if (isRefusal(at)) return at
      const making = new Making(doc, context, doc.storyOf(at.id)?.path),
        offset = offsetAt(doc, at, where),
        run = pictureFor(making, picture, roomAt(doc, at.id))
      if (isRefusal(offset)) return offset
      return isRefusal(run) ? run : making.steps(insteadOf(doc, [putAt(at.element, offset, [run])]))
    }
    const seat = seatAt(doc, where)
    if (isRefusal(seat)) return seat
    const making = new Making(doc, context, doc.storyOf(seat.inside)?.path),
      made = blocksFor(
        making,
        [{ picture }],
        roomAt(doc, seat.after ?? (seat.inside === doc.body.id ? null : seat.inside)),
      )
    return isRefusal(made) ? made : making.steps(placed(doc, seat, made, making.block))
  },
  example: { where: 'end', upload: 'u_logo', description: 'The logo of the company', align: 'centre' },
})
