import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { uploadedPicture } from '../../model/picture-size.ts'
import {
  changedDrawing,
  drawingAt,
  noCrop,
  withBox,
  withCropped,
  withDescription,
  withPicture,
} from '../../model/picture-tree.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const replacePicture = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'replacePicture',
  says: 'Shows another picture in the same place. It keeps the proportions of the new one, inside the frame of the old one',
  input: taking({
    picture: At,
    upload: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(400)).annotate({
      description: 'The ID of an upload',
    }),
    description: Schema.optional(
      Schema.String.check(Schema.isMaxLength(2_000)).annotate({
        description: 'What the new one shows. The old description stays if you leave it out',
      }),
    ),
  }),
  resolve: (doc, input, context) => {
    const at = drawingAt(doc, input.picture),
      next = uploadedPicture(context, input.upload)
    if (isRefusal(at)) return at
    if (isRefusal(next)) return next
    if (at.picture === undefined) return refuse('invalid', `${input.picture} is a chart or a drawing, not a picture`)
    const making = new Making(doc, context, doc.storyOf(at.id)?.path),
      relation = making.picture(next),
      lying = next.turned % 180 === 90,
      frame = at.turned % 180 === 90 ? { width: at.box.height, height: at.box.width } : at.box
    const scale = Math.min(
        frame.width / (lying ? next.height : next.width),
        frame.height / (lying ? next.width : next.height),
      ),
      box = { width: next.width * scale, height: next.height * scale }
    return making.steps(
      insteadOf(doc, [
        changedDrawing(at.element, at.number, (d) => {
          const shown = withBox(withPicture(withCropped(d, noCrop), relation, next.turned), box, next.turned)
          return input.description === undefined ? shown : withDescription(shown, input.description)
        }),
      ]),
    )
  },
  example: { picture: 'picture 1', upload: 'u_logo' },
})
