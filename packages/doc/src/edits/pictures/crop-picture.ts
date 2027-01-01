import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { changedDrawing, cropOf, drawingAt, withBox, withCropped } from '../../model/picture-tree.ts'
import { At, insteadOf } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

const edge = Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-10), Schema.isLessThanOrEqualTo(1)))
export const cropPicture = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'cropPicture',
  says: 'Cuts off the edges of a picture. What stays keeps its size. The whole picture stays in the file',
  input: taking({ picture: At, left: edge, top: edge, right: edge, bottom: edge }).annotate({
    description: 'Shares of the whole picture from 0 to 1. Those left out stay as they are, and 0 brings an edge back',
  }),
  resolve: (doc, input, context) => {
    const at = drawingAt(doc, input.picture)
    if (isRefusal(at)) return at
    if (at.picture === undefined) return refuse('invalid', `${input.picture} is a chart or a drawing, not a picture`)
    const before = cropOf(at.picture)
    if (before === undefined)
      return refuse('invalid', 'How this picture is cropped now cannot be read. Replace the picture first')
    const after = {
      left: input.left ?? before.left,
      top: input.top ?? before.top,
      right: input.right ?? before.right,
      bottom: input.bottom ?? before.bottom,
    }
    if (after.left + after.right >= 0.999 || after.top + after.bottom >= 0.999)
      return refuse('invalid', 'Nothing of the picture would be left')
    const wide = 1 - before.left - before.right,
      tall = 1 - before.top - before.bottom
    if (wide <= 0.001 || tall <= 0.001) return refuse('invalid', 'Nothing of this picture is left to crop')
    const box = {
      width: (at.box.width * (1 - after.left - after.right)) / wide,
      height: (at.box.height * (1 - after.top - after.bottom)) / tall,
    }
    return new Making(doc, context).steps(
      insteadOf(doc, [changedDrawing(at.element, at.number, (d) => withBox(withCropped(d, after), box, at.turned))]),
    )
  },
  example: { picture: 'picture 1', left: 0.1, right: 0.1 },
})
