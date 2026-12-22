import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { child } from '@office/ooxml'
import { pictureMedia, pictureUploads } from '../../model/picture-media.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { movedShapes, ownPosition } from '../../model/moving.ts'
import { cropOf, intoBox, withCrop, withOtherPicture } from '../../model/picture.ts'
import { onSlide } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { describedPiece } from '../../model/shape-look.ts'
import { At, changes, shapeAtAddress } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const replacePicture = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'replacePicture',
  role: 'editor',
  refuses: ['deleted', 'unsupported'],
  says: 'Replaces a picture while keeping its crop and independent effects. The cropped part of the new picture fits inside the old frame without stretching.',
  input: z.strictObject({
    picture: At,
    ...pictureUploads.shape,
    description: z
      .string()
      .max(10_000)
      .optional()
      .describe('What the new one shows. The old description stays if you leave it out'),
  }),
  resolve: (deck, input, context) => {
    const place = shapeAtAddress(deck, input.picture),
      next = pictureMedia(deck, context, input)
    if (isRefusal(place)) return place
    if (isRefusal(next)) return next
    const { slide, shape } = place,
      fill = child(shape.element, 'p:blipFill'),
      around = surroundings(deck, slide.path),
      own = around === undefined ? undefined : ownPosition(around, shape.element)
    if (fill === undefined || own === undefined || around === undefined)
      return refuse('invalid', `"${shape.name}" is not a picture`)
    const replacement = withOtherPicture(fill, next.path, next.svg)
    if (replacement === undefined)
      return refuse('unsupported', 'This picture has no editable image or depends on a separate effect layer')
    const crop = cropOf(fill)
    const width = next.width * (1 - crop.left - crop.right),
      height = next.height * (1 - crop.top - crop.bottom)
    if (width <= 0 || height <= 0) return refuse('invalid', 'Nothing of this picture is left to replace')
    const now = onSlide(own, shape.groups),
      { frame } = intoBox({ width, height }, now, false)
    return changes(deck, [
      ...next.changes,
      pieceChange(
        slide.id,
        shape.id,
        'picture',
        child(replacement, 'a:srcRect') === undefined ? withCrop(replacement, crop) : replacement,
      ),
      ...movedShapes(slide.id, around, new Map([[shape.id, { ...now, ...frame }]])),
      ...(input.description === undefined
        ? []
        : [pieceChange(slide.id, shape.id, 'about', ...describedPiece(shape.element, input.description))]),
    ])
  },
  example: { picture: 'Slide 1/Picture 2', upload: 'u_logo' },
})
