import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { child } from '@office/ooxml'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { movedShapes, ownPosition } from '../../model/moving.ts'
import { croppedFrame, cropOf, withCrop } from '../../model/picture.ts'
import { onSlide } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { At, changes, shapeAtAddress } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

const edge = z.number().min(-10).max(1).optional()
export const cropPicture = defineEdit<DeckReader, Deck>()({
  ...asChanges,
  name: 'cropPicture',
  role: 'editor',
  refuses: ['deleted'],
  says: 'Crop edges in place at original scale. Keep the full image.',
  input: z
    .strictObject({ picture: At, left: edge, top: edge, right: edge, bottom: edge })
    .describe('Shares of the whole picture from 0 to 1. Those left out stay as they are, and 0 brings an edge back'),
  resolve: (deck, input) => {
    const place = shapeAtAddress(deck, input.picture)
    if (isRefusal(place)) return place
    const { slide, shape } = place,
      fill = child(shape.element, 'p:blipFill'),
      around = surroundings(deck, slide.path),
      own = around === undefined ? undefined : ownPosition(around, shape.element)
    if (fill === undefined || own === undefined || around === undefined)
      return refuse('invalid', `"${shape.name}" is not a picture`)
    const before = cropOf(fill),
      after = {
        left: input.left ?? before.left,
        top: input.top ?? before.top,
        right: input.right ?? before.right,
        bottom: input.bottom ?? before.bottom,
      }
    if (after.left + after.right >= 0.999 || after.top + after.bottom >= 0.999)
      return refuse('invalid', 'Nothing of the picture would be left')
    if (before.left + before.right >= 0.999 || before.top + before.bottom >= 0.999)
      return refuse('invalid', 'Nothing of this picture is left to crop')
    return changes(deck, [
      pieceChange(slide.id, shape.id, 'picture', withCrop(fill, after)),
      ...movedShapes(slide.id, around, new Map([[shape.id, croppedFrame(onSlide(own, shape.groups), before, after)]])),
    ])
  },
  example: { picture: 'Slide 1/Picture 2', left: 0.1, right: 0.1 },
})
