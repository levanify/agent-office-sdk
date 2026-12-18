import { z } from 'zod'
import { defineEdit, isRefusal, refuse } from '@office/core'
import { child } from '@office/ooxml'
import { placeMedia } from '../../model/carry.ts'
import type { Deck, DeckReader } from '../../model/deck.ts'
import { surroundings } from '../../model/inherit.ts'
import { uploadedPicture } from '../../model/media.ts'
import { movedShapes, ownPosition } from '../../model/moving.ts'
import { intoBox, noCrop, withCrop, withOtherPicture } from '../../model/picture.ts'
import { onSlide } from '../../model/position.ts'
import { pieceChange } from '../../model/shape-changes.ts'
import { describedPiece } from '../../model/shape-look.ts'
import { At, changes, shapeAtAddress } from '../../model/targets.ts'
import { asChanges } from '../undo/put-back.ts'

export const replacePicture = defineEdit<DeckReader, Deck>()({
  ...asChanges, name: 'replacePicture', role: 'editor', refuses: ['deleted'], says: 'Shows another picture in the same place. It keeps the proportions of the new one, inside the frame of the old one',
  input: z.strictObject({ picture: At, upload: z.string().min(1).describe('The ID of an upload'), description: z.string().max(10_000).optional().describe('What the new one shows. The old description stays if you leave it out') }),
  resolve: (deck, input, context) => {
    const place = shapeAtAddress(deck, input.picture), next = uploadedPicture(context, input.upload)
    if (isRefusal(place)) return place
    if (isRefusal(next)) return next
    const { slide, shape } = place, fill = child(shape.element, 'p:blipFill'), around = surroundings(deck, slide.path), own = around === undefined ? undefined : ownPosition(around, shape.element)
    if (fill === undefined || own === undefined || around === undefined) return refuse('invalid', `"${shape.name}" is not a picture`)
    const media = placeMedia(deck, next.bytes, next.type), now = onSlide(own, shape.groups), { frame } = intoBox(next, now, false)
    return changes(deck, [
      ...media.changes, pieceChange(slide.id, shape.id, 'picture', withCrop(withOtherPicture(fill, media.path), noCrop)), ...movedShapes(slide.id, around, new Map([[shape.id, { ...now, ...frame }]])),
      ...(input.description === undefined ? [] : [pieceChange(slide.id, shape.id, 'about', ...describedPiece(shape.element, input.description))]),
    ])
  },
  example: { picture: 'Slide 1/Picture 2', upload: 'u_logo' },
})
