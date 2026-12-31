import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  ImageId,
  CropPicture,
  CropUpdate,
  fitsPixels,
  sameClip,
  type PlacementState,
} from '../../model/placed-image.ts'

export const imageCrop: Edit<PlacementState, PlacementState, 'imageCrop', typeof CropPicture.Type, CropUpdate> =
  defineEdit<PlacementState, PlacementState>()({
    name: 'imageCrop',
    role: 'editor',
    version: 1,
    input: CropPicture,
    stored: CropUpdate,
    says: 'Clip one managed JPEG to a rectangle of source pixels or clear the crop with null without deleting image data',
    refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
    resolve: ({ placements: state }, { object, clip }, context) => {
      if (state === undefined) {
        context.leaveToServer?.()
        return refuse('invalid', 'Use the original PDF to crop a picture')
      }
      const picture = state.images.get(object)
      if (picture === undefined) return refuse('deleted', 'That picture is unavailable')
      return { object, before: picture.clip ?? null, after: clip }
    },
    check: ({ placements: state }, update) => {
      const picture = state?.images.get(update.object)
      if (state === undefined || picture === undefined) return refuse('deleted', 'That picture is unavailable')
      if (!sameClip(picture.clip, update.before)) return refuse('changed_since', 'The picture crop changed')
      if (update.after !== null && !fitsPixels(update.after, picture.asset.pixels))
        return refuse('invalid', 'Choose a crop inside the source pixels')
      if (state.supports?.(update) === false) return refuse('unsupported', 'Cannot save this crop safely')
      return undefined
    },
    touches: (_state, { object }) => [{ writes: placeOf(object), what: 'content' }],
    apply: (state, update) => {
      state.placements?.apply(update)
      return undoWith(imageCrop, { object: update.object, before: update.after, after: update.before })
    },
    example: {
      object: Schema.decodeUnknownSync(ImageId)('i_A'),
      clip: {
        x: Schema.decodeUnknownSync(Amount)(2),
        y: Schema.decodeUnknownSync(Amount)(4),
        width: Schema.decodeUnknownSync(Amount)(8),
        height: Schema.decodeUnknownSync(Amount)(8),
      },
    },
  })
