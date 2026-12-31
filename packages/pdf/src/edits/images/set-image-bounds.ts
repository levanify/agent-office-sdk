import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  ImageId,
  ImageMove,
  insidePage,
  ResizeImage,
  sameBounds,
  type PlacementState,
} from '../../model/placed-image.ts'

export const setImageBounds: Edit<
  PlacementState,
  PlacementState,
  'setImageBounds',
  typeof ResizeImage.Type,
  ImageMove
> = defineEdit<PlacementState, PlacementState>()({
  name: 'setImageBounds',
  role: 'editor',
  version: 1,
  input: ResizeImage,
  stored: ImageMove,
  says: 'Move or scale one managed PDF image within the visible page without changing the shared image data',
  refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: ({ placements: state }, { id, box }, context) => {
    if (state === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use the original PDF to edit an image')
    }
    const current = state.images.get(id)
    if (current === undefined) return refuse('deleted', 'That placement is unavailable')
    return { id, before: current.box, after: box }
  },
  check: ({ placements: state }, update) => {
    if (state === undefined) return refuse('deleted', 'This placement is unavailable')
    const { id, before, after } = update
    const current = state.images.get(id)
    if (current === undefined) return refuse('deleted', 'That placement is unavailable')
    if (!sameBounds(before, current.box)) return refuse('changed_since', 'The placement changed')
    if (!insidePage(state, { ...current, box: after }))
      return refuse('invalid', 'Fit the picture inside the visible crop')
    return state.supports?.(update) === false ? refuse('invalid', 'Cannot save this placement safely') : undefined
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
  apply: (state, update) => {
    const { id, before, after } = update
    state.placements?.apply(update)
    return undoWith(setImageBounds, { id, before: after, after: before })
  },
  example: {
    id: Schema.decodeUnknownSync(ImageId)('i_A'),
    box: {
      x: Schema.decodeUnknownSync(Amount)(5),
      y: Schema.decodeUnknownSync(Amount)(5),
      width: Schema.decodeUnknownSync(Amount)(36),
      height: Schema.decodeUnknownSync(Amount)(48),
    },
  },
})
