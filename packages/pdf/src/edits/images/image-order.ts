import { defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  ImageId,
  OrderPictures,
  OrderUpdate,
  pagePictures,
  sameIds,
  type PlacementState,
} from '../../model/placed-image.ts'

export const imageOrder: Edit<PlacementState, PlacementState, 'imageOrder', typeof OrderPictures.Type, OrderUpdate> =
  defineEdit<PlacementState, PlacementState>()({
    name: 'imageOrder',
    role: 'editor',
    version: 1,
    input: OrderPictures,
    stored: OrderUpdate,
    says: 'Move selected managed images on one PDF page to the front or back while keeping their relative paint order',
    refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
    resolve: ({ placements: state }, { objects, position }, context) => {
      if (state === undefined) {
        context.leaveToServer?.()
        return refuse('invalid', 'Use the original PDF to rearrange pictures')
      }
      const selected = new Set(objects)
      if (objects.length !== selected.size) return refuse('invalid', 'Select each picture once')
      const [first] = objects
      if (first === undefined) return refuse('invalid', 'Select a picture')
      const target = state.images.get(first)?.target
      if (target === undefined || objects.some((id) => !state.images.has(id)))
        return refuse('deleted', 'A selected picture is unavailable')
      if (objects.some((id) => state.images.get(id)?.target !== target))
        return refuse('invalid', 'Select pictures on one page')
      const before = pagePictures(state.images, target)
      const chosen = before.filter((id) => selected.has(id)),
        others = before.filter((id) => !selected.has(id))
      return { target, before, after: position === 'front' ? [...others, ...chosen] : [...chosen, ...others] }
    },
    check: ({ placements: state }, update) => {
      const { target, before, after } = update
      if (state === undefined || !state.targets.includes(target))
        return refuse('deleted', 'The selected page is unavailable')
      if (!sameIds(pagePictures(state.images, target), before)) return refuse('changed_since', 'The pictures changed')
      if (
        new Set(after).size !== before.length ||
        after.length !== before.length ||
        after.some((id) => !before.includes(id))
      )
        return refuse('invalid', 'The order must include every picture on that page once')
      if (state.supports?.(update) === false) return refuse('unsupported', 'Cannot save this order safely')
      return undefined
    },
    touches: (_state, { target, before }) => [
      { writes: placeOf(target), what: 'content' },
      ...before.map((id) => ({ writes: placeOf(id), what: 'content' as const })),
    ],
    apply: (state, update) => {
      state.placements?.apply(update)
      return undoWith(imageOrder, { target: update.target, before: update.after, after: update.before })
    },
    example: { objects: [Schema.decodeUnknownSync(ImageId)('i_A')], position: 'front' },
  })
