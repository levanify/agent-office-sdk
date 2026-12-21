import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { ImageId, ImageMove, insidePage, ResizeImage, sameBounds, type ImageReader, type ImageWriter } from '../../model/placed-image.ts'

export const setImageBounds: Edit<ImageReader, ImageWriter, 'setImageBounds', z.infer<typeof ResizeImage>, ImageMove> = defineEdit<ImageReader, ImageWriter>()({
  name: 'setImageBounds', role: 'editor', version: 1, input: ResizeImage, stored: ImageMove,
  says: 'Move or scale one managed PDF image within the visible page without changing the shared image data',
  refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: (state, { id, box }) => {
    const current = state.images.get(id)
    if (current === undefined) return refuse('deleted', 'That placement is unavailable')
    return { id, before: current.box, after: box }
  },
  check: (state, { id, before, after }) => {
    const current = state.images.get(id)
    if (current === undefined) return refuse('deleted', 'That placement is unavailable')
    if (!sameBounds(before, current.box)) return refuse('changed_since', 'The placement changed')
    if (!insidePage(state, { ...current, box: after })) return refuse('invalid', 'Fit the picture inside the visible crop')
    return undefined
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
  apply: (state, { id, before, after }) => {
    state.moveImage({ id, before, after })
    return undoWith(setImageBounds, { id, before: after, after: before })
  },
  example: { id: ImageId.parse('i_A'), box: { x: Amount.parse(5), y: Amount.parse(5), width: Amount.parse(36), height: Amount.parse(48) } },
})
