import { isRefusal, refuse, type Context, type Prepared, type Refusal } from '@office/core'
import { imageRotation } from '../edits/images/image-rotation.ts'
import { insertImage } from '../edits/images/insert-image.ts'
import { setImageBounds } from '../edits/images/set-image-bounds.ts'
import {
  ImageChange,
  ImageMove,
  InsertImage,
  SetImageBounds,
  sameBounds,
  ImageCrop,
  ImageOrder,
  CropUpdate,
  OrderUpdate,
  sameClip,
  sameIds,
  type PlacementState,
} from '../model/placed-image.ts'
import { ImageRotation, ImageTurn, type RotationState } from '../model/image-turn.ts'
import type { PdfDraft } from './pdf-draft.ts'
import { imageCrop } from '../edits/images/image-crop.ts'
import { imageOrder } from '../edits/images/image-order.ts'

type State = PlacementState & RotationState
export function imageCommands(
  state: State,
  context: Context,
  apply: (ready: Prepared<State>, base: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'insertImage' | 'imageRotation' | 'setImageBounds' | 'imageCrop' | 'imageOrder'> {
  return {
    imageCrop: (request) => {
      const parsed = ImageCrop.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose an image ID, crop in whole pixels or null, and a revision')
      const { revision, ...change } = parsed.data
      const ready = imageCrop.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = CropUpdate.parse(ready.recorded)
      return apply(ready, revision, sameClip(before, after))
    },
    imageOrder: (request) => {
      const parsed = ImageOrder.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose pictures, front or back, and a revision')
      const { revision, ...change } = parsed.data
      const ready = imageOrder.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = OrderUpdate.parse(ready.recorded)
      return apply(ready, revision, sameIds(before, after))
    },
    imageRotation: (request) => {
      const parsed = ImageRotation.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose an image, angle, center and revision')
      const { revision: base, ...change } = parsed.data
      const ready = imageRotation.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageTurn.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
    insertImage: (request) => {
      const parsed = InsertImage.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose a placement ID, page, uploaded image, box and revision')
      const { revision: base, ...change } = parsed.data
      const ready = insertImage.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageChange.parse(ready.recorded)
      return apply(ready, base, before === after)
    },
    setImageBounds: (request) => {
      const parsed = SetImageBounds.safeParse(request)
      if (!parsed.success) return refuse('invalid', 'Choose an image ID, new box and revision')
      const { revision: base, ...change } = parsed.data
      const ready = setImageBounds.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = ImageMove.parse(ready.recorded)
      return apply(ready, base, sameBounds(before, after))
    },
  }
}
