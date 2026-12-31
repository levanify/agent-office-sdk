import { Result } from 'effect'
import { readAs, isRefusal, refuse, type Context, type Prepared, type Refusal, ownData } from '@office/core'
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
const readImageMove = ownData(ImageMove)
const readImageChange = ownData(ImageChange)
const readImageTurn = ownData(ImageTurn)
const readOrderUpdate = ownData(OrderUpdate)
const readCropUpdate = ownData(CropUpdate)

type State = PlacementState & RotationState
export function imageCommands(
  state: State,
  context: Context,
  apply: (ready: Prepared<State>, base: number, unchanged: boolean) => number | Refusal,
): Pick<PdfDraft, 'insertImage' | 'imageRotation' | 'setImageBounds' | 'imageCrop' | 'imageOrder'> {
  return {
    imageCrop: (request) => {
      const parsed = readAs(ImageCrop, request)
      if (Result.isFailure(parsed))
        return refuse('invalid', 'Choose an image ID, crop in whole pixels or null, and a revision')
      const { revision, ...change } = parsed.success
      const ready = imageCrop.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readCropUpdate(ready.recorded)
      return apply(ready, revision, sameClip(before, after))
    },
    imageOrder: (request) => {
      const parsed = readAs(ImageOrder, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose pictures, front or back, and a revision')
      const { revision, ...change } = parsed.success
      const ready = imageOrder.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readOrderUpdate(ready.recorded)
      return apply(ready, revision, sameIds(before, after))
    },
    imageRotation: (request) => {
      const parsed = readAs(ImageRotation, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose an image, angle, center and revision')
      const { revision: base, ...change } = parsed.success
      const ready = imageRotation.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readImageTurn(ready.recorded)
      return apply(ready, base, before === after)
    },
    insertImage: (request) => {
      const parsed = readAs(InsertImage, request)
      if (Result.isFailure(parsed))
        return refuse('invalid', 'Choose a placement ID, page, uploaded image, box and revision')
      const { revision: base, ...change } = parsed.success
      const ready = insertImage.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readImageChange(ready.recorded)
      return apply(ready, base, before === after)
    },
    setImageBounds: (request) => {
      const parsed = readAs(SetImageBounds, request)
      if (Result.isFailure(parsed)) return refuse('invalid', 'Choose an image ID, new box and revision')
      const { revision: base, ...change } = parsed.success
      const ready = setImageBounds.prepare(state, change, context)
      if (isRefusal(ready)) return ready
      const { before, after } = readImageMove(ready.recorded)
      return apply(ready, base, sameBounds(before, after))
    },
  }
}
