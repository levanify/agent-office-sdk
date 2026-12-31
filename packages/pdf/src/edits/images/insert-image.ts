import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  imageAsset,
  ImageChange,
  ImageId,
  insidePage,
  NewImage,
  sameImage,
  validAsset,
  type PlacementState,
} from '../../model/placed-image.ts'

export const insertImage: Edit<PlacementState, PlacementState, 'insertImage', typeof NewImage.Type, ImageChange> =
  defineEdit<PlacementState, PlacementState>()({
    name: 'insertImage',
    role: 'editor',
    version: 1,
    input: NewImage,
    stored: ImageChange,
    says: 'Insert an uploaded baseline JPEG with a unique placement ID in points from the visible top left',
    refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
    resolve: ({ placements: state }, { id, page, asset, box }, context) => {
      if (state === undefined) {
        context.leaveToServer?.()
        return refuse('invalid', 'Use the original PDF to edit an image')
      }
      const target = state.targets[page - 1]
      if (target === undefined) return refuse('invalid', 'Choose a page in this PDF')
      const bytes = context.upload(asset)
      if (bytes === undefined) return refuse('deleted', 'That upload is unavailable')
      const source = imageAsset(bytes)
      if (source === undefined)
        return refuse('unsupported', 'Choose a complete three-component baseline JPEG up to 512 KiB')
      return { image: { id, target, box, asset: source }, before: state.images.has(id), after: true }
    },
    check: ({ placements: state }, update) => {
      if (state === undefined) return refuse('deleted', 'This placement is unavailable')
      const { image, before, after } = update
      const current = state.images.get(image.id)
      if (before !== (current !== undefined) || (current !== undefined && !sameImage(current, image)))
        return refuse('changed_since', 'The placement ID or data changed')
      if (!after)
        return state.supports?.(update) === false
          ? refuse('unsupported', 'Cannot remove this placement safely')
          : undefined
      if (!state.slots.has(image.target) || state.stories.has(image.target))
        return refuse('unsupported', 'Choose a blank page or a managed image page')
      if (!insidePage(state, image)) return refuse('invalid', 'Fit the image inside the visible crop')
      if (current === undefined && state.images.size >= 128)
        return refuse('unsupported', 'This draft has 128 image placements')
      if (!validAsset(image.asset)) return refuse('invalid', 'The JPEG payload and dimensions disagree')
      const assets = new Set([image.asset.data])
      for (const item of state.images.values()) assets.add(item.asset.data)
      let bytes = 0
      for (const data of assets) bytes += (data.length / 4) * 3 - (data.endsWith('==') ? 2 : data.endsWith('=') ? 1 : 0)
      if (bytes > 4 * 1024 * 1024) return refuse('unsupported', 'Reduce the total image data')
      return state.supports?.(update) === false ? refuse('unsupported', 'Cannot save this placement safely') : undefined
    },
    touches: (_state, { image }) => [
      { writes: placeOf(image.id), what: 'existence' },
      { writes: placeOf(image.target), what: 'content' },
    ],
    apply: (state, update) => {
      state.placements?.apply(update)
      return undoWith(insertImage, { image: update.image, before: update.after, after: update.before })
    },
    example: {
      page: 1,
      id: Schema.decodeUnknownSync(ImageId)('i_A'),
      asset: 'scan',
      box: {
        x: Schema.decodeUnknownSync(Amount)(0),
        y: Schema.decodeUnknownSync(Amount)(0),
        width: Schema.decodeUnknownSync(Amount)(30),
        height: Schema.decodeUnknownSync(Amount)(40),
      },
    },
  })
