import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { imageAsset, ImageChange, ImageId, insidePage, NewImage, sameImage, validAsset, type ImageReader, type ImageWriter } from '../../model/placed-image.ts'

export const insertImage: Edit<ImageReader, ImageWriter, 'insertImage', z.infer<typeof NewImage>, ImageChange> = defineEdit<ImageReader, ImageWriter>()({
  name: 'insertImage', role: 'editor', version: 1, input: NewImage, stored: ImageChange,
  says: 'Insert an uploaded baseline JPEG with a unique placement ID in points from the visible top left',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (state, { id, page, asset, box }, context) => {
    const target = state.targets[page - 1]
    if (target === undefined) return refuse('invalid', 'Choose a page in this PDF')
    const bytes = context.upload(asset)
    if (bytes === undefined) return refuse('deleted', 'That upload is unavailable')
    const source = imageAsset(bytes)
    if (source === undefined) return refuse('unsupported', 'Choose a complete three-component baseline JPEG up to 512 KiB')
    return { image: { id, target, box, asset: source }, before: state.images.has(id), after: true }
  },
  check: (state, { image, before, after }) => {
    const current = state.images.get(image.id)
    if (before !== (current !== undefined) || (current !== undefined && !sameImage(current, image))) return refuse('changed_since', 'The placement ID or data changed')
    if (!after) return undefined
    if (!state.slots.has(image.target) || state.stories.has(image.target)) return refuse('unsupported', 'Choose a blank page or a managed image page')
    if (!insidePage(state, image)) return refuse('invalid', 'Fit the image inside the visible crop')
    if (current === undefined && state.images.size >= 128) return refuse('unsupported', 'This draft has 128 image placements')
    if (!validAsset(image.asset)) return refuse('invalid', 'The JPEG payload and dimensions disagree')
    const assets = new Set([image.asset.data])
    for (const item of state.images.values()) assets.add(item.asset.data)
    let bytes = 0
    for (const data of assets) bytes += data.length / 4 * 3 - (data.endsWith('==') ? 2 : data.endsWith('=') ? 1 : 0)
    if (bytes > 4 * 1024 * 1024) return refuse('unsupported', 'Reduce the total image data')
    return undefined
  },
  touches: (_state, { image }) => [{ writes: placeOf(image.id), what: 'existence' }, { writes: placeOf(image.target), what: 'content' }],
  apply: (state, update) => {
    state.changeImage(update)
    return undoWith(insertImage, { image: update.image, before: update.after, after: update.before })
  },
  example: { page: 1, id: ImageId.parse('i_A'), asset: 'scan', box: { x: Amount.parse(0), y: Amount.parse(0), width: Amount.parse(30), height: Amount.parse(40) } },
})
