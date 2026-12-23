import { Amount, record } from '@office/core'
import { z } from 'zod'
import { ImageId, insidePage, type ImageReader, type Picture } from './placed-image.ts'

const input = z.strictObject({ object: ImageId, angle: z.number().min(-360).max(360), origin: z.literal('center') })
export const Rotation = input.readonly()
export const RotationCommand = input.extend({ edit: z.literal('imageRotation') })
export const ImageRotation = input.extend({ revision: z.int().nonnegative() }).readonly()
export type ImageRotation = z.input<typeof ImageRotation>
const degrees = z.pipe(z.number().nonnegative().lt(360), Amount)
export const ImageTurn = record({ id: ImageId, before: degrees, after: degrees })
export type ImageTurn = z.infer<typeof ImageTurn>
export interface RotationState {
  readonly rotations?: {
    readonly current: (id: ImageId) => number | undefined
    readonly fits: (update: ImageTurn) => boolean
    readonly turn: (update: ImageTurn) => void
  }
}
export function rotations(
  images: ReadonlyMap<ImageId, Picture>,
  state: ImageReader,
  replace: (item: Picture) => void,
): NonNullable<RotationState['rotations']> {
  return {
    current: (id) => (images.has(id) ? (images.get(id)?.angle ?? 0) : undefined),
    fits: ({ id, after }) => {
      const item = images.get(id)
      return item !== undefined && insidePage(state, { ...item, angle: after })
    },
    turn: ({ id, after }) => {
      const item = images.get(id)
      if (item === undefined) throw Error('Missing checked PDF image')
      replace({ ...item, angle: after })
    },
  }
}
