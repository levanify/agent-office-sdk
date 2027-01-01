import { taking, Amount, record } from '@office/core'
import { Schema } from 'effect'
import { ImageId, insidePage, type ImageReader, type Picture } from './placed-image.ts'

const input = record({
  object: ImageId,
  angle: Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-360), Schema.isLessThanOrEqualTo(360)),
  origin: Schema.Literal('center'),
})
export const Rotation = input
export const RotationCommand = taking({ ...input.fields, edit: Schema.Literal('imageRotation') })
export const ImageRotation = record({ ...input.fields, revision: Schema.Natural })
export type ImageRotation = typeof ImageRotation.Encoded
const degrees = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThan(360)).pipe(
  Schema.decodeTo(Amount),
)
export const ImageTurn = record({ id: ImageId, before: degrees, after: degrees })
export type ImageTurn = typeof ImageTurn.Type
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
