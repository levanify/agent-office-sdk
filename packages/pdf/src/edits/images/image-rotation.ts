import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import { ImageId } from '../../model/placed-image.ts'
import { ImageTurn, Rotation, type RotationState } from '../../model/image-turn.ts'

export const imageRotation: Edit<RotationState, RotationState, 'imageRotation', typeof Rotation.Type, ImageTurn> =
  defineEdit<RotationState, RotationState>()({
    name: 'imageRotation',
    role: 'editor',
    version: 1,
    input: Rotation,
    stored: ImageTurn,
    says: 'Set the clockwise angle of one managed PDF picture around its center without changing shared image data',
    refuses: ['invalid', 'deleted', 'changed_since'],
    resolve: ({ rotations }, { object, angle }, context) => {
      if (rotations === undefined) {
        context.leaveToServer?.()
        return refuse('invalid', 'Rotate the picture on the server with the original page')
      }
      const current = rotations.current(object)
      if (current === undefined) return refuse('deleted', 'That picture is unavailable')
      const after = (Math.round((angle + 360) * 1000000) % 360000000) / 1000000
      return {
        id: object,
        before: Schema.decodeUnknownSync(Amount)(current),
        after: Schema.decodeUnknownSync(Amount)(after),
      }
    },
    check: ({ rotations }, turn) => {
      const current = rotations?.current(turn.id)
      if (current === undefined) return refuse('deleted', 'That picture is unavailable')
      if (current !== turn.before) return refuse('changed_since', 'The picture has rotated')
      if (!rotations?.fits(turn)) return refuse('invalid', 'Choose a rotation that fits inside this editable page')
      return undefined
    },
    touches: (_, turn) => [{ writes: placeOf(turn.id), what: 'content' }],
    apply: ({ rotations }, turn) => {
      rotations?.turn(turn)
      return undoWith(imageRotation, { id: turn.id, before: turn.after, after: turn.before })
    },
    example: { object: Schema.decodeUnknownSync(ImageId)('i_A'), angle: 90, origin: 'center' },
  })
