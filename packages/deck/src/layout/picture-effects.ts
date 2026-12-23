import { rectangle, shadowBehind, type Frame, type Instruction } from '@office/draw'
import type { PictureTreatments } from '../model/picture-effects.ts'

const bands = 24
export function behindPicture(
  effects: PictureTreatments,
  frame: Frame,
  outlines: readonly { readonly path: string; readonly line: number }[],
  pictures: readonly Instruction[],
): readonly Instruction[] {
  const { glow, reflection } = effects
  const behind: Instruction[] = []
  if (glow !== undefined)
    behind.push(
      ...shadowBehind(
        outlines.map((path) => ({ ...path, filled: false })),
        { blur: 2 * glow.radius, angle: 0, distance: 0, colour: glow.colour, opacity: glow.opacity },
      ),
    )
  if (reflection !== undefined && reflection.opacity > 0 && pictures.length > 0) {
    const height = (frame.height * reflection.length) / bands
    for (let i = 0; i < bands; i++) {
      const start = frame.height + reflection.distance + i * height
      behind.push({
        kind: 'clip',
        path: rectangle(0, start, frame.width, height),
        inside: [
          {
            kind: 'group',
            matrix: [1, 0, 0, -1, 0, 2 * frame.height + reflection.distance],
            opacity: reflection.opacity * (1 - (i + 0.5) / bands),
            inside: pictures,
          },
        ],
      })
    }
  }
  return behind
}
