import { paletteOf, type Ink } from './colour.ts'
import { chainOf, lookOf, type Surroundings } from './inherit.ts'
import { fillOf, groupFill, lineOf } from './read-look.ts'
import type { Fill } from './read-fill.ts'
import { editableGradient } from './shape-gradient.ts'
import type { ShapeView } from './shapes.ts'

function paint(fill: Fill, shape: ShapeView) {
  if (fill.kind === 'solid') return { kind: fill.kind, ...fill.ink }
  if (fill.kind === 'gradient')
    return {
      kind: fill.kind,
      shape: fill.shape,
      angle: fill.angle,
      stops: fill.stops,
      editable: editableGradient(lookOf(shape.shown)) !== undefined,
    }
  return { kind: fill.kind }
}
export interface ShapePaint {
  readonly fill: ReturnType<typeof paint>
  readonly line?: Ink & { readonly width: number; readonly dash: string; readonly custom?: readonly number[] }
}
export function shapePaint(around: Surroundings, shape: ShapeView): ShapePaint {
  const chain = chainOf(around, shape.shown),
    palette = paletteOf(around)
  const fill =
    shape.kind === 'line' ? { kind: 'none' as const } : fillOf(chain, around, palette, groupFill(shape.groups, palette))
  const line = lineOf(chain, around, palette)
  return {
    fill: paint(fill, shape),
    ...(line === undefined
      ? {}
      : {
          line: {
            ...line.ink,
            width: line.width,
            dash: line.dash,
            ...(line.ownDash === undefined ? {} : { custom: line.ownDash }),
          },
        }),
  }
}
