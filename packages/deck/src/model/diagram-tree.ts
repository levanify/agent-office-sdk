import { diagramFields } from '@office/draw'
export type { DiagramTree } from '@office/draw'
import { z } from 'zod'
import { At } from './targets.ts'
import { PlaceInput, ShapeName } from './place-input.ts'

const { id, parent, text, item, nodes, layout, index } = diagramFields
const target = { diagram: At, id } as const
export const DiagramEdit = z.discriminatedUnion('action', [
  z.strictObject({
    action: z.literal('create'),
    slide: At,
    name: ShapeName.optional(),
    position: z.strictObject({
      x: PlaceInput.shape.x,
      y: PlaceInput.shape.y,
      width: PlaceInput.shape.width,
      height: PlaceInput.shape.height,
    }),
    layout,
    nodes,
  }),
  z.strictObject({ action: z.literal('add'), diagram: At, item, index: index.optional() }),
  z.strictObject({ action: z.literal('move'), ...target, parent, index }),
  z.strictObject({ action: z.literal('promote'), ...target }),
  z.strictObject({ action: z.literal('demote'), ...target }),
  z.strictObject({ action: z.literal('remove'), ...target }),
  z.strictObject({ action: z.literal('rename'), ...target, text }),
  z.strictObject({ action: z.literal('layout'), diagram: At, layout }),
])
