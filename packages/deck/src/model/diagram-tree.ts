import { diagramFields } from '@office/draw'
export type { DiagramTree } from '@office/draw'
import { Schema } from 'effect'
import { oneBy, taking } from '@office/core'
import { At } from './targets.ts'
import { PlaceInput, ShapeName } from './place-input.ts'

const { id, parent, text, item, nodes, layout, index } = diagramFields
const target = { diagram: At, id } as const
export const DiagramEdit = oneBy('action', [
  taking({
    action: Schema.Literal('create'),
    slide: At,
    name: Schema.optional(ShapeName),
    position: taking({
      x: PlaceInput.fields.x,
      y: PlaceInput.fields.y,
      width: PlaceInput.fields.width,
      height: PlaceInput.fields.height,
    }),
    layout,
    nodes,
  }),
  taking({ action: Schema.Literal('add'), diagram: At, item, index: Schema.optional(index) }),
  taking({ action: Schema.Literal('move'), ...target, parent, index }),
  taking({ action: Schema.Literal('promote'), ...target }),
  taking({ action: Schema.Literal('demote'), ...target }),
  taking({ action: Schema.Literal('remove'), ...target }),
  taking({ action: Schema.Literal('rename'), ...target, text }),
  taking({ action: Schema.Literal('layout'), diagram: At, layout }),
])
