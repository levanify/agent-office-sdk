import { tableCell, tableGrid } from './table-grid.ts'
import { model3d } from './model-view.ts'
import { z } from 'zod'
import { shapePath } from './shape-path.ts'
import { shapePaint } from './shape-paint.ts'
import { giving, word } from './action.ts'
import { connectorFields } from './connector-fields.ts'
import { picturePlacement } from './picture-placement.ts'

const anchors = z.array(z.string().min(1))
export const shapeInspection = {
  ...connectorFields,
  description: z.string().optional().describe('Alternative text'),
  shapePaint,
  shapePath,
  model3d,
  tableCell,
  tableGrid,
  diagram: giving({
    layout: word(['down', 'right']),
    nodes: z
      .array(
        giving({
          id: z.number().int().positive().max(1000000),
          parent: z.number().int().positive().max(1000000).nullable(),
          text: z.string().min(1).max(500),
        }),
      )
      .min(1)
      .max(128),
  }).optional(),
  shapePlacement: giving({
    frame: picturePlacement.unwrap().shape.frame.describe('Slide points before the net rotation in degrees and flips'),
    groups: anchors.describe('Containing group addresses, outermost first'),
    depth: z.number().int().nonnegative().describe('Layer among siblings, zero at the back'),
    members: anchors.optional().describe('Direct members of this group, back to front'),
  }).optional(),
}
