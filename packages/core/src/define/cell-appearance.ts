import { z } from 'zod'
import { giving, word } from './action.ts'

const source = word(['cell', 'style', 'none'])
const colour = z.string()
const edge = z.array(
  giving({
    source,
    kind: word(['line', 'none']),
    colour: colour.optional(),
    width: z.number().optional(),
    opacity: z.number().optional(),
    dash: z.string().optional(),
  }),
)
export const cellAppearance = giving({
  style: z.string().optional(),
  fill: giving({
    source,
    kind: word(['none', 'solid', 'gradient', 'picture', 'pattern']),
    colour: colour.optional(),
    opacity: z.number().optional(),
  }),
  margins: giving({ left: z.number(), right: z.number(), top: z.number(), bottom: z.number() }),
  anchor: word(['top', 'middle', 'bottom']),
  borders: giving({ left: edge, right: edge, top: edge, bottom: edge }).describe(
    'One visible edge for each adjacent row or column, in reading order',
  ),
  runs: z.array(
    giving({
      text: z.string(),
      font: z.string(),
      size: z.number(),
      colour,
      bold: z.boolean(),
      italic: z.boolean(),
      paragraph: z.number().int().positive(),
    }),
  ),
  warnings: z.array(z.string()).optional(),
})
