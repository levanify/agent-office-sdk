import { z } from 'zod'
import { giving, word } from './action.ts'

const colour = z.string().regex(/^#[0-9a-fA-F]{6}$/)
const line = giving({ width: z.number().positive(), colour, kind: z.string() }).optional()
export const documentParagraph = giving({
  style: z.string().optional(),
  align: word(['left', 'centre', 'right', 'justified', 'distributed']),
  indent: z.number(),
  indentRight: z.number().optional(),
  firstLine: z.number().describe('Beyond the indent. Negative when the first line hangs'),
  spaceBefore: z.number(),
  spaceAfter: z.number(),
  lineSpacing: z.union([
    z.number().positive(),
    giving({ points: z.number().positive(), least: z.boolean().optional() }),
  ]),
  tabs: z
    .array(
      giving({
        at: z.number(),
        align: word(['left', 'center', 'right', 'decimal', 'bar']),
        leader: z.string().optional(),
      }),
    )
    .optional(),
  fill: colour.optional(),
  lines: giving({ above: line, below: line, left: line, right: line, between: line }).optional(),
  rightToLeft: z.boolean().optional(),
  widowControl: z.boolean().optional(),
  keepWithNext: z.boolean().optional(),
  keepLinesTogether: z.boolean().optional(),
  startOnNewPage: z.boolean().optional(),
}).describe(
  'What the style and the direct settings give, in points and in the words of setParagraphStyle. A setting left out is the usual one',
)
