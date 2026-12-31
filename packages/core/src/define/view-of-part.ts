import { z } from 'zod'
import { giving, word } from './action.ts'
import { plain } from './fields.ts'

const text = z.string().optional(),
  yes = z.boolean().optional(),
  frame = giving({ x: z.number(), y: z.number(), width: z.number(), height: z.number() })
const line = giving({ name: z.string(), at: z.number(), size: z.number() })
export const viewOfPart = giving({
  kind: word(['grid', 'page']),
  place: z.string(),
  name: z.string(),
  width: z.number(),
  height: z.number(),
  drawing: z.string().describe('An SVG picture of the part, packed with gzip, as base64'),
  notExact: z.array(z.string()).optional(),
  about: text,
  turns: giving({ number: z.int(), of: z.int(), before: text, after: text }),
  further: giving({ above: text, below: text, left: text, right: text }).optional(),
  grid: giving({
    sheet: z.string(),
    rows: z.array(line).max(2_000),
    columns: z.array(line).max(2_000),
    date1904: z.boolean(),
    cells: z
      .array(
        giving({
          at: z.string(),
          shown: z.string(),
          value: plain.optional(),
          formula: text,
          format: text,
          quoted: yes,
          across: z.int().optional(),
          down: z.int().optional(),
          why: text,
        }),
      )
      .max(10_000),
  }).optional(),
  spots: z
    .array(
      giving({
        id: z.string(),
        place: z.string(),
        kind: z.string(),
        frame,
        text: z.string(),
        wording: giving({
          size: z.number(),
          bold: z.boolean(),
          align: word(['left', 'centre', 'right', 'justify']),
          anchor: word(['middle', 'bottom']).optional(),
        }),
        linked: yes,
        why: text,
      }),
    )
    .max(10_000)
    .optional(),
})
