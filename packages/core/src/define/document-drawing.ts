import { z } from 'zod'
const id = z.int().min(1).max(2147483647)
export const drawingText = z
  .string()
  .max(2048)
  .refine((value) => Array.from(value).every((c) => c.charCodeAt(0) >= 32), 'Use a single line of text')
  .meta({ pattern: '^[^\\u0000-\\u001f]*$' })
const colour = z.string().regex(/^[0-9A-Fa-f]{6}$/)
const distance = z.number().min(0).max(1584)
const size = z.number().min(12).max(1584)
const node = z.strictObject({
  id,
  kind: z.enum(['textBox', 'rect', 'roundRect', 'ellipse']),
  box: z
    .strictObject({ x: distance, y: distance, width: size, height: size })
    .describe('Position and size in points from the canvas top left'),
  text: drawingText,
  fill: colour.nullable().describe('Six hexadecimal RGB digits, or null for no fill'),
  stroke: colour.nullable().describe('Six hexadecimal RGB digits, or null for no outline'),
})
const port = z.strictObject({ node: id, side: z.enum(['left', 'top', 'right', 'bottom']) })
const connection = z.strictObject({ id, from: port, to: port, colour, arrow: z.boolean() })
export const documentCanvas = z.strictObject({
  nodes: z.array(node).min(1).max(64),
  connectors: z.array(connection).max(128),
})

export type DocumentCanvas = z.infer<typeof documentCanvas>
const paragraph = z.string().min(1).max(400)
export const documentDrawing = z.discriminatedUnion('kind', [
  z.strictObject({ kind: z.literal('canvas'), paragraph, canvas: documentCanvas }),
  z.strictObject({ kind: z.literal('textBox'), paragraph, text: drawingText }),
])
