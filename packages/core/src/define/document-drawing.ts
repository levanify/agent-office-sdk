import { oneBy } from './one-by.ts'
import { Schema } from 'effect'
import { taking } from './action.ts'
import { giving, word } from './action.ts'
const id = Schema.Int.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(2147483647))
export const drawingText = Schema.String.check(
  Schema.isMaxLength(2048),
  Schema.makeFilter((value) => Array.from(value).every((c) => c.charCodeAt(0) >= 32), {
    message: 'Use a single line of text',
  }),
).annotate({ pattern: '^[^\\u0000-\\u001f]*$' })
const colour = Schema.String.check(Schema.isPattern(/^[0-9A-Fa-f]{6}$/))
const distance = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1584))
const size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(12), Schema.isLessThanOrEqualTo(1584))
const shapes = ['textBox', 'rect', 'roundRect', 'ellipse'] as const,
  sides = ['left', 'top', 'right', 'bottom'] as const
const node = taking({
  id,
  kind: Schema.Literals(shapes),
  box: taking({ x: distance, y: distance, width: size, height: size }).annotate({
    description: 'Position and size in points from the canvas top left',
  }),
  text: drawingText,
  fill: Schema.NullOr(colour).annotate({ description: 'Six hexadecimal RGB digits, or null for no fill' }),
  stroke: Schema.NullOr(colour).annotate({ description: 'Six hexadecimal RGB digits, or null for no outline' }),
})
const port = taking({ node: id, side: Schema.Literals(sides) })
const connection = taking({ id, from: port, to: port, colour, arrow: Schema.Boolean })
export const documentCanvas = taking({
  nodes: Schema.Array(node).check(Schema.isMinLength(1), Schema.isMaxLength(64)),
  connectors: Schema.Array(connection).check(Schema.isMaxLength(128)),
})

export type DocumentCanvas = typeof documentCanvas.Type
const paragraph = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(400))
const shownPort = giving({ node: id, side: word(sides) })
const shownCanvas = giving({
  nodes: Schema.Array(giving({ ...node.fields, kind: word(shapes), box: giving(node.fields.box.fields) })).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(64),
  ),
  connectors: Schema.Array(giving({ ...connection.fields, from: shownPort, to: shownPort })).check(
    Schema.isMaxLength(128),
  ),
})
export const documentDrawing = oneBy('kind', [
  giving({ kind: Schema.Literal('canvas'), paragraph, canvas: shownCanvas }),
  giving({ kind: Schema.Literal('textBox'), paragraph, text: drawingText }),
])
