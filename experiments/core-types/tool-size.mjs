// How long are the instructions an agent gets for the edit tool, if every edit is described in it?
import { Schema, Struct } from 'effect'
const { Array: listOf, Boolean: yesOrNo, Finite: number, Literals: oneOf, Null, String: text, Struct: object } = Schema, says = (schema, description) => schema.annotate({ description })
const cell = says(Schema.Union([text, number, yesOrNo, Null]), 'A value, or a formula that starts with =')
const maybe = (fields) => Struct.map(fields, Schema.optional)
const edits = { setText: object({ at: says(text, 'The text box, cell or paragraph'), text }), insertRows: object({ before: says(text, 'The row to insert above, such as Revenue!14'), values: says(listOf(listOf(cell)), 'Content of the new rows') }),
  setStyle: object({ at: text, ...maybe({ font: object(maybe({ name: text, size: number, bold: yesOrNo, italic: yesOrNo, colour: text })), fill: text, borders: listOf(object({ side: oneOf(['top', 'bottom', 'left', 'right']), line: oneOf(['thin', 'medium', 'thick', 'double']), colour: text })), numberFormat: text, align: oneOf(['left', 'centre', 'right']) }) }),
  addChart: object({ at: text, kind: oneOf(['column', 'bar', 'line', 'pie', 'scatter', 'bridge', 'football field', 'combo', 'stacked with totals', 'line with growth']), series: listOf(object({ name: text, source: text, axis: oneOf(['primary', 'secondary']) })), title: text }) }
const sizes = Object.entries(edits).map(([name, schema]) => [name, JSON.stringify(Schema.toJsonSchemaDocument(schema).schema).length])
const average = sizes.reduce((sum, [, n]) => sum + n, 0) / sizes.length
console.log(sizes.map(([n, s]) => `${n} ${s}`).join(', '), `\naverage ${Math.round(average)} characters. For 116 edits: about ${Math.round(average * 116 / 4 / 1000)},000 tokens at 4 characters each, before any description or example`)
