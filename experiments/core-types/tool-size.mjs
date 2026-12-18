// How long are the instructions an agent gets for the edit tool, if every edit is described in it?
import { pathToFileURL } from 'node:url'
import { join } from 'node:path'
import { modules } from './compiler.mjs'
const { z } = await import(pathToFileURL(join(modules, 'zod/index.js')).href)
const cell = z.union([z.string(), z.number(), z.boolean(), z.null()]).describe('A value, or a formula that starts with =')
const edits = { setText: z.object({ at: z.string().describe('The text box, cell or paragraph'), text: z.string() }), insertRows: z.object({ before: z.string().describe('The row to insert above, such as Revenue!14'), values: z.array(z.array(cell)).describe('Content of the new rows') }),
  setStyle: z.object({ at: z.string(), font: z.object({ name: z.string(), size: z.number(), bold: z.boolean(), italic: z.boolean(), colour: z.string() }).partial(), fill: z.string(), borders: z.array(z.object({ side: z.enum(['top', 'bottom', 'left', 'right']), line: z.enum(['thin', 'medium', 'thick', 'double']), colour: z.string() })), numberFormat: z.string(), align: z.enum(['left', 'centre', 'right']) }).partial({ font: true, fill: true, borders: true, numberFormat: true, align: true }),
  addChart: z.object({ at: z.string(), kind: z.enum(['column', 'bar', 'line', 'pie', 'scatter', 'bridge', 'football field', 'combo', 'stacked with totals', 'line with growth']), series: z.array(z.object({ name: z.string(), source: z.string(), axis: z.enum(['primary', 'secondary']) })), title: z.string() }) }
const sizes = Object.entries(edits).map(([name, schema]) => [name, JSON.stringify(z.toJSONSchema(schema, { io: 'input', unrepresentable: 'any' })).length])
const average = sizes.reduce((sum, [, n]) => sum + n, 0) / sizes.length
console.log(sizes.map(([n, s]) => `${n} ${s}`).join(', '), `\naverage ${Math.round(average)} characters. For 116 edits: about ${Math.round(average * 116 / 4 / 1000)},000 tokens at 4 characters each, before any description or example`)
