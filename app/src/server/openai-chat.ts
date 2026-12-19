import { z } from 'zod'
import type { Asked } from './example-agent.ts'

export const model = 'gpt-6.2-sol'
const endpoint = 'https://us.api.openai.com/v1/responses'
const title = z.string().min(1).max(160)
const cell = z.union([z.string().max(500), z.number(), z.boolean(), z.null()])
const sheet = z.strictObject({ type: z.literal('spreadsheet'), title, rows: z.array(z.array(cell).min(1).max(26)).min(1).max(150) })
const paragraph = z.strictObject({ heading: z.boolean(), text: z.string().min(1).max(4000) })
const memo = z.strictObject({ type: z.literal('document'), title, paragraphs: z.array(paragraph).min(1).max(80) })
const slide = z.strictObject({ title, body: z.string().min(1).max(600) })
const deck = z.strictObject({ type: z.literal('deck'), title, slides: z.array(slide).min(1).max(20) })
const Plan = z.strictObject({ reply: z.string().min(1).max(4000), files: z.array(z.union([sheet, memo, deck])).max(3) })
export type Plan = z.infer<typeof Plan>
type File = Plan['files'][number]
const Answer = z.object({ status: z.string(), output: z.array(z.object({ type: z.string(), content: z.array(z.object({ type: z.string(), text: z.string().optional() })).optional() })) })
const instructions: readonly string[] = [
  'You are the writing assistant in an Office editor. Answer in the user’s language. Generate actual editable files when asked, using the files array. For questions or clarification return no files.',
  'You can create up to three new files per message. This turn has no file access. If asked to inspect or edit an existing file, tell the user to select the relevant cells, paragraph or slide text and choose Read selection or Edit selection before sending. Never claim to have made that edit.',
  'Keep the reply brief. Do not include links or markdown. Use plain text in the files. Label invented figures as illustrative and never invent citations.',
  'Spreadsheets start at A1 on Sheet1. Put headers first and use equal width rows. Use numbers for quantities and simple Excel formulas starting with = for calculations, with correct row references. Do not use external references or links.',
  'For documents the title is inserted automatically. Use heading paragraphs to separate sections. For decks provide one short title and concise body per slide. Separate points with newlines.',
]

export function editsFor(file: File): readonly Readonly<Record<string, unknown>>[] {
  if (file.type === 'document') {
    const blocks = file.paragraphs.map(({ heading, text }) => heading ? { paragraph: text, named: 'Heading 2' } : { paragraph: text })
    return [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: file.title, named: 'Heading 1' }, ...blocks] }]
  }
  if (file.type === 'deck') return file.slides.map(({ title, body }) => ({ edit: 'addSlide', layout: 'Title and Content', where: 'end', title, texts: [body] }))
  const width = Math.max(...file.rows.map((row) => row.length)), last = String.fromCharCode(64 + width)
  const values = file.rows.map((row) => Array.from({ length: width }, (_, index) => row[index] ?? null))
  return [
    { edit: 'setCells', at: 'Sheet1!A1', values },
    { edit: 'setStyle', range: `Sheet1!A1:${last}1`, font: { bold: true, colour: '#FFFFFF' }, fill: '#164E63' },
    { edit: 'setSize', columns: `Sheet1!A:${last}`, size: 'fit' },
    { edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 1 },
  ]
}

export class ChatFailure extends Error {}
export function requestFor({ text, history }: Asked) {
  return {
    model, instructions: instructions.join(' '), store: false, reasoning: { effort: 'low' }, max_output_tokens: 6000,
    input: [...history ?? [], { role: 'user', content: text }],
    text: { format: { type: 'json_schema', name: 'office_artifacts', strict: true, schema: z.toJSONSchema(Plan) } },
  }
}

export async function generate(key: string, asked: Asked, signal: AbortSignal): Promise<Plan> {
  return planFrom(await respond(key, requestFor(asked), signal))
}
export async function respond(key: string, request: object, signal: AbortSignal): Promise<Response> {
  return fetch(endpoint, {
    method: 'POST', signal: AbortSignal.any([signal, AbortSignal.timeout(120_000)]), redirect: 'error',
    headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' },
    body: JSON.stringify(request),
  })
}

export async function planFrom(response: Response): Promise<Plan> {
  return outputOf(response, Plan)
}
export async function outputOf<T>(response: Response, schema: z.ZodType<T>): Promise<T> {
  if (!response.ok) throw new ChatFailure(`OpenAI returned HTTP ${response.status}. ${response.status === 429 ? 'Check the API usage limit or try again later.' : response.status === 401 ? 'Check the server API key and project region.' : 'Please try again.'}`)
  const answer = Answer.parse(await response.json())
  const output = answer.output.find((item) => item.type === 'message')?.content?.find((part) => part.type === 'output_text')?.text
  if (answer.status !== 'completed' || output === undefined) throw new ChatFailure('OpenAI could not finish this response. Try a smaller request.')
  return schema.parse(JSON.parse(output))
}
