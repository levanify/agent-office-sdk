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
const kind = z.enum(['column', 'stacked_column', 'percent_column', 'bar', 'stacked_bar', 'percent_bar', 'line', 'area', 'stacked_area', 'percent_area', 'pie', 'doughnut'])
const chartSheet = z.strictObject({ chart: kind, ...sheet.shape })
const series = z.strictObject({ name: title, values: z.array(z.number()).min(1).max(150) })
const chartSlide = z.strictObject({ kind: z.enum([...kind.options, 'pareto']), title, labels: z.array(title).min(1).max(150), series: z.array(series).min(1).max(12) })
const deck = z.strictObject({ type: z.literal('deck'), title, slides: z.array(z.union([slide, chartSlide])).min(1).max(20) })
const Plan = z.strictObject({ reply: z.string().min(1).max(4000), files: z.array(z.union([sheet, chartSheet, memo, deck])).max(3) })
export type Plan = z.infer<typeof Plan>
type File = Plan['files'][number]
const Answer = z.object({ status: z.string(), output: z.array(z.object({ type: z.string(), content: z.array(z.object({ type: z.string(), text: z.string().optional() })).optional() })) })
const instructions: readonly string[] = [
  'You are the writing assistant in an Office editor. Answer in the user’s language. Generate actual editable files when asked, using the files array. For questions or clarification return no files.',
  'You can create up to three new files per message. This turn has no file access. If asked to inspect or edit an existing file, tell the user to select the relevant cells, paragraph or slide text and choose Read selection or Edit selection before sending. Never claim to have made that edit.',
  'Keep the reply brief. Do not include links or markdown. Use plain text in the files. Label invented figures as illustrative and never invent citations.',
  'Spreadsheets start at A1 on Sheet1. Put headers first and use equal width rows. Use numbers for quantities and simple Excel formulas starting with = for calculations, with correct row references. Do not use external references or links.',
  'For a spreadsheet chart include chart only when requested. Use a text header row, one column of category labels and one or more numeric series, with no totals. Pie needs one series.',
  'A deck can mix text slides and native chart slides. To chart data use a chart slide with title, kind, labels and named numeric series of the same length as labels. For pie or Pareto give one nonnegative series with a positive total. Pareto needs distinct category labels. Do not repeat chart data in a text slide.',
  'For documents the title is inserted automatically. Use heading paragraphs to separate sections. For decks provide one short title and concise body per slide. Separate points with newlines.',
]

function checkFile(file: File): void {
  if (file.title.trim() === '') throw new ChatFailure('Give each file a title.')
  if (file.type === 'spreadsheet' && 'chart' in file) {
    const [head, ...rows] = file.rows
    if (head === undefined || head.length < 2 || rows.length === 0 || head.some((cell) => typeof cell !== 'string' || cell.trim() === '') ||
      (file.chart === 'pie' && head.length !== 2) || rows.some((row) => row.length !== head.length || row[0] === null || (typeof row[0] === 'string' && row[0].trim() === '') || row.slice(1).some((v) => typeof v !== 'number' && !(typeof v === 'string' && v.startsWith('='))))) {
      throw new ChatFailure('The chart needs a header row, category labels and matching numeric columns.')
    }
  }
  if (file.type !== 'deck') return
  for (const item of file.slides) {
    if ('body' in item) continue
    const { kind, labels, series } = item, names = labels.map((value) => value.trim())
    if (names.includes('') || series.some((line) => line.name.trim() === '' || line.name.trim().startsWith('=') || line.values.length !== labels.length)) throw new ChatFailure('The slide chart needs a named value for each category.')
    if (kind === 'pie' || kind === 'pareto') {
      const values = series[0]?.values ?? []
      if (series.length !== 1 || !values.some((v) => v > 0) || values.some((v) => v < 0) || (kind === 'pareto' && new Set(names).size !== names.length)) throw new ChatFailure('Use one nonnegative series with a positive total and distinct categories.')
    }
  }
}

export function editsFor(file: File): readonly Readonly<Record<string, unknown>>[] {
  if (file.type === 'document') {
    const blocks = file.paragraphs.map(({ heading, text }) => heading ? { paragraph: text, named: 'Heading 2' } : { paragraph: text })
    return [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: file.title, named: 'Heading 1' }, ...blocks] }]
  }
  if (file.type === 'deck') return file.slides.flatMap((item, index): readonly Readonly<Record<string, unknown>>[] => {
    if ('body' in item) return [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: item.title, texts: [item.body] }]
    const { title, kind, labels, series } = item, chart = kind === 'pareto' ? { kind: 'combo', pareto: {} } : { kind }
    return [
      { edit: 'addSlide', layout: 'Blank', where: 'end' },
      { edit: 'addChart', on: `Slide ${index + 1}`, title, ...chart, data: { labels, series }, position: { x: 50, y: 30, width: 860, height: 480 } },
    ]
  })
  const width = Math.max(...file.rows.map((row) => row.length)), last = String.fromCharCode(64 + width)
  const values = file.rows.map((row) => Array.from({ length: width }, (_, index) => row[index] ?? null))
  return [
    { edit: 'setCells', at: 'Sheet1!A1', values },
    { edit: 'setStyle', range: `Sheet1!A1:${last}1`, font: { bold: true, colour: '#FFFFFF' }, fill: '#164E63' },
    { edit: 'setSize', columns: `Sheet1!A:${last}`, size: 'fit' },
    { edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 1 },
    ...('chart' in file ? [{ edit: 'addChart', on: `Sheet1!A${values.length + 3}`, title: file.title, kind: file.chart, data: { range: `Sheet1!A1:${last}${values.length}`, seriesIn: 'columns' } }] : []),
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

export type Responses = (request: object, signal: AbortSignal) => Promise<Response>
export async function generate(respond: Responses, asked: Asked, signal: AbortSignal): Promise<Plan> {
  return planFrom(await respond(requestFor(asked), signal))
}
export function openAI(key: string): Responses {
  return (request, signal) => fetch(endpoint, {
    method: 'POST', signal: AbortSignal.any([signal, AbortSignal.timeout(120_000)]), redirect: 'error',
    headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' },
    body: JSON.stringify(request),
  })
}

export async function planFrom(response: Response): Promise<Plan> {
  const plan = await outputOf(response, Plan)
  for (const file of plan.files) checkFile(file)
  return plan
}
export async function outputOf<T>(response: Response, schema: z.ZodType<T>): Promise<T> {
  if (!response.ok) throw new ChatFailure(`OpenAI returned HTTP ${response.status}. ${response.status === 429 ? 'Check the API usage limit or try again later.' : response.status === 401 ? 'Check the server API key and project region.' : 'Please try again.'}`)
  const answer = Answer.parse(await response.json())
  const output = answer.output.find((item) => item.type === 'message')?.content?.find((part) => part.type === 'output_text')?.text
  if (answer.status !== 'completed' || output === undefined) throw new ChatFailure('OpenAI could not finish this response. Try a smaller request.')
  return schema.parse(JSON.parse(output))
}
