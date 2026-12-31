import { Effect, Schema } from 'effect'
import { outside, type OutsideFailed } from './outside.ts'
import { taking, jsonSchema } from '@office/core'
import type { Asked } from './example-agent.ts'

export const model = 'gpt-6.2-sol'
const endpoint = 'https://us.api.openai.com/v1/responses'
const title = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(160))
const cell = Schema.Union([Schema.String.check(Schema.isMaxLength(500)), Schema.Finite, Schema.Boolean, Schema.Null])
const sheet = taking({
  type: Schema.Literal('spreadsheet'),
  title,
  rows: Schema.Array(Schema.Array(cell).check(Schema.isMinLength(1), Schema.isMaxLength(26))).check(
    Schema.isMinLength(1),
    Schema.isMaxLength(150),
  ),
})
const paragraph = taking({
  heading: Schema.Boolean,
  text: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4000)),
})
const memo = taking({
  type: Schema.Literal('document'),
  title,
  paragraphs: Schema.Array(paragraph).check(Schema.isMinLength(1), Schema.isMaxLength(80)),
})
const slide = taking({ title, body: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(600)) })
const kind = Schema.Literals([
  'column',
  'stacked_column',
  'percent_column',
  'bar',
  'stacked_bar',
  'percent_bar',
  'line',
  'area',
  'stacked_area',
  'percent_area',
  'pie',
  'doughnut',
])
const chartSheet = taking({ chart: kind, ...sheet.fields })
const series = taking({
  name: title,
  values: Schema.Array(Schema.Finite).check(Schema.isMinLength(1), Schema.isMaxLength(150)),
})
const chartSlide = taking({
  kind: Schema.Literals([...kind.literals, 'pareto']),
  title,
  labels: Schema.Array(title).check(Schema.isMinLength(1), Schema.isMaxLength(150)),
  series: Schema.Array(series).check(Schema.isMinLength(1), Schema.isMaxLength(12)),
})
const deck = taking({
  type: Schema.Literal('deck'),
  title,
  slides: Schema.Array(Schema.Union([slide, chartSlide])).check(Schema.isMinLength(1), Schema.isMaxLength(20)),
})
const Plan = taking({
  reply: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(4000)),
  files: Schema.Array(Schema.Union([sheet, chartSheet, memo, deck])).check(Schema.isMaxLength(3)),
})
export type Plan = typeof Plan.Type
type File = Plan['files'][number]
const Answer = Schema.Struct({
  status: Schema.String,
  output: Schema.Array(
    Schema.Struct({
      type: Schema.String,
      content: Schema.optional(
        Schema.Array(Schema.Struct({ type: Schema.String, text: Schema.optional(Schema.String) })),
      ),
    }),
  ),
})
const instructions: readonly string[] = [
  'You are the writing assistant in an Office editor. Answer in the user’s language. Generate actual editable files when asked, using the files array. For questions or clarification return no files.',
  'You can create up to three new files per message. This turn has no file access. If asked to inspect or edit an existing file, tell the user to select the relevant cells, paragraph or slide text and choose Read selection or Edit selection before sending. Never claim to have made that edit.',
  'Keep the reply brief. Do not include links or markdown. Use plain text in the files. Label invented figures as illustrative and never invent citations.',
  'Spreadsheets start at A1 on Sheet1. Put headers first and use equal width rows. Use numbers for quantities and simple Excel formulas starting with = for calculations, with correct row references. Do not use external references or links.',
  'For a spreadsheet chart include chart only when requested. Use a text header row, one column of category labels and one or more numeric series, with no totals. Pie needs one series.',
  'A deck can mix text slides and native chart slides. To chart data use a chart slide with title, kind, labels and named numeric series of the same length as labels. For pie or Pareto give one nonnegative series with a positive total. Pareto needs distinct category labels. Do not repeat chart data in a text slide.',
  'For documents the title is inserted automatically. Use heading paragraphs to separate sections. For decks provide one short title and concise body per slide. Separate points with newlines.',
]

function checkFile(file: File): ChatFailure | undefined {
  if (file.title.trim() === '') return new ChatFailure({ message: 'Give each file a title.' })
  if (file.type === 'spreadsheet' && 'chart' in file) {
    const [head, ...rows] = file.rows
    if (
      head === undefined ||
      head.length < 2 ||
      rows.length === 0 ||
      head.some((cell) => typeof cell !== 'string' || cell.trim() === '') ||
      (file.chart === 'pie' && head.length !== 2) ||
      rows.some(
        (row) =>
          row.length !== head.length ||
          row[0] === null ||
          (typeof row[0] === 'string' && row[0].trim() === '') ||
          row.slice(1).some((v) => typeof v !== 'number' && !(typeof v === 'string' && v.startsWith('='))),
      )
    ) {
      return new ChatFailure({ message: 'The chart needs a header row, category labels and matching numeric columns.' })
    }
  }
  if (file.type !== 'deck') return undefined
  for (const item of file.slides) {
    if ('body' in item) continue
    const { kind, labels, series } = item,
      names = labels.map((value) => value.trim())
    if (
      names.includes('') ||
      series.some(
        (line) => line.name.trim() === '' || line.name.trim().startsWith('=') || line.values.length !== labels.length,
      )
    )
      return new ChatFailure({ message: 'The slide chart needs a named value for each category.' })
    if (kind === 'pie' || kind === 'pareto') {
      const values = series[0]?.values ?? []
      if (
        series.length !== 1 ||
        !values.some((v) => v > 0) ||
        values.some((v) => v < 0) ||
        (kind === 'pareto' && new Set(names).size !== names.length)
      )
        return new ChatFailure({ message: 'Use one nonnegative series with a positive total and distinct categories.' })
    }
  }
  return undefined
}

export function editsFor(file: File): readonly Readonly<Record<string, unknown>>[] {
  if (file.type === 'document') {
    const blocks = file.paragraphs.map(({ heading, text }) =>
      heading ? { paragraph: text, named: 'Heading 2' } : { paragraph: text },
    )
    return [{ edit: 'insertBlocks', where: 'end', blocks: [{ paragraph: file.title, named: 'Heading 1' }, ...blocks] }]
  }
  if (file.type === 'deck')
    return file.slides.flatMap((item, index): readonly Readonly<Record<string, unknown>>[] => {
      if ('body' in item)
        return [{ edit: 'addSlide', layout: 'Title and Content', where: 'end', title: item.title, texts: [item.body] }]
      const { title, kind, labels, series } = item,
        chart = kind === 'pareto' ? { kind: 'combo', pareto: {} } : { kind }
      return [
        { edit: 'addSlide', layout: 'Blank', where: 'end' },
        {
          edit: 'addChart',
          on: `Slide ${index + 1}`,
          title,
          ...chart,
          data: { labels, series },
          position: { x: 50, y: 30, width: 860, height: 480 },
        },
      ]
    })
  const width = Math.max(...file.rows.map((row) => row.length)),
    last = String.fromCharCode(64 + width)
  const values = file.rows.map((row) => Array.from({ length: width }, (_, index) => row[index] ?? null))
  return [
    { edit: 'setCells', at: 'Sheet1!A1', values },
    { edit: 'setStyle', range: `Sheet1!A1:${last}1`, font: { bold: true, colour: '#FFFFFF' }, fill: '#164E63' },
    { edit: 'setSize', columns: `Sheet1!A:${last}`, size: 'fit' },
    { edit: 'setSheetView', sheet: 'Sheet1', frozenRows: 1 },
    ...('chart' in file
      ? [
          {
            edit: 'addChart',
            on: `Sheet1!A${values.length + 3}`,
            title: file.title,
            kind: file.chart,
            data: { range: `Sheet1!A1:${last}${values.length}`, seriesIn: 'columns' },
          },
        ]
      : []),
  ]
}

export class ChatFailure extends Schema.TaggedError<ChatFailure, { readonly brand: unique symbol }>()('ChatFailure', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
export function requestFor({ text, history }: Asked) {
  return {
    model,
    instructions: instructions.join(' '),
    store: false,
    reasoning: { effort: 'low' },
    max_output_tokens: 6000,
    input: [...(history ?? []), { role: 'user', content: text }],
    text: { format: { type: 'json_schema', name: 'office_artifacts', strict: true, schema: jsonSchema(Plan) } },
  }
}

export type Responses = (request: object, signal: AbortSignal) => Effect.Effect<Response, OutsideFailed>
export const generate = Effect.fn('generate')(function* (respond: Responses, asked: Asked, signal: AbortSignal) {
  return yield* planFrom(yield* respond(requestFor(asked), signal))
})
export function openAI(key: string): Responses {
  return (request, signal) =>
    outside(() =>
      fetch(endpoint, {
        method: 'POST',
        signal: AbortSignal.any([signal, AbortSignal.timeout(120_000)]),
        redirect: 'error',
        headers: { authorization: `Bearer ${key}`, 'content-type': 'application/json' },
        body: JSON.stringify(request),
      }),
    )
}

export const planFrom = Effect.fn('planFrom')(function* (response: Response) {
  const plan = yield* outputOf(response, Plan)
  for (const file of plan.files) {
    const wrong = checkFile(file)
    if (wrong !== undefined) return yield* wrong
  }
  return plan
})
export const outputOf = Effect.fn('outputOf')(function* <T>(response: Response, schema: Schema.Codec<T, unknown>) {
  if (!response.ok)
    return yield* new ChatFailure({
      message: `OpenAI returned HTTP ${response.status}. ${response.status === 429 ? 'Check the API usage limit or try again later.' : response.status === 401 ? 'Check the server API key and project region.' : 'Please try again.'}`,
    })
  const answer = yield* Schema.decodeUnknownEffect(Answer)(yield* outside(() => response.json())).pipe(
    Effect.catchTag('SchemaError', (error) => Effect.die(error)),
  )
  const output = answer.output
    .find((item) => item.type === 'message')
    ?.content?.find((part) => part.type === 'output_text')?.text
  if (answer.status !== 'completed' || output === undefined)
    return yield* new ChatFailure({ message: 'OpenAI could not finish this response. Try a smaller request.' })
  return yield* Schema.decodeUnknownEffect(Schema.fromJsonString(schema))(output).pipe(
    Effect.catchTag('SchemaError', (error) => Effect.die(error)),
  )
})
