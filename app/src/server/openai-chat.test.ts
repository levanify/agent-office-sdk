import { expect, it } from 'vitest'
import { Effect } from 'effect'
import { ChatFailure, editsFor, planFrom as planning, requestFor } from './openai-chat.ts'

const planFrom = (response: Response) => Effect.runPromise(planning(response))

const answer = (files: readonly object[], status = 'completed'): Response =>
  Response.json({
    status,
    output: [
      { type: 'reasoning' },
      { type: 'message', content: [{ type: 'output_text', text: JSON.stringify({ reply: 'Ready', files }) }] },
    ],
  })

it('U05 sends only chat turns to the chosen model and keeps the selection local', () => {
  const request = requestFor({
    text: 'What month?',
    history: [
      { role: 'user', content: 'January 52' },
      { role: 'assistant', content: 'Understood' },
    ],
    selection: { file: 'local-id', place: 'Private!B2', revision: 7 },
  })
  expect(JSON.stringify(request)).not.toMatch(/Private!B2|local-id/)
  expect(request).toMatchObject({
    model: 'gpt-6.2-sol',
    store: false,
    input: [
      { role: 'user', content: 'January 52' },
      { role: 'assistant', content: 'Understood' },
      { role: 'user', content: 'What month?' },
    ],
    text: { format: { type: 'json_schema', strict: true } },
  })
})

it('U03 refuses an incomplete response, invalid file or API error before any edits', async () => {
  await expect(planFrom(answer([], 'incomplete'))).rejects.toBeInstanceOf(ChatFailure)
  await expect(planFrom(answer([{ type: 'document', title: 'Draft', paragraphs: [] }]))).rejects.toThrow()
  await expect(planFrom(new Response('private data', { status: 429 }))).rejects.toBeInstanceOf(ChatFailure)
  await expect(planFrom(answer([]))).resolves.toEqual({ reply: 'Ready', files: [] })
})

it('U01 writes numeric cells and formulas, document headings and separate slides from one answer', async () => {
  const { files } = await planFrom(
    answer([
      {
        type: 'spreadsheet',
        title: 'Costs',
        rows: [['Item', 'Cost'], ['Rent', 52], ['Unknown'], ['Total', '=SUM(B2:B3)']],
      },
      {
        type: 'document',
        title: 'Brief',
        paragraphs: [
          { heading: true, text: 'Plan' },
          { heading: false, text: 'Open in May.' },
        ],
      },
      {
        type: 'deck',
        title: 'Launch',
        slides: [
          { title: 'Costs', body: 'Rent' },
          { title: 'Timing', body: 'May' },
        ],
      },
    ]),
  )
  const [sheet, memo, slides] = files.map(editsFor)
  expect(sheet?.[0]).toEqual({
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['Item', 'Cost'],
      ['Rent', 52],
      ['Unknown', null],
      ['Total', '=SUM(B2:B3)'],
    ],
  })
  expect(memo?.[0]).toMatchObject({
    edit: 'insertBlocks',
    blocks: [
      { paragraph: 'Brief', named: 'Heading 1' },
      { paragraph: 'Plan', named: 'Heading 2' },
      { paragraph: 'Open in May.' },
    ],
  })
  expect(slides).toMatchObject([
    { edit: 'addSlide', title: 'Costs', texts: ['Rent'] },
    { edit: 'addSlide', title: 'Timing', texts: ['May'] },
  ])
})

it('U01 H14 accepts a mixture of text and chart slides and rejects mismatched and negative ranked data', async () => {
  const plot = {
    title: 'Returns',
    kind: 'pareto',
    labels: ['Late', 'Cost'],
    series: [{ name: 'Cases', values: [2, 5] }],
  }
  const deck = { type: 'deck', title: 'Quality', slides: [{ title: 'Report', body: 'Two reasons' }, plot] }
  const { files } = await planFrom(answer([deck]))
  expect(files.flatMap(editsFor)).toMatchObject([
    { edit: 'addSlide' },
    { edit: 'addSlide', layout: 'Blank' },
    { edit: 'addChart', on: 'Slide 2', kind: 'combo', pareto: {}, data: { labels: plot.labels, series: plot.series } },
  ])
  for (const values of [[1], [1, -2], [0, 0]]) {
    await expect(
      planFrom(answer([{ ...deck, slides: [{ ...plot, series: [{ name: 'Cases', values }] }] }])),
    ).rejects.toThrow()
  }
  await expect(planFrom(answer([{ ...deck, slides: [{ ...plot, artifact: 'another-file' }] }]))).rejects.toThrow()
})

it('U01 rejects the whole plan when a later file has a blank title [cap:CHAT-CREATE]', async () => {
  const book = { type: 'spreadsheet', title: 'Forecast', rows: [[42]] }
  const memo = { type: 'document', title: ' \t ', paragraphs: [{ heading: false, text: 'Outlook' }] }
  await expect(planFrom(answer([book, memo]))).rejects.toThrow(ChatFailure)
})

it('U01 rejects missing category text before creating a chart workbook [cap:CHAT-CHART]', async () => {
  const book = { type: 'spreadsheet', title: 'Revenue', chart: 'column' }
  await expect(
    planFrom(
      answer([
        {
          ...book,
          rows: [
            ['Year', 'Sales'],
            ['  ', 8],
          ],
        },
      ]),
    ),
  ).rejects.toThrow(ChatFailure)
  await expect(
    planFrom(
      answer([
        {
          ...book,
          rows: [
            ['Year', 'Sales'],
            [0, 8],
          ],
        },
      ]),
    ),
  ).resolves.toMatchObject({ files: [book] })
})
