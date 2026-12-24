import { isRefusal, type Context } from '@office/core'
import { openPdfSource, pdfCommands, type PdfSource } from '@office/pdf'
import { expect, it } from 'vitest'
import { ordinaryPdf, readingPdfs } from './ordinary-pdf.cases.ts'

const pdfium = await readingPdfs()
const story =
  'The harbour opens at six in the morning and closes when the last boat has come in, so please plan the delivery of fresh fish, ice and bread around those hours and call the office first.'
const terms = 'Pay within thirty days.'
const context = (): Context => ({
  author: 'u1',
  authorName: 'Ann',
  now: '2026-12-24T10:00:00Z',
  baseRevision: 1,
  ids: { next: () => 'x1' },
  linked: () => undefined,
  upload: () => undefined,
})

async function opened(): Promise<PdfSource> {
  const source = openPdfSource(await ordinaryPdf([[story, terms]]), undefined, undefined, pdfium)
  if (isRefusal(source)) throw Error(source.message)
  return source
}
function run(source: PdfSource, name: string, input: Readonly<Record<string, unknown>>) {
  const command = pdfCommands.find((item) => item.name === name)
  if (command === undefined) throw Error(name + ' is missing')
  const ready = command.prepare(source, { revision: 1, page: 1, ...input }, context())
  if (isRefusal(ready)) return ready
  return ready.run(source)
}
const linesOf = (source: PdfSource) => source.content?.read(1)?.lines ?? []
const joined = (rows: readonly { readonly text: string }[]) => rows.map(({ text }) => text).join(' ')
const pictureOf = ({ reader }: PdfSource) => {
  const drawn = reader.render({ page: 1, scale: 1 })
  if (isRefusal(drawn)) throw Error(drawn.message)
  return Array.from(drawn.media.values(), ({ bytes }) => Buffer.from(bytes).toString('base64'))
}

it('L09 rewrites a whole paragraph in its own font and wraps it again to the same or a new width [cap:PD-01] [cap:CMD-PDF-EDIT-PAGE-TEXT]', async () => {
  const source = await opened()
  const before = linesOf(source)
  const [first] = before
  const group = before.filter(({ paragraph }) => paragraph === first?.paragraph)
  expect(group.length).toBeGreaterThan(1)
  expect(joined(group)).toBe(story)
  expect(joined(before.slice(group.length))).toBe(terms)

  const text = story.replace('fresh fish', 'fresh fish, oysters, crab')
  const lines = group.map(({ id }) => id)
  expect(isRefusal(run(source, 'editPageText', { paragraphs: [{ lines, text }] }))).toBe(false)
  const wider = linesOf(source).filter(({ text: words }) => words !== terms)
  expect(joined(wider)).toBe(text)
  expect(new Set(wider.map(({ font }) => font))).toEqual(new Set(group.map(({ font }) => font)))
  expect(wider[0]?.base.y).toBeCloseTo(group[0]?.base.y ?? 0, 1)
  const step = (rows: typeof group) => (rows[1]?.base.y ?? 0) - (rows[0]?.base.y ?? 0)
  expect(step(wider)).toBeCloseTo(step(group), 1)

  const narrow = { lines: wider.map(({ id }) => id), width: 240, align: 'right' }
  expect(isRefusal(run(source, 'editPageText', { paragraphs: [narrow] }))).toBe(false)
  const column = linesOf(source).filter(({ text: words }) => words !== terms)
  expect(joined(column)).toBe(text)
  expect(column.length).toBeGreaterThan(wider.length)
  for (const { box } of column) {
    expect(box.width).toBeLessThan(243)
    expect(Math.abs(box.x + box.width - (group[0]?.box.x ?? 0) - 240)).toBeLessThan(3)
  }
})

it('L09 puts invisible words over a scan so that they can be found but not seen [cap:PD-01] [cap:CMD-PDF-ADD-PAGE-TEXT]', async () => {
  const source = await opened()
  const before = pictureOf(source)
  const words = { x: 60, y: 500, width: 300, text: 'Recognised receipt 4711', invisible: true }
  expect(isRefusal(run(source, 'addPageText', words))).toBe(false)
  expect(pictureOf(source)).toEqual(before)
  const found = source.reader.search({ query: 'receipt 4711' })
  if (isRefusal(found)) throw Error(found.message)
  expect(found.map(({ page }) => page)).toEqual([1])
})

it('L09 refuses a paragraph whose lines are gone [cap:PD-01]', async () => {
  const source = await opened()
  const gone = run(source, 'editPageText', { paragraphs: [{ lines: ['t_9x99'], text: 'Lost' }] })
  expect(isRefusal(gone) && gone.refused).toBe('deleted')
  const none = run(source, 'editPageText', {})
  expect(isRefusal(none) && none.refused).toBe('invalid')
})
