import { isRefusal } from '@office/core'
import { bytesOfText, OfficePackage, textOfBytes } from '@office/ooxml'
import { joinedTypes, picturePainter } from '@office/server'
import { beforeAll, describe, expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { scoreOf, type PageScore, type SeenPage } from './page-score.ts'
import { pagesIn, pdfsByLibreOffice } from './read-pages.ts'
import { writtenAgain } from './single-edits.ts'

const day = { now: '2026-12-19T09:00:00', fresh: 'no' } as const,
  types = await joinedTypes(fontFolder)
const start = {
  spreadsheet: [
    {
      edit: 'setCells',
      at: 'Sheet1!A1',
      values: [
        ['Region', 'Sales'],
        ['Norway', 412],
        ['Sweden', 287],
        ['Denmark', -123],
        ['Finland', 331],
      ],
    },
    { edit: 'setCells', at: 'Sheet1!A8', values: [['Costs rose in autumn']] },
    { edit: 'setStyle', range: 'Sheet1!A8', alignment: { wrap: true } },
    { edit: 'setSize', columns: 'Sheet1!A:A', size: 160 },
    { edit: 'setSize', rows: 'Sheet1!8:8', size: 40 },
    { edit: 'addChart', on: 'Sheet1!A12', kind: 'column', title: 'Regions', data: { range: 'A1:B5' } },
  ],
  deck: [
    { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Plan' },
    {
      edit: 'addShape',
      slide: 'Slide 1',
      kind: 'rect',
      position: { x: 100, y: 200, width: 120, height: 90 },
      look: { fill: '#1F4E79', line: 'none' },
    },
  ],
} as const
type Name = keyof typeof start
const its = (name: Name) => {
  const type = types.find((t) => t.name === name)
  if (type === undefined) throw new Error(name)
  return type
}
function changed(bytes: Uint8Array, part: RegExp, from: string | RegExp, to: string): Uint8Array {
  const pack = OfficePackage.open(bytes),
    path = pack.paths.find((p) => part.test(p)) ?? '',
    text = textOfBytes(pack.bytes(path) ?? new Uint8Array()),
    next = text.replace(from, to)
  if (next === text) throw new Error(`Nothing to plant in ${path}`)
  pack.setBytes(path, bytesOfText(next))
  return pack.save()
}
function made(name: Name): Uint8Array {
  const type = its(name),
    file = type.open(type.empty('Pages'))
  let next = 0
  const done = file.request(
    start[name],
    {
      ids: { next: () => `made${++next}n` },
      author: 'u_1',
      authorName: 'Ann',
      now: '2026-12-19T09:00:00.000Z',
      upload: () => undefined,
      linked: () => undefined,
      source: () => undefined,
    },
    day,
  )
  if ('refusal' in done) throw new Error(done.refusal.message)
  return writtenAgain(type, file)
}
function expectIn({ missing, extra }: PageScore, gone: string, came: string): void {
  expect(missing).toContain(gone)
  expect(extra).toContain(came)
}
describe('a page beside the page of an Office program', () => {
  const files = { spreadsheet: made('spreadsheet'), deck: made('deck') }
  let theirs: Readonly<Record<Name, readonly SeenPage[]>> = { spreadsheet: [], deck: [] }
  const score = async (name: Name, planted: Uint8Array): Promise<PageScore> => {
    const read = its(name).readOffice(planted, 'Pages')
    if (isRefusal(read)) throw new Error(read.message)
    const pages = its(name).open(read.snapshot).pages(undefined, 'Pages'),
      [page] = theirs[name]
    if (isRefusal(pages)) throw new Error(pages.message)
    const drawn = await (await picturePainter(fontFolder)).pdf(pages, 'Pages')
    if (isRefusal(drawn)) throw new Error(drawn.message)
    const [ours] = pagesIn(drawn.bytes)
    if (ours === undefined || page === undefined) throw new Error('No page')
    return scoreOf(ours, page)
  }
  beforeAll(() => {
    const pdfs = pdfsByLibreOffice([
        { name: 'book.xlsx', bytes: files.spreadsheet },
        { name: 'slides.pptx', bytes: files.deck },
      ]),
      pages = (name: string): readonly SeenPage[] => pagesIn(pdfs.get(name) ?? new Uint8Array())
    theirs = { spreadsheet: pages('book.xlsx'), deck: pages('slides.pptx') }
  }, 120_000)
  const sheet = /^xl\/worksheets\/sheet1\.xml$/,
    words = /^xl\/sharedStrings\.xml$/,
    chart = /^xl\/charts\/chart[^/]*\.xml$/,
    slide = /^ppt\/slides\/[^/]+\.xml$/,
    { spreadsheet, deck } = files
  it('F06 finds no fault in a page that says the same', async () => {
    expect(await score('spreadsheet', spreadsheet)).toMatchObject({
      missing: [],
      extra: [],
      swapped: [],
      broken: [],
      breaks: 1,
    })
    expect(await score('deck', deck)).toMatchObject({
      missing: [],
      extra: [],
      swapped: [],
      broken: [],
      moved: [],
      breaks: 1,
    })
  }, 120_000)
  it('F06 sees a shape that stands three dots to the side', async () => {
    const { moved } = await score(
      'deck',
      changed(deck, slide, '<a:off x="1270000"', `<a:off x="${1_270_000 + 18_288}"`),
    )
    expect(moved.length).toBeGreaterThan(0)
    expect(new Set(moved.map((m) => m.across))).toEqual(new Set([3]))
  }, 120_000)
  it('F06 sees one other digit', async () => {
    expectIn(await score('spreadsheet', changed(spreadsheet, sheet, '<v>287</v>', '<v>286</v>')), '287', '286')
  }, 120_000)
  it('F06 sees that a minus sign is gone', async () => {
    expectIn(await score('spreadsheet', changed(spreadsheet, sheet, '<v>-123</v>', '<v>123</v>')), '-123', '123')
  }, 120_000)
  it('F06 sees two labels of a chart that changed places', async () => {
    const swapped = [
      ['Norway', 'Fin'],
      ['Finland', 'Norway'],
      ['Fin', 'Finland'],
    ].reduce(
      (bytes, [from = '', to = '']) =>
        changed(
          changed(bytes, chart, new RegExp(`<c:v>${from}</c:v>`, 'g'), `<c:v>${to}</c:v>`),
          words,
          `<t>${from}</t>`,
          `<t>${to}</t>`,
        ),
      spreadsheet,
    )
    expect((await score('spreadsheet', swapped)).swapped).toHaveLength(2)
  }, 120_000)
  it('F06 sees a word that went to the next line', async () => {
    expect(
      (await score('spreadsheet', changed(spreadsheet, words, 'rose in autumn', 'rose in\nautumn'))).broken,
    ).toEqual(['in | autumn'])
  }, 120_000)
  it('F06 reports both numeric changes on a rendered XLSX page [cap:GATE-528]', async () => {
    const first = changed(spreadsheet, sheet, '<v>287</v>', '<v>286</v>')
    const report = await score('spreadsheet', changed(first, sheet, '<v>-123</v>', '<v>123</v>'))
    expectIn(report, '287', '286')
    expectIn(report, '-123', '123')
  }, 120_000)
})
