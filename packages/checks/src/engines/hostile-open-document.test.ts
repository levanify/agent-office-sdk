import { cpuUsage } from 'node:process'
import { isRefusal } from '@office/core'
import { doc, readOffice, searchEntries } from '@office/doc'
import { bytesOfText, OfficePackage, packFiles } from '@office/ooxml'
import { fileWorkers, type Workshop } from '@office/server'
import { afterAll, beforeAll, expect, it } from 'vitest'
import { fontFolder } from '../access/office-with-real-files.ts'
import { odsInput } from './ods-input.ts'
import { odtFixture } from './odt-fixture.ts'

const table = (count: number, cell: string, across = 1): string =>
  `<t:table><t:table-column t:number-columns-repeated="${across}"/><t:table-row t:number-rows-repeated="${count}"><t:table-cell t:number-columns-repeated="${across}">${cell}</t:table-cell></t:table-row></t:table>`
const paragraph = (inside: string, count = 1): string => `<x:p>${inside.repeat(count)}</x:p>`
const note = '<x:note x:note-class="footnote"><x:note-body><x:p>a</x:p></x:note-body></x:note>'
const picture = (words: string): string =>
  `<g:frame v:width="1in" v:height="1in"><g:image l:href="Pictures/dot.png"/><v:desc>${words}</v:desc></g:frame>`
const copies = 'ODT: The repeated rows and cells of a table hold too much'
const refused: readonly (readonly [string, () => string, string])[] = [
  ['repeated rows full of tabs', () => table(60_000, paragraph('<x:tab/>', 2_000)), copies],
  ['repeated rows full of bookmarks', () => table(60_000, paragraph('<x:bookmark x:name="a"/>', 2_000)), copies],
  ['repeated rows full of empty spans', () => table(60_000, paragraph('<x:span/>', 20_000)), copies],
  ['repeated rows full of page fields', () => table(60_000, paragraph('<x:page-number/>', 2_000)), copies],
  ['repeated rows full of notes', () => table(3_000, paragraph(note, 1_000)), copies],
  ['repeated cells full of pictures', () => table(1_000, paragraph(picture('a'), 1_000), 60), copies],
  ['repeated rows with a long description', () => table(60_000, paragraph(picture('x'.repeat(2_000_000)))), copies],
  ['repeated rows in repeated rows', () => table(400, table(400, paragraph('<x:tab/>', 400))), copies],
  [
    '400,000 list items that start again',
    () => `<x:list>${'<x:list-item x:start-value="7"/>'.repeat(400_000)}</x:list>`,
    'ODT: Too many lists',
  ],
]
let workers: Workshop & { readonly close: () => Promise<void> }
beforeAll(() => {
  workers = fileWorkers(fontFolder, () => undefined, {
    workers: 1,
    secondsToStart: 300,
    seconds: 40,
    megabytes: 1_536,
  })
})
afterAll(async () => {
  await workers.close()
})
it.each(refused)(
  'F03 P05 refuses an ODT with %s before it makes the copies [cap:DO-70]',
  async (_what, body, message) => {
    const bytes = odtFixture({ body: body() })
    expect(bytes.length).toBeLessThan(120_000)
    expect(
      await workers.run(
        'begin',
        { type: 'document', from: { kind: 'office', name: 'Plan.odt', bytes }, now: '2026-12-23T09:00:00.000Z' },
        ['acme'],
      ),
    ).toMatchObject({ refused: 'invalid', message })
  },
  400_000,
)
const sheets = (count: number, inside: string): string =>
  Array.from({ length: count }, (_, i) => `<table:table table:name="S${i + 1}">${inside}</table:table>`).join('')
const sized = `<style:style style:name="r" style:family="table-row"><style:table-row-properties style:row-height="30pt"/></style:style><style:style style:name="c" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>`
const one = '<table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row>'
const sheetsRefused: readonly (readonly [string, () => string, string])[] = [
  [
    '200 million rows of their own height',
    () => sheets(200, '<table:table-row table:style-name="r" table:number-rows-repeated="1000"/>'.repeat(1_000)),
    'ODS: Too many row heights and column widths',
  ],
  [
    '4 million columns of their own width',
    () =>
      sheets(
        250,
        `${'<table:table-column table:style-name="c" table:number-columns-repeated="900"/>'.repeat(18)}${one}`,
      ),
    'ODS: Too many row heights and column widths',
  ],
  [
    '60,000 merged cells as wide as the sheet',
    () =>
      sheets(
        1,
        '<table:table-row><table:table-cell table:number-columns-spanned="16384"/></table:table-row>'.repeat(60_000),
      ),
    'ODS: The merged cells cover too many columns',
  ],
]
const startsSheet = (tables: string) =>
  workers.run(
    'begin',
    {
      type: 'spreadsheet',
      from: { kind: 'office', name: 'Plan.ods', bytes: odsInput({ tables, automatic: sized }) },
      now: '2026-12-23T09:00:00.000Z',
    },
    ['acme'],
  )
it.each(sheetsRefused)(
  'F03 P05 refuses an ODS with %s before it makes them [cap:SH-79]',
  async (_what, tables, message) => {
    expect(await startsSheet(tables())).toMatchObject({ refused: 'invalid', message })
  },
  400_000,
)
it('F01 opens an ODS with 30 sheets of 65,000 rows of their own height [cap:SH-79]', async () => {
  const rows = '<table:table-row table:style-name="r" table:number-rows-repeated="65000"/>'
  expect(await startsSheet(sheets(30, `${one}${rows}`))).toHaveProperty('snapshot')
}, 400_000)
it('F03 P05 opens an ODS with 16,384 kinds of columns and 800,000 empty cells [cap:SH-79]', async () => {
  const row = `<table:table-row>${'<table:table-cell/>'.repeat(16_000)}</table:table-row>`
  expect(await startsSheet(sheets(1, `${'<table:table-column/>'.repeat(16_384)}${row.repeat(50)}`))).toHaveProperty(
    'snapshot',
  )
}, 400_000)
function withOutline(levels: number, body: string): Uint8Array {
  const files = OfficePackage.entries(odtFixture({ body })),
    styles = new TextDecoder().decode(files.get('styles.xml')),
    outline = `<x:outline-style>${'<x:outline-level-style x:level="9"/>'.repeat(levels)}</x:outline-style>`
  return packFiles(
    [...files].map(([path, bytes]) => ({
      path,
      bytes: path === 'styles.xml' ? bytesOfText(styles.replace('</d:styles>', `${outline}</d:styles>`)) : bytes,
      squeeze: true,
    })),
  )
}
it('F03 P05 reads 10,000 headings beside a list of 60,000 heading levels in under 8 seconds of processor time [cap:DO-70]', () => {
  const file = withOutline(60_000, '<x:h x:outline-level="1">a</x:h>'.repeat(10_000)),
    before = cpuUsage(),
    read = readOffice(file, 'Plan.odt'),
    { user, system } = cpuUsage(before)
  expect(isRefusal(read)).toBe(false)
  expect((user + system) / 1e6).toBeLessThan(8)
}, 400_000)
it('F03 P05 lists the words of 20,000 footnotes for the search in under 8 seconds of processor time [cap:DO-70]', () => {
  const read = readOffice(odtFixture({ body: paragraph(note, 20_000) }), 'Plan.odt')
  if (isRefusal(read)) throw new Error(read.message)
  const reader = doc.open(read.snapshot),
    before = cpuUsage(),
    found = searchEntries(reader).length,
    { user, system } = cpuUsage(before)
  expect(found).toBeGreaterThanOrEqual(20_000)
  expect((user + system) / 1e6).toBeLessThan(8)
}, 400_000)
it('F01 opens an ODT with long repeated rows, empty or plain [cap:DO-70]', () => {
  for (const body of [
    table(5_000, '', 20),
    table(60_000, paragraph('a')),
    table(1_000, paragraph('One <x:tab/>two'), 10),
  ])
    expect(readOffice(odtFixture({ body }), 'Plan.odt')).toHaveProperty('snapshot')
}, 400_000)
