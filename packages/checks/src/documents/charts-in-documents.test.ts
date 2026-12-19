import { readFile } from 'node:fs/promises'
import { isRefusal, OpenArtifact, type RawEdit } from '@office/core'
import { chartsRead, doc, documentPages, links, openSnapshot, read, readDocument, saveSnapshot, snapshotFor, writeDocument, type Doc, type DocReader } from '@office/doc'
import { chartSays, loadFonts, openChart, type ChartFiles, type ChartSays, type FontBook, type Instruction } from '@office/draw'
import { bytesOfText, OfficePackage, writeXml } from '@office/ooxml'
import { beforeAll, describe, expect, it } from 'vitest'
import { contextFrom, did, sampleDocument, settling } from './sample-document.ts'

type Open = OpenArtifact<DocReader, Doc>
const fontFolder = new URL('../../../draw/fonts/', import.meta.url)
const flat = (all: readonly Instruction[]): readonly Instruction[] => all.flatMap((i) => ('inside' in i ? [i, ...flat(i.inside)] : [i]))
const data = { labels: ['2023', '2024', '2025'], series: [{ name: 'Cloud', values: [10, 20, 30] }, { name: 'Devices', values: [9, -8, 7] }] }
const adding = (where: unknown, more: object = {}): RawEdit => ({ edit: 'addChart', where, kind: 'column', title: 'Cloud & devices', data, ...more })
const opened = (bytes: Uint8Array): Open => new OpenArtifact<DocReader, Doc>(doc, bytes)
const withChart = (where: unknown = { after: 'Summary' }, more: object = {}): Open => { const file = opened(sampleDocument()); did(file, [adding(where, more)], contextFrom('c')); return file }
function filesOf(reader: DocReader, chart = 'chart 1'): ChartFiles {
  const { charts } = chartsRead(reader), at = charts.find(chart), files = isRefusal(at) ? undefined : charts.files(at)
  if (files === undefined) throw new Error(`There is no ${chart}`)
  return files
}
function says(reader: DocReader, chart = 'chart 1'): ChartSays {
  const found = openChart(filesOf(reader, chart))
  if (found.kind === 'kept') throw new Error(found.why)
  return chartSays(found.chart)
}
const cells = (files: ChartFiles): string => { const pack = OfficePackage.open(files.workbook ?? new Uint8Array()); return pack.paths.filter((p) => /sheet\d+\.xml$|sharedStrings/.test(p)).map((p) => pack.text(p) ?? '').join('') }
const chartParts = (bytes: Uint8Array): readonly string[] => OfficePackage.open(bytes).paths.filter((p) => /charts\/|embeddings\//.test(p))
const outline = (reader: DocReader): string => JSON.stringify(read(reader, { what: 'outline', place: undefined, after: undefined, limit: 500, role: 'editor' }))
const content = (reader: DocReader, place?: string): string => JSON.stringify(read(reader, { what: 'content', place, after: undefined, limit: 500, role: 'editor' }))

describe('charts in documents', () => {
  let fonts: FontBook
  beforeAll(async () => { fonts = await loadFonts((file) => readFile(new URL(file, fontFolder))) })
  const drawn = (reader: DocReader): string => { const pages = documentPages(reader, fonts); return Array.from({ length: pages.count }, (_, i) => flat(pages.page(i)?.instructions ?? []).flatMap((x) => (x.kind === 'glyphs' ? [x.text] : [])).join(' ')).join('\n') }

  it('H01 puts a chart after a paragraph, draws it on the page, and names it in the outline and the content', () => {
    const { reader } = withChart()
    expect(says(reader)).toMatchObject({ kind: 'column', title: 'Cloud & devices', columns: ['Label', 'Cloud', 'Devices'], rows: [['2023', '10', '9'], ['2024', '20', '-8'], ['2025', '30', '7']] })
    for (const word of ['Cloud & devices', '2024', 'Devices']) expect(drawn(reader)).toContain(word)
    expect(outline(reader)).toContain('chart 1')
    expect(content(reader)).toContain('2024 | 20 | -8')
  })
  it('H09 keeps the same chart, workbook and place after saving as Word, as a clean copy and as a snapshot', () => {
    const { reader } = withChart(), word = readDocument(writeDocument(reader).bytes, 'x'), kept = openSnapshot(saveSnapshot(openSnapshot(doc.save(readDocument(writeDocument(reader).bytes, 'x').doc))))
    expect(word.notes).toEqual([])
    for (const again of [word.doc, kept]) {
      expect(writeXml(filesOf(again).xml, false)).toBe(writeXml(filesOf(reader).xml, false))
      expect(filesOf(again).workbook).toEqual(filesOf(reader).workbook)
      expect(content(again, 'Summary')).toContain('2024 | 20 | -8')
    }
    const clean = writeDocument(reader, { copy: 'clean' }).bytes
    expect(chartParts(clean).some((p) => p.includes('embeddings'))).toBe(false)
    expect(says(readDocument(clean, 'x').doc)).toEqual(says(reader))
  })
  it('H09 changes the workbook inside together with the chart, and takes both back with one undo', () => {
    const file = withChart(), before = file.save(), recorded = did(file, [{ edit: 'setChartData', chart: 'chart 1', data: { labels: ['A', 'B'], series: [{ name: 'Cloud', values: [777, 888] }] } }, { edit: 'setSeries', chart: 'chart 1', series: 'Cloud', colour: '#1F4E79' }], contextFrom('d'))
    expect(says(file.reader)).toMatchObject({ columns: ['Label', 'Cloud'], rows: [['A', '777'], ['B', '888']] })
    expect([cells(filesOf(file.reader)).includes('777'), cells(filesOf(file.reader)).includes('Devices')]).toEqual([true, false])
    expect(drawn(file.reader)).not.toContain('Devices')
    file.takeBack(recorded)
    expect(file.save()).toEqual(before)
    expect(drawn(file.reader)).toContain('Devices')
  })
  it('H09 takes back a series exactly when the chart names its extensions once, at its beginning', () => {
    const pack = OfficePackage.open(writeDocument(withChart().reader, { copy: 'full' }).bytes), path = pack.paths.find((at) => /charts\/chart[^/]*\.xml$/.test(at)) ?? '', mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006', c14 = 'http://schemas.microsoft.com/office/drawing/2007/8/2/chart'
    pack.setBytes(path, bytesOfText((pack.text(path) ?? '').replace('<c:chartSpace ', `<c:chartSpace xmlns:mc="${mc}" xmlns:c14="${c14}" `).replace('<c:chart>', '<mc:AlternateContent><mc:Choice Requires="c14"><c14:style val="102"/></mc:Choice><mc:Fallback><c:style val="2"/></mc:Fallback></mc:AlternateContent><c:chart>')))
    const file = opened(saveSnapshot(readDocument(pack.save(), 'Up').doc)), before = file.save(), recorded = did(file, [{ edit: 'removeSeries', chart: 'chart 1', series: 'Devices' }], contextFrom('d'))
    expect(says(file.reader).columns).toEqual(['Label', 'Cloud'])
    file.takeBack(recorded)
    expect(file.save()).toEqual(before)
  })
  it('H01 stands in a cell of a table and before a block, and keeps a size that was asked for', () => {
    const file = withChart({ before: 'table 1' }, { width: 300, height: 120 })
    did(file, [adding({ after: 'table 1 B2 paragraph 1' }, { title: 'In a cell' })], contextFrom('e'))
    const { charts } = chartsRead(file.reader), seats = ['chart 1', 'chart 2'].map((n) => { const at = charts.find(n); return isRefusal(at) ? undefined : charts.seatOf(at) })
    expect(seats[0]).toMatchObject({ width: 300, height: 120 })
    expect(seats[1]?.width ?? 999).toBeLessThan(200)
    expect(content(file.reader)).toContain('In a cell')
    expect(says(readDocument(writeDocument(file.reader).bytes, 'x').doc, 'chart 2').title).toBe('In a cell')
  })
  it('H10 copies a chart, and changing or deleting the copy leaves the first one as it was', () => {
    const file = withChart(), first = says(file.reader)
    did(file, [{ edit: 'copyChart', chart: 'chart 1', where: 'end' }, { edit: 'setChartText', chart: 'chart 2', title: 'Second' }], contextFrom('f'))
    expect([says(file.reader), says(file.reader, 'chart 2').title]).toEqual([first, 'Second'])
    const both = file.save(), at = file.reader.blocks.filter((b) => b.kind === 'paragraph').length, gone = did(file, [{ edit: 'deleteBlocks', blocks: [`paragraph ${at}`] }], contextFrom('g'))
    expect(says(file.reader)).toEqual(first)
    expect(chartParts(writeDocument(file.reader).bytes).filter((p) => !p.includes('_rels'))).toHaveLength(2)
    file.takeBack(gone)
    expect(file.save()).toEqual(both)
  })
  it('H03 keeps the link of a chart in the Word file and in a snapshot, and leaves it out for a viewer', () => {
    const file = opened(sampleDocument()), ours = (reader: DocReader): readonly unknown[] => links(reader).filter((l) => l.shownAt.startsWith('chart')).map((l) => [l.shownAt, l.address, l.mark])
    did(file, [adding('end', { data: { artifact: 'a_1', labels: ['Debt'], series: [{ name: 'Net debt', values: 'Model!C12' }] } })], contextFrom('h'))
    expect(ours(file.reader)).toEqual([['chart 1', 'Model!C12', expect.any(String)]])
    const back = readDocument(writeDocument(file.reader).bytes, 'x').doc
    expect([ours(back), ours(openSnapshot(file.save()))]).toEqual([ours(file.reader), ours(file.reader)])
    expect(says(openSnapshot(snapshotFor(file.reader, 'viewer'))).rows).toEqual([['Debt', '48.2']])
  })
  it('H01 says no to a place that is not there, to data without numbers, and to a picture named as a chart', () => {
    const file = withChart(), ask = (edit: RawEdit): string => { const done = file.request([edit], contextFrom('i'), settling); return 'refusal' in done ? done.refusal.refused : 'done' }, before = file.save()
    expect([ask(adding({ after: 'paragraph 99' })), ask(adding('end', { data: { labels: ['A'], series: [{ name: 'S', values: [null] }] } })), ask({ edit: 'setChartText', chart: 'picture 1', title: 'x' }), ask(adding('end', { x: 3 }))]).toEqual(['invalid', 'no_numbers', 'invalid', 'invalid'])
    expect(file.save()).toEqual(before)
  })
})
