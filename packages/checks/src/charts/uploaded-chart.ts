import { isRefusal, OpenArtifact, type ArtifactType, type Context, type RawEdit, type Recorded, type Refusal } from '@office/core'
import { deck, emptyDeck, readDeck, writeDeck, type Deck, type DeckReader } from '@office/deck'
import { chartsRead as chartsInText, doc, emptyDocument, readDocument, writeDocument, type Doc, type DocReader } from '@office/doc'
import { chartSays, openChart, shelfContext, type Chart, type ChartFiles, type ChartSays, type HasCharts } from '@office/draw'
import { OfficePackage } from '@office/ooxml'
import { chartsRead, emptyWorkbook, readWorkbook, sheet, writeWorkbook, type Workbook, type WorkbookReader } from '@office/sheet'

export type Alter = (pack: OfficePackage, chart: string) => void
interface Kind<Reader, Writer extends Reader> {
  readonly type: ArtifactType<string, Reader, Writer>
  readonly empty: () => Writer
  readonly read: (bytes: Uint8Array) => Writer
  readonly write: (reader: Reader) => Uint8Array
  readonly charts: (reader: Reader) => Pick<HasCharts['charts'], 'find' | 'files'>
  readonly names: readonly [string, ...(readonly string[])]
  readonly ready: readonly RawEdit[]
  readonly place: object
}
const ofOneChart: ReadonlySet<string> = new Set(['addSeries', 'copyChart', 'moveSeries', 'removeSeries', 'setAxis', 'setChartData', 'setChartStyle', 'setChartText', 'setFinanceParts', 'setSeries'])
const now = '2026-12-18T10:00:00.000Z'
const inDeck: Kind<DeckReader, Deck> = {
  type: deck, empty: () => emptyDeck('Charts'), read: (bytes) => readDeck(bytes).deck, write: (reader) => writeDeck(reader).bytes, charts: (reader) => reader.charts,
  names: ['Slide 1/Chart 1', 'Slide 1/Chart 2'], ready: [{ edit: 'addSlide', layout: 'Title Only', where: 'end' }], place: { on: 'Slide 1' },
}
const inText: Kind<DocReader, Doc> = {
  type: doc, empty: () => emptyDocument('Charts'), read: (bytes) => readDocument(bytes, 'Charts').doc, write: (reader) => writeDocument(reader).bytes, charts: (reader) => chartsInText(reader).charts, names: ['chart 1', 'chart 2'], ready: [], place: { where: 'end' },
}
export const cells = [['Label', 'A', 'B'], ['a', 10, 2], ['b', 20, 3], ['c', 30, 4]]
const onSheet: Kind<WorkbookReader, Workbook> = {
  type: sheet, empty: () => emptyWorkbook('Charts'), read: (bytes) => readWorkbook(bytes, { title: 'Charts', zone: 'UTC' }).book, write: (reader) => writeWorkbook(reader, { copy: 'full', now }).bytes, charts: (reader) => chartsRead(reader).charts,
  names: ['Sheet1!Chart 1', 'Sheet1!Chart 2'], ready: [{ edit: 'setCells', at: 'Sheet1!A1', values: cells }], place: { on: 'Sheet1!H2' },
}

export interface Done { readonly recorded: Recorded; readonly undo: () => Refusal | undefined }
export interface ChartAtWork {
  readonly name: string
  readonly ask: (edit: string, input?: object) => Done | Refusal
  readonly run: (edit: string, input?: object) => Done
  readonly also: (recorded: Recorded) => Refusal | 'clash' | undefined
  readonly files: (chart?: number) => ChartFiles
  readonly chart: (chart?: number) => Chart
  readonly says: (chart?: number) => ChartSays
  readonly file: () => Uint8Array
  readonly pack: () => OfficePackage
  readonly twin: () => ChartAtWork
  readonly again: () => ChartAtWork
  readonly altered: (alter: Alter) => ChartAtWork
}
function atWork<Reader, Writer extends Reader>(kind: Kind<Reader, Writer>, snapshot: Uint8Array, context: Context): ChartAtWork {
  const open = new OpenArtifact(kind.type, snapshot), done: Recorded[] = []
  const ask = (edit: string, input: object = {}): Done | Refusal => {
    const recorded = open.request([{ edit, ...(ofOneChart.has(edit) ? { chart: kind.names[0] } : {}), ...input }], context, { now, fresh: 'no' })
    if ('refusal' in recorded) return recorded.refusal
    done.push(recorded)
    return { recorded, undo: () => { const back = open.accept(recorded.undo, { now, fresh: 'no' }, {}, 'undo'); return 'refusal' in back ? back.refusal : undefined } }
  }
  const files = (n = 1): ChartFiles => { const charts = kind.charts(open.reader), at = charts.find(kind.names[n - 1] ?? kind.names[0]), found = isRefusal(at) ? undefined : charts.files(at); if (found === undefined) throw new Error(`There is no chart ${n}`); return found }
  const chart = (n = 1): Chart => { const found = openChart(files(n)); if (found.kind === 'kept') throw new Error(found.why); return found.chart }
  const file = (): Uint8Array => kind.write(open.reader), read = (bytes: Uint8Array): ChartAtWork => atWork(kind, kind.type.save(kind.read(bytes)), context)
  return {
    name: kind.names[0], ask, files, chart, file, says: (n) => chartSays(chart(n)), pack: () => OfficePackage.open(file()),
    run: (edit, input) => { const result = ask(edit, input); if ('refused' in result) throw new Error(`${edit} was refused: ${result.message}`); return result },
    also: (recorded) => {
      if (done.some((d) => open.clashes(recorded.touched, d.touched))) return 'clash'
      const result = open.accept(recorded.edits, { now, fresh: 'no' })
      if ('refusal' in result) return result.refusal
      done.push(recorded)
      return undefined
    },
    twin: () => atWork(kind, open.save(), context), again: () => read(file()),
    altered: (alter) => { const pack = OfficePackage.open(file()), path = pack.paths.find((p) => /\/charts\/chart[^/]*\.xml$/.test(p)); if (path === undefined) throw new Error('There is no chart in the file'); alter(pack, path); return read(pack.save()) },
  }
}
export const plainData = { labels: ['a', 'b', 'c'], series: [{ name: 'A', values: [10, 20, 30] }, { name: 'B', values: [2, 3, 4] }] }
function started<Reader, Writer extends Reader>(kind: Kind<Reader, Writer>, chart: object, linked: Context['linked'] | undefined): ChartAtWork {
  const work = atWork(kind, kind.type.save(kind.empty()), shelfContext(linked))
  for (const { edit, ...input } of kind.ready) work.run(edit, input)
  work.run('addChart', { ...kind.place, name: 'Chart 1', kind: 'column', data: kind.names === onSheet.names ? { range: 'Sheet1!A1:C4' } : plainData, ...chart })
  return work
}
export const chartIn = {
  deck: (chart: object = {}, linked?: Context['linked']): ChartAtWork => started(inDeck, chart, linked),
  text: (chart: object = {}, linked?: Context['linked']): ChartAtWork => started(inText, chart, linked),
  sheet: (chart: object = {}, linked?: Context['linked']): ChartAtWork => started(onSheet, chart, linked),
} as const
const standing = <Reader, Writer extends Reader>(kind: Kind<Reader, Writer>, file: Uint8Array, name: string): ChartAtWork => atWork({ ...kind, names: [name] }, kind.type.save(kind.read(file)), shelfContext(undefined))
export const chartInFile = {
  deck: (file: Uint8Array, name: string): ChartAtWork => standing(inDeck, file, name), text: (file: Uint8Array, name: string): ChartAtWork => standing(inText, file, name), sheet: (file: Uint8Array, name: string): ChartAtWork => standing(onSheet, file, name),
} as const
export const inXml = (change: (text: string) => string): Alter => (pack, chart) => { const before = pack.text(chart) ?? '', next = change(before); if (next === before) throw new Error('Nothing in the chart was changed'); pack.setBytes(chart, new TextEncoder().encode(next)) }
export const inWorkbook = (change: (book: OfficePackage) => void): Alter => (pack, chart) => {
  const path = pack.relations(chart).find((r) => r.type.endsWith('/package'))?.target, book = path === undefined ? undefined : pack.bytes(path)
  if (path === undefined || book === undefined) throw new Error('There is no workbook in the chart')
  const inside = OfficePackage.open(book)
  change(inside)
  pack.setBytes(path, inside.save())
}
