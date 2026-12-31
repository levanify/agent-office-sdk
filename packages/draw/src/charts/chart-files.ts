import {
  KeptXml,
  UserText,
  isRefusal,
  lastingText,
  listOf,
  record,
  refuse,
  type LastingTextSchema,
  type Refusal,
} from '@office/core'
import { attribute, element, readXml, writeXml, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { base64, fromBase64 } from './base64.ts'
import { cellChanges } from './cells-to-change.ts'
import { makeChart, seriesOf, type Chart } from './chart.ts'
import type { ChartSpec, Data, Value } from './chart-spec.ts'
import { cellsReadByKept } from './derived.ts'
import {
  changedInPlace,
  disagreement,
  newWorkbook,
  openWorkbook,
  withOwnSheet,
  type Disagreement,
  type Shown,
} from './embedded-workbook.ts'
import { readChart, type OpenedChart } from './read-chart.ts'
import { layoutOf, type TableSource } from './table-layout.ts'
import { writeChart } from './write-chart.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export interface PartBeside {
  readonly relation: string
  readonly content: string
  readonly bytes: Uint8Array
}
export interface ChartFiles {
  readonly xml: Element
  readonly workbook?: Uint8Array | undefined
  readonly overlay?: Element | undefined
  readonly beside?: readonly PartBeside[] | undefined
}
export const workbookId = 'workbook'
export const overlayId = 'overlay'
export const Packed: LastingTextSchema<'PackedWorkbook'> = lastingText('PackedWorkbook', 70_000_000)
export const StoredChart = record({
  xml: KeptXml,
  workbook: Schema.optional(Packed),
  overlay: Schema.optional(KeptXml),
  beside: Schema.optional(listOf(record({ relation: UserText, content: UserText, bytes: Packed }))),
})
export type StoredChart = typeof StoredChart.Type
const text = (e: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(e, false))
export const storedChart = (files: ChartFiles): StoredChart => ({
  xml: text(files.xml),
  ...(files.workbook === undefined ? {} : { workbook: Schema.decodeUnknownSync(Packed)(base64(files.workbook)) }),
  ...(files.overlay === undefined ? {} : { overlay: text(files.overlay) }),
  ...(files.beside === undefined || files.beside.length === 0
    ? {}
    : {
        beside: files.beside.map((b) => ({
          relation: readUserText(b.relation),
          content: readUserText(b.content),
          bytes: Schema.decodeUnknownSync(Packed)(base64(b.bytes)),
        })),
      }),
})
export const chartFiles = (stored: StoredChart): ChartFiles => ({
  xml: readXml(stored.xml),
  workbook: stored.workbook === undefined ? undefined : fromBase64(stored.workbook),
  overlay: stored.overlay === undefined ? undefined : readXml(stored.overlay),
  beside: stored.beside?.map((b) => ({ ...b, bytes: fromBase64(b.bytes) })),
})

export const openChart = (files: ChartFiles): OpenedChart => readChart(files.xml)
export const openChartOnSheet = (files: ChartFiles): OpenedChart => readChart(files.xml, true)

const pointer = (spec: ChartSpec, name: string, id: string): string | undefined =>
  attribute(
    spec.keptOutside.find((e) => e.name === name),
    id,
  )
const withPointer = (spec: ChartSpec, name: string, next: Element | undefined): ChartSpec => ({
  ...spec,
  keptOutside: [...spec.keptOutside.filter((e) => e.name !== name), ...(next === undefined ? [] : [next])],
})
export const isEmbedded = (spec: ChartSpec): boolean =>
  spec.source.kind === 'table' || pointer(spec, 'c:externalData', 'r:id') !== undefined
const checked = (spec: ChartSpec): Chart => {
  const chart = makeChart(spec)
  if (isRefusal(chart)) throw new Error(chart.message)
  return chart
}
const placed = ({ from, values }: Data): { readonly from: string | undefined; readonly values: readonly Value[] } => ({
  from,
  values,
})
const placesIn = (spec: ChartSpec): readonly Shown[] => {
  const { plot } = spec,
    labels = plot.kind === 'dots' ? undefined : plot.rows.labels,
    all: { readonly from: string | undefined; readonly values: readonly Value[] }[] =
      labels === undefined
        ? []
        : [{ from: labels.from, values: labels.levels.length === 1 ? (labels.levels[0] ?? []) : [] }]
  for (const s of seriesOf(spec))
    all.push(
      { from: s.name?.from, values: [s.name?.text ?? null] },
      { from: s.labels?.cells?.from, values: s.labels?.cells?.texts ?? [] },
      ...('keys' in s
        ? [placed(s.x), placed(s.y), ...(s.size === undefined ? [] : [placed(s.size)])]
        : [placed(s.values)]),
    )
  return all.flatMap(({ from, values }) => (from === undefined ? [] : [{ from, values }]))
}

export type Replacing = 'all_numbers' | 'a_part'
interface Before {
  readonly files: ChartFiles
  readonly chart: Chart | undefined
}
interface Booked {
  readonly spec: ChartSpec
  readonly workbook: Uint8Array | undefined
}
const outsideSays =
    'The numbers of this chart are in a workbook outside this file. Use setChartData to give it numbers of its own',
  plainSource: Readonly<TableSource> = { kind: 'table', sheet: 'Sheet1', row: 1, column: 1 }
const disagrees = ({ cell, held, shown }: Disagreement): Refusal<'would_lose'> =>
  refuse(
    'would_lose',
    `${cell} in the workbook of this chart holds ${String(held ?? 'nothing')}, and the chart shows ${String(shown ?? 'nothing')}. Use setChartData to say what the chart shows now. The workbook then keeps its cells, and the chart gets a sheet of its own`,
  )
function booked(
  spec: ChartSpec,
  source: TableSource,
  before: Before | undefined,
  replacing: Replacing,
): Booked | Refusal<'would_lose'> {
  const bytes = before?.files.workbook,
    old = before?.chart?.spec,
    was = old?.source.kind === 'table' ? old.source : undefined,
    isOutside = bytes === undefined && pointer(spec, 'c:externalData', 'r:id') !== undefined
  const { columns } = layoutOf(spec, source),
    oldColumns = old === undefined || was === undefined ? undefined : layoutOf(old, was).columns,
    stays = was !== undefined && was.sheet === source.sheet && was.row === source.row && was.column === source.column
  const own = (at: TableSource): ChartSpec => ({
    ...withPointer(
      spec,
      'c:externalData',
      element('c:externalData', { 'r:id': workbookId }, [element('c:autoUpdate', { val: 0 })]),
    ),
    source: at,
  })
  const changes = stays ? cellChanges(columns, oldColumns, source) : []
  if (stays && changes.length === 0 && (bytes !== undefined || isOutside)) return { spec, workbook: bytes }
  if (isOutside && replacing === 'a_part') return refuse('would_lose', outsideSays)
  if (bytes === undefined) {
    const at = isOutside ? plainSource : source
    return { spec: own(at), workbook: newWorkbook(columns, at) }
  }
  const book = openWorkbook(bytes)
  if (book === undefined)
    return refuse(
      'would_lose',
      'The workbook of this chart is of a kind that cannot be changed here. Make a new chart with these numbers',
    )
  if (stays) {
    const done = changedInPlace(book, source, changes, cellsReadByKept(spec))
    if (done.kind === 'done') return { spec, workbook: done.workbook }
    if (done.kind === 'disagrees' && replacing === 'a_part') return disagrees(done.at)
  } else if (replacing === 'a_part' && old !== undefined) {
    const found = disagreement(book, placesIn(old))
    if (found !== undefined) return disagrees(found)
  }
  const made = withOwnSheet(book, columns)
  return { spec: own(made.source), workbook: made.workbook }
}
export function changedFiles(
  chart: Chart,
  before: Before | undefined,
  replacing: Replacing,
): ChartFiles | Refusal<'would_lose'> {
  const { source } = chart.spec,
    done =
      source.kind === 'table'
        ? booked(chart.spec, source, before, replacing)
        : { spec: chart.spec, workbook: before?.files.workbook }
  return isRefusal(done)
    ? done
    : {
        ...before?.files,
        xml: writeChart(done.spec === chart.spec ? chart : checked(done.spec)),
        workbook: done.workbook,
      }
}
export function saveChart(chart: Chart, before?: Before): ChartFiles {
  const files = changedFiles(chart, before, 'all_numbers')
  if (isRefusal(files)) throw new Error(files.message)
  return files
}
