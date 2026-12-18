import { KeptXml, isRefusal, lastingText, record, type LastingTextSchema } from '@office/core'
import { attribute, child, element, readXml, writeXml, type Element } from '@office/ooxml'
import type { z } from 'zod'
import { base64, fromBase64 } from './base64.ts'
import { makeChart, type Chart } from './chart.ts'
import type { ChartSpec } from './chart-spec.ts'
import { changedWorkbook, freeSheetName, newWorkbook, regionOf, roomFor, type Region } from './embedded-workbook.ts'
import { overlayFor } from './growth-arrow.ts'
import { readChart, type OpenedChart } from './read-chart.ts'
import { layoutOf, type TableSource } from './table-layout.ts'
import { writeChart } from './write-chart.ts'

export interface ChartFiles { readonly xml: Element; readonly workbook?: Uint8Array | undefined; readonly overlay?: Element | undefined }
export const workbookId = 'workbook'
export const overlayId = 'overlay'
export const Packed: LastingTextSchema<'PackedWorkbook'> = lastingText('PackedWorkbook', 70_000_000)
export const StoredChart = record({ xml: KeptXml, workbook: Packed.optional(), overlay: KeptXml.optional() })
export type StoredChart = z.infer<typeof StoredChart>
const text = (e: Element): KeptXml => KeptXml.parse(writeXml(e, false))
export const storedChart = (files: ChartFiles): StoredChart => ({
  xml: text(files.xml), ...(files.workbook === undefined ? {} : { workbook: Packed.parse(base64(files.workbook)) }), ...(files.overlay === undefined ? {} : { overlay: text(files.overlay) }),
})
export const chartFiles = (stored: StoredChart): ChartFiles => ({ xml: readXml(stored.xml), workbook: stored.workbook === undefined ? undefined : fromBase64(stored.workbook), overlay: stored.overlay === undefined ? undefined : readXml(stored.overlay) })

export const openChart = (files: ChartFiles): OpenedChart => readChart(files.xml)

const pointer = (spec: ChartSpec, name: string, id: string): string | undefined => attribute(spec.keptOutside.find((e) => e.name === name), id)
const withPointer = (spec: ChartSpec, name: string, next: Element | undefined): ChartSpec => ({ ...spec, keptOutside: [...spec.keptOutside.filter((e) => e.name !== name), ...(next === undefined ? [] : [next])] })
export const isEmbedded = (spec: ChartSpec): boolean => spec.source.kind === 'table' || pointer(spec, 'c:externalData', 'r:id') !== undefined
const checked = (spec: ChartSpec): Chart => {
  const chart = makeChart(spec)
  if (isRefusal(chart)) throw new Error(chart.message)
  return chart
}
const sameTable = (a: ChartSpec, b: ChartSpec, at: TableSource, before: TableSource): boolean => JSON.stringify([at, layoutOf(a, at).columns]) === JSON.stringify([before, layoutOf(b, before).columns])

export function saveChart(chart: Chart, before?: { readonly files: ChartFiles; readonly chart: Chart | undefined }): ChartFiles {
  const bytes = before?.files.workbook, old = before?.chart?.spec, { source } = chart.spec
  let next = chart, workbook = bytes
  if (source.kind === 'table') {
    const was = old?.source.kind === 'table' ? old.source : undefined, linked = withPointer(chart.spec, 'c:externalData', element('c:externalData', { 'r:id': workbookId }, [element('c:autoUpdate', { val: 0 })]))
    const region: Region | undefined = old === undefined || was === undefined || was.sheet !== source.sheet || was.row !== source.row || was.column !== source.column ? undefined : regionOf(layoutOf(old, was).columns), { columns } = layoutOf(chart.spec, source)
    if (bytes === undefined) { workbook = newWorkbook(columns, source); next = checked(linked) } else if (old !== undefined && was !== undefined && sameTable(chart.spec, old, source, was)) next = checked(linked)
    else {
      const stays = region !== undefined && roomFor(bytes, source, regionOf(columns), region), at: TableSource = stays ? source : { kind: 'table', sheet: freeSheetName(bytes, 'Chart data'), row: 1, column: 1 }
      next = checked({ ...linked, source: at })
      workbook = changedWorkbook(bytes, columns, at, stays ? region : undefined)
    }
  }
  const overlay = overlayFor(next, before?.files.overlay, Number(next.spec.words === undefined ? 10 : attribute(child(child(child(next.spec.words, 'a:p'), 'a:pPr'), 'a:defRPr'), 'sz') ?? 1_000) / 100)
  const drawn = overlay === undefined ? (before?.files.overlay === undefined ? next : checked(withPointer(next.spec, 'c:userShapes', undefined))) : checked(withPointer(next.spec, 'c:userShapes', element('c:userShapes', { 'r:id': overlayId })))
  return { xml: writeChart(drawn), workbook, overlay }
}
