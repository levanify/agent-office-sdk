import { Amount, KeptXml, UserText, record, type Context, type Place, type Refusal } from '@office/core'
import { Schema } from 'effect'
import type { HasMargin, WritesMargin } from '../model/margin.ts'
import type { ChartFiles } from './chart-files.ts'
import type { Value } from './chart-spec.ts'
import type { House } from './defaults.ts'

export const ChartSeat = record({
  at: UserText,
  within: UserText,
  name: UserText,
  x: Amount,
  y: Amount,
  width: Amount,
  height: Amount,
  kept: Schema.optional(KeptXml),
})
export type ChartSeat = typeof ChartSeat.Type
export interface WantedSeat<On> {
  readonly on: On
  readonly name?: string | undefined
  readonly x?: number | undefined
  readonly y?: number | undefined
  readonly width?: number | undefined
  readonly height?: number | undefined
}

export interface CellBlock {
  readonly values: readonly (readonly Value[])[]
  readonly formats: readonly (readonly (string | undefined)[])[]
  readonly rowKeys: readonly number[] | undefined
  readonly columnKeys: readonly number[] | undefined
  readonly old: number
  readonly missing: number
  readonly waits?: ((row: number, column: number) => boolean) | undefined
  readonly from: (top: number, left: number, bottom: number, right: number) => string | undefined
}
export const wholeChart = (charts: Pick<ChartReader, 'files' | 'whole'>, at: string): ChartFiles | undefined =>
  (charts.whole ?? charts.files)(at)
export interface ChartReader<On = never> {
  readonly find: (address: string) => UserText | Refusal<'invalid'>
  readonly files: (at: string) => ChartFiles | undefined
  readonly held: (at: string) => ChartFiles | undefined
  readonly whole?: (at: string) => ChartFiles | undefined
  readonly house: (at: string) => House
  readonly fresh: (files: ChartFiles) => ChartFiles
  readonly cells: (address: string, context: Context) => CellBlock | Refusal<'invalid'> | undefined
  readonly seat: (wanted: WantedSeat<On>, context: Context) => ChartSeat | Refusal<'invalid'>
  readonly seatOf: (at: string) => ChartSeat | undefined
  readonly copied?: (seat: ChartSeat, from: string) => ChartSeat
  readonly isRoom: (seat: ChartSeat) => boolean
  readonly gapOf?: (seat: ChartSeat) => Place | undefined
}
export interface ChartWriter<On = never> extends ChartReader<On> {
  readonly put: (at: string, files: ChartFiles, around?: KeptXml) => KeptXml | undefined
  readonly add: (seat: ChartSeat, files: ChartFiles) => KeptXml | undefined
  readonly take: (at: string, was: KeptXml | undefined) => void
}
export interface HasCharts<On = never> extends HasMargin {
  readonly charts: ChartReader<On>
  readonly kind: 'deck' | 'sheet' | 'doc'
}
export interface WritesCharts<On = never> extends WritesMargin {
  readonly charts: ChartWriter<On>
  readonly kind: 'deck' | 'sheet' | 'doc'
}
