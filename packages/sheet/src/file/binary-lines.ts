import { Schema } from 'effect'
import { Amount, refuse, type Refusal } from '@office/core'
import { fileWidth } from '../model/column-width.ts'
import { LineSize } from '../model/sheet-parts.ts'
import { columnRuns } from './column-sizes.ts'
import type { Sheet } from '../model/workbook.ts'
import type { View } from './places.ts'
import { outlineLevels } from './sheet-view.ts'

const below = 0x40
const right = 0x80
export const usualSummary = below | right
export const mostTwips = 8190
export const mostUnits = 65535
const usualUnits = 2340
const usualWidth = 8.43
export interface BinaryRow {
  readonly twips: number
  readonly isChosen: boolean
  readonly level: number
  readonly isFolded: boolean
}
export interface BinaryColumns extends Omit<BinaryRow, 'twips'> {
  readonly from: number
  readonly to: number
  readonly units: number
}
export interface BinaryLines {
  readonly twips: number
  readonly isTaller: boolean
  readonly units: number
  readonly isWider: boolean
  readonly rows: ReadonlyMap<number, BinaryRow>
  readonly columns: readonly BinaryColumns[]
  readonly deepest: { readonly rows: number; readonly columns: number }
  readonly summary: number
  readonly isCut: boolean
}
interface Limits {
  readonly format: 'XLS' | 'XLSB'
  readonly usualTwips: number
  readonly lastRow: number
  readonly lastColumn: number
}
const isWithin = (value: number, most: number) => value >= 0 && value <= most
export function binaryLines(view: View, { format, usualTwips, lastRow, lastColumn }: Limits): BinaryLines | Refusal {
  const { sheet } = view
  const { standardWidth, standardHeight } = sheet.parts,
    { summaryAbove, summaryLeft } = sheet.parts.view
  const isWider = Math.abs(standardWidth - usualWidth) >= 0.005,
    units = isWider ? unitsOf(standardWidth) : usualUnits,
    twips = twipsOf(standardHeight)
  if (!isWithin(twips, mostTwips) || !isWithin(units, mostUnits))
    return refuse('unsupported', `The default worksheet size exceeds ${format} limits`)
  const columns: BinaryColumns[] = [],
    rows = new Map<number, BinaryRow>()
  let isCut = false
  for (const { from, to, size } of columnRuns(view)) {
    if (size.size === undefined && size.level === 0 && !size.folded) continue
    if (to > lastColumn) isCut = true
    if (from > lastColumn) continue
    const own = size.size === undefined ? units : unitsOf(size.size)
    if (!isWithin(own, mostUnits)) return refuse('unsupported', `The column width exceeds ${format} limits`)
    columns.push({
      from,
      to: Math.min(to, lastColumn),
      units: own,
      isChosen: size.size !== undefined,
      level: size.level,
      isFolded: size.folded,
    })
  }
  for (const [key, size] of sheet.rowSizes) {
    const row = sheet.rows.positionOf(key)
    if (row === undefined || (size.size === undefined && size.level === 0 && !size.folded)) continue
    if (row > lastRow) {
      isCut = true
      continue
    }
    const own = size.size === undefined ? twips : twipsOf(size.size)
    if (!isWithin(own, mostTwips)) return refuse('unsupported', `The row height exceeds ${format} limits`)
    const isChosen = size.size !== undefined && size.measured !== true
    rows.set(row, { twips: own, isChosen, level: size.level, isFolded: size.folded })
  }
  return {
    twips,
    isTaller: twips !== usualTwips,
    units,
    isWider,
    rows,
    columns,
    deepest: outlineLevels(view),
    summary: (summaryAbove === true ? 0 : below) | (summaryLeft === true ? 0 : right),
    isCut,
  }
}
const unitsOf = (width: number) => Math.round(fileWidth(width) * 256)
const twipsOf = (height: number) => Math.round(height * 20)
interface ReadLine {
  readonly size: number | undefined
  readonly isMeasured: boolean
  readonly level: number
  readonly isHidden: boolean
  readonly isFolded: boolean
  readonly style?: number
}
export function readLine({ size, isMeasured, level, isHidden, isFolded, style = 0 }: ReadLine): LineSize | undefined {
  if (size === undefined && level === 0 && !isHidden && !isFolded && style === 0) return undefined
  return Schema.decodeUnknownSync(LineSize)({
    ...(size === undefined ? {} : { size, ...(isMeasured ? { measured: true } : {}) }),
    hidden: isHidden,
    level: Schema.decodeUnknownSync(Amount)(level),
    folded: isFolded,
    ...(style === 0 ? {} : { style: Schema.decodeUnknownSync(Amount)(style) }),
  })
}
export function readSummary(sheet: Sheet, flags: number): void {
  if ((flags & usualSummary) === usualSummary) return
  sheet.putPart('view', {
    ...sheet.parts.view,
    ...((flags & below) === 0 ? { summaryAbove: true } : {}),
    ...((flags & right) === 0 ? { summaryLeft: true } : {}),
  })
}
