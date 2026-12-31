import { Schema } from 'effect'
import { Amount } from '@office/core'
import { shownOfPixels, shownWidth } from '../model/column-width.ts'
import type { Sheet } from '../model/workbook.ts'
import { mostTwips, mostUnits, readLine, readSummary, type BinaryLines } from './binary-lines.ts'
import { foldOutlines } from './outline-visibility.ts'
import { joinXls, long, record, words } from './xls-binary.ts'
import { badXls } from './xls-container.ts'
import type { Biff } from './xls-records.ts'

export const legacyLimits = { format: 'XLS', usualTwips: 255, lastRow: 65536, lastColumn: 256 } as const
const usualCharacters = 8
const digit = 7
const block = 32
export class LegacyLines {
  readonly #sheet: Sheet
  readonly #note: (text: string) => void
  readonly #rows: Biff[] = []
  readonly #columns: Biff[] = []
  #units: number | undefined
  #characters: number | undefined
  #axes = 0
  #hasHeight = false
  readonly #styleAt: (index: number) => number
  constructor(sheet: Sheet, note: (text: string) => void, styleAt: (index: number) => number) {
    this.#sheet = sheet
    this.#note = note
    this.#styleAt = styleAt
  }
  take(type: number, body: Biff): void {
    if (type === 0x208) this.#rows.push(body)
    else if (type === 0x7d) this.#columns.push(body)
    else if (type === 0x55) this.#characters = body.word(0)
    else if (type === 0x99) this.#units = body.word(0)
    else if (type === 0x81) readSummary(this.#sheet, body.word(0))
    else if (type === 0x225) {
      if ((body.word(0) & 2) !== 0) this.#note('Rows that are hidden by default are shown.')
      this.#hasHeight = true
      const twips = body.word(2)
      if (twips > mostTwips) badXls('Invalid default row height.')
      this.#sheet.putPart('standardHeight', Schema.decodeUnknownSync(Amount)(twips / 20))
    }
  }
  finish(): void {
    if (!this.#hasHeight)
      this.#sheet.putPart('standardHeight', Schema.decodeUnknownSync(Amount)(legacyLimits.usualTwips / 20))
    const sheet = this.#sheet,
      { standardWidth } = sheet.parts,
      width = this.#standardWidth()
    if (width !== undefined && Math.abs(width - standardWidth) >= 0.005)
      sheet.putPart('standardWidth', Schema.decodeUnknownSync(Amount)(width))
    for (const body of this.#columns) this.#column(body)
    for (const body of this.#rows) this.#row(body)
    foldOutlines(sheet)
  }
  #standardWidth(): number | undefined {
    if (this.#units !== undefined) return shownWidth(this.#units / 256)
    if (this.#characters === undefined) return undefined
    if (this.#characters > 255) badXls('Invalid default column width.')
    return shownOfPixels(Math.ceil((this.#characters * digit + 5) / 8) * 8, digit)
  }
  #column(body: Biff): void {
    const first = body.word(0),
      last = body.word(2),
      flags = body.word(8),
      isHidden = (flags & 1) !== 0
    if (isHidden && (first > last || last > legacyLimits.lastColumn)) badXls('Invalid column range.')
    const end = Math.min(last, legacyLimits.lastColumn - 1)
    this.#axes += Math.max(0, end - first + 1)
    if (this.#axes > mostUnits + 1) badXls('Too many column definitions.')
    const width = shownWidth(body.word(4) / 256),
      isOwn = (flags & 2) !== 0 || Math.abs(width - this.#sheet.parts.standardWidth) >= 0.005,
      line = readLine({
        size: isOwn && !(isHidden && width === 0) ? width : undefined,
        isMeasured: false,
        level: (flags >> 8) & 7,
        isHidden,
        isFolded: (flags & 0x1000) !== 0,
        style: this.#styleAt(body.word(6)),
      })
    if (line === undefined) return
    for (let i = first; i <= end; i++)
      this.#sheet.putColumnSize(this.#sheet.columns.keyAt(i + 1) ?? badXls('Invalid column.'), line)
  }
  #row(body: Biff): void {
    const flags = body.word(12),
      said = body.word(6),
      isHidden = (flags & 32) !== 0,
      isChosen = (flags & 64) !== 0,
      twips = said & 0x7fff,
      height = Math.min(twips, mostTwips) / 20,
      isOwn = isChosen || (said < 0x8000 && height !== this.#sheet.parts.standardHeight)
    if (twips > mostTwips) this.#note('Row heights over 409.5 points were set to 409.5 points.')
    const line = readLine({
      size: isOwn && !(isHidden && height === 0) ? height : undefined,
      isMeasured: !isChosen,
      level: flags & 7,
      isHidden,
      isFolded: (flags & 16) !== 0,
      style: (flags & 128) === 0 ? 0 : this.#styleAt(body.word(14) & 0xfff),
    })
    if (line !== undefined)
      this.#sheet.putRowSize(this.#sheet.rows.keyAt(body.word(0) + 1) ?? badXls('Invalid row.'), line)
  }
}
export function sizeRecords(lines: BinaryLines, standardWidth: number): Uint8Array {
  const { deepest, columns, isTaller, isWider, summary } = lines
  const gutter = (levels: number) => (levels === 0 ? 0 : levels + 1)
  return joinXls([
    record(0x80, long(0), words(gutter(deepest.rows), gutter(deepest.columns))),
    record(0x225, words(Number(isTaller), lines.twips)),
    record(0x81, words(0x401 | summary)),
    record(0x55, words(isWider ? Math.min(255, Math.round(standardWidth)) : usualCharacters)),
    ...columns.map(({ from, to, units, isChosen, level, isFolded }) =>
      record(0x7d, words(from - 1, to - 1, units, 15, (isChosen ? 2 : 0) | (level << 8) | (isFolded ? 0x1000 : 0), 0)),
    ),
  ])
}
export const widthRecord = ({ isWider, units }: BinaryLines): Uint8Array =>
  isWider ? record(0x99, words(units)) : new Uint8Array()
export interface WrittenCell {
  readonly row: number
  readonly column: number
  readonly bytes: Uint8Array
}
export function rowBlocks(lines: BinaryLines, cells: readonly WrittenCell[]): readonly Uint8Array[] {
  const spans = new Map<number, { readonly first: number; readonly last: number }>()
  for (const { row, column } of cells) spans.set(row, { first: spans.get(row)?.first ?? column - 1, last: column })
  const out: Uint8Array[] = []
  let at = 0,
    rows: Uint8Array[] = [],
    end = 0
  const close = () => {
    for (const row of rows) out.push(row)
    rows = []
    for (let cell = cells[at]; cell !== undefined && cell.row <= end; cell = cells[++at]) out.push(cell.bytes)
  }
  for (const row of [...new Set([...spans.keys(), ...lines.rows.keys()])].sort((a, b) => a - b)) {
    if (row > end) {
      close()
      end = Math.ceil(row / block) * block
    }
    const own = lines.rows.get(row),
      { first, last } = spans.get(row) ?? { first: 0, last: 0 },
      flags = (own?.level ?? 0) | (own?.isFolded === true ? 16 : 0) | (own?.isChosen === true ? 64 : 0) | 0x100
    rows.push(record(0x208, words(row - 1, first, last, own?.twips ?? lines.twips, 0, 0, flags, 15)))
  }
  close()
  return out
}
