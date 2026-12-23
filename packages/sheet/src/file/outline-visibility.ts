import { element, elementsOf, type Element } from '@office/ooxml'
import { levelBit, visibility } from '../model/line-visibility.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import type { Sheet, SheetReader } from '../model/workbook.ts'
import { extensions, extensionIn } from './sheet-source.ts'
import { treesNamed, type Sliced } from './xml-slices.ts'

interface Positions<Key> {
  readonly length: number
  readonly keyAt: (position: number) => Key | undefined
  readonly positionOf: (key: Key) => number | undefined
}
function foldedLevels<Key>(
  axis: Positions<Key>,
  sizes: ReadonlyMap<Key, LineSize>,
  before: boolean,
): ReadonlyMap<Key, number> {
  const levels = new Map<Key, number>(),
    step = before ? 1 : -1
  for (const [key, marker] of sizes) {
    if (!marker.folded || !Number.isInteger(marker.level) || marker.level < 0 || marker.level >= 7) continue
    const at = axis.positionOf(key)
    if (at === undefined) continue
    const bit = levelBit(marker.level + 1)
    for (let index = at + step; index >= 1 && index <= axis.length; index += step) {
      const line = axis.keyAt(index)
      if (line === undefined) break
      const detail = sizes.get(line)
      if (detail === undefined || !detail.hidden || detail.level <= marker.level || detail.level > 7) break
      levels.set(line, (levels.get(line) ?? 0) | bit)
    }
  }
  return levels
}
function restore<Key>(
  axis: Positions<Key>,
  sizes: ReadonlyMap<Key, LineSize>,
  before: boolean,
  put: (key: Key, size: LineSize) => void,
  entries: readonly Element[],
  name: string,
): void {
  const levels = foldedLevels(axis, sizes, before)
  for (const [key, closedLevels] of levels) {
    const size = sizes.get(key)
    if (size !== undefined) put(key, visibility(size, { manual: false, closedLevels }))
  }
  for (const entry of entries) {
    if (entry.name !== name) continue
    const { at, level, mask, manual, filtered } = entry.attributes
    const index = Number(at)
    if (!Number.isInteger(index) || index < 1 || index > axis.length || String(index) !== at) continue
    const key = axis.keyAt(index)
    if (key === undefined) continue
    const size = sizes.get(key)
    if (
      size === undefined ||
      !size.hidden ||
      String(size.level) !== level ||
      size.level < 0 ||
      size.level > 7 ||
      !Number.isInteger(size.level)
    )
      continue
    if ((size.filtered === true ? '1' : '0') !== filtered || (manual !== '1' && manual !== '0')) continue
    const bits = Number(mask)
    if (!Number.isInteger(bits) || bits < 0 || bits >= 1 << size.level || String(bits) !== mask) continue
    if ((bits === 0) !== !levels.has(key) || (bits === 0 && size.filtered !== true)) continue
    put(key, visibility(size, { manual: manual === '1', closedLevels: bits }))
  }
}

export function readOutlines(sheet: Sheet, sliced: Sliced): void {
  const ext = extensionIn(treesNamed(sliced, 'extLst')[0], extensions.outlines)
  const entries =
    ext?.name === 'ao:visibility' &&
    ext.attributes['xmlns:ao'] === extensions.outlines &&
    ext.children.length <= sheet.rowSizes.size + sheet.columnSizes.size
      ? elementsOf(ext)
      : []
  foldOutlines(sheet, entries)
}
export function foldOutlines(sheet: Sheet, entries: readonly Element[] = []): void {
  const { summaryAbove, summaryLeft } = sheet.parts.view
  restore(sheet.rows, sheet.rowSizes, summaryAbove === true, sheet.putRowSize, entries, 'ao:row')
  restore(sheet.columns, sheet.columnSizes, summaryLeft === true, sheet.putColumnSize, entries, 'ao:col')
}
function extra<Key>(
  axis: Positions<Key>,
  sizes: ReadonlyMap<Key, LineSize>,
  before: boolean,
  name: string,
): readonly Element[] {
  const levels = foldedLevels(axis, sizes, before),
    extra: Element[] = []
  for (const [key, size] of sizes) {
    if (!size.hidden || (size.manuallyHidden !== true && (size.closedLevels ?? 0) === (levels.get(key) ?? 0))) continue
    const at = axis.positionOf(key)
    if (at !== undefined)
      extra.push(
        element(name, {
          at,
          level: size.level,
          mask: size.closedLevels ?? 0,
          manual: size.manuallyHidden === true,
          filtered: size.filtered === true,
        }),
      )
  }
  return extra
}
export function outlineVisibility(sheet: SheetReader): Element | undefined {
  const { summaryAbove, summaryLeft } = sheet.parts.view
  const rows = extra(sheet.rows, sheet.rowSizes, summaryAbove === true, 'ao:row')
  const cols = extra(sheet.columns, sheet.columnSizes, summaryLeft === true, 'ao:col')
  return rows.length === 0 && cols.length === 0
    ? undefined
    : element('ao:visibility', { 'xmlns:ao': extensions.outlines }, [...rows, ...cols])
}
