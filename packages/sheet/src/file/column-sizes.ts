import { Schema } from 'effect'
import { childrenOf, element, flagAt, numberAt, type Element } from '@office/ooxml'
import { columnKey, mostColumns } from '../model/ids.ts'
import { LineSize } from '../model/sheet-parts.ts'
import type { View } from './places.ts'
import { fileWidth, shownWidth } from '../model/column-width.ts'
import { given, type SheetSource } from './sheet-source.ts'
const readLineSize = Schema.decodeUnknownSync(LineSize)

export function readColumnSizes(source: SheetSource): void {
  for (const col of source.all('cols').flatMap((c) => childrenOf(c, 'col'))) {
    const from = numberAt(col, 'min') ?? 1,
      to = Math.min(mostColumns, numberAt(col, 'max') ?? from),
      width = numberAt(col, 'width'),
      style = numberAt(col, 'style')
    const size = readLineSize({
      ...given('size', width === undefined ? undefined : shownWidth(width)),
      hidden: flagAt(col, 'hidden') ?? false,
      level: numberAt(col, 'outlineLevel') ?? 0,
      folded: flagAt(col, 'collapsed') ?? false,
      ...given('style', style === 0 ? undefined : style),
    })
    for (let c = from; c <= to; c++) source.sheet.putColumnSize(columnKey(c), size)
  }
}
export const sameSize = (a: LineSize | undefined, b: LineSize | undefined): boolean =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    a.size === b.size &&
    a.measured === b.measured &&
    a.hidden === b.hidden &&
    a.filtered === b.filtered &&
    a.manuallyHidden === b.manuallyHidden &&
    a.closedLevels === b.closedLevels &&
    a.level === b.level &&
    a.folded === b.folded &&
    a.style === b.style)
export interface SizeRun {
  readonly from: number
  readonly to: number
  readonly size: LineSize
}
export function columnRuns({ sheet }: View): readonly SizeRun[] {
  const placed = [...sheet.columnSizes]
      .flatMap(([key, size]): readonly (readonly [number, LineSize])[] => {
        const at = sheet.columns.positionOf(key)
        return at === undefined ? [] : [[at, size]]
      })
      .sort((a, b) => a[0] - b[0]),
    runs: SizeRun[] = []
  for (const [at, size] of placed) {
    const last = runs.at(-1)
    if (last !== undefined && last.to === at - 1 && sameSize(last.size, size))
      runs[runs.length - 1] = { ...last, to: at }
    else runs.push({ from: at, to: at, size })
  }
  return runs
}
export function writeColumnSizes(view: View): readonly Element[] {
  const standard = view.sheet.parts.standardWidth
  const cols = columnRuns(view).map(({ from, to, size }) =>
    element('col', {
      min: from,
      max: to,
      width: fileWidth(size.size ?? standard),
      style: size.style,
      hidden: size.hidden ? true : undefined,
      customWidth: size.size === undefined ? undefined : true,
      outlineLevel: size.level === 0 ? undefined : size.level,
      collapsed: size.folded ? true : undefined,
    }),
  )
  return cols.length === 0 ? [] : [element('cols', {}, cols)]
}
