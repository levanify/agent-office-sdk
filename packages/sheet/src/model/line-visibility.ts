import { Amount, trusted } from '@office/core'
import type { LineSize } from './sheet-parts.ts'

const mask: (bits: number) => NonNullable<LineSize['closedLevels']> = trusted(Amount)
export const levelBit = (level: number): number => (level >= 1 && level <= 7 ? 1 << (level - 1) : 0)

interface Visibility {
  readonly manual?: boolean
  readonly filtered?: boolean
  readonly closedLevels?: number
}

export function visibility(size: LineSize, change: Visibility): LineSize {
  const { manuallyHidden, filtered, closedLevels, ...rest } = size
  const manual =
    change.manual ?? (manuallyHidden === true || (size.hidden && filtered !== true && closedLevels === undefined))
  const byFilter = change.filtered ?? filtered === true
  const groups = change.closedLevels ?? closedLevels ?? 0
  return {
    ...rest,
    hidden: manual || byFilter || groups !== 0,
    ...(manual && (byFilter || groups !== 0) ? { manuallyHidden: true } : {}),
    ...(byFilter ? { filtered: true } : {}),
    ...(groups !== 0 ? { closedLevels: mask(groups) } : {}),
  }
}
