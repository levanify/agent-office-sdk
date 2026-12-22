import type { LineSize } from '../model/sheet-parts.ts'
import { amount } from './lasting.ts'

export const plainSize = (): LineSize => ({ hidden: false, level: amount(0), folded: false })
export function keptSize({ filtered, manual, ...size }: LineSize): LineSize | undefined {
  if (size.hidden) return filtered === true ? { ...size, filtered, ...(manual === true ? { manual } : {}) } : size
  return size.size === undefined && size.level === 0 && !size.folded && size.style === undefined ? undefined : size
}

export function filterSize(was: LineSize | undefined, filtered: boolean): LineSize | undefined {
  const { manual, ...size } = was ?? plainSize()
  const byHand = manual === true || (size.hidden && size.filtered !== true)
  return keptSize({ ...size, hidden: filtered || byHand, filtered, ...(byHand && filtered ? { manual: true } : {}) })
}
