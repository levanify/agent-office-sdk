import type { LineSize } from '../model/sheet-parts.ts'
import { amount } from './lasting.ts'

export const plainSize = (): LineSize => ({ hidden: false, level: amount(0), folded: false })
export function keptSize({ filtered, ...size }: LineSize): LineSize | undefined {
  if (size.hidden) return filtered === true ? { ...size, filtered } : size
  return size.size === undefined && size.level === 0 && !size.folded && size.style === undefined ? undefined : size
}
