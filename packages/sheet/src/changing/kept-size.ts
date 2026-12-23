import { visibility } from '../model/line-visibility.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import { amount } from './lasting.ts'

export const plainSize = (): LineSize => ({ hidden: false, level: amount(0), folded: false })
export function keptSize({ filtered, measured, ...line }: LineSize): LineSize | undefined {
  const size = measured === true && line.size !== undefined ? { ...line, measured } : line
  if (size.hidden) return filtered === true ? { ...size, filtered } : size
  return size.size === undefined && size.level === 0 && !size.folded && size.style === undefined ? undefined : size
}

export function filterSize(was: LineSize | undefined, filtered: boolean): LineSize | undefined {
  return keptSize(visibility(was ?? plainSize(), { filtered }))
}
