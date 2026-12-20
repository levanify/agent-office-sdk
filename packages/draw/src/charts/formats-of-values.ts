import type { Data, NumberLook, RowLabels, Value } from './chart-spec.ts'
import { formatNumber } from '../locale/number-format.ts'

export type Formats = Pick<Data, 'format' | 'formats'>
const general = 'General'

export function formatAt({ format, formats }: Formats, row: number): string | undefined {
  let low = 0, high = (formats?.length ?? 0) - 1
  while (low <= high) {
    const middle = (low + high) >> 1, found = formats?.[middle]
    if (found === undefined) break
    if (found[0] === row) return found[1]
    if (found[0] < row) low = middle + 1; else high = middle - 1
  }
  return format
}
export function formatsOf(values: readonly Value[], codes: readonly (string | undefined)[]): Formats {
  const numbered = codes.flatMap((code, i): readonly (readonly [number, string | undefined])[] => (typeof values[i] === 'number' ? [[i, code]] : [])), known = numbered.filter(([, code]) => code !== undefined)
  if (known.length === 0) return { format: undefined, formats: undefined }
  const format = known.find(([, code]) => code !== general)?.[1] ?? general, others = numbered.flatMap(([i, code]): readonly (readonly [number, string])[] => ((code ?? general) === format ? [] : [[i, code ?? general]]))
  return { format, formats: others.length === 0 ? undefined : others }
}
const withoutWords = (code: string): string => { const bare = code.replace(/"[^"]*"|\\[A-Za-z]/g, '').trim(); return bare === '' ? general : bare }
export function movedFormats(data: Formats, values: readonly Value[], cameFrom: readonly (number | undefined)[], newRows: 'as the others' | 'without words' = 'as the others'): Formats {
  const { format, formats } = data
  if (format === undefined || (formats === undefined && (newRows === 'as the others' || cameFrom.every((row) => row !== undefined)))) return { format, formats }
  const fresh = withoutWords(format), next = cameFrom.flatMap((row, i): readonly (readonly [number, string])[] => { const own = row === undefined ? fresh : formatAt(data, row); return own === undefined || own === format || typeof values[i] !== 'number' ? [] : [[i, own]] })
  return { format, formats: next.length === 0 ? undefined : next }
}

export const shown = (value: Value, format: string, from1904: boolean): string => (typeof value === 'number' ? formatNumber(value, format, { date1904: from1904 }).text.trim() : value ?? '')
export const shownAt = (data: Data, row: number, from1904: boolean): string => shown(data.values[row] ?? null, formatAt(data, row) ?? general, from1904)
export const formatOf = (look: NumberLook | undefined, linked: string | undefined): string => (look === undefined || (look.linked && linked !== undefined) ? linked ?? general : look.code)
export function withHeadings(labels: RowLabels, use: 'identity' | 'display'): RowLabels {
  if (labels.kind !== 'levels') return labels
  const leaves = labels.levels[0] ?? [], repeated = new Set<Value>()
  if (use === 'display') {
    const seen = new Set<Value>()
    for (const leaf of leaves) {
      if (seen.has(leaf)) repeated.add(leaf)
      seen.add(leaf)
    }
    if (repeated.size === 0) return labels
  }
  const levels = labels.levels.map((level, i) => {
    if (i === 0) return level
    let heading: Value = null
    return level.map((value, row) => {
      if (value !== null && value !== '') heading = value
      return use === 'identity' || repeated.has(leaves[row] ?? null) ? heading : value
    })
  })
  return { ...labels, levels }
}
export const labelTextsOf = (labels: RowLabels, row: number, from1904: boolean): string =>
  labels.kind === 'numbers' ? shown(labels.levels[0]?.[row] ?? null, formatAt(labels, row) ?? general, from1904) : labels.levels.toReversed().map((level) => level[row] ?? '').filter((v) => v !== '').join(' ')
