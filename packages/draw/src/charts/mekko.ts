import { refuse, type Refusal } from '@office/core'

interface Values { readonly label: string; readonly values: readonly number[]; readonly width?: number | undefined }
export interface Mekko {
  readonly mode: 'units' | 'percent'
  readonly series: readonly string[]
  readonly columns: readonly Values[]
  readonly order?: 'input' | 'width' | 'total' | undefined
  readonly otherAfter?: number | undefined
}
interface Source { readonly label: string; readonly values: readonly number[]; readonly basis: number; readonly total: number }
interface Segment { readonly value: number; readonly top: number; readonly height: number }
interface Stack extends Source { readonly left: number; readonly width: number; readonly segments: readonly Segment[] }
interface Plan { readonly mean: number; readonly columns: readonly Stack[] }

const sum = (values: readonly number[]): number => values.reduce((n, v) => n + v, 0)
export function mekko({ mode, series, columns, order, otherAfter }: Mekko): Plan | Refusal<'invalid'> {
  const percent = mode === 'percent', data: Source[] = []
  if (columns.length === 0 || series.length === 0) return refuse('invalid', 'Provide categories and series')
  if (percent && columns.some((c) => c.width !== undefined) && columns.some((c) => c.width === undefined)) return refuse('invalid', 'Supply a width for every category or use all category totals')
  for (const { label, values, width } of columns) {
    if (values.length !== series.length || values.some((n) => !Number.isFinite(n) || n < 0)) return refuse('invalid', 'Supply one non-negative value per series for ' + label)
    const total = sum(values), basis = width ?? (percent ? total : undefined)
    if (basis === undefined || !Number.isFinite(basis) || basis <= 0 || !Number.isFinite(total)) return refuse('invalid', 'Supply a positive width for ' + label)
    if (percent && total === 0) return refuse('invalid', 'A percentage stack needs a positive total for ' + label)
    data.push({ label, values, basis, total })
  }
  if (order === 'width') data.sort((a, b) => b.basis - a.basis)
  if (order === 'total') data.sort((a, b) => b.total - a.total)
  if (otherAfter !== undefined) {
    if (!Number.isSafeInteger(otherAfter) || otherAfter < 1) return refuse('invalid', 'Keep at least one category before Other')
    const tail = data.splice(otherAfter)
    if (tail.length > 0) {
      const basis = sum(tail.map((c) => c.basis))
      const values = series.map((_, i) => sum(tail.map((c) => (c.values[i] ?? 0) * (c.basis / basis) / (percent ? c.total : 1))))
      data.push({ label: 'Other', basis, total: sum(values), values })
    }
  }
  const all = sum(data.map((c) => c.basis)), peak = Math.max(...data.map((c) => c.total))
  if (!Number.isFinite(all) || !Number.isFinite(peak) || peak <= 0) return refuse('invalid', 'Choose finite widths with at least one positive height')
  let left = 0
  const stacks = data.map((column, index) => {
    const x = left, width = index === data.length - 1 ? 1 - left : column.basis / all
    left += width
    let top = 1
    const segments = column.values.map((value) => {
      const height = value / (percent ? column.total : peak)
      top = Math.max(0, top - height)
      return { value, top, height }
    })
    return { ...column, left: x, width, segments }
  })
  return { columns: stacks, mean: percent ? 1 : sum(stacks.map((c) => c.width * c.total)) }
}
