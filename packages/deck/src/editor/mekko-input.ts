import { isRefusal } from '@office/core'
import { mekko, type Mekko } from '@office/draw'

export function pastedMekko(data: string, basis: 'units' | 'totals' | 'column'): Mekko | string {
  const rows = data.trim().split(/\r?\n/).map((line) => line.split(line.includes('\t') ? '\t' : ',').map((field) => field.trim()))
  const [first, ...rest] = rows, start = basis === 'totals' ? 1 : 2, series = first?.slice(start) ?? []
  if (series.length < 1 || series.length > 6 || series.some((s) => s === '' || s.length > 80)) return 'Name one to six series in the first row.'
  if (rest.length < 1 || rest.length > 32) return 'Add one to 32 rows below the headings.'
  const columns = []
  for (const [index, row] of rest.entries()) {
    const [label = ''] = row
    if (row.length !== start + series.length || label.length > 80 || row.includes('')) return 'Check the label and number of values in row ' + (index + 2)
    const values = row.slice(start).map(Number)
    columns.push({ label, values, ...basis !== 'totals' ? { width: Number(row[1]) } : {} })
  }
  const input: Mekko = { columns, mode: basis === 'units' ? 'units' : 'percent', series }, plan = mekko(input)
  return isRefusal(plan) ? plan.message : input
}
