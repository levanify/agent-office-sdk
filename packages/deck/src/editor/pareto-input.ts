import { isRefusal } from '@office/core'
import { rankedCategories } from '@office/draw'

export function pastedPareto(text: string, percent: string) {
  const rows = text.trim().split(/\r?\n/).map((line) => line.split(line.includes('\t') ? '\t' : ',').map((cell) => cell.trim()))
  const [heads, ...data] = rows, name = heads?.[1]
  if (name === undefined || data.length === 0 || rows.some((row) => row.length !== 2 || row.some((v) => v === ''))) return 'Paste two columns with headings and at least one category.'
  const threshold = percent.trim() === '' ? undefined : Number(percent) / 100
  if (threshold !== undefined && !(threshold > 0 && threshold <= 1)) return 'Choose a threshold above zero and at most 100 percent.'
  const labels = data.map((row) => row[0] ?? ''), values = data.map((row) => Number(row[1]))
  const pareto = threshold === undefined ? {} : { threshold }
  const checked = rankedCategories({ kind: 'table', labels: { kind: 'text', levels: [labels] }, series: [{ values: { values } }] }, pareto)
  return isRefusal(checked) ? checked.message : { data: { labels, series: [{ name, values }] }, pareto }
}
