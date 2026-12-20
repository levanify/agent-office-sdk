import { frozen, isRefusal, refuse, type EditCommand, type Refusal } from '@office/core'
import { setChartData } from '@office/draw'
import { z } from 'zod'
import { publicationData } from './publication.ts'
import type { Selection } from './selection.ts'

const role = z.string().min(1).max(255).refine((name) => name.trim().length > 0 && !name.trimStart().startsWith('='))
const destination = z.strictObject({
  chart: z.string().max(2000).regex(/^Slide [1-9][0-9]*\/[^/\r\n]+$/),
  revision: z.int().nonnegative(), category: role, series: z.array(role).min(1).max(255),
})
export interface StandalonePlan {
  readonly revision: number
  readonly edits: readonly EditCommand<typeof setChartData>[]
}

export function standalone(selection: Selection, input: unknown): StandalonePlan | Refusal {
  const target = destination.safeParse(input)
  if (!target.success) return refuse('invalid', 'Choose an exact slide chart, local deck revision and named worksheet roles.')
  const { chart, revision, category, series } = target.data
  const columns = [category, ...series].map((heading) => selection.fields.findIndex((field) => field.heading === heading))
  if (columns.includes(-1)) return refuse('invalid', 'Choose unique headings from this selection.')
  const visible = publicationData(selection, columns)
  if (isRefusal(visible)) return visible
  const labels = new Set<string>()
  const amounts = series.map((name) => ({ name, values: new Array<number>() }))
  for (const row of visible.rows) {
    const label = row[0]?.value
    if (typeof label !== 'string' || label.trim() === '' || labels.has(label)) return refuse('invalid', 'Choose unique, nonempty text categories.')
    labels.add(label)
    for (const [index, entry] of amounts.entries()) {
      const value = row[index + 1]?.value
      if (typeof value !== 'number') return refuse('invalid', 'Choose series containing only numbers.')
      entry.values.push(value)
    }
  }
  const inputData = { chart, data: { labels: [...labels], series: amounts } }
  if (!setChartData.input.safeParse(inputData).success) return refuse('invalid', 'These values cannot replace chart data.')
  return frozen<StandalonePlan>({ revision, edits: [{ edit: 'setChartData', ...inputData }] })
}
