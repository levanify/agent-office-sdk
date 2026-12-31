import { taking, readAs, frozen, isRefusal, refuse, type EditCommand, type Refusal } from '@office/core'
import { setChartData } from '@office/draw'
import { Result, Schema } from 'effect'
import { publicationData } from './publication.ts'
import type { Selection } from './selection.ts'

const role = Schema.String.check(
  Schema.isMinLength(1),
  Schema.isMaxLength(255),
  Schema.makeFilter((name) => name.trim().length > 0 && !name.trimStart().startsWith('=')),
)
const destination = taking({
  chart: Schema.String.check(Schema.isMaxLength(2000), Schema.isPattern(/^Slide [1-9][0-9]*\/[^/\r\n]+$/)),
  revision: Schema.Natural,
  category: role,
  series: Schema.Array(role).check(Schema.isMinLength(1), Schema.isMaxLength(255)),
})
export interface StandalonePlan {
  readonly revision: number
  readonly edits: readonly EditCommand<typeof setChartData>[]
}

export function standalone(selection: Selection, input: unknown): StandalonePlan | Refusal {
  const target = readAs(destination, input)
  if (Result.isFailure(target))
    return refuse('invalid', 'Choose an exact slide chart, local deck revision and named worksheet roles.')
  const { chart, revision, category, series } = target.success
  const columns = [category, ...series].map((heading) =>
    selection.fields.findIndex((field) => field.heading === heading),
  )
  if (columns.includes(-1)) return refuse('invalid', 'Choose unique headings from this selection.')
  const visible = publicationData(selection, columns)
  if (isRefusal(visible)) return visible
  const labels = new Set<string>()
  const amounts = series.map((name) => ({ name, values: new Array<number>() }))
  for (const row of visible.rows) {
    const label = row[0]?.value
    if (typeof label !== 'string' || label.trim() === '' || labels.has(label))
      return refuse('invalid', 'Choose unique, nonempty text categories.')
    labels.add(label)
    for (const [index, entry] of amounts.entries()) {
      const value = row[index + 1]?.value
      if (typeof value !== 'number') return refuse('invalid', 'Choose series containing only numbers.')
      entry.values.push(value)
    }
  }
  const inputData = { chart, data: { labels: [...labels], series: amounts } }
  if (Result.isFailure(readAs(setChartData.input, inputData)))
    return refuse('invalid', 'These values cannot replace chart data.')
  return frozen<StandalonePlan>({ revision, edits: [{ edit: 'setChartData', ...inputData }] })
}
