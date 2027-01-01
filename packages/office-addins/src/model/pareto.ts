import { taking, readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { rankedCategories } from '@office/draw'
import { Result, Schema } from 'effect'
import type { ChartView } from './preview-window.ts'
import { savedJson } from './saved-json.ts'

const heading = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255))
const recipe = taking({
  recipe: Schema.Literal('CP04'),
  category: heading,
  measure: heading,
  threshold: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))),
})

interface RankedPoint {
  readonly key: string
  readonly amount: number
  readonly cumulative: number
  readonly text: string
  readonly format: string | undefined
}
export interface ParetoPlan {
  readonly definition: typeof recipe.Type
  readonly points: readonly RankedPoint[]
}

export function pareto(snapshot: ChartView, input: unknown): ParetoPlan | Refusal {
  if (typeof input === 'string' && input.length > 4096) return refuse('invalid', 'Choose a smaller saved recipe.')
  const json = typeof input === 'string' ? savedJson(input) : Result.succeed(input)
  if (Result.isFailure(json)) return refuse('invalid', 'The saved recipe is unreadable.')
  const parsed = readAs(recipe, json.success)
  if (Result.isFailure(parsed)) return refuse('invalid', 'Choose two fields and a threshold from 0 to 100%.')
  const definition = parsed.success
  const field = (name: string) =>
    snapshot.fields.findIndex((item, index) => item.heading === name && snapshot.hiddenColumns[index] === false)
  const category = field(definition.category),
    measure = field(definition.measure)
  if (snapshot.hiddenRows[0] !== false || category < 0 || measure < 0 || category === measure)
    return refuse('invalid', 'Choose distinct visible fields with unique headings.')
  const labels: string[] = [],
    values: number[] = []
  const display = new Map<string, { readonly text: string; readonly format: string | undefined }>()
  for (const [index, row] of snapshot.rows.entries()) {
    if (index === 0 || snapshot.hiddenRows[index] !== false) continue
    const key = row[category],
      value = row[measure]
    if (key?.kind !== 'text' || value?.kind !== 'number')
      return refuse('invalid', 'Include text categories and numeric measures.')
    labels.push(key.value)
    values.push(value.value)
    display.set(key.value.trim(), { text: value.text, format: value.format })
  }
  const ranked = rankedCategories(
    {
      kind: 'table',
      labels: { kind: 'text', levels: [labels] },
      series: [{ name: { text: definition.measure }, values: { values, format: 'General' } }],
    },
    { threshold: definition.threshold },
  )
  if (isRefusal(ranked)) return ranked
  const points: RankedPoint[] = []
  for (const [index, key] of (ranked.labels.levels[0] ?? []).entries()) {
    const amount = ranked.series[0]?.values.values[index],
      cumulative = ranked.series[1]?.values.values[index]
    const cell = display.get(String(key))
    if (typeof key !== 'string' || typeof amount !== 'number' || typeof cumulative !== 'number' || !cell)
      return refuse('invalid', 'Check the ranked category values.')
    points.push({ key, amount, cumulative, ...cell })
  }
  return frozen({ definition, points })
}
