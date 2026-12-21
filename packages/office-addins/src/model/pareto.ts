import { frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { rankedCategories } from '@office/draw'
import { z } from 'zod'
import type { ChartView } from './preview-window.ts'

const heading = z.string().min(1).max(255)
const recipe = z.strictObject({
  recipe: z.literal('CP04'), category: heading, measure: heading, threshold: z.number().min(0).max(1).optional(),
}).readonly()

interface RankedPoint {
  readonly key: string
  readonly amount: number
  readonly cumulative: number
  readonly text: string
  readonly format: string | undefined
}
export interface ParetoPlan {
  readonly definition: z.infer<typeof recipe>
  readonly points: readonly RankedPoint[]
}

export function pareto(snapshot: ChartView, input: unknown): ParetoPlan | Refusal {
  if (typeof input === 'string' && input.length > 4096) return refuse('invalid', 'Choose a smaller saved recipe.')
  let parsed
  try {
    parsed = typeof input === 'string' ? recipe.safeParse(JSON.parse(input)) : recipe.safeParse(input)
  } catch {
    return refuse('invalid', 'The saved recipe is unreadable.')
  }
  if (!parsed.success) return refuse('invalid', 'Choose two fields and a threshold from 0 to 100%.')
  const definition = parsed.data
  const field = (name: string) => snapshot.fields.findIndex((item, index) => item.heading === name && snapshot.hiddenColumns[index] === false)
  const category = field(definition.category), measure = field(definition.measure)
  if (snapshot.hiddenRows[0] !== false || category < 0 || measure < 0 || category === measure) return refuse('invalid', 'Choose distinct visible fields with unique headings.')
  const labels: string[] = [], values: number[] = []
  const display = new Map<string, { readonly text: string; readonly format: string | undefined }>()
  for (const [index, row] of snapshot.rows.entries()) {
    if (index === 0 || snapshot.hiddenRows[index] !== false) continue
    const key = row[category], value = row[measure]
    if (key?.kind !== 'text' || value?.kind !== 'number') return refuse('invalid', 'Include text categories and numeric measures.')
    labels.push(key.value)
    values.push(value.value)
    display.set(key.value.trim(), { text: value.text, format: value.format })
  }
  const ranked = rankedCategories({
    kind: 'table', labels: { kind: 'text', levels: [labels] },
    series: [{ name: { text: definition.measure }, values: { values, format: 'General' } }],
  }, { threshold: definition.threshold })
  if (isRefusal(ranked)) return ranked
  const points: RankedPoint[] = []
  for (const [index, key] of (ranked.labels.levels[0] ?? []).entries()) {
    const amount = ranked.series[0]?.values.values[index], cumulative = ranked.series[1]?.values.values[index]
    const cell = display.get(String(key))
    if (typeof key !== 'string' || typeof amount !== 'number' || typeof cumulative !== 'number' || !cell) return refuse('invalid', 'Check the ranked category values.')
    points.push({ key, amount, cumulative, ...cell })
  }
  return frozen({ definition, points })
}
