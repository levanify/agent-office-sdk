import { refuse, type Refusal } from '@office/core'
import { value } from './assembled.ts'
import type { Wrong } from './chart.ts'
import type { Axis, Plot } from './chart-spec.ts'
import { dateStep, showsDates } from './defaults.ts'

export function spacedByDate(axis: Axis, plot: Plot, wished: boolean | undefined): Axis | Refusal<Wrong> {
  if (wished === undefined || wished === (axis.kind === 'dates')) return axis
  if (plot.kind !== 'axes' || axis.kind === 'numbers')
    return refuse('invalid', 'Only the axis "labels" of a chart with columns, bars, lines or areas can follow dates')
  const plain = { ...axis, least: undefined, most: undefined, every: undefined, minorEvery: undefined }
  if (!wished)
    return {
      ...plain,
      kind: 'labels',
      kept: [
        value('c:auto', false),
        value('c:lblAlgn', 'ctr'),
        value('c:lblOffset', 100),
        value('c:noMultiLvlLbl', false),
      ],
    }
  const { labels } = plot.rows,
    [days = []] = labels.levels
  if (labels.kind !== 'numbers' || !showsDates(labels.format) || !days.some((day) => typeof day === 'number'))
    return refuse('invalid', 'The labels are not dates. Write them as dates, not as text, and use a date format')
  const inOrder = [...new Set(days.filter((day) => typeof day === 'number'))].toSorted((a, b) => a - b)
  return {
    ...plain,
    kind: 'dates',
    kept: [value('c:auto', false), value('c:lblOffset', 100), value('c:baseTimeUnit', dateStep(inOrder))],
  }
}
