import { refuse, type Refusal } from '@office/core'
import { blockKinds, type BlockKind, type ChartSpec, type Labels, type Plot } from './chart-spec.ts'
import type { KindRule } from './chart-rules.data.ts'

export type Unfit = 'invalid' | 'kinds_cannot_mix' | 'not_that_kind'
type Blocks = Extract<Plot, { readonly kind: 'blocks' }>
export const blockKindOf = (kind: string | undefined): BlockKind | undefined =>
  blockKinds.find((known) => known === kind)
const beyond: ReadonlySet<string> = new Set(['c:tx', 'c:layout', 'c:extLst'])

export function numbersFault({ plot }: Pick<ChartSpec, 'plot'>): Refusal<'invalid'> | undefined {
  if (plot.kind !== 'blocks') return undefined
  const kind = plot.drawn,
    all = plot.series[0].values.values.filter((v) => typeof v === 'number')
  if (all.some((v) => v < 0)) return refuse('invalid', `A ${kind} cannot show a value below zero`)
  return all.length > 0 && all.every((v) => v === 0)
    ? refuse('invalid', `A ${kind} needs at least one value above zero`)
    : undefined
}
function labelsFault(labels: Labels | undefined, kind: BlockKind, rule: KindRule): Refusal<Unfit> | undefined {
  if (labels === undefined) return undefined
  if (labels.cells !== undefined || labels.points.some((p) => 'parts' in p && p.parts.some((e) => beyond.has(e.name))))
    return refuse('not_that_kind', `The labels of a ${kind} show its own names and numbers, not other texts`)
  return labels.shows.every((content) => rule.shows.includes(content))
    ? undefined
    : refuse('not_that_kind', `The labels of a ${kind} can show: ${rule.shows.join(', ')}`)
}
export function blocksFault(
  spec: Pick<ChartSpec, 'legend' | 'table'>,
  { drawn, series }: Blocks,
  rule: KindRule,
): Refusal<Unfit> | undefined {
  const [line] = series
  if (series.length > 1) return refuse('kinds_cannot_mix', `A ${drawn} shows one series, and this data has more`)
  if (spec.table !== undefined || (spec.legend?.leftOut.length ?? 0) > 0)
    return refuse('not_that_kind', `A ${drawn} has no table of its data, and its legend leaves nothing out`)
  if (line.points.some((p) => p.parts.some((e) => e.name !== 'c:spPr')))
    return refuse('not_that_kind', `A part of a ${drawn} can only have its own colour and outline`)
  return labelsFault(line.labels, drawn, rule)
}
