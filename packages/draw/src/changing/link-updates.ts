import { isRefusal, listOf, record, refuse, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import type { HasCharts } from '../charts/has-charts.ts'
import { Link, type HasMargin } from '../model/margin.ts'
import { ChartStep } from './chart-step.ts'
import { canFollow, updatedChart } from './linked-charts.ts'
import { linkFrom, sourceOfLink } from './linking.ts'
import { At, linksAt } from './margin-asks.ts'

export const UpdateInput = z.strictObject({
  links: z.union([z.literal('all'), z.array(At).min(1).max(500)]).describe('Places or IDs of links, or all. With all, those whose source you may not open stay as they are'),
  oldIsFine: z.boolean().optional().describe('Say true only when a person agreed to take numbers that are out of date or may be old'),
})
export const UpdatedLinks = record({ links: listOf(Link), charts: listOf(ChartStep).optional() })
export type UpdatedLinks = z.infer<typeof UpdatedLinks>
export const updateReasons = ['deleted', 'missing_number', 'unconfirmed'] as const
type Stopped = Refusal<(typeof updateReasons)[number] | 'invalid'>
function updatedCharts(file: HasCharts, named: readonly Link[], all: boolean, oldIsFine: boolean | undefined, context: Context): readonly ChartStep[] | Stopped {
  const steps: ChartStep[] = []
  for (const at of new Set(named.filter((l) => l.kind === 'embeds').map((l) => l.at))) {
    const links = file.margin.links.filter((l) => l.kind === 'embeds' && l.at === at), [first] = links
    if (all && file.charts.files(at) === undefined) continue
    if (!canFollow(file, at)) { if (all) continue; return refuse('missing_number', `${first?.address ?? 'That range'} feeds a chart that was linked before its ranges were remembered. Use setChartData once, with the same ranges`) }
    if (all && links.some((l) => context.linked(l.artifact, sourceOfLink(l)) === undefined)) continue
    const step = updatedChart(file, at, context, oldIsFine)
    if (isRefusal(step)) return refuse(step.refused === 'unconfirmed' ? 'unconfirmed' : step.refused === 'deleted' ? 'deleted' : 'missing_number', `${file.charts.seatOf(at)?.name ?? 'A chart'}: ${step.message}`)
    steps.push(step)
  }
  return steps
}
const saysTheSame = (now: Link, before: Link | undefined): boolean => before !== undefined && before.state === 'current' && now.mark === before.mark && now.shown === before.shown && now.value === before.value && now.format === before.format && now.confirmedBy === before.confirmedBy
export function updatedLinks(file: HasMargin, { links, oldIsFine }: z.infer<typeof UpdateInput>, context: Context, charted?: HasCharts): UpdatedLinks | Stopped {
  const named = links === 'all' ? file.margin.links : links.flatMap((at) => linksAt(file, at)), lost = links === 'all' ? undefined : links.find((at) => linksAt(file, at).length === 0), next: Link[] = []
  if (lost !== undefined) return refuse('deleted', `There is no linked number at ${lost}`)
  const steps = charted === undefined ? [] : updatedCharts(charted, named, links === 'all', oldIsFine, context)
  if (isRefusal(steps)) return steps
  for (const link of new Set(named)) {
    if (link.kind === 'embeds') continue
    if (links === 'all' && context.linked(link.artifact, sourceOfLink(link)) === undefined) continue
    const { format: _before, ownFormat, ...old } = link, made = linkFrom(context, { ...old, address: sourceOfLink(link), oldIsFine, ...(ownFormat === undefined ? {} : { format: ownFormat }) })
    if (isRefusal(made)) return made
    next.push({ ...made, kind: link.kind })
  }
  const before = new Map(file.margin.links.map((l) => [l.id, l])), moved = { links: next.filter((l) => !saysTheSame(l, before.get(l.id))), charts: steps.filter((s) => s.links.some((l) => l.link === undefined || !saysTheSame(l.link, before.get(l.id)))) }, { links: newer, charts } = moved.links.length + moved.charts.length === 0 ? { links: next, charts: steps } : moved
  return next.length + steps.length === 0 ? refuse('missing_number', 'There is no linked number here whose source you can open') : { links: newer, ...(charts.length === 0 ? {} : { charts }) }
}
