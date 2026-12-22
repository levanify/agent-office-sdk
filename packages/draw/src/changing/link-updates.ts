import { isRefusal, listOf, record, refuse, type Context, type Refusal } from '@office/core'
import { z } from 'zod'
import type { HasCharts } from '../charts/has-charts.ts'
import { Link, type HasMargin } from '../model/margin.ts'
import { ChartStep } from './chart-step.ts'
import { canFollow, updatedChart } from './linked-charts.ts'
import { calledOther, isAnother, isMissing, newestOf } from './following.ts'
import { LinkedNumber, linkFrom } from './linking.ts'
import { At, linksAt } from './margin-asks.ts'

export const UpdateInput = z.strictObject({
  links: z
    .union([z.literal('all'), z.array(At).min(1).max(500)])
    .describe(
      'Places or IDs of links, or all. With all, those whose source is gone, is called something else now or is not yours to open stay as they are',
    ),
  oldIsFine: z
    .boolean()
    .optional()
    .describe(
      'Say true only when a person agreed to take numbers that are out of date, may be old, or stand beside other labels than before',
    ),
})
export const ReviewedUpdateInput = UpdateInput.extend({
  sourceRevisions: z
    .array(z.strictObject({ artifact: LinkedNumber.shape.artifact, revision: z.int().nonnegative() }))
    .min(1)
    .max(500)
    .optional()
    .describe(
      'For named links, require the reviewed revision of every source file. Give each source once. The whole group is refused if a source has changed.',
    ),
})
export const UpdatedLinks = record({ links: listOf(Link), charts: listOf(ChartStep).optional() })
export type UpdatedLinks = z.infer<typeof UpdatedLinks>
export const updateReasons = ['deleted', 'missing_number', 'unconfirmed'] as const
type Stopped = Refusal<(typeof updateReasons)[number] | 'invalid'>
function updatedCharts(
  file: HasCharts,
  named: readonly Link[],
  all: boolean,
  oldIsFine: boolean | undefined,
  original: Context,
): readonly ChartStep[] | Stopped {
  const steps: ChartStep[] = [],
    values = new Map<string, ReturnType<Context['linked']>>()
  const context: Context = {
    ...original,
    linked: (id, address, since) => {
      const key = JSON.stringify([id, address, since])
      if (!values.has(key)) values.set(key, original.linked(id, address, since))
      return values.get(key)
    },
  }
  for (const at of new Set(named.filter((l) => l.kind === 'embeds').map((l) => l.at))) {
    const links = file.margin.links.filter((l) => l.kind === 'embeds' && l.at === at),
      [first] = links
    if (all && file.charts.files(at) === undefined) continue
    if (!canFollow(file, at)) {
      if (all) continue
      return refuse(
        'missing_number',
        `${first?.address ?? 'That range'} feeds a chart that was linked before its ranges were remembered. Use setChartData once, with the same ranges`,
      )
    }
    if (
      all &&
      links.some((l) => {
        const now = newestOf(context, l)
        return now === undefined || now === 'gone' || isAnother(l, now, links)
      })
    )
      continue
    const step = updatedChart(file, at, context, oldIsFine)
    if (isRefusal(step))
      return refuse(
        step.refused === 'unconfirmed' ? 'unconfirmed' : step.refused === 'deleted' ? 'deleted' : 'missing_number',
        `${file.charts.seatOf(at)?.name ?? 'A chart'}: ${step.message}`,
        undefined,
        step.old,
      )
    steps.push(step)
  }
  return steps
}
const isUnchanged = (now: Link, before: Link | undefined): boolean =>
  before !== undefined &&
  before.state === 'current' &&
  now.mark === before.mark &&
  now.shown === before.shown &&
  now.value === before.value &&
  now.format === before.format &&
  now.confirmedBy === before.confirmedBy
function selectedLinks(file: HasMargin, links: z.infer<typeof UpdateInput>['links']): readonly Link[] | Stopped {
  if (links === 'all') return file.margin.links
  const selected = new Map<string, Link>()
  for (const at of links) {
    const matches = linksAt(file, at)
    if (matches.length === 0) return refuse('deleted', `There is no linked number at ${at}`)
    for (const link of matches) {
      if (selected.has(link.id)) return refuse('invalid', `A linked number at ${at} is named twice`)
      selected.set(link.id, link)
    }
  }
  return [...selected.values()]
}
export function updatedLinks(
  file: HasMargin,
  { links, oldIsFine, sourceRevisions }: z.infer<typeof ReviewedUpdateInput>,
  context: Context,
  charted?: HasCharts,
): UpdatedLinks | Stopped {
  if (sourceRevisions !== undefined && links === 'all')
    return refuse('invalid', 'Name the links to update with the reviewed spreadsheet revisions')
  const named = selectedLinks(file, links),
    next: Link[] = []
  if (isRefusal(named)) return named
  const steps = charted === undefined ? [] : updatedCharts(charted, named, links === 'all', oldIsFine, context)
  if (isRefusal(steps)) return steps
  for (const link of named) {
    if (link.kind === 'embeds') continue
    const now = newestOf(context, link),
      at = file.addressOf(link.at) ?? link.id
    if (links === 'all' && (now === undefined || now === 'gone' || isMissing(now) || isAnother(link, now))) continue
    if (now === 'gone')
      return refuse(
        'missing_number',
        `The cell behind the number at ${at} is gone from its file. Link another one, or type a number in its place`,
      )
    if (now !== undefined && isAnother(link, now)) {
      if (oldIsFine !== true) return calledOther(at, now)
      context.letStand?.({ place: at, value: now.shown[0]?.[0] ?? '', why: 'other_labels' })
    }
    const { format: _before, ownFormat, ...old } = link,
      made = linkFrom(context, { ...old, oldIsFine, ...(ownFormat === undefined ? {} : { format: ownFormat }) }, now)
    if (isRefusal(made)) return made
    next.push({ ...made, kind: link.kind })
  }
  if (sourceRevisions !== undefined) {
    const reviewed = new Map(sourceRevisions.map(({ artifact, revision }) => [artifact, revision])),
      sources = [...next, ...steps.flatMap((step) => step.links.flatMap(({ link }) => link ?? []))]
    if (
      reviewed.size !== sourceRevisions.length ||
      reviewed.size !== new Set(sources.map((l) => l.artifact)).size ||
      sources.some((l) => !reviewed.has(l.artifact))
    )
      return refuse('invalid', 'Give the revision of each selected source exactly once and no other revisions')
    if (sources.some((l) => reviewed.get(l.artifact) !== l.revision))
      return refuse('invalid', 'A spreadsheet revision changed. Preview the sources again before refreshing the links')
    return { links: next, charts: steps }
  }
  const before = new Map(file.margin.links.map((l) => [l.id, l])),
    moved = {
      links: next.filter((l) => !isUnchanged(l, before.get(l.id))),
      charts: steps.filter((s) => s.links.some((l) => l.link === undefined || !isUnchanged(l.link, before.get(l.id)))),
    },
    { links: newer, charts } = moved.links.length + moved.charts.length === 0 ? { links: next, charts: steps } : moved
  return next.length + steps.length === 0
    ? refuse(
        'missing_number',
        'There is no linked number here whose source you can open, and where the same number still stands. A trace says what became of each',
      )
    : { links: newer, ...(charts.length === 0 ? {} : { charts }) }
}
