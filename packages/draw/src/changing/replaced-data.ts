import { Result } from 'effect'
import { readAs, namesInShort, type Recorded } from '@office/core'
import type { HasCharts } from '../charts/has-charts.ts'
import type { Link } from '../model/margin.ts'
import { chartReplies, chartsIn, ChartStep, linksOf } from './chart-step.ts'
import { heldData } from './linked-charts.ts'

type Inputs = ReturnType<typeof heldData>
type Series = Inputs['data']['series'][number]
const fields = (s: Series) => ('values' in s ? [s.values] : [s.x, s.y, s.size])

function entirelyChanged(old: Series, now: Series): boolean {
  const next = fields(now)
  let had = false
  for (const [j, part] of fields(old).entries()) {
    if (part === undefined) continue
    for (const [i, value] of part.values.entries()) {
      if (typeof value !== 'number') continue
      if (value === next[j]?.values[i]) return false
      had = true
    }
  }
  return had
}

function counts({ data }: Inputs) {
  let numbers = 0,
    points = 0
  for (const s of data.series) {
    if ('x' in s) points += s.x.values.length
    for (const part of fields(s)) {
      if (part) for (const v of part.values) if (typeof v === 'number') numbers++
    }
  }
  return { numbers, rows: data.kind === 'table' ? (data.series[0]?.values.values.length ?? 0) : points }
}
function seriesAfter(before: Inputs, after: Inputs) {
  const old = new Set(before.numbers)
  const live = new Set(after.numbers)
  const key = (s: Series) => JSON.stringify([s.name?.text, ...fields(s).map((part) => part?.values)])
  const added = Map.groupBy(
    after.numbers.flatMap((id, i) => {
      const series = after.data.series[i]
      return old.has(id) || series === undefined ? [] : [{ id, series }]
    }),
    ({ series }) => key(series),
  )
  const restored = new Map<number, number>()
  if (added.size > 0)
    for (const [i, id] of before.numbers.entries()) {
      const series = before.data.series[i]
      if (live.has(id) || series === undefined) continue
      const next = added.get(key(series))?.pop()
      if (next !== undefined) restored.set(id, next.id)
    }
  return (id: number) => restored.get(id) ?? id
}
type SeriesAfter = ReturnType<typeof seriesAfter>
function fewer(before: Inputs, after: Inputs, now: SeriesAfter) {
  const a = counts(before),
    b = counts(after),
    n = a.numbers - b.numbers
  const remaining = new Map(after.numbers.map((id, i) => [id, after.data.series[i]]))
  const replaced: string[] = []
  const removed = before.data.series.flatMap((s, i) => {
    const next = remaining.get(now(before.numbers[i] ?? -1))
    if (next === undefined) return [s.name?.text ?? 'Series ' + String(i + 1)]
    const from = s.name?.text,
      to = next.name?.text
    if (from !== undefined && to !== undefined && from.toLowerCase() !== to.toLowerCase() && entirelyChanged(s, next))
      replaced.push(from + ' was replaced by ' + to)
    return []
  })
  const changes = replaced.length > 0 ? [namesInShort(replaced)] : []
  if (n <= 0) return removed.length > 0 ? [...changes, 'Removed series ' + namesInShort(removed)] : changes
  const unit = before.data.kind === 'dots' ? 'points' : 'categories'
  const details = []
  if (removed.length > 0) details.push('series ' + namesInShort(removed))
  if (b.rows < a.rows) details.push(`${a.rows - b.rows} of ${a.rows} ${unit}`)
  const count = n === 1 ? '1 number is gone' : `${n} numbers are gone`
  const what = details.length === 0 ? '' : ' (' + details.join(', ') + ')'
  return [...changes, `${count}${what}. If that was not meant, undo and send all the data`]
}
function supplied({ feeds, artifact, address }: Link, now: SeriesAfter) {
  if (feeds === undefined) return [{ piece: 'chart ' + JSON.stringify([artifact, address]), of: undefined }]
  const { part, series, level } = feeds,
    whole = part === 'table' || part === 'columns'
  const each = series.map((id) => ({ piece: `${whole ? 'values' : part} ${now(id)}`, of: id }))
  const heads =
    part === 'table' ? ['labels'] : series.length === 0 ? [level === undefined ? part : `${part} ${level}`] : []
  return [...heads.map((piece) => ({ piece, of: undefined })), ...each]
}
function disconnected(before: Inputs, old: readonly Link[], now: readonly Link[], current: SeriesAfter) {
  const live = new Set(now.flatMap((l) => supplied(l, (id) => id).map((s) => s.piece)))
  const lost = old.flatMap((link) => {
    const gone = supplied(link, current).filter((s) => !live.has(s.piece))
    return gone.length === 0 ? [] : [{ link, gone }]
  })
  if (lost.length === 0) return []
  const names = new Map(before.numbers.map((n, i) => [n, before.data.series[i]?.name?.text]))
  const ranges = lost.map(({ link: { feeds, address }, gone }) => {
    const name = names.get(gone.find((g) => g.of !== undefined)?.of ?? feeds?.series[0] ?? -1) ?? 'Chart'
    const part = feeds?.part,
      onlyLabels = part === 'labels' || (part === 'table' && gone.every((g) => g.of === undefined))
    const owner = onlyLabels ? 'Category labels' : part === 'name' ? name + ' name' : name
    return `${owner} from ${address}`
  })
  return [
    `Removed ${lost.length} workbook ${lost.length === 1 ? 'link' : 'links'}: ${namesInShort(ranges)}. To keep links, send the ranges instead of the displayed values`,
  ]
}
export function deckChartReplies(file: HasCharts, recorded: Recorded) {
  const targets = new Set(
    recorded.edits.flatMap((e) => {
      if (e.edit !== 'setChartData') return []
      const step = readAs(ChartStep, e.recorded)
      return Result.isSuccess(step) ? [step.success.at] : []
    }),
  )
  return chartReplies(recorded.undo, chartsIn(file), (steps, was, is) => {
    const at = steps[0]?.at
    if (at === undefined || !targets.has(at)) return []
    const before = heldData(was),
      after = heldData(is)
    const prior = new Map(steps.flatMap((s) => s.links.map((l) => [l.id, l.link] as const)))
    const current = seriesAfter(before, after)
    const lost = disconnected(
      before,
      [...prior.values()].flatMap((l) => l ?? []),
      linksOf(file, at),
      current,
    )
    return [...fewer(before, after, current), ...lost].map((note) => (file.addressOf(at) ?? 'Chart') + ': ' + note)
  })
}
