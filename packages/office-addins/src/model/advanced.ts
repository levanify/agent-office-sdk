import { readAs, frozen, isRefusal, refuse, type Refusal } from '@office/core'
import { mekko } from '@office/draw'
import { Result, Schema } from 'effect'

interface Mark {
  readonly id: string
  readonly label: string
  readonly value: number
  readonly left: number
  readonly width: number
  readonly top: number
  readonly height: number
  readonly series: number
  readonly milestone?: boolean
}
export interface Plot {
  readonly summary: string
  readonly marks: readonly Mark[]
}
interface Row {
  readonly label: string
  readonly values: readonly number[]
}
const modes = Schema.Literals(['bridge', 'reverse', 'units', 'percent', 'gantt'])
const invalid = () =>
  refuse('invalid', 'Use unique text headers, unique row labels and finite numeric values in every data column.')
const idOf = (row: string, field: string) => JSON.stringify([row, field])

export function advanced(
  kind: string,
  cells: unknown,
  anchor: number,
  interval?: readonly [number, number],
): Plot | Refusal {
  const mode = readAs(modes, kind)
  if (Result.isFailure(mode)) return refuse('unsupported', 'Choose a supported preview.')
  if (
    !Array.isArray(cells) ||
    cells.length < 2 ||
    !Array.isArray(cells[0]) ||
    cells[0].length < 2 ||
    cells.length * cells[0].length > 10000
  )
    return invalid()
  const headings = readAs(Schema.Array(Schema.Trim.check(Schema.isMinLength(1))), cells[0])
  if (Result.isFailure(headings) || new Set(headings.success).size !== headings.success.length) return invalid()
  const titles = headings.success.slice(1),
    rows: Row[] = [],
    labels = new Set<string>()
  const schema = Schema.TupleWithRest(Schema.Tuple([Schema.Trim.check(Schema.isMinLength(1))]), [Schema.Finite])
  for (let i = 1; i < cells.length; i++) {
    const parsed = readAs(schema, cells[i])
    if (Result.isFailure(parsed)) return invalid()
    const [label, ...values] = parsed.success
    if (values.length !== titles.length || labels.has(label)) return invalid()
    labels.add(label)
    rows.push({ label, values })
  }
  const modeName = mode.success
  const plan =
    modeName === 'gantt'
      ? timeline(rows, titles, interval)
      : modeName === 'units' || modeName === 'percent'
        ? market(rows, titles, modeName)
        : bridge(rows, titles, anchor, modeName === 'reverse')
  if (isRefusal(plan)) return plan
  if (plan.marks.some((m) => ![m.left, m.width, m.top, m.height, m.value].every(Number.isFinite))) return invalid()
  return frozen(plan)
}

function bridge(rows: readonly Row[], titles: readonly string[], anchor: number, reverse: boolean): Plot | Refusal {
  if (!Number.isFinite(anchor)) return refuse('invalid', 'Provide a numeric bridge anchor.')
  const start = reverse
    ? rows.reduceRight((sum, row) => row.values.reduceRight((n, value) => n - value, sum), anchor)
    : anchor
  let level = start,
    low = Math.min(0, level),
    high = Math.max(0, level)
  const bars = rows.flatMap((row, i) =>
    row.values.map((value, series) => {
      const before = level,
        title = titles[series] ?? ''
      level += value
      low = Math.min(low, level)
      high = Math.max(high, level)
      return {
        id: idOf(row.label, title),
        label: row.label + ' · ' + title,
        series,
        value,
        left: (i + 0.1) / rows.length,
        width: 0.8 / rows.length,
        end: Math.max(level, before),
      }
    }),
  )
  const scale = high === low ? 1 : high - low
  const marks = bars.map(({ end, ...bar }) => ({
    ...bar,
    top: (high - end) / scale,
    height: Math.abs(bar.value) / scale,
  }))
  return { summary: String(start) + ' → ' + String(level), marks }
}

function market(rows: readonly Row[], titles: readonly string[], mode: 'units' | 'percent'): Plot | Refusal {
  const fields = mode === 'units' ? titles.slice(1) : titles
  const plan = mekko({
    mode,
    series: fields,
    columns: rows.map(({ label, values }) =>
      mode === 'percent' ? { label, values } : { label, width: values[0], values: values.slice(1) },
    ),
  })
  if (isRefusal(plan)) return plan
  const marks = plan.columns.flatMap(({ label, left, width, segments }) =>
    segments.map((segment, series) => {
      const field = fields[series] ?? ''
      return { ...segment, id: idOf(label, field), label: label + ' · ' + field, series, left, width }
    }),
  )
  return { summary: mode === 'units' ? 'Weighted mean ' + String(plan.mean) : 'Share of total area', marks }
}

function timeline(
  rows: readonly Row[],
  titles: readonly string[],
  interval?: readonly [number, number],
): Plot | Refusal {
  if (titles.length !== 2) return refuse('invalid', 'Select task, start and finish columns.')
  const tasks = rows.map(({ label, values }) => ({ label, start: values[0] ?? NaN, end: values[1] ?? NaN }))
  if (tasks.some(({ start, end }) => !(start >= 0 && start <= end && end < 2958466)))
    return refuse('invalid', 'Check the start and finish dates.')
  const first = Math.min(...tasks.map((task) => task.start)),
    last = Math.max(...tasks.map((task) => task.end))
  const [from, to] = interval ?? [first, Math.max(first + 1, last)]
  if (!Number.isFinite(from) || !Number.isFinite(to) || from >= to)
    return refuse('invalid', 'Choose an increasing calendar interval.')
  const marks = tasks.flatMap(({ label, start, end }, i) =>
    end < from || start > to
      ? []
      : [
          {
            label,
            id: label,
            milestone: start === end,
            value: end - start,
            series: 0,
            left: (Math.max(from, start) - from) / (to - from),
            width: (Math.min(to, end) - Math.max(from, start)) / (to - from),
            top: (i + 0.2) / tasks.length,
            height: 0.6 / tasks.length,
          },
        ],
  )
  return { summary: 'Excel days ' + String(from) + ' – ' + String(to), marks }
}
