import { isRefusal, refuse, type Refusal } from '@office/core'
import { element, type Element } from '@office/ooxml'
import type { Chart, Wrong } from './chart.ts'
import { limits } from './chart-rules.data.ts'
import type { Axes, Axis, Crossing, TickMark, Title } from './chart-spec.ts'
import { axisGrey, axisTitle, faint, type House } from './defaults.ts'
import { majorTimeUnit } from './chart-scales.ts'
import { spacedByDate } from './date-axis.ts'
import { settled } from './derived.ts'
import { withLine, withWords, type Colour } from './looks.ts'

export const axisNames = ['labels', 'values', 'second_values', 'second_labels', 'x', 'y'] as const
export type AxisName = (typeof axisNames)[number]
export interface AxisChange {
  readonly least?: number | null | undefined
  readonly most?: number | null | undefined
  readonly every?: number | null | undefined
  readonly minorEvery?: number | null | undefined
  readonly log?: number | null | undefined
  readonly format?: string | null | undefined
  readonly title?: string | null | undefined
  readonly shown?: boolean | undefined
  readonly labels?: Axis['labels'] | undefined
  readonly backwards?: boolean | undefined
  readonly unit?: number | null | undefined
  readonly unitShown?: boolean | undefined
  readonly crosses?: Crossing | undefined
  readonly gridlines?: Colour | undefined
  readonly minorGridlines?: Colour | undefined
  readonly marks?: TickMark | undefined
  readonly turned?: number | null | undefined
  readonly size?: number | undefined
  readonly levels?: 'one' | 'all' | undefined
  readonly labelEvery?: number | null | undefined
  readonly line?: Colour | undefined
  readonly lineWidth?: number | undefined
  readonly byDate?: boolean | undefined
}
const given = <T>(next: T | null | undefined, before: T | undefined): T | undefined =>
  next === undefined ? before : (next ?? undefined)
const gridFor = (next: AxisChange['gridlines'], before: Axis['grid']): Axis['grid'] =>
  next === undefined
    ? before
    : next === 'none'
      ? undefined
      : { look: withLine(undefined, { colour: next === 'quiet' ? faint : next, width: 0.5 }) }
const putKept = (
  kept: readonly Element[],
  name: string,
  val: string | number | boolean | undefined,
): readonly Element[] => [
  ...kept.filter((e) => e.name !== name),
  ...(val === undefined ? [] : [element(name, { val })]),
]
export function titleWith(
  before: Title | undefined,
  text: string | null | undefined,
  fresh: (text: string) => Title,
  change: (title: Title, text: string) => Title,
): Title | undefined {
  const plain = text?.trim()
  return text === undefined
    ? before
    : plain === undefined || plain === ''
      ? undefined
      : before === undefined
        ? fresh(plain)
        : change(before, plain)
}

function changedAxis(
  axis: Axis,
  change: AxisChange,
  spec: Chart['spec'],
  house: House,
  retitled: (title: Title, text: string) => Title,
): Axis {
  const upright = axis.side === 'left' || axis.side === 'right',
    log = given(change.log, axis.log),
    size = change.size ?? house.size - 1
  const kept = [
    [
      'c:noMultiLvlLbl',
      change.levels === undefined || axis.kind !== 'labels' ? undefined : change.levels === 'one',
    ] as const,
    ['c:tickLblSkip', axis.kind !== 'labels' ? undefined : change.labelEvery] as const,
  ].reduce((list, [name, val]) => (val === undefined ? list : putKept(list, name, val ?? undefined)), axis.kept)
  const sized = change.size === undefined ? axis.words : withWords(axis.words, { size: change.size }),
    words = change.turned === undefined ? sized : withWords(sized, { turned: change.turned ?? 0 })
  const limit = (asked: number | null | undefined, before: number | undefined): number | undefined =>
    asked === undefined && typeof change.log === 'number' && before !== undefined && before <= 0
      ? undefined
      : given(asked, before)
  const look =
    change.line === undefined && change.lineWidth === undefined
      ? axis.look
      : withLine(axis.look, {
          ...(change.line === undefined ? {} : { colour: change.line === 'quiet' ? axisGrey : change.line }),
          ...(change.lineWidth === undefined ? {} : { width: change.lineWidth }),
        })
  const unit =
    change.unit === undefined
      ? axis.unit
      : change.unit === null
        ? undefined
        : { size: change.unit, label: axis.unit?.label }
  return {
    ...axis,
    kept:
      axis.kind === 'dates' && change.every !== undefined
        ? putKept(kept, 'c:majorTimeUnit', change.every === null ? undefined : majorTimeUnit(axis, spec))
        : kept,
    words,
    look,
    log,
    least: limit(change.least, axis.least),
    most: limit(change.most, axis.most),
    every: given(change.every, axis.every),
    minorEvery: given(change.minorEvery, axis.minorEvery),
    format:
      change.format === undefined
        ? axis.format
        : change.format === null
          ? { code: 'General', linked: true }
          : { code: change.format, linked: false },
    title: titleWith(axis.title, change.title, (text) => axisTitle(text, size, upright), retitled),
    hidden: change.shown === undefined ? axis.hidden : !change.shown,
    deleted: change.shown === undefined ? axis.deleted : undefined,
    labels: change.labels ?? axis.labels,
    backwards: change.backwards ?? axis.backwards,
    unit:
      unit === undefined || change.unitShown === undefined
        ? unit
        : { ...unit, label: change.unitShown ? element('c:dispUnitsLbl') : undefined },
    crosses: change.crosses ?? axis.crosses,
    grid: gridFor(change.gridlines, axis.grid),
    minorGrid: gridFor(change.minorGridlines, axis.minorGrid),
    marks: change.marks ?? axis.marks,
  }
}
const numbersOnly: readonly (keyof AxisChange)[] = ['least', 'most', 'every', 'minorEvery', 'log', 'unit', 'unitShown']
export function withAxis(
  chart: Chart,
  which: AxisName,
  change: AxisChange,
  house: House,
  retitled: (title: Title, text: string) => Title,
): Chart | Refusal<Wrong> {
  const { spec } = chart,
    { plot } = spec
  if (plot.kind === 'pie' || plot.kind === 'rings') return refuse('not_that_kind', 'A pie has no axes')
  if (plot.kind === 'blocks') return refuse('not_that_kind', `A ${plot.drawn} has no axes to change`)
  const second = which === 'second_values' || which === 'second_labels',
    axes = second ? (plot.kind === 'axes' ? plot.second : undefined) : plot.first,
    name: 'x' | 'y' = which === 'labels' || which === 'x' || which === 'second_labels' ? 'x' : 'y'
  if (axes === undefined) return refuse('not_that_kind', 'This chart has no second axis. Move a series to it first')
  const axis = spacedByDate(axes[name], plot, change.byDate)
  if (isRefusal(axis)) return axis
  const wrong =
    axis.kind === 'labels'
      ? numbersOnly.find((field) => change[field] !== undefined && change[field] !== null)
      : undefined
  if (wrong !== undefined) return refuse('invalid', 'That axis shows labels, so it has no scale. Use the axis "values"')
  if (change.unit !== undefined && change.unit !== null && change.unit <= 0)
    return refuse('invalid', 'The unit of an axis has to be above zero')
  if (change.log !== undefined && change.log !== null && (change.log < limits.log[0] || change.log > limits.log[1]))
    return refuse('bad_limits', 'The base of a log scale is between 2 and 1,000')
  const changed = changedAxis(axis, change, spec, house, retitled),
    next: Axes = name === 'x' ? { x: changed, y: axes.y } : { x: axes.x, y: changed }
  return settled({
    ...spec,
    plot:
      plot.kind === 'dots' ? { ...plot, first: next } : second ? { ...plot, second: next } : { ...plot, first: next },
  })
}
export function leftOutOnLog(chart: Chart): number {
  const { plot } = chart.spec
  if (plot.kind === 'pie' || plot.kind === 'rings' || plot.kind === 'blocks') return 0
  const isBelow = (v: number | string | null | undefined, log: number | undefined): boolean =>
    log !== undefined && typeof v === 'number' && v <= 0
  return plot.kind === 'dots'
    ? plot.series.reduce(
        (sum, s) =>
          sum +
          s.keys.filter((_, i) => isBelow(s.x.values[i], plot.first.x.log) || isBelow(s.y.values[i], plot.first.y.log))
            .length,
        0,
      )
    : plot.groups.reduce(
        (sum, g) =>
          sum +
          g.series.reduce(
            (n, s) =>
              n +
              s.values.values.filter((v) => isBelow(v, (g.on === 'second' ? plot.second : plot.first)?.y.log)).length,
            0,
          ),
        0,
      )
}
