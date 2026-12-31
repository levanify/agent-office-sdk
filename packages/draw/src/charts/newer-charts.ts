import { each, isRefusal, type NonEmpty } from '@office/core'
import {
  attribute,
  BrokenXml,
  child,
  childrenOf,
  element,
  elementsOf,
  mapElements,
  numberAt,
  readXml,
  textOf,
  withChild,
  type Element,
} from '@office/ooxml'
import { orderOf, value } from './assembled.ts'
import { limits } from './chart-rules.data.ts'
import { linesOf, makeChart, seriesOf } from './chart.ts'
import type { Axes, Axis, ChartSpec, Data, Group, Labels, Line, PointStyle, RowLabels, Value } from './chart-spec.ts'
import { chartTitle, filled, legendAt, linkedFormat, plainLabels, unseen, type House } from './defaults.ts'
import { errorTexts } from './chart-rules.data.ts'
import { paragraphsOf, words } from './looks.ts'
import { newChart } from './new-chart.ts'
import { openChart } from './chart-files.ts'
import { readName } from './read-data.ts'
import type { OpenedChart } from './read-chart.ts'
import { plainTheme } from './theme-colours.ts'

const kept = (why: string): OpenedChart => ({ kind: 'kept', why })
const house = (): House => ({ size: 9, background: false, theme: plainTheme })
const flag = (e: Element | undefined, name: string): boolean | undefined => {
  const said = attribute(e, name)
  return said === undefined ? undefined : said === '1' || said === 'true'
}
interface Level {
  readonly values: readonly (string | null)[]
  readonly format: string | undefined
}
function levelsIn(data: Element | undefined, kind: 'cat' | 'val'): readonly Level[] {
  const found = ['cx:strDim', 'cx:numDim']
    .flatMap((name) => childrenOf(data, name))
    .find((d) => attribute(d, 'type') === kind)
  return childrenOf(found, 'cx:lvl').map((lvl) => {
    const points = new Map(childrenOf(lvl, 'cx:pt').map((p) => [Number(attribute(p, 'idx')), textOf(p)])),
      said = Number(attribute(lvl, 'ptCount') ?? 0),
      count = Number.isInteger(said) && said >= 0 && said <= limits.points ? said : 0
    return {
      values: Array.from({ length: count }, (_, i) => points.get(i) ?? null),
      format: attribute(lvl, 'formatCode'),
    }
  })
}
const asNumber = (text: string | null): Value => {
  const n = text === null || text.trim() === '' ? Number.NaN : Number(text)
  return Number.isFinite(n) ? n : text !== null && errorTexts.has(text) ? text : null
}
const asLook = (e: Element | undefined): Element | undefined => {
  const own = child(e, 'cx:spPr')
  return own === undefined ? undefined : { ...own, name: 'c:spPr' }
}
const asWords = (e: Element | undefined): Element | undefined => {
  const own = child(e, 'cx:txPr')
  return own === undefined || child(own, 'a:p') === undefined ? undefined : { ...own, name: 'c:txPr' }
}
function textIn(e: Element | undefined): string | undefined {
  const tx = child(e, 'cx:tx'),
    rich = child(tx, 'cx:rich')
  return tx === undefined
    ? undefined
    : rich === undefined
      ? textOf(child(child(tx, 'cx:txData'), 'cx:v'))
      : paragraphsOf(rich)
}
interface Newer {
  readonly series: Element
  readonly labels: RowLabels
  readonly data: Data
  readonly count: number
  readonly chart: Element
  readonly axes: readonly Element[]
}

function newerIn(root: Element): Newer | string {
  const chart = child(root, 'cx:chart'),
    plot = child(chart, 'cx:plotArea'),
    all = childrenOf(child(plot, 'cx:plotAreaRegion'), 'cx:series').filter((s) => flag(s, 'hidden') !== true),
    [series] = all,
    kind = attribute(series, 'layoutId')
  if (chart === undefined || series === undefined || all.length > 1 || (kind !== 'waterfall' && kind !== 'funnel'))
    return 'It is one of the newer kinds that Office 2016 added'
  const id = attribute(child(series, 'cx:dataId'), 'val'),
    data = childrenOf(child(root, 'cx:chartData'), 'cx:data').find((d) => attribute(d, 'id') === id),
    [numbers] = levelsIn(data, 'val'),
    texts = levelsIn(data, 'cat')
  if (numbers === undefined || numbers.values.length === 0) return 'Its file holds no saved numbers'
  const count = numbers.values.length,
    level = ({ values }: Level): readonly (string | null)[] =>
      Array.from({ length: count }, (_, i) => values[i] ?? null)
  const labels: RowLabels =
    texts.length === 0
      ? { kind: 'text', levels: [Array.from({ length: count }, (_, i) => String(i + 1))] }
      : { kind: texts.length === 1 ? 'text' : 'levels', levels: texts.map(level) }
  return {
    series,
    labels,
    count,
    chart,
    data: { values: numbers.values.map(asNumber), format: numbers.format },
    axes: childrenOf(plot, 'cx:axis'),
  }
}
const axisWith = ({ axes }: Newer, scaling: string): Element | undefined =>
  axes.find((a) => child(a, scaling) !== undefined)
const limit = (text: string | undefined): number | undefined => {
  const n = Number(text ?? 'auto')
  return Number.isFinite(n) ? n : undefined
}
function axesOf(newer: Newer, before: Axes, format: string | undefined): Axes {
  const across = axisWith(newer, 'cx:catScaling'),
    up = axisWith(newer, 'cx:valScaling'),
    scaling = child(up, 'cx:valScaling'),
    code = child(up, 'cx:numFmt')
  const unseenAxis = (e: Element | undefined): boolean => e === undefined || flag(e, 'hidden') === true,
    look = (axis: Axis, e: Element | undefined): Axis => ({
      ...axis,
      look: asLook(e) ?? axis.look,
      words: asWords(e),
      labels: child(e, 'cx:tickLabels') === undefined ? 'none' : axis.labels,
      hidden: unseenAxis(e),
    })
  return {
    x: look(before.x, across),
    y: {
      ...look(before.y, up),
      least: limit(attribute(scaling, 'min')),
      most: limit(attribute(scaling, 'max')),
      every: limit(attribute(scaling, 'majorUnit')),
      grid:
        child(up, 'cx:majorGridlines') === undefined
          ? undefined
          : {
              look:
                asLook(child(up, 'cx:majorGridlines')) ??
                element('c:spPr', {}, [
                  element('a:ln', { w: 6350 }, [element('a:solidFill', {}, [element('a:srgbClr', { val: 'D9D9D9' })])]),
                ]),
            },
      format:
        code === undefined || flag(code, 'sourceLinked') === true
          ? linkedFormat(format)
          : { code: attribute(code, 'formatCode') ?? 'General', linked: false },
    },
  }
}
const pointLooks = ({ series }: Newer): readonly PointStyle[] =>
  childrenOf(series, 'cx:dataPt').flatMap((p) => {
    const look = asLook(p),
      key = Number(attribute(p, 'idx'))
    return look === undefined || !Number.isInteger(key) ? [] : [{ key, parts: [look] }]
  })
const labelShown = ({ series }: Newer): Element | undefined => {
  const labels = child(series, 'cx:dataLabels')
  return labels !== undefined && flag(child(labels, 'cx:visibility'), 'value') !== false ? labels : undefined
}
function finished(
  newer: Newer,
  spec: ChartSpec,
  groups: NonEmpty<Group>,
  axes: Axes,
  leftOut: readonly number[],
): OpenedChart {
  const { chart } = newer,
    title = child(chart, 'cx:title'),
    said = textIn(title),
    legend = child(chart, 'cx:legend'),
    side = attribute(legend, 'pos'),
    { plot } = spec
  if (plot.kind !== 'axes') return kept('Its file holds nothing to draw')
  const made = makeChart({
    ...spec,
    plot: { ...plot, groups, first: axes },
    title:
      title === undefined
        ? undefined
        : {
            ...chartTitle(said === undefined || said === '' ? 'Chart Title' : said, { ...house(), size: 12 }),
            layout: undefined,
          },
    titleGone: title === undefined,
    legend:
      legend === undefined
        ? undefined
        : { ...legendAt(side === 'b' ? 'bottom' : side === 'l' ? 'left' : side === 'r' ? 'right' : 'top'), leftOut },
  })
  return isRefusal(made) ? kept(made.message) : { kind: 'editable', chart: made }
}

function waterfall(newer: Newer): OpenedChart {
  const { series, data, count, labels } = newer,
    layout = child(series, 'cx:layoutPr'),
    totals = childrenOf(child(layout, 'cx:subtotals'), 'cx:idx')
      .map((e) => Number(attribute(e, 'val')))
      .filter((i) => Number.isInteger(i) && i >= 0 && i < count)
  const values = data.values.map((v, i) => (v === null && totals.includes(i) ? 0 : v)),
    made = newChart(
      {
        kind: 'bridge',
        data: { kind: 'table', labels, series: [{ values: { ...data, values } }] },
        totals,
        source: { kind: 'placed' },
      },
      house(),
    )
  if (isRefusal(made) || made.spec.plot.kind !== 'axes' || made.spec.finance?.kind !== 'bridge')
    return kept(isRefusal(made) ? made.message : 'Its file holds nothing to draw')
  const {
      plot,
      finance: { parts },
    } = made.spec,
    own = asLook(series),
    points = pointLooks(newer),
    shown = labelShown(newer),
    joined = flag(child(layout, 'cx:visibility'), 'connectorLines') !== false
  const colours = new Map([
      [parts.up, 'accent1'],
      [parts.upBelow, 'accent1'],
      [parts.down, 'accent2'],
      [parts.downBelow, 'accent2'],
      [parts.total, 'accent3'],
    ] as const),
    joins = new Set([parts.joinA, parts.joinB, parts.joinC])
  const line = (s: Line): Line => {
    const colour = colours.get(s.number)
    if (colour !== undefined) return { ...s, look: own ?? filled({ theme: colour }), points }
    if (joins.has(s.number)) return joined ? s : { ...s, look: unseen() }
    return s.number === parts.top
      ? {
          ...s,
          labels:
            shown === undefined || s.labels === undefined
              ? undefined
              : { ...s.labels, words: asWords(shown) ?? words({ size: house().size }) },
        }
      : s
  }
  const shownInLegend = new Set([parts.up, parts.down, parts.total]),
    format = linesOf(made.spec)[0]?.values.format
  return finished(
    newer,
    { ...made.spec, finance: undefined },
    each(plot.groups, (g) => ({
      ...g,
      ...(g.kind === 'column' ? { gap: gapIn(newer, 50) } : {}),
      series: each(g.series, line),
    })),
    axesOf(newer, plot.first, format),
    linesOf(made.spec)
      .map((l) => l.number)
      .filter((n) => !shownInLegend.has(n) || (n === parts.total && totals.length === 0)),
  )
}
const gapIn = (newer: Newer, usual: number): number => {
  const said = limit(attribute(child(axisWith(newer, 'cx:catScaling'), 'cx:catScaling'), 'gapWidth'))
  return said === undefined ? usual : Math.max(0, Math.min(500, Math.round(said * 100)))
}

function funnel(newer: Newer): OpenedChart {
  const { series, data, labels } = newer,
    all = data.values.filter((v) => typeof v === 'number'),
    most = Math.max(0, ...all)
  if (most <= 0 || all.some((v) => v < 0)) return kept('It is a funnel with numbers that are not above zero')
  const base = data.values.map((v) => (typeof v === 'number' ? (most - v) / 2 : null)),
    made = newChart(
      {
        kind: 'stacked_bar',
        data: {
          kind: 'table',
          labels,
          series: [
            { values: { values: base, format: data.format } },
            { name: { text: textIn(series) ?? 'Series1' }, values: data },
          ],
        },
        source: { kind: 'placed' },
      },
      house(),
    )
  if (isRefusal(made) || made.spec.plot.kind !== 'axes')
    return kept(isRefusal(made) ? made.message : 'Its file holds nothing to draw')
  const { plot } = made.spec,
    shown = labelShown(newer),
    look: Labels | undefined =
      shown === undefined
        ? undefined
        : plainLabels('centre', { words: asWords(shown) ?? words({ size: house().size }) }),
    axes = axesOf(newer, plot.first, data.format)
  const line = (s: Line): Line =>
    s.number === 0
      ? { ...s, look: unseen(), labels: undefined }
      : { ...s, look: asLook(series) ?? filled({ theme: 'accent1' }), points: pointLooks(newer), labels: look }
  return finished(
    newer,
    made.spec,
    each(plot.groups, (g) => ({ ...g, gap: gapIn(newer, 6), series: each(g.series, line) })),
    { x: axes.x, y: { ...axes.y, hidden: true, least: 0, most, grid: undefined } },
    [0],
  )
}
export const savedNumbersOnly = 'It is drawn from the numbers that were saved with it, and it can only be looked at'
export function openNewerText(text: string): OpenedChart {
  try {
    return openNewerChart(readXml(text))
  } catch (problem) {
    if (problem instanceof BrokenXml) return kept('Its file is damaged')
    throw problem
  }
}
export function openNewerChart(root: Element): OpenedChart {
  const newer = root.name === 'cx:chartSpace' ? newerIn(root) : 'It is not a chart that we know'
  return typeof newer === 'string'
    ? kept(newer)
    : attribute(newer.series, 'layoutId') === 'funnel'
      ? funnel(newer)
      : waterfall(newer)
}
export interface ChartToDraw {
  readonly opened: OpenedChart
  readonly notes: readonly string[]
}
const numbersOf: ReadonlyMap<string, 'c:val' | 'c:yVal'> = new Map([
  ['c:barChart', 'c:val'],
  ['c:lineChart', 'c:val'],
  ['c:areaChart', 'c:val'],
  ['c:scatterChart', 'c:yVal'],
])
function drawWithEmptySeries(root: Element): ChartToDraw | undefined {
  const notes: string[] = []
  const tree = mapElements(root, (group) => {
    const numbers = numbersOf.get(group.name)
    if (numbers === undefined) return group
    const children = group.children.map((s) => {
      if (typeof s === 'string' || s.name !== 'c:ser' || child(s, numbers) !== undefined) return s
      const index = numberAt(child(s, 'c:idx'), 'val'),
        name = readName(child(s, 'c:tx'))?.text
      if (index === undefined) return s
      notes.push(
        `Series ${index + 1}${name !== undefined && name !== '' ? ` (${name})` : ''} has no values. The chart shows the available numbers.`,
      )
      return { ...s, children: [...s.children, element(numbers, {}, [element('c:numLit')])] }
    })
    return { ...group, children }
  })
  if (notes.length === 0) return undefined
  const opened = openChart({ xml: tree })
  return opened.kind === 'editable' &&
    seriesOf(opened.chart.spec).some((s) => ('y' in s ? s.y : s.values).values.some((v) => typeof v === 'number'))
    ? { opened, notes }
    : undefined
}
function stockLines(root: Element): ChartToDraw | undefined {
  const plot = child(child(root, 'c:chart'), 'c:plotArea'),
    stock = child(plot, 'c:stockChart')
  if (
    plot === undefined ||
    stock === undefined ||
    elementsOf(plot).filter((g) => g.name.endsWith('Chart')).length !== 1
  )
    return undefined
  const count = childrenOf(stock, 'c:ser').length
  if (count !== 3 && count !== 4) return undefined
  const lines = withChild({ ...stock, name: 'c:lineChart' }, value('c:marker', true), orderOf('c:lineChart'))
  const xml = mapElements(root, (e) =>
    e === stock ? lines : e.name === 'c:chart' ? withChild(e, value('c:dispBlanksAs', 'gap'), orderOf('c:chart')) : e,
  )
  const opened = openChart({ xml })
  return opened.kind === 'kept' ? undefined : { opened, notes: ['This stock chart can be drawn but not edited.'] }
}
export function openToDraw(root: Element): ChartToDraw {
  const opened = openChart({ xml: root })
  if (opened.kind === 'kept' && root.name === 'c:chartSpace') {
    const stock = stockLines(root)
    if (stock !== undefined) return stock
    const partial = drawWithEmptySeries(root)
    if (partial !== undefined) return partial
  }
  if (opened.kind !== 'kept' || root.name !== 'cx:chartSpace') return { opened, notes: [] }
  const looked = openNewerChart(root)
  return { opened: looked, notes: looked.kind === 'kept' ? [] : [`A chart is of a newer kind. ${savedNumbersOnly}`] }
}
