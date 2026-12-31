import { aligned } from './slice-pin.ts'
import { isRefusal, some, type NonEmpty } from '@office/core'
import { attribute, child, childrenOf, elementsOf, withWholeNumbers, type Element } from '@office/ooxml'
import { isOn, numberIn, others, ranked, valueOf } from './assembled.ts'
import { kindRules, uris } from './chart-rules.data.ts'
import { makeChart, seriesOf, type Chart } from './chart.ts'
import { isStock } from './chart-spec.ts'
import type { Axes, ChartSpec, Group, GroupKind, Legend, Line, Plot, Rows } from './chart-spec.ts'
import { extension, putExtension, undeclared } from './extensions.ts'
import { financeHolds, straightHolds } from './finance-data.ts'
import { largest } from './largest.ts'
import { readBlocks } from './read-blocks.ts'
import { readMemory, usualNext, type Memory } from './memory.ts'
import { axisElements, axisId, readAxis, readTitle } from './read-axis.ts'
import { Doubts, readLabels, readNumbers } from './read-data.ts'
import { pointCount, rawSeries, readDots, readLine } from './read-series.ts'
import { strangeStock } from './stock.ts'
import { asTable } from './table-place.ts'
import { noLabels } from './write-labels.ts'

export type OpenedChart =
  { readonly kind: 'editable'; readonly chart: Chart } | { readonly kind: 'kept'; readonly why: string }

const notEdited: ReadonlyMap<string, string> = new Map([
  ['c:area3DChart', 'a 3-D area chart'],
  ['c:line3DChart', 'a 3-D line chart'],
  ['c:pie3DChart', 'a 3-D pie'],
  ['c:bar3DChart', '3-D bars'],
  ['c:surfaceChart', 'a surface'],
  ['c:surface3DChart', 'a 3-D surface'],
  ['c:ofPieChart', 'a pie with a second pie'],
])
const plain = ['c:areaChart', 'c:barChart', 'c:lineChart', 'c:radarChart', 'c:stockChart'] as const
const taken = [
  'c:ser',
  'c:axId',
  'c:gapWidth',
  'c:overlap',
  'c:grouping',
  'c:barDir',
  'c:varyColors',
  'c:firstSliceAng',
  'c:holeSize',
  'c:scatterStyle',
  'c:bubbleScale',
] as const

function keptPieces(group: Element): { readonly kept: readonly Element[]; readonly shared: Element | undefined } {
  const kept = others(group, ...taken),
    labels = kept.find((k) => k.name === 'c:dLbls')
  const shows =
    labels !== undefined &&
    elementsOf(labels).some(
      (e) =>
        e.name.startsWith('c:show') &&
        e.name !== 'c:showLeaderLines' &&
        e.attributes['val'] !== '0' &&
        e.attributes['val'] !== 'false',
    )
  return shows
    ? { kept: kept.map((k) => (k === labels ? noLabels() : k)), shared: labels }
    : { kept, shared: undefined }
}
function rowsFrom(groups: readonly Element[], memory: Memory, doubts: Doubts): Rows {
  const all = groups.flatMap((g) => rawSeries(g, doubts)),
    cat = all.map((s) => child(s.e, 'c:cat')).find((c) => c !== undefined),
    { labels } = readLabels(cat, doubts)
  const count = all.reduce(
    (most, s) => Math.max(most, pointCount(s.e, doubts)),
    largest(labels.levels.map((l) => l.length)),
  )
  return { keys: memory.rows(count), labels }
}

function axesPlot(groups: readonly Element[], plotArea: Element, memory: Memory, doubts: Doubts): Plot | undefined {
  const axes = new Map(axisElements(plotArea).map((e) => [axisId(e), e])),
    pairs: (readonly string[])[] = []
  for (const g of groups) {
    const ids = childrenOf(g, 'c:axId').map((e) => attribute(e, 'val') ?? '')
    if (ids.some((id) => !axes.has(id)) || ids.length < 2) return doubts.add('A series uses an axis that is not there')
    if (!pairs.some((p) => p.join() === ids.join())) pairs.push(ids)
  }
  const firstAxis = [...axes.keys()][0] ?? '',
    ordered = pairs.toSorted((a, b) => Number(b.includes(firstAxis)) - Number(a.includes(firstAxis)))
  if (ordered.length > 2) return doubts.add('It has more than two pairs of axes')
  const pair = (ids: readonly string[] | undefined): Axes | undefined => {
    const both = (ids ?? [])
        .map((id) => axes.get(id))
        .filter((e) => e !== undefined)
        .map((e) => readAxis(e, ordered.length === 2)),
      y = both.find((a) => a.kind === 'numbers'),
      x = both.find((a) => a !== y)
    return x === undefined || y === undefined ? undefined : { x, y }
  }
  const first = pair(ordered[0]),
    second = pair(ordered[1]),
    sharedX = ordered[1] !== undefined && ordered[0]?.some((id) => ordered[1]?.includes(id) === true) === true
  if (first === undefined || (ordered[1] !== undefined && second === undefined))
    return doubts.add('It has an axis of a kind that we do not edit')
  const visible = (group: Element) =>
    childrenOf(group, 'c:axId').some((id) => {
      const axis = axes.get(attribute(id, 'val') ?? '')
      return (
        (axis?.name === 'c:catAx' || axis?.name === 'c:dateAx') &&
        isOn(axis, 'c:delete') !== true &&
        valueOf(axis, 'c:tickLblPos') !== 'none'
      )
    })
  const rows = rowsFrom(
    second === undefined ? groups : groups.toSorted((a, b) => Number(visible(b)) - Number(visible(a))),
    memory,
    doubts,
  )
  const read = some(
    groups.flatMap((g): readonly Group[] => {
      const { kept, shared } = keptPieces(g),
        direction = valueOf(g, 'c:barDir'),
        kind: GroupKind =
          g.name === 'c:areaChart'
            ? 'area'
            : g.name === 'c:lineChart'
              ? 'line'
              : g.name === 'c:radarChart'
                ? valueOf(g, 'c:radarStyle') === 'filled'
                  ? 'filled_radar'
                  : 'radar'
                : g.name === 'c:stockChart'
                  ? child(g, 'c:upDownBars') === undefined
                    ? 'high_low_close'
                    : 'candlestick'
                  : direction === 'bar'
                    ? 'bar'
                    : 'column'
      const word = valueOf(g, 'c:grouping'),
        series = some(
          rawSeries(g, doubts).map((s) => {
            const line = readLine(s, rows.keys, rows.labels, shared, doubts)
            const policy =
              kind === 'line' && word !== 'stacked' && word !== 'percentStacked'
                ? memory.lineBlanks.get(s.number)
                : undefined
            if (isStock(kind)) return { ...line, before: memory.looks.get(s.number) }
            return policy === undefined ? line : { ...line, lineBlanks: policy }
          }),
        )
      const on =
        ordered[0]?.join() ===
        childrenOf(g, 'c:axId')
          .map((e) => attribute(e, 'val') ?? '')
          .join()
          ? 'first'
          : 'second'
      return series === undefined
        ? []
        : [
            {
              kind,
              stack: word === 'stacked' ? 'stacked' : word === 'percentStacked' ? 'percent' : 'none',
              on,
              gap: numberIn(g, 'c:gapWidth'),
              overlap: numberIn(g, 'c:overlap'),
              varied: isOn(g, 'c:varyColors') ?? false,
              series,
              kept,
            },
          ]
    }),
  )
  if (read === undefined) return doubts.add('It has no series')
  return {
    kind: 'axes',
    rows,
    groups: read,
    first,
    second:
      second === undefined || !read.some((g) => g.on === 'second')
        ? undefined
        : sharedX
          ? { ...second, x: { ...second.x, hidden: true } }
          : second,
  }
}
function plotIn(plotArea: Element, memory: Memory, doubts: Doubts): Plot | undefined {
  const groups = elementsOf(plotArea).filter((e) => e.name.endsWith('Chart')),
    strange = groups.find((g) => notEdited.has(g.name)),
    group = groups[0]
  if (strange !== undefined) return doubts.add(`It is ${notEdited.get(strange.name) ?? 'a kind that we do not edit'}`)
  if (group === undefined) return doubts.add('It has no series')
  const stock = strangeStock(groups)
  if (stock !== undefined) return doubts.add(stock)
  if (groups.every((g) => plain.some((name) => name === g.name))) return axesPlot(groups, plotArea, memory, doubts)
  if (groups.length > 1) return doubts.add('It mixes kinds that we do not edit together')
  const { kept, shared } = keptPieces(group),
    varied = isOn(group, 'c:varyColors') ?? false
  if (group.name === kindRules.dots.element || group.name === kindRules.bubble.element) {
    const series = some(
      rawSeries(group, doubts).map((s) =>
        readDots(s, memory.points(s.number, pointCount(s.e, doubts)), shared, doubts),
      ),
    )
    const axes = new Map(axisElements(plotArea).map((e) => [axisId(e), e])),
      [x, y] = childrenOf(group, 'c:axId').map((e) => axes.get(attribute(e, 'val') ?? ''))
    if (series === undefined) return doubts.add('It has no series')
    if (x?.name !== 'c:valAx' || y?.name !== 'c:valAx') return doubts.add('A series uses an axis that is not there')
    return {
      kind: 'dots',
      sized: group.name === kindRules.bubble.element,
      style: valueOf(group, 'c:scatterStyle') ?? 'lineMarker',
      series,
      first: { x: readAxis(x), y: readAxis(y) },
      scale: numberIn(group, 'c:bubbleScale'),
      varied,
      kept,
    }
  }
  const rows = rowsFrom([group], memory, doubts),
    series: NonEmpty<Line> | undefined = some(
      rawSeries(group, doubts).map((s) => ({
        ...readLine(s, rows.keys, rows.labels, shared, doubts),
        before: memory.looks.get(s.number),
      })),
    ),
    turned = numberIn(group, 'c:firstSliceAng') ?? 0
  if (series === undefined) return doubts.add('It has no series')
  const [shown, ...notShown] = series
  if (group.name === kindRules.pie.element)
    return aligned({ kind: 'pie', rows, shown, notShown, turned, pin: memory.pin, varied, kept })
  const hole = numberIn(group, 'c:holeSize') ?? 10
  return aligned({
    kind: 'rings',
    rows,
    series,
    hole: hole === 1 && memory.closedCentre ? 0 : hole,
    turned,
    pin: memory.pin,
    varied,
    kept,
  })
}
function legendIn(e: Element | undefined, plot: Plot): Legend | undefined {
  if (e === undefined) return undefined
  const order = seriesOf({ plot }).map((s) => s.number),
    byPoint =
      plot.kind === 'pie' ||
      plot.kind === 'rings' ||
      (plot.kind === 'axes' && order.length === 1 && plot.groups[0].varied)
  const out = byPoint
      ? []
      : childrenOf(e, 'c:legendEntry').filter(
          (x) => isOn(x, 'c:delete') === true && order[numberIn(x, 'c:idx') ?? -1] !== undefined,
        ),
    side = valueOf(e, 'c:legendPos')
  return {
    side: side === 'l' ? 'left' : side === 't' ? 'top' : side === 'b' ? 'bottom' : side === 'tr' ? 'corner' : 'right',
    overlay: isOn(e, 'c:overlay') ?? false,
    leftOut: out.flatMap((x) => order[numberIn(x, 'c:idx') ?? -1] ?? []).sort((a, b) => a - b),
    layout: child(e, 'c:layout'),
    look: child(e, 'c:spPr'),
    words: child(e, 'c:txPr'),
    kept: elementsOf(e).filter((x) => x.name === 'c:extLst' || (x.name === 'c:legendEntry' && !out.includes(x))),
  }
}

export function readChart(root: Element, onSheet = false): OpenedChart {
  const kept = (why: string): OpenedChart => ({ kind: 'kept', why })
  if (root.name === 'cx:chartSpace') return readBlocks(root, onSheet)
  if (root.name !== 'c:chartSpace') return kept('It is not a chart that we know')
  const { tree: said, prefixes, clash } = undeclared(root)
  if (clash) return kept('Its file uses one short name for two things')
  const doughnut = child(child(child(said, 'c:chart'), 'c:plotArea'), 'c:doughnutChart')
  if (numberIn(doughnut, 'c:holeSize') === 0) return kept('The Office hole size must be between 1 and 90%')
  const tree = withWholeNumbers(said),
    chart = child(tree, 'c:chart'),
    plotArea = child(chart, 'c:plotArea'),
    doubts = new Doubts()
  if (chart === undefined || plotArea === undefined) return kept('It has nothing to draw')
  if (child(tree, 'c:pivotSource') !== undefined) return kept('It draws a pivot table')
  const memory = readMemory(extension(child(tree, 'c:extLst'), uris.ours)),
    plot = plotIn(plotArea, memory, doubts)
  if (plot === undefined || doubts.first !== undefined)
    return kept(doubts.first ?? 'It is of a kind that we do not edit')
  const usual = usualNext({ plot }),
    blanks = valueOf(chart, 'c:dispBlanksAs'),
    outside = others(tree, 'c:date1904', 'c:chart', 'c:spPr', 'c:txPr')
  const spec: ChartSpec = {
    plot,
    alignClusterLabels: memory.alignClusterLabels,
    title: readTitle(child(chart, 'c:title')),
    titleGone: isOn(chart, 'c:autoTitleDeleted') ?? false,
    legend: legendIn(child(chart, 'c:legend'), plot),
    table: child(plotArea, 'c:dTable'),
    layout: child(plotArea, 'c:layout'),
    plotLook: child(plotArea, 'c:spPr'),
    look: child(tree, 'c:spPr'),
    words: child(tree, 'c:txPr'),
    blanks: blanks === 'gap' ? 'gap' : blanks === 'span' ? 'joined' : 'zero',
    onlyVisible: isOn(chart, 'c:plotVisOnly') ?? true,
    from1904: isOn(tree, 'c:date1904') ?? false,
    pareto: memory.pareto,
    source: { kind: 'placed' },
    straights: [],
    nextSeries: Math.max(usual.series, memory.next?.series ?? 0),
    nextRow: Math.max(usual.row, memory.next?.row ?? 0),
    keptOutside: putExtension(outside, uris.ours, undefined),
    keptInside: ranked(
      'c:chart',
      others(chart, 'c:title', 'c:autoTitleDeleted', 'c:plotArea', 'c:legend', 'c:plotVisOnly', 'c:dispBlanksAs'),
    ),
    keptInPlot: elementsOf(plotArea).filter((e) => e.name === 'c:extLst'),
    prefixes,
  }
  const finance = memory.finance?.(
      (parent) => readNumbers(parent, doubts),
      plot.kind === 'dots' ? 0 : plot.rows.keys.length,
    ),
    straight = { ...spec, straights: memory.straights.filter((s) => straightHolds(spec, s)) },
    named = finance !== undefined && financeHolds(spec, finance) ? { ...straight, finance } : straight
  const checked = makeChart(child(tree, 'c:externalData') === undefined ? named : asTable(named))
  return isRefusal(checked)
    ? kept(`Its file holds something that does not fit: ${checked.message}`)
    : { kind: 'editable', chart: checked }
}
