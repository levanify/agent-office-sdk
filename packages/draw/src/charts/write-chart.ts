import { element, withChildren, type Element } from '@office/ooxml'
import { assembled, value } from './assembled.ts'
import { isRound, linesOf, ruleOf, seriesOf, type Chart } from './chart.ts'
import { kindRules, uris, type KindRule } from './chart-rules.data.ts'
import { isStock } from './chart-spec.ts'
import type { ChartSpec, Dots, Group, Legend, Line, Rows } from './chart-spec.ts'
import { declared, putExtension } from './extensions.ts'
import { memoryElement } from './memory.ts'
import { directedErrors } from './series-analysis.ts'
import { holdsWords, layoutOf, type SeriesRefs } from './table-layout.ts'
import { axesElements, joinedTo, titleElement } from './write-axis.ts'
import { labelData, nameData, numberData, textData } from './write-data.ts'
import { writeBlocks } from './write-blocks.ts'
import { cellTexts, labelElement, ownTexts } from './write-labels.ts'

interface Writing {
  readonly refs: ReadonlyMap<number, SeriesRefs> | undefined
  readonly labels: string | undefined
  readonly order: ReadonlyMap<number, number>
}

function common(
  s: Line | Dots,
  rule: KindRule,
  keys: readonly number[],
  writing: Writing,
): readonly (Element | undefined)[] {
  const refs = writing.refs?.get(s.number),
    at = new Map(keys.map((key, i) => [key, i])),
    indexOf = (key: number): number => at.get(key) ?? -1
  const name = s.name === undefined ? undefined : nameData(s.name.text, refs?.name ?? s.name.from, s.name.kept)
  const points = s.points
    .map((p) => ({ index: indexOf(p.key), p }))
    .sort((a, b) => a.index - b.index)
    .map(({ index, p }) => assembled('c:dPt', 'c:dPt', [value('c:idx', index), ...p.parts]))
  const cells = s.labels?.cells,
    ref = refs?.texts ?? cells?.from
  const kept =
    cells === undefined
      ? s.kept
      : ref === undefined
        ? putExtension(s.kept, uris.ours, ownTexts(cells.texts))
        : putExtension(s.kept, uris.labelRange, cellTexts(cells.texts, ref))
  return [
    value('c:idx', s.number),
    value('c:order', writing.order.get(s.number) ?? s.number),
    name,
    s.look,
    s.marker,
    ...points,
    s.labels === undefined ? undefined : labelElement(s.labels, s.number, indexOf, keys.length, ref !== undefined),
    rule.smooth ? value('c:smooth', s.smooth) : undefined,
    ...kept,
  ]
}
function lineElement(s: Line, rule: KindRule, rows: Rows, writing: Writing): Element {
  const labels = s.ownLabels ?? labelData(rows.labels, writing.labels ?? rows.labels.from, s.besideLabels)
  return assembled(rule.series, 'c:ser', [
    ...common(s, rule, rows.keys, writing),
    labels,
    numberData('c:val', s.values, writing.refs?.get(s.number)?.values ?? s.values.from),
  ])
}
function dotsElement(s: Dots, rule: KindRule, writing: Writing): Element {
  const refs = writing.refs?.get(s.number),
    words = holdsWords(s.x.values)
  const x = words
    ? textData('c:xVal', s.x.values, refs?.x ?? s.x.from, s.x.kept)
    : numberData('c:xVal', s.x, refs?.x ?? s.x.from)
  return assembled(rule.series, 'c:ser', [
    ...common(s, rule, s.keys, writing),
    x,
    numberData('c:yVal', s.y, refs?.values ?? s.y.from),
    s.size === undefined ? undefined : numberData('c:bubbleSize', s.size, refs?.size ?? s.size.from),
  ])
}
const stacks: Readonly<Record<Group['stack'], string>> = {
  none: 'standard',
  stacked: 'stacked',
  percent: 'percentStacked',
}
function groupElement(g: Group, rows: Rows, writing: Writing): Element {
  const rule = ruleOf(g),
    bars = g.kind === 'column' || g.kind === 'bar'
  return joinedGroup(
    assembled(rule.element, rule.element, [
      bars ? value('c:barDir', g.kind === 'bar' ? 'bar' : 'col') : undefined,
      isRound(g) || isStock(g.kind)
        ? undefined
        : value('c:grouping', bars && g.stack === 'none' ? 'clustered' : stacks[g.stack]),
      isStock(g.kind) ? undefined : value('c:varyColors', g.varied),
      ...g.series.map((s) =>
        lineElement(g.kind === 'bar' ? { ...s, kept: directedErrors(s.kept, undefined) } : s, rule, rows, writing),
      ),
      g.gap === undefined ? undefined : value('c:gapWidth', g.gap),
      g.overlap === undefined ? undefined : value('c:overlap', g.overlap),
      ...g.kept,
    ]),
    g.on,
  )
}
function joinedGroup(group: Element, on: 'first' | 'second'): Element {
  const last = group.children.filter((c) => typeof c !== 'string' && c.name === 'c:extLst'),
    joined = joinedTo(
      withChildren(
        group,
        group.children.filter((c) => !last.includes(c)),
      ),
      on,
    )
  return withChildren(joined, [...joined.children, ...last])
}
function plotElements(spec: ChartSpec, writing: Writing): readonly Element[] {
  const { plot } = spec
  switch (plot.kind) {
    case 'axes':
      return [
        ...plot.groups.map((g) => groupElement(g, plot.rows, writing)),
        ...axesElements(plot.first, 'first', plot.second !== undefined),
        ...(plot.second === undefined ? [] : axesElements(plot.second, 'second')),
      ]
    case 'dots': {
      const rule = plot.sized ? kindRules.bubble : kindRules.dots
      const group = assembled(rule.element, rule.element, [
        plot.sized ? undefined : value('c:scatterStyle', plot.style),
        value('c:varyColors', plot.varied),
        ...plot.series.map((s) => dotsElement({ ...s, kept: directedErrors(s.kept, 'y') }, rule, writing)),
        plot.scale === undefined ? undefined : value('c:bubbleScale', plot.scale),
        ...plot.kept,
      ])
      return [joinedGroup(group, 'first'), ...axesElements(plot.first, 'first')]
    }
    case 'blocks':
      return []
    case 'pie':
    case 'rings': {
      const rule = plot.kind === 'pie' ? kindRules.pie : kindRules.rings
      return [
        assembled(rule.element, rule.element, [
          value('c:varyColors', plot.varied),
          ...linesOf(spec).map((s) => lineElement(s, rule, plot.rows, writing)),
          value('c:firstSliceAng', plot.turned),
          plot.kind === 'rings' ? value('c:holeSize', plot.hole === 0 ? 1 : plot.hole) : undefined,
          ...plot.kept,
        ]),
      ]
    }
  }
}
const legendSides: Readonly<Record<Legend['side'], string>> = {
  right: 'r',
  left: 'l',
  top: 't',
  bottom: 'b',
  corner: 'tr',
}
function legendElement(legend: Legend, order: ReadonlyMap<number, number>): Element {
  const entries = legend.leftOut
    .map((n) => order.get(n))
    .filter((i) => i !== undefined)
    .sort((a, b) => a - b)
    .map((i) => element('c:legendEntry', {}, [value('c:idx', i), value('c:delete', true)]))
  return assembled('c:legend', 'c:legend', [
    value('c:legendPos', legendSides[legend.side]),
    ...entries,
    legend.layout,
    value('c:overlay', legend.overlay),
    legend.look,
    legend.words,
    ...legend.kept,
  ])
}
const blankWords: Readonly<Record<ChartSpec['blanks'], string>> = { gap: 'gap', zero: 'zero', joined: 'span' }

export function writeChart(chart: Chart): Element {
  const { spec } = chart
  if (spec.plot.kind === 'blocks') return writeBlocks(spec, spec.plot)
  const order = new Map(seriesOf(spec).map((s, i) => [s.number, i])),
    layout = spec.source.kind === 'table' ? layoutOf(spec, spec.source) : undefined
  const writing: Writing = { refs: layout?.series, labels: layout?.labels, order }
  const plotArea = element('c:plotArea', {}, [
    spec.layout ?? element('c:layout'),
    ...plotElements(spec, writing),
    spec.table,
    spec.plotLook,
    ...spec.keptInPlot,
  ])
  const inside = assembled('c:chart', 'c:chart', [
    spec.title === undefined ? undefined : titleElement(spec.title),
    value('c:autoTitleDeleted', spec.titleGone),
    plotArea,
    spec.legend === undefined ? undefined : legendElement(spec.legend, order),
    value('c:plotVisOnly', spec.onlyVisible),
    value('c:dispBlanksAs', blankWords[spec.blanks]),
    ...spec.keptInside,
  ])
  const outside = putExtension(spec.keptOutside, uris.ours, memoryElement(spec))
  return declared(
    assembled('c:chartSpace', 'c:chartSpace', [
      value('c:date1904', spec.from1904),
      inside,
      spec.look,
      spec.words,
      ...outside,
    ]),
    spec.prefixes,
  )
}
