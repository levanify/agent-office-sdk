import { isRefusal } from '@office/core'
import { attribute, child, childrenOf, element, elementsOf, everyElement, textOf, type Element } from '@office/ooxml'
import { faultIn } from './assembled.ts'
import { readBlockLabels } from './block-labels.ts'
import { blockKindOf } from './block-rules.ts'
import { ourExtension, renamed, shellOf, sizeWord } from './block-shell.ts'
import { limits } from './chart-rules.data.ts'
import { makeChart, type Chart } from './chart.ts'
import type { BlockKind, ChartSpec, Legend, Line, Rows, Title, Value } from './chart-spec.ts'
import { makeTitle } from './defaults.ts'
import { largest } from './largest.ts'
import { undeclared } from './extensions.ts'
import { orders } from './element-order.data.ts'
import { paragraphsOf, richText } from './looks.ts'
import { readMemory, usualNext, type Memory } from './memory.ts'
import { asTable, cellsIn } from './table-place.ts'

export type OpenedBlocks =
  { readonly kind: 'editable'; readonly chart: Chart } | { readonly kind: 'kept'; readonly why: string }
export const newerKind = 'It is one of the newer kinds that Office 2016 added'
const kept = (why: string): OpenedBlocks => ({ kind: 'kept', why })
const yes = (text: string | undefined): boolean => text === '1' || text === 'true'

interface Found {
  readonly drawn: BlockKind
  readonly chart: Element
  readonly region: Element
  readonly series: Element
  readonly numbers: Element
  readonly texts: Element | undefined
}
function foundIn(space: Element): Found | undefined {
  const chart = child(space, 'cx:chart'),
    region = child(child(chart, 'cx:plotArea'), 'cx:plotAreaRegion'),
    all = childrenOf(region, 'cx:series'),
    [series] = all,
    sets = childrenOf(child(space, 'cx:chartData'), 'cx:data'),
    [data] = sets,
    drawn = blockKindOf(attribute(series, 'layoutId'))
  if (chart === undefined || region === undefined || series === undefined || data === undefined) return undefined
  if (all.length > 1 || sets.length > 1 || yes(attribute(series, 'hidden')) || drawn === undefined) return undefined
  const numbers = childrenOf(data, 'cx:numDim'),
    texts = childrenOf(data, 'cx:strDim'),
    [number] = numbers,
    [text] = texts
  if (number === undefined || numbers.length > 1 || texts.length > 1) return undefined
  if (attribute(number, 'type') !== sizeWord(drawn) || (text !== undefined && attribute(text, 'type') !== 'cat'))
    return undefined
  return attribute(child(series, 'cx:dataId'), 'val') === attribute(data, 'id')
    ? { drawn, chart, region, series, numbers: number, texts: text }
    : undefined
}
function strangeIn(space: Element, { chart, series, numbers, texts }: Found): string | undefined {
  for (const e of everyElement(space)) {
    if (!e.name.startsWith('cx:') || orders[e.name] === undefined) continue
    const fault = faultIn(e.name, elementsOf(e))
    if (fault !== undefined) return fault
    if (/^cx:data(Pt|Label)$/.test(e.name) && child(e, 'cx:extLst') !== undefined)
      return 'newer content on one of its points'
  }
  const reads = [...everyElement(space)].filter((e) => /^c[\dx]*:(f|nf|sqref)$/.test(e.name)),
    known = [
      child(numbers, 'cx:f'),
      child(texts, 'cx:f'),
      ...[series, child(chart, 'cx:title')].map((e) => child(child(child(e, 'cx:tx'), 'cx:txData'), 'cx:f')),
    ]
  if (reads.some((e) => !known.includes(e))) return 'more that reads cells'
  return child(child(series, 'cx:tx'), 'cx:rich') === undefined ? undefined : 'a series name with its own style'
}

function levelsIn(dim: Element | undefined, count: number): readonly (readonly (string | null)[])[] {
  return childrenOf(dim, 'cx:lvl').map((lvl) => {
    const points = new Map(childrenOf(lvl, 'cx:pt').map((p) => [Number(attribute(p, 'idx')), textOf(p)]))
    return Array.from({ length: count }, (_, i) => points.get(i) ?? null)
  })
}
const asNumber = (text: string | null): Value => {
  const n = text === null || text.trim() === '' ? Number.NaN : Number(text)
  return Number.isFinite(n) ? n : null
}
const cellsOf = (dim: Element | undefined): string | undefined => {
  const from = child(dim, 'cx:f')
  return from === undefined ? undefined : textOf(from)
}
function placesIn({ numbers, series }: Found): number {
  const cells = cellsIn(cellsOf(numbers)),
    styled = childrenOf(series, 'cx:dataPt').map((p) => Number(attribute(p, 'idx')) + 1),
    long = cells === undefined ? 1 : Math.max(cells.lastRow - cells.row, cells.lastColumn - cells.column) + 1
  return largest([long, ...styled])
}
function countOf(found: Found, followed: boolean): number | undefined {
  const { numbers, texts } = found
  if (followed && childrenOf(numbers, 'cx:lvl').length === 0 && cellsOf(numbers) !== undefined)
    return Math.min(limits.points, placesIn(found))
  const levels = [...childrenOf(numbers, 'cx:lvl'), ...childrenOf(texts, 'cx:lvl')],
    counts = levels.map((lvl) => Number(attribute(lvl, 'ptCount'))),
    last = levels.flatMap((lvl) => childrenOf(lvl, 'cx:pt').map((p) => Number(attribute(p, 'idx')) + 1)),
    most = counts.reduce((a, b) => Math.max(a, b), 0)
  return [...counts, ...last].every((n) => Number.isInteger(n) && n >= 0) &&
    most <= limits.points &&
    last.every((n) => n <= most) &&
    childrenOf(numbers, 'cx:lvl').length <= 1
    ? most
    : undefined
}

function readTitle(e: Element | undefined): Title | undefined {
  if (e === undefined) return undefined
  const tx = child(e, 'cx:tx'),
    data = child(tx, 'cx:txData'),
    words = renamed(child(e, 'cx:txPr'), 'c:txPr'),
    from = cellsOf(data),
    rich = renamed(child(tx, 'cx:rich'), 'c:rich'),
    text = rich === undefined ? textOf(child(data, 'cx:v')) : paragraphsOf(rich),
    own =
      rich ??
      (from !== undefined || text === ''
        ? undefined
        : words !== undefined && paragraphsOf(words) === text
          ? renamed(words, 'c:rich')
          : richText(text, words))
  return {
    text,
    from,
    rich: own,
    overlay: yes(attribute(e, 'overlay')),
    look: renamed(child(e, 'cx:spPr'), 'c:spPr'),
    words: rich === undefined && own !== undefined ? undefined : words,
    layout: attribute(e, 'align') === 'min' ? makeTitle('', {}, true).layout : undefined,
  }
}
function readLegend(e: Element | undefined): Legend | undefined {
  if (e === undefined) return undefined
  const side = attribute(e, 'pos')
  return {
    side:
      side === 'l'
        ? 'left'
        : side === 't'
          ? 'top'
          : side === 'b'
            ? 'bottom'
            : attribute(e, 'align') === 'min'
              ? 'corner'
              : 'right',
    overlay: yes(attribute(e, 'overlay')),
    leftOut: [],
    look: renamed(child(e, 'cx:spPr'), 'c:spPr'),
    words: renamed(child(e, 'cx:txPr'), 'c:txPr'),
    kept: [],
  }
}
function readLine({ series, numbers, drawn }: Found, rows: Rows, { looks, errors }: Memory): Line {
  const name = child(child(series, 'cx:tx'), 'cx:txData'),
    number = Number(attribute(series, 'formatIdx') ?? 0),
    count = rows.keys.length
  const own = Number.isInteger(number) && number >= 0 && number < limits.series ? number : 0
  return {
    number: own,
    name: name === undefined ? undefined : { text: textOf(child(name, 'cx:v')), from: cellsOf(name) },
    values: {
      values: (levelsIn(numbers, count)[0] ?? Array.from({ length: count }, () => null)).map(
        (v, i) => asNumber(v) ?? errors.get(i) ?? null,
      ),
      from: cellsOf(numbers),
      format: attribute(child(numbers, 'cx:lvl'), 'formatCode') ?? 'General',
    },
    look: renamed(child(series, 'cx:spPr'), 'c:spPr'),
    smooth: false,
    points: childrenOf(series, 'cx:dataPt').flatMap((p) => {
      const key = rows.keys[Number(attribute(p, 'idx'))],
        look = child(p, 'cx:spPr')
      return key === undefined || look === undefined ? [] : [{ key, parts: [renamed(look, 'c:spPr')] }]
    }),
    labels: readBlockLabels(child(series, 'cx:dataLabels'), rows.keys, [drawn === 'funnel' ? 'value' : 'category']),
    before: looks.get(own),
    kept: [],
  }
}
const workbookPointer = (e: Element | undefined): readonly Element[] =>
  e === undefined
    ? []
    : [
        element('c:externalData', { 'r:id': attribute(e, 'r:id') }, [
          element('c:autoUpdate', { val: attribute(e, 'cx:autoUpdate') ?? attribute(e, 'autoUpdate') ?? '0' }),
        ]),
      ]

export function readBlocks(root: Element, onSheet = false): OpenedBlocks {
  const { tree, prefixes, clash } = undeclared(root)
  if (clash) return kept('Its file uses one short name for two things')
  const found = foundIn(tree),
    strange = found === undefined ? undefined : strangeIn(tree, found),
    pointer = workbookPointer(child(child(tree, 'cx:chartData'), 'cx:externalData')),
    count = found === undefined ? undefined : countOf(found, onSheet && pointer.length === 0)
  if (found === undefined) return kept(newerKind)
  if (strange !== undefined) return kept(`Its file holds something that we do not edit: ${strange}`)
  if (count === undefined || count === 0) return kept('Its file holds no saved numbers')
  const memory = readMemory(ourExtension(tree)),
    held = levelsIn(found.texts, count),
    levels =
      held.length === 0 && cellsOf(found.texts) !== undefined ? [Array.from({ length: count }, () => null)] : held,
    rows: Rows = {
      keys: memory.rows(count),
      labels:
        found.texts === undefined || levels.length === 0
          ? { kind: 'none', levels: [] }
          : { kind: levels.length === 1 ? 'text' : 'levels', levels, from: cellsOf(found.texts) },
    },
    plot: ChartSpec['plot'] = {
      kind: 'blocks',
      drawn: found.drawn,
      rows,
      series: [readLine(found, rows, memory)],
      shell: shellOf(tree),
      kept: [],
    },
    usual = usualNext({ plot }),
    title = readTitle(child(found.chart, 'cx:title'))
  const spec: ChartSpec = {
    plot,
    title,
    titleGone: title === undefined,
    legend: readLegend(child(found.chart, 'cx:legend')),
    plotLook: renamed(child(child(found.region, 'cx:plotSurface'), 'cx:spPr'), 'c:spPr'),
    look: renamed(child(tree, 'cx:spPr'), 'c:spPr'),
    words: renamed(child(tree, 'cx:txPr'), 'c:txPr'),
    blanks: 'gap',
    onlyVisible: true,
    from1904: false,
    source: { kind: 'placed' },
    straights: [],
    nextSeries: Math.max(usual.series, memory.next?.series ?? 0),
    nextRow: Math.max(usual.row, memory.next?.row ?? 0),
    keptOutside: pointer,
    keptInside: [],
    keptInPlot: [],
    prefixes,
  }
  const checked = makeChart(pointer.length === 0 ? spec : asTable(spec))
  return isRefusal(checked)
    ? kept(`Its file holds something that does not fit: ${checked.message}`)
    : { kind: 'editable', chart: checked }
}
