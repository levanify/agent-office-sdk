import {
  attribute,
  child,
  childrenOf,
  element,
  elementsOf,
  everyElement,
  mapElements,
  withAttributes,
  withChildren,
  type Element,
} from '@office/ooxml'
import { groupsByRow, numbersIn, type BlockNumbers } from './block-numbers.ts'
import { ourExtension } from './block-shell.ts'
import { numberIn } from './assembled.ts'
import { uris } from './chart-rules.data.ts'
import { extension } from './extensions.ts'
import { largest } from './largest.ts'
import { readMemory } from './memory.ts'
import { styledPoints } from './read-series.ts'

const marks: ReadonlySet<string> = new Set(['c:dPt', 'c:dLbl', 'cx:dataPt', 'cx:dataLabel', 'cx:dataLabelHidden']),
  lists: ReadonlySet<string> = new Set(['c15:dlblRangeCache', 'ao:texts']),
  dotted: ReadonlySet<string> = new Set(['c:scatterChart', 'c:bubbleChart'])
const data: ReadonlySet<string> = new Set(['c:cat', 'c:val', 'c:xVal', 'c:yVal', 'c:bubbleSize']),
  everyRow = 'all'
export const onlySeries = 'only'
const newer = 'cx:chartSpace',
  isSeries = (name: string): boolean => name === 'c:ser' || name === 'cx:series',
  isGroup = (name: string): boolean => name.endsWith('Chart') || name === 'cx:plotAreaRegion'
const seriesOfGroup = (g: Element): readonly Element[] => elementsOf(g).filter((e) => isSeries(e.name))
const groupsIn = (tree: Element): readonly Element[] => {
  if (tree.name === newer) return childrenOf(child(child(tree, 'cx:chart'), 'cx:plotArea'), 'cx:plotAreaRegion')
  const area = child(child(tree, 'c:chart'), 'c:plotArea')
  return area === undefined ? [] : elementsOf(area).filter((e) => e.name.endsWith('Chart'))
}
const savedCount = (e: Element): number =>
  largest(
    elementsOf(e)
      .filter((d) => data.has(d.name))
      .flatMap((d) =>
        elementsOf(d).map((held) => {
          const cache = elementsOf(held).find((x) => x.name.endsWith('Cache')) ?? held
          return (
            numberIn(cache, 'c:ptCount') ??
            largest(childrenOf(cache, 'c:pt').map((p) => Number(attribute(p, 'idx')) + 1))
          )
        }),
      ),
  )
const pointsIn = (e: Element): number => {
  const saved = savedCount(e)
  return saved > 0 ? saved : styledPoints(e)
}
export type RowsOfSeries = ReadonlyMap<string, readonly number[]>
const seriesId = (e: Element): string =>
  e.name === 'cx:series' ? onlySeries : (attribute(child(e, 'c:idx'), 'val') ?? '')
const savedRows = (tree: Element): number =>
  largest(
    [...everyElement(child(tree, 'cx:chartData') ?? tree)]
      .filter((e) => e.name === 'cx:lvl')
      .map((e) => Number(attribute(e, 'ptCount') ?? 0)),
  )
export function rowsIn(tree: Element): RowsOfSeries {
  if (tree.name === newer) {
    const rows = readMemory(ourExtension(tree)).rows(savedRows(tree))
    return new Map(
      groupsIn(tree)
        .flatMap(seriesOfGroup)
        .map((e) => [seriesId(e), rows]),
    )
  }
  const memory = readMemory(extension(child(tree, 'c:extLst'), uris.ours)),
    groups = groupsIn(tree),
    all = groups.flatMap((g) => seriesOfGroup(g).map((e) => ({ e, own: dotted.has(g.name) }))),
    rows = memory.rows(largest(all.map(({ e }) => pointsIn(e))))
  return new Map(all.map(({ e, own }) => [seriesId(e), own ? memory.points(Number(seriesId(e)), pointsIn(e)) : rows]))
}
export const sameRows = (a: RowsOfSeries, b: RowsOfSeries): boolean =>
  a.size === b.size &&
  [...a].every(([series, rows]) => {
    const other = b.get(series)
    return other !== undefined && other.length === rows.length && rows.every((row, i) => row === other[i])
  })

type Move = (index: number) => number | undefined
const numberedId = /^(\{[0-9a-f]{8}-0000-4000-8000-)([0-9a-f]{12})(\})$/i
function markAt(e: Element, move: Move): readonly Element[] {
  const index = indexOf(e),
    next = move(index)
  if (next === undefined) return []
  if (next === index) return [e]
  if (e.name.startsWith('cx:')) return [withAttributes(e, { idx: next })]
  const placed = withChildren(
    e,
    e.children.map((c) => (typeof c !== 'string' && c.name === 'c:idx' ? withAttributes(c, { val: next }) : c)),
  )
  return [
    next < 0
      ? placed
      : mapElements(placed, (x) => {
          const [, before, number, after] = x.name === 'a:fld' ? (numberedId.exec(attribute(x, 'id') ?? '') ?? []) : []
          return before === undefined || after === undefined || Number.parseInt(number ?? '', 16) !== index
            ? x
            : withAttributes(x, { id: `${before}${next.toString(16).padStart(12, '0')}${after}` })
        }),
  ]
}
const indexOf = (e: Element): number =>
    Number(e.name.startsWith('cx:') ? attribute(e, 'idx') : attribute(child(e, 'c:idx'), 'val')),
  rankOf = (e: Element): number => (e.name === 'cx:dataLabelHidden' ? 1 : 0)
function inOrder(list: readonly Element[]): readonly Element[] {
  const first = list.findIndex((e) => marks.has(e.name))
  return first < 0
    ? list
    : [
        ...list.slice(0, first),
        ...list
          .filter((e) => marks.has(e.name))
          .sort((a, b) => (rankOf(a) === rankOf(b) ? indexOf(a) - indexOf(b) : rankOf(a) - rankOf(b))),
        ...list.slice(first).filter((e) => !marks.has(e.name)),
      ]
}
interface Moving {
  readonly move: Move
  readonly count: (said: string | undefined) => string | number | undefined
  readonly sorts: boolean
}
function listAt(e: Element, { move, count, sorts }: Moving): Element {
  const points = childrenOf(e, 'c:pt').flatMap((p): readonly Element[] => {
    const next = move(Number(attribute(p, 'idx')))
    return next === undefined ? [] : [withAttributes(p, { idx: next })]
  })
  return withChildren(e, [
    element('c:ptCount', { val: count(attribute(child(e, 'c:ptCount'), 'val')) }),
    ...(sorts ? points.sort((a, b) => Number(attribute(a, 'idx')) - Number(attribute(b, 'idx'))) : points),
  ])
}
function seriesAt(e: Element, moving: Moving): Element {
  const list = (all: readonly Element[]): readonly Element[] => {
    const next = all.flatMap((x) => (marks.has(x.name) ? markAt(x, moving.move) : [x]))
    return moving.sorts ? inOrder(next) : next
  }
  return withChildren(
    e,
    list(elementsOf(e)).map((c) =>
      c.name === 'c:dLbls' || c.name === 'cx:dataLabels'
        ? withChildren(c, list(elementsOf(c)))
        : c.name === 'c:extLst'
          ? mapElements(c, (x) => (lists.has(x.name) ? listAt(x, moving) : x))
          : c,
    ),
  )
}
const marked = (e: Element): boolean =>
  elementsOf(e).some(
    (c) =>
      c.name === 'c:dPt' ||
      c.name === 'cx:dataPt' ||
      (c.name === 'cx:dataLabels' && elementsOf(c).some((x) => marks.has(x.name))) ||
      (c.name === 'c:dLbls' && child(c, 'c:dLbl') !== undefined) ||
      (c.name === 'c:extLst' && [...everyElement(c)].some((x) => lists.has(x.name))),
  )
function withMarks(tree: Element, moving: (series: string) => Moving): Element {
  const inside = (parent: Element, name: (n: string) => boolean, change: (e: Element) => Element): Element =>
    withChildren(
      parent,
      parent.children.map((c) => (typeof c !== 'string' && name(c.name) ? change(c) : c)),
    )
  return groupsIn(tree).some((g) => seriesOfGroup(g).some(marked))
    ? inside(
        tree,
        (n) => n === 'c:chart' || n === 'cx:chart',
        (chart) =>
          inside(
            chart,
            (n) => n === 'c:plotArea' || n === 'cx:plotArea',
            (area) =>
              inside(area, isGroup, (g) =>
                inside(g, isSeries, (s) => (marked(s) ? seriesAt(s, moving(seriesId(s))) : s)),
              ),
          ),
      )
    : tree
}

const groupSpan = 4_294_967_296,
  folded = (key: number): number => key % groupSpan
function blocksIn(tree: Element, rows: RowsOfSeries): BlockNumbers | undefined {
  const series = groupsIn(tree).flatMap(seriesOfGroup)[0],
    id = attribute(child(series, 'cx:dataId'), 'val'),
    data = childrenOf(child(tree, 'cx:chartData'), 'cx:data').find((d) => attribute(d, 'id') === id)
  return tree.name === newer ? numbersIn(series, data, rows.get(onlySeries) ?? []) : undefined
}
function toKeys({ ofRow, groups }: BlockNumbers, keys: readonly number[]): Move {
  const known = new Map([
    ...ofRow.map((number, row) => [number, keys[row] ?? row] as const),
    ...groups.map(
      (g) =>
        [
          g.number,
          g.path.length * groupSpan + g.keys.reduce((least, key) => Math.min(least, folded(key)), groupSpan - 1),
        ] as const,
    ),
  ])
  return (number) => known.get(number) ?? -1 - number
}
function groupPlaces(blocks: BlockNumbers | undefined): Move {
  const at = groupsByRow((blocks?.groups ?? []).map((g) => ({ ...g, keys: g.keys.map(folded) })))
  return (key) => at(Math.floor(key / groupSpan), folded(key))?.number
}

export function byRow(tree: Element, rows: RowsOfSeries, sorts = false): Element {
  const blocks = blocksIn(tree, rows)
  return withMarks(tree, (series) => {
    const keys = rows.get(series) ?? []
    return {
      sorts,
      move: blocks === undefined ? (i) => keys[i] ?? -1 - i : toKeys(blocks, keys),
      count: (said) => (Number(said) === keys.length ? everyRow : said),
    }
  })
}
export function byPlace(tree: Element, before: RowsOfSeries, touched: boolean): Element {
  const rows = rowsIn(tree),
    blocks = blocksIn(tree, rows),
    ofGroup = groupPlaces(blocks),
    sorts = touched || !sameRows(before, rows)
  return withMarks(tree, (series) => {
    const keys = rows.get(series) ?? [],
      count = blocks?.count ?? keys.length,
      place = new Map(keys.map((key, i) => [key, blocks === undefined ? i : blocks.ofRow[i]]))
    return {
      sorts,
      move: (key) =>
        key < 0 ? (-1 - key < count ? undefined : -1 - key) : place.has(key) ? place.get(key) : ofGroup(key),
      count: (said) => (said === everyRow ? keys.length : said),
    }
  })
}
export const marksGone = (tree: Element, series: string, piece: Element): boolean => {
  const rows = new Set((rowsIn(tree).get(series) ?? []).flatMap((key) => [key, folded(key)]))
  return [...everyElement(piece)].some(
    (e) => marks.has(e.name) && indexOf(e) >= 0 && !rows.has(indexOf(e)) && !rows.has(folded(indexOf(e))),
  )
}
