import { attribute, child, childrenOf, element, elementsOf, everyElement, mapElements, withAttributes, withChildren, type Element } from '@office/ooxml'
import { numberIn } from './assembled.ts'
import { uris } from './chart-rules.data.ts'
import { extension } from './extensions.ts'
import { largest } from './largest.ts'
import { readMemory } from './memory.ts'
import { styledPoints } from './read-series.ts'

const marks: ReadonlySet<string> = new Set(['c:dPt', 'c:dLbl']), lists: ReadonlySet<string> = new Set(['c15:dlblRangeCache', 'ao:texts']), dotted: ReadonlySet<string> = new Set(['c:scatterChart', 'c:bubbleChart'])
const data: ReadonlySet<string> = new Set(['c:cat', 'c:val', 'c:xVal', 'c:yVal', 'c:bubbleSize']), everyRow = 'all'
const groupsIn = (tree: Element): readonly Element[] => { const area = child(child(tree, 'c:chart'), 'c:plotArea'); return area === undefined ? [] : elementsOf(area).filter((e) => e.name.endsWith('Chart')) }
const savedCount = (e: Element): number => largest(elementsOf(e).filter((d) => data.has(d.name)).flatMap((d) => elementsOf(d).map((held) => {
  const cache = elementsOf(held).find((x) => x.name.endsWith('Cache')) ?? held
  return numberIn(cache, 'c:ptCount') ?? largest(childrenOf(cache, 'c:pt').map((p) => Number(attribute(p, 'idx')) + 1))
})))
const pointsIn = (e: Element): number => { const saved = savedCount(e); return saved > 0 ? saved : styledPoints(e) }
export type RowsOfSeries = ReadonlyMap<string, readonly number[]>
const seriesId = (e: Element): string => attribute(child(e, 'c:idx'), 'val') ?? ''
export function rowsIn(tree: Element): RowsOfSeries {
  const memory = readMemory(extension(child(tree, 'c:extLst'), uris.ours)), groups = groupsIn(tree), all = groups.flatMap((g) => childrenOf(g, 'c:ser').map((e) => ({ e, own: dotted.has(g.name) }))), rows = memory.rows(largest(all.map(({ e }) => pointsIn(e))))
  return new Map(all.map(({ e, own }) => [seriesId(e), own ? memory.points(Number(seriesId(e)), pointsIn(e)) : rows]))
}
export const sameRows = (a: RowsOfSeries, b: RowsOfSeries): boolean => a.size === b.size && [...a].every(([series, rows]) => { const other = b.get(series); return other !== undefined && other.length === rows.length && rows.every((row, i) => row === other[i]) })

type Move = (index: number) => number | undefined
const numberedId = /^(\{[0-9a-f]{8}-0000-4000-8000-)([0-9a-f]{12})(\})$/i
function markAt(e: Element, move: Move): readonly Element[] {
  const index = Number(attribute(child(e, 'c:idx'), 'val')), next = move(index)
  if (next === undefined) return []
  if (next === index) return [e]
  const placed = withChildren(e, e.children.map((c) => (typeof c !== 'string' && c.name === 'c:idx' ? withAttributes(c, { val: next }) : c)))
  return [next < 0 ? placed : mapElements(placed, (x) => {
    const [, before, number, after] = x.name === 'a:fld' ? numberedId.exec(attribute(x, 'id') ?? '') ?? [] : []
    return before === undefined || after === undefined || Number.parseInt(number ?? '', 16) !== index ? x : withAttributes(x, { id: `${before}${next.toString(16).padStart(12, '0')}${after}` })
  })]
}
const indexOf = (e: Element): number => Number(attribute(child(e, 'c:idx'), 'val'))
function inOrder(list: readonly Element[]): readonly Element[] {
  const first = list.findIndex((e) => marks.has(e.name))
  return first < 0 ? list : [...list.slice(0, first), ...list.filter((e) => marks.has(e.name)).sort((a, b) => indexOf(a) - indexOf(b)), ...list.slice(first).filter((e) => !marks.has(e.name))]
}
interface Moving { readonly move: Move; readonly count: (said: string | undefined) => string | number | undefined; readonly sorts: boolean }
function listAt(e: Element, { move, count, sorts }: Moving): Element {
  const points = childrenOf(e, 'c:pt').flatMap((p): readonly Element[] => { const next = move(Number(attribute(p, 'idx'))); return next === undefined ? [] : [withAttributes(p, { idx: next })] })
  return withChildren(e, [element('c:ptCount', { val: count(attribute(child(e, 'c:ptCount'), 'val')) }), ...(sorts ? points.sort((a, b) => Number(attribute(a, 'idx')) - Number(attribute(b, 'idx'))) : points)])
}
function seriesAt(e: Element, moving: Moving): Element {
  const list = (all: readonly Element[]): readonly Element[] => { const next = all.flatMap((x) => (marks.has(x.name) ? markAt(x, moving.move) : [x])); return moving.sorts ? inOrder(next) : next }
  return withChildren(e, list(elementsOf(e)).map((c) => (c.name === 'c:dLbls' ? withChildren(c, list(elementsOf(c))) : c.name === 'c:extLst' ? mapElements(c, (x) => (lists.has(x.name) ? listAt(x, moving) : x)) : c)))
}
const marked = (e: Element): boolean => elementsOf(e).some((c) => c.name === 'c:dPt' || (c.name === 'c:dLbls' && child(c, 'c:dLbl') !== undefined) || (c.name === 'c:extLst' && [...everyElement(c)].some((x) => lists.has(x.name))))
function withMarks(tree: Element, moving: (series: string) => Moving): Element {
  const inside = (parent: Element, name: (n: string) => boolean, change: (e: Element) => Element): Element => withChildren(parent, parent.children.map((c) => (typeof c !== 'string' && name(c.name) ? change(c) : c)))
  return groupsIn(tree).some((g) => childrenOf(g, 'c:ser').some(marked)) ? inside(tree, (n) => n === 'c:chart', (chart) => inside(chart, (n) => n === 'c:plotArea', (area) => inside(area, (n) => n.endsWith('Chart'), (g) => inside(g, (n) => n === 'c:ser', (s) => (marked(s) ? seriesAt(s, moving(seriesId(s))) : s))))) : tree
}

export function byRow(tree: Element, rows: RowsOfSeries, sorts = false): Element {
  return withMarks(tree, (series) => { const keys = rows.get(series) ?? []; return { sorts, move: (i) => keys[i] ?? -1 - i, count: (said) => (Number(said) === keys.length ? everyRow : said) } })
}
export function byPlace(tree: Element, before: RowsOfSeries, touched: boolean): Element {
  const rows = rowsIn(tree), sorts = touched || !sameRows(before, rows)
  return withMarks(tree, (series) => {
    const keys = rows.get(series) ?? [], place = new Map(keys.map((key, i) => [key, i]))
    return { sorts, move: (key) => (key < 0 ? (-1 - key < keys.length ? undefined : -1 - key) : place.get(key)), count: (said) => (said === everyRow ? keys.length : said) }
  })
}
export const marksGone = (tree: Element, series: string, piece: Element): boolean => {
  const rows = new Set(rowsIn(tree).get(series) ?? [])
  return [...everyElement(piece)].some((e) => marks.has(e.name) && indexOf(e) >= 0 && !rows.has(indexOf(e)))
}
