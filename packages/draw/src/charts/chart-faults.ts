import {
  attribute,
  child,
  childrenOf,
  elementsOf,
  readXml,
  textOf,
  writeXml,
  wrongNumber,
  type Element,
} from '@office/ooxml'
import type { ChartFiles } from './chart-files.ts'
import { orderOf, standsOnce } from './assembled.ts'
import { besideDeleted, eitherOr, orders } from './element-order.data.ts'
import { blockFaults } from './block-faults.ts'
import { agree, readWorkbook } from './embedded-workbook.ts'
import { largest } from './largest.ts'
import { cellsIn } from './table-place.ts'

const seriesOrders: ReadonlyMap<string, string> = new Map([
  ['c:areaChart', 'area series'],
  ['c:lineChart', 'line series'],
  ['c:barChart', 'bar series'],
  ['c:radarChart', 'radar series'],
  ['c:stockChart', 'line series'],
  ['c:pieChart', 'pie series'],
  ['c:doughnutChart', 'pie series'],
  ['c:scatterChart', 'dots series'],
  ['c:bubbleChart', 'bubble series'],
])
const withText: ReadonlySet<string> = new Set([
  'a:t',
  'c:v',
  'c:f',
  'c:separator',
  'c:formatCode',
  'c15:f',
  'c15:sqref',
])
const val = (e: Element | undefined, name: string): string | undefined => attribute(child(e, name), 'val')
const doubled = (list: readonly (string | undefined)[]): boolean => new Set(list).size !== list.length

function* orderFaults(e: Element, parent: string): Generator<string> {
  const owner = e.name === 'c:ser' ? (seriesOrders.get(parent) ?? '') : e.name === 'c:rich' ? 'c:txPr' : e.name,
    order = orders[owner] === undefined ? undefined : orderOf(owner),
    wrong = wrongNumber(e),
    names = elementsOf(e).map((c) => c.name)
  if (wrong !== undefined) yield wrong
  if (order !== undefined) {
    const ranks = names.map((n) => order.indexOf(n))
    for (const [i, rank] of ranks.entries())
      if (rank < 0 && !names[i]?.startsWith('mc:')) yield `${names[i]} does not belong in ${e.name}`
    if (ranks.some((r, i) => r < (ranks[i - 1] ?? -1))) yield `${e.name} has its parts in the wrong order`
    const single = names.filter((n) => standsOnce(owner, n))
    if (doubled(single)) yield `${e.name} states something twice`
    for (const set of eitherOr)
      if (set.filter((n) => names.includes(n)).length > 1) yield `${e.name} has both of ${set.join(', ')}`
    if (e.name.startsWith('c:dLbl') && val(e, 'c:delete') === '1' && names.some((n) => !besideDeleted.has(n)))
      yield `${e.name} is deleted and still says how it looks`
  }
  if (
    !withText.has(e.name) &&
    e.name.startsWith('c:') &&
    e.children.some((c) => typeof c === 'string' && c.trim() !== '')
  )
    yield `${e.name} holds text`
  for (const c of elementsOf(e)) yield* orderFaults(c, e.name)
}
interface Cache {
  readonly from: string | undefined
  readonly count: number
  readonly points: ReadonlyMap<number, string>
}
function cacheOf(e: Element | undefined): Cache | undefined {
  const ref = (e === undefined ? [] : elementsOf(e)).find((c) => /^c:(str|num)(Ref|Lit)$/.test(c.name)),
    held = ref === undefined ? undefined : (child(ref, 'c:strCache') ?? child(ref, 'c:numCache') ?? ref)
  return held === undefined
    ? undefined
    : {
        from: child(ref, 'c:f') === undefined ? undefined : textOf(child(ref, 'c:f')),
        count: Number(val(held, 'c:ptCount') ?? 0),
        points: new Map(childrenOf(held, 'c:pt').map((p) => [Number(attribute(p, 'idx')), textOf(child(p, 'c:v'))])),
      }
}
function* dataFaults(ser: Element, cell: ReturnType<typeof readWorkbook> | undefined): Generator<string> {
  const held = ['c:tx', 'c:cat', 'c:val', 'c:xVal', 'c:yVal', 'c:bubbleSize'].map(
      (n) => [n, cacheOf(child(ser, n))] as const,
    ),
    main = held.find(([n, cache]) => cache !== undefined && (n === 'c:val' || n === 'c:yVal'))?.[1],
    count = main?.count ?? 0
  if (main === undefined) yield 'A series has no numbers'
  for (const [name, cache] of held) {
    if (cache === undefined) continue
    if (cell !== undefined && name !== 'c:tx' && name !== 'c:cat' && cache.count !== count)
      yield `${name} has another number of points`
    if ([...cache.points.keys()].some((i) => i < 0 || i >= cache.count)) yield `${name} has a point after its last one`
    const at = cellsIn(cache.from)
    if (cell === undefined) continue
    if (at === undefined) {
      yield `${name} does not say where its data is`
      continue
    }
    const cells = (at.lastRow - at.row + 1) * (at.lastColumn - at.column + 1)
    if (cells !== cache.count) yield `${name} covers ${cells} cells and has ${cache.count} points`
    for (let i = 0; i < cache.count; i++) {
      const own = cell(at.sheet, at.row + (at.row === at.lastRow ? 0 : i), at.column + (at.row === at.lastRow ? i : 0)),
        said = cache.points.get(i)
      if (
        own === null
          ? said !== undefined && said !== ''
          : typeof own === 'number'
            ? !agree(own, Number(said))
            : said !== own && !(own === '' && said === undefined)
      )
        yield `${name} does not agree with the workbook`
    }
  }
  const most = largest(held.flatMap(([n, cache]) => (n === 'c:tx' || cache === undefined ? [] : [cache.count])))
  for (const list of [childrenOf(ser, 'c:dPt'), childrenOf(child(ser, 'c:dLbls'), 'c:dLbl')]) {
    const numbers = list.map((e) => val(e, 'c:idx'))
    if (doubled(numbers)) yield 'A point is styled twice'
    if (numbers.some((n) => Number(n) >= (cell === undefined ? most : count)))
      yield 'A style belongs to a point that is gone'
  }
}
const readBackFaults = (xml: Element): readonly string[] =>
  writeXml(readXml(writeXml(xml, false)), false) === writeXml(xml, false)
    ? []
    : ['The XML does not read back as it was']
export function faultsIn(files: ChartFiles, embedded: boolean): readonly string[] {
  if (files.xml.name === 'cx:chartSpace') {
    const book = embedded && files.workbook !== undefined ? readWorkbook(files.workbook) : undefined
    return [
      ...new Set([
        ...orderFaults(files.xml, ''),
        ...(embedded && book === undefined ? ['There is no workbook'] : []),
        ...blockFaults(files.xml, book),
        ...readBackFaults(files.xml),
      ]),
    ]
  }
  const plot = child(child(files.xml, 'c:chart'), 'c:plotArea'),
    inside = plot === undefined ? [] : elementsOf(plot),
    groups = inside.filter((e) => seriesOrders.has(e.name)),
    series = groups.flatMap((g) => childrenOf(g, 'c:ser')),
    axes = inside.filter((e) => /^c:(cat|date|val)Ax$/.test(e.name)),
    ids = axes.map((a) => val(a, 'c:axId'))
  const found = [...orderFaults(files.xml, '')],
    cell = embedded && files.workbook !== undefined ? readWorkbook(files.workbook) : undefined
  if (embedded && cell === undefined) found.push('There is no workbook')
  if (series.length === 0) found.push('There is no series')
  if (doubled(series.map((s) => val(s, 'c:idx'))) || doubled(series.map((s) => val(s, 'c:order'))))
    found.push('Two series have the same number')
  if (doubled(ids)) found.push('Two axes have the same number')
  for (const a of axes)
    if (
      val(
        axes.find((b) => val(b, 'c:axId') === val(a, 'c:crossAx')),
        'c:crossAx',
      ) !== val(a, 'c:axId')
    )
      found.push('Two axes do not cross each other')
  for (const g of groups) {
    const own = childrenOf(g, 'c:axId').map((a) => attribute(a, 'val'))
    if (own.length !== (/pie|doughnut/.test(g.name) ? 0 : 2) || own.some((id) => !ids.includes(id)))
      found.push('A series uses an axis that does not exist')
  }
  for (const id of ids)
    if (!groups.some((g) => childrenOf(g, 'c:axId').some((a) => attribute(a, 'val') === id)))
      found.push('An axis belongs to no series')
  for (const s of series) found.push(...dataFaults(s, cell))
  found.push(...readBackFaults(files.xml))
  if ((files.overlay === undefined) !== (child(files.xml, 'c:userShapes') === undefined))
    found.push('The drawing on the chart has no part, or no pointer')
  return [...new Set(found)]
}
