import type { PlainElement } from '../../src/engines/plain-xml.ts'
import {
  attribute,
  child,
  children,
  colourOf,
  elements,
  every,
  local,
  type Noted,
  numberOf,
  type Package,
  setting,
  words,
  textOr,
} from './parts.ts'
import { newerChartFacts } from './newer-chart-facts.ts'

const pointsIn = (cache: PlainElement | undefined): string =>
  children(cache, 'pt')
    .map((one) => (attribute(one, 'idx') ?? '') + '=' + words(child(one, 'v')))
    .join('; ')
const sourceIn = (element: PlainElement | undefined): PlainElement | undefined => elements(element)[0]
const cacheIn = (source: PlainElement | undefined): PlainElement | undefined =>
  elements(source).find((one) => local(one.name).endsWith('Cache')) ??
  (local(source?.name ?? '').endsWith('Lit') ? source : undefined)
const value = (element: PlainElement | undefined, ...path: readonly string[]): string | undefined =>
  attribute(child(element, ...path), 'val')

function series(noted: Noted, place: string, one: PlainElement): void {
  const name = child(one, 'tx'),
    reference = child(name, 'strRef')
  noted.say(place + ' name', textOr(words(child(reference, 'strCache', 'pt', 'v')), words(child(name, 'v'))))
  noted.say(place + ' name from', textOr(words(child(reference, 'f')), undefined))
  for (const [part, says] of [
    ['cat', 'labels'],
    ['val', 'values'],
    ['xVal', 'x'],
    ['yVal', 'y'],
    ['bubbleSize', 'sizes'],
  ] as const) {
    const source = sourceIn(child(one, part))
    if (source === undefined) continue
    noted.say(place + ' ' + says + ' from', textOr(words(child(source, 'f')), undefined))
    noted.say(place + ' ' + says, pointsIn(cacheIn(source)))
  }
  const look = child(one, 'spPr')
  noted.say(place + ' fill', colourOf(child(look, 'solidFill')) ?? (child(look, 'noFill') ? 'none' : undefined))
  noted.say(place + ' line', colourOf(child(look, 'ln', 'solidFill')))
  for (const point of children(one, 'dPt'))
    noted.say(place + ' point ' + value(point, 'idx') + ' fill', colourOf(child(point, 'spPr', 'solidFill')))
  for (const label of children(child(one, 'dLbls'), 'dLbl'))
    noted.say(place + ' label ' + value(label, 'idx'), textOr(every(label, 't').map(words).join(''), 'shown'))
  const beside = every(child(one, 'extLst'), 'datalabelsRange')[0]
  noted.say(
    place + ' words in labels',
    beside &&
      children(child(beside, 'dlblRangeCache'), 'pt')
        .filter((its) => words(its) !== '')
        .map((its) => attribute(its, 'idx') + '=' + words(its))
        .join('; '),
  )
  noted.say(place + ' labels show value', child(one, 'dLbls', 'showVal') && setting(child(one, 'dLbls', 'showVal')))
  noted.say(place + ' trend', value(one, 'trendline', 'trendlineType'))
  const bars = child(one, 'errBars')
  noted.say(place + ' error bars', value(bars, 'errBarType'))
  for (const side of ['plus', 'minus'] as const) {
    const source = sourceIn(child(bars, side))
    noted.say(place + ' error ' + side + ' from', textOr(words(child(source, 'f')), undefined))
    noted.say(place + ' error ' + side, source === undefined ? undefined : pointsIn(cacheIn(source)))
  }
}
function axis(noted: Noted, place: string, one: PlainElement): void {
  noted.say(place + ' kind', local(one.name))
  noted.say(place + ' position', value(one, 'axPos'))
  noted.say(place + ' deleted', setting(child(one, 'delete')))
  noted.say(place + ' least', numberOf(value(one, 'scaling', 'min')))
  noted.say(place + ' most', numberOf(value(one, 'scaling', 'max')))
  noted.say(place + ' log', numberOf(value(one, 'scaling', 'logBase')))
  noted.say(place + ' order', value(one, 'scaling', 'orientation'))
  noted.say(place + ' format', attribute(child(one, 'numFmt'), 'formatCode'))
  noted.say(place + ' crosses', value(one, 'crosses') ?? value(one, 'crossesAt'))
  noted.say(place + ' units', value(one, 'dispUnits', 'builtInUnit'))
  noted.say(place + ' title', textOr(every(child(one, 'title'), 't').map(words).join(''), undefined))
}
export function chartFacts(noted: Noted, file: Package, path: string, place: string): void {
  const space = file.xml(path)
  if (child(space, 'chartData') !== undefined) return newerChartFacts(noted, space, place)
  const chart = child(space, 'chart'),
    area = child(chart, 'plotArea'),
    groups = elements(area).filter((one) => local(one.name).endsWith('Chart')),
    axes = elements(area).filter((one) => /^(cat|val|date|ser)Ax$/.test(local(one.name)))
  noted.say(place + ' kinds', groups.map((one) => local(one.name)).join(' '))
  for (const group of groups) {
    noted.say(place + ' radar', value(group, 'radarStyle'))
    noted.say(place + ' hole', numberOf(value(group, 'holeSize')))
    noted.say(place + ' starts at', numberOf(value(group, 'firstSliceAng')))
    if (local(group.name) !== 'stockChart') continue
    const bars = child(group, 'upDownBars')
    noted.say(place + ' lines from high to low', child(group, 'hiLowLines') !== undefined)
    noted.say(place + ' bars from open to close', bars !== undefined)
    noted.say(place + ' rising fill', colourOf(child(bars, 'upBars', 'spPr', 'solidFill')))
    noted.say(place + ' falling fill', colourOf(child(bars, 'downBars', 'spPr', 'solidFill')))
  }
  noted.say(
    place + ' title',
    textOr(
      every(child(chart, 'title'), 't').map(words).join(''),
      child(chart, 'title') === undefined ? 'none' : 'automatic',
    ),
  )
  noted.say(place + ' title from', textOr(words(child(chart, 'title', 'tx', 'strRef', 'f')), undefined))
  noted.say(place + ' no title', setting(child(chart, 'autoTitleDeleted')))
  noted.say(place + ' legend', value(chart, 'legend', 'legendPos') ?? 'none')
  noted.say(place + ' table', child(area, 'dTable') !== undefined)
  noted.say(place + ' axes', axes.length)
  const all = groups.flatMap((group) => children(group, 'ser').map((one) => ({ group, one })))
  noted.say(place + ' series', all.length)
  const inOrder = all.toSorted((a, b) => Number(value(a.one, 'order')) - Number(value(b.one, 'order')))
  for (const [n, { group, one }] of inOrder.entries()) {
    const its = place + ' series ' + (n + 1)
    noted.say(its + ' kind', local(group.name))
    noted.say(its + ' direction', value(group, 'barDir'))
    noted.say(its + ' grouping', value(group, 'grouping'))
    noted.say(
      its + ' axis',
      children(group, 'axId')
        .map((id) => axes.findIndex((ax) => value(ax, 'axId') === attribute(id, 'val')) + 1)
        .join(' '),
    )
    const measured = axes.find(
      (ax) =>
        local(ax.name) === 'valAx' && children(group, 'axId').some((id) => attribute(id, 'val') === value(ax, 'axId')),
    )
    noted.say(its + ' measured on', value(measured, 'axPos'))
    series(noted, its, one)
  }
  for (const [n, one] of axes.entries()) axis(noted, place + ' axis ' + (n + 1), one)
}
