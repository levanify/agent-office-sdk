import { element, withChildren, elementsOf, type Element } from '@office/ooxml'
import { assembled, value } from './assembled.ts'
import { withLine } from './looks.ts'
import { extensionIn, putExtension, withPieces } from './extensions.ts'
import { builtInUnits, uris } from './chart-rules.data.ts'
import type { Axes, Axis, Grid, Title } from './chart-spec.ts'
import { nameData } from './write-data.ts'

const sides: Readonly<Record<Axis['side'], string>> = { bottom: 'b', left: 'l', right: 'r', top: 't' }
const labelWords: Readonly<Record<Axis['labels'], string>> = { next: 'nextTo', low: 'low', high: 'high', none: 'none' }
const grid = (name: string, g: Grid | undefined): Element | undefined =>
  g === undefined ? undefined : element(name, {}, [g.look])

export function titleElement(title: Title): Element {
  const text =
    title.from !== undefined
      ? element('c:tx', {}, elementsOf(nameData(title.text, title.from, title.kept)))
      : title.rich === undefined
        ? undefined
        : element('c:tx', {}, [title.rich])
  return assembled('c:title', 'c:title', [
    text,
    title.layout,
    value('c:overlay', title.overlay),
    title.look,
    title.words,
    title.keptInTitle,
  ])
}
function unitElement(unit: NonNullable<Axis['unit']>): Element {
  const word = builtInUnits.get(unit.size)
  return element('c:dispUnits', {}, [
    word === undefined ? value('c:custUnit', unit.size) : value('c:builtInUnit', word),
    unit.label,
    unit.kept,
  ])
}
function axisElement(axis: Axis, id: number, other: number): Element {
  const name = axis.kind === 'labels' ? 'c:catAx' : axis.kind === 'dates' ? 'c:dateAx' : 'c:valAx'
  const scaling = assembled('c:scaling', 'c:scaling', [
    axis.log === undefined ? undefined : value('c:logBase', axis.log),
    value('c:orientation', axis.backwards ? 'maxMin' : 'minMax'),
    axis.most === undefined ? undefined : value('c:max', axis.most),
    axis.least === undefined ? undefined : value('c:min', axis.least),
    axis.keptInScale,
  ])
  return assembled(name, name, [
    value('c:axId', id),
    scaling,
    value('c:delete', axis.hidden),
    value('c:axPos', sides[axis.side]),
    grid('c:majorGridlines', axis.grid),
    grid('c:minorGridlines', axis.minorGrid),
    axis.title === undefined ? undefined : titleElement(axis.title),
    axis.format === undefined
      ? undefined
      : element('c:numFmt', { formatCode: axis.format.code, sourceLinked: axis.format.linked }),
    value('c:majorTickMark', axis.marks),
    value('c:minorTickMark', axis.minorMarks),
    value('c:tickLblPos', labelWords[axis.labels]),
    axis.look,
    axis.words,
    value('c:crossAx', other),
    typeof axis.crosses === 'number'
      ? value('c:crossesAt', axis.crosses)
      : value('c:crosses', axis.crosses === 'auto' ? 'autoZero' : axis.crosses === 'least' ? 'min' : 'max'),
    axis.kind === 'numbers' ? value('c:crossBetween', axis.between ? 'between' : 'midCat') : undefined,
    axis.every === undefined ? undefined : axis.kind === 'labels' ? undefined : value('c:majorUnit', axis.every),
    axis.minorEvery === undefined || axis.kind === 'labels' ? undefined : value('c:minorUnit', axis.minorEvery),
    axis.unit === undefined ? undefined : unitElement(axis.unit),
    ...axis.kept,
  ])
}
function keepScale(axis: Axis): Axis {
  if (!axis.hidden || axis.deleted) return axis
  const name = 'ao:hiddenScale',
    previous = element(
      name,
      { labels: axis.labels, major: axis.marks, minor: axis.minorMarks },
      axis.look ? [axis.look] : [],
    ),
    ext = withPieces(extensionIn(axis.kept, uris.ours), uris.ours, [previous], [name])
  return {
    ...axis,
    hidden: false,
    labels: 'none',
    marks: 'none',
    minorMarks: 'none',
    look: withLine(axis.look, { colour: 'none' }),
    kept: putExtension(axis.kept, uris.ours, ext),
  }
}
export const axisIds = { first: [500_000_001, 500_000_002], second: [500_000_003, 500_000_004] } as const
export const axesElements = (
  axes: Axes,
  which: 'first' | 'second',
  paired = which === 'second',
): readonly Element[] => {
  const [x, y] = axisIds[which],
    both = [axisElement(axes.x, x, y), axisElement(paired ? keepScale(axes.y) : axes.y, y, x)]
  return which === 'first' ? both : both.toReversed()
}
export const joinedTo = (group: Element, which: 'first' | 'second'): Element =>
  withChildren(group, [...group.children, ...axisIds[which].map((id) => value('c:axId', id))])
