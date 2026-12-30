import { child, elementsOf, type Element } from '@office/ooxml'
import { isOn, numberIn, others, valueOf } from './assembled.ts'
import { builtInUnits } from './chart-rules.data.ts'
import type { Axis, Grid, TickMark, Title } from './chart-spec.ts'
import { paragraphsOf } from './looks.ts'
import { readName } from './read-data.ts'
import { readFormat } from './read-labels.ts'

export function readTitle(e: Element | undefined): Title | undefined {
  if (e === undefined) return undefined
  const tx = child(e, 'c:tx'),
    rich = child(tx, 'c:rich'),
    name = child(tx, 'c:strRef') === undefined ? undefined : readName(tx)
  return {
    text: name?.text ?? paragraphsOf(rich),
    from: name?.from,
    kept: name?.kept,
    rich: name === undefined ? rich : undefined,
    overlay: isOn(e, 'c:overlay') ?? false,
    look: child(e, 'c:spPr'),
    words: child(e, 'c:txPr'),
    layout: child(e, 'c:layout'),
    keptInTitle: child(e, 'c:extLst'),
  }
}
const readGrid = (e: Element | undefined): Grid | undefined =>
  e === undefined ? undefined : { look: child(e, 'c:spPr') }
const mark = (word: string | undefined): TickMark =>
  word === 'none' || word === 'in' || word === 'out' ? word : 'cross'
const taken = [
  'c:axId',
  'c:scaling',
  'c:delete',
  'c:axPos',
  'c:majorGridlines',
  'c:minorGridlines',
  'c:title',
  'c:numFmt',
  'c:majorTickMark',
  'c:minorTickMark',
  'c:tickLblPos',
  'c:spPr',
  'c:txPr',
  'c:crossAx',
  'c:crosses',
  'c:crossesAt',
  'c:crossBetween',
  'c:dispUnits',
] as const
const sideOf = (word: string | undefined): Axis['side'] =>
  word === 'l' ? 'left' : word === 'r' ? 'right' : word === 't' ? 'top' : 'bottom'
function readUnit(e: Element | undefined): Axis['unit'] {
  if (e === undefined) return undefined
  const word = valueOf(e, 'c:builtInUnit'),
    size = numberIn(e, 'c:custUnit') ?? [...builtInUnits].find(([, w]) => w === word)?.[0]
  return size === undefined ? undefined : { size, label: child(e, 'c:dispUnitsLbl'), kept: child(e, 'c:extLst') }
}
export function readAxis(e: Element): Axis {
  const kind = e.name === 'c:catAx' ? 'labels' : e.name === 'c:dateAx' ? 'dates' : 'numbers',
    scaling = child(e, 'c:scaling'),
    crosses = valueOf(e, 'c:crosses'),
    words = valueOf(e, 'c:tickLblPos')
  const numbered = kind === 'labels' ? [] : ['c:majorUnit', 'c:minorUnit']
  return {
    kind,
    hidden: isOn(e, 'c:delete') ?? false,
    side: sideOf(valueOf(e, 'c:axPos')),
    backwards: valueOf(scaling, 'c:orientation') === 'maxMin',
    least: numberIn(scaling, 'c:min'),
    most: numberIn(scaling, 'c:max'),
    log: numberIn(scaling, 'c:logBase'),
    keptInScale: child(scaling, 'c:extLst'),
    every: kind === 'labels' ? undefined : numberIn(e, 'c:majorUnit'),
    minorEvery: kind === 'labels' ? undefined : numberIn(e, 'c:minorUnit'),
    grid: readGrid(child(e, 'c:majorGridlines')),
    minorGrid: readGrid(child(e, 'c:minorGridlines')),
    title: readTitle(child(e, 'c:title')),
    format: readFormat(e),
    marks: mark(valueOf(e, 'c:majorTickMark')),
    minorMarks: valueOf(e, 'c:minorTickMark') === undefined ? 'none' : mark(valueOf(e, 'c:minorTickMark')),
    labels: words === 'low' || words === 'high' || words === 'none' ? words : 'next',
    look: child(e, 'c:spPr'),
    words: child(e, 'c:txPr'),
    crosses: numberIn(e, 'c:crossesAt') ?? (crosses === 'min' ? 'least' : crosses === 'max' ? 'most' : 'auto'),
    between: valueOf(e, 'c:crossBetween') !== 'midCat',
    unit: readUnit(child(e, 'c:dispUnits')),
    kept: others(e, ...taken, ...numbered),
  }
}
export const axisId = (e: Element): string => valueOf(e, 'c:axId') ?? ''
export const axisElements = (plotArea: Element): readonly Element[] =>
  elementsOf(plotArea).filter(
    (e) => e.name === 'c:catAx' || e.name === 'c:dateAx' || e.name === 'c:valAx' || e.name === 'c:serAx',
  )
