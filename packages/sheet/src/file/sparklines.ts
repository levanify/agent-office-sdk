import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import {
  attribute,
  child,
  childrenOf,
  element,
  flagAt,
  numberAt,
  textOf,
  withAttributes,
  without,
  type Element,
} from '@office/ooxml'
import { Sparkline } from '../model/sheet-parts.ts'
import { Colour } from '../model/style.ts'
import { readColour, writeColour } from './colours.ts'
import { areaIn, refOf, type View } from './places.ts'
import { writtenFormula } from './read-formulas.ts'
import { extensions, given, type SheetSource } from './sheet-source.ts'
const asColour = Schema.decodeUnknownSync(Colour),
  readSparkline = Schema.decodeUnknownSync(Sparkline)

const usualWidth = 0.75
const marked = [
  ['first', 'x14:colorFirst', 'first'],
  ['last', 'x14:colorLast', 'last'],
  ['highest', 'x14:colorHigh', 'high'],
  ['lowest', 'x14:colorLow', 'low'],
] as const
function pointsIn(group: Element): Sparkline['points'] {
  const found = marked.flatMap(([name, tag, flag]) => {
    const colour = flagAt(group, flag) === true ? readColour(child(group, tag)) : undefined
    return colour === undefined ? [] : [[name, colour] as const]
  })
  return found.length === 0 ? undefined : Object.fromEntries(found)
}
function lookFrom(group: Element, index: number): Omit<Sparkline, 'at' | 'source'> {
  const own = attribute(group, 'type') ?? 'line',
    blanks = attribute(group, 'displayEmptyCellsAs'),
    width = numberAt(group, 'lineWeight')
  return {
    ...(blanks === 'span' || blanks === 'zero' ? { empty: blanks } : {}),
    ...(attribute(group, 'minAxisType') === 'group' && attribute(group, 'maxAxisType') === 'group'
      ? { group: Schema.decodeUnknownSync(UserText)('saved-' + index) }
      : {}),
    kind: own === 'line' || own === 'column' ? own : 'stacked',
    ...given('colour', readColour(child(group, 'x14:colorSeries'))),
    ...given(
      'negative',
      flagAt(group, 'negative') === true ? readColour(child(group, 'x14:colorNegative')) : undefined,
    ),
    markers: flagAt(group, 'markers') ?? false,
    axis: flagAt(group, 'displayXAxis') ?? false,
    ...given('least', attribute(group, 'minAxisType') === 'custom' ? amountAt(group, 'manualMin') : undefined),
    ...given('most', attribute(group, 'maxAxisType') === 'custom' ? amountAt(group, 'manualMax') : undefined),
    ...given('width', width === undefined || width === usualWidth ? undefined : amountAt(group, 'lineWeight')),
    ...(flagAt(group, 'rightToLeft') === true ? { backwards: true as const } : {}),
    ...given('points', pointsIn(group)),
  }
}
const amountAt = (group: Element, name: string): Amount | undefined => {
  const n = numberAt(group, name)
  return n === undefined ? undefined : Schema.decodeUnknownSync(Amount)(n)
}
export function readSparklines(source: SheetSource): readonly Sparkline[] {
  return childrenOf(source.extension(extensions.sparklines), 'x14:sparklineGroup').flatMap((group, index) => {
    const look = lookFrom(group, index)
    return childrenOf(child(group, 'x14:sparklines'), 'x14:sparkline').flatMap((s) => {
      const at = areaIn(textOf(child(s, 'xm:sqref'))),
        from = source.formulas.stored(textOf(child(s, 'xm:f')), source.sheet, at)
      return at === undefined || from === undefined ? [] : [readSparkline({ ...look, at, source: from })]
    })
  })
}
const said = (look: Readonly<Record<string, unknown>>): string =>
  JSON.stringify(
    Object.entries(look)
      .filter(([, v]) => v !== undefined)
      .sort(([a], [b]) => (a < b ? -1 : 1)),
  )
const lookOf = ({ at: _at, source: _source, ...look }: Sparkline): string => said(look)
const lookIn = (group: Element, index: number): string => said(lookFrom(group, index))
export const sparklinesMeaning = (view: View): unknown =>
  view.sheet.parts.sparklines.map((s) => [lookOf(s), refOf(view.sheet, s.at), writtenFormula(s.source, view)])
export function writeSparklines(view: View, old: Element | undefined): Element | undefined {
  const kept = childrenOf(old, 'x14:sparklineGroup').map((group, index): readonly [string, Element] => [
      lookIn(group, index),
      group,
    ]),
    bases = new Map([...kept].reverse()),
    groups = new Map<string, Sparkline[]>()
  for (const s of view.sheet.parts.sparklines) {
    const key = lookOf(s),
      list = groups.get(key)
    if (list === undefined) groups.set(key, [s])
    else list.push(s)
  }
  const written = [...groups].flatMap(([key, list]) => {
    const [first] = list,
      lines = list.flatMap((s) => {
        const at = refOf(view.sheet, s.at),
          from = writtenFormula(s.source, view)
        return at === undefined || from === undefined
          ? []
          : [element('x14:sparkline', {}, [element('xm:f', {}, [from]), element('xm:sqref', {}, [at])])]
      })
    if (first === undefined || lines.length === 0) return []
    const base = bases.get(key),
      box = element('x14:sparklines', {}, lines)
    if (base !== undefined)
      return [{ ...without(base, 'x14:sparklines'), children: [...without(base, 'x14:sparklines').children, box] }]
    const group = withAttributes(element('x14:sparklineGroup', { displayEmptyCellsAs: first.empty ?? 'gap' }), {
      type: first.kind === 'line' ? undefined : first.kind,
      markers: first.markers ? true : undefined,
      negative: first.negative === undefined ? undefined : true,
      displayXAxis: first.axis ? true : undefined,
      manualMin: first.least,
      manualMax: first.most,
      minAxisType: first.group !== undefined ? 'group' : first.least === undefined ? undefined : 'custom',
      maxAxisType: first.group !== undefined ? 'group' : first.most === undefined ? undefined : 'custom',
      lineWeight: first.width,
      rightToLeft: first.backwards,
      ...Object.fromEntries(
        marked.flatMap(([name, , flag]) => (first.points?.[name] === undefined ? [] : [[flag, true]])),
      ),
    })
    return [
      {
        ...group,
        children: [
          writeColour('x14:colorSeries', first.colour ?? asColour({ theme: 4 })),
          ...(first.negative === undefined ? [] : [writeColour('x14:colorNegative', first.negative)]),
          ...marked.flatMap(([name, tag]) => {
            const colour = first.points?.[name]
            return colour === undefined ? [] : [writeColour(tag, colour)]
          }),
          box,
        ],
      },
    ]
  })
  return written.length === 0
    ? undefined
    : element('x14:sparklineGroups', { 'xmlns:xm': 'http://schemas.microsoft.com/office/excel/2006/main' }, written)
}
