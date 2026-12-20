import { attribute, child, childrenOf, element, flagAt, numberAt, textOf, withAttributes, without, type Element } from '@office/ooxml'
import { Sparkline } from '../model/sheet-parts.ts'
import { Colour } from '../model/style.ts'
import { readColour, writeColour } from './colours.ts'
import { areaIn, refOf, type View } from './places.ts'
import { writtenFormula } from './read-formulas.ts'
import { extensions, given, type SheetSource } from './sheet-source.ts'

function settings(group: Element, index: number) {
  const blanks = attribute(group, 'displayEmptyCellsAs')
  return {
    ...blanks === 'span' || blanks === 'zero' ? { empty: blanks } : {},
    ...attribute(group, 'minAxisType') === 'group' && attribute(group, 'maxAxisType') === 'group' ? { group: 'saved-' + index } : {},
  }
}
export function readSparklines(source: SheetSource): readonly Sparkline[] {
  return childrenOf(source.extension(extensions.sparklines), 'x14:sparklineGroup').flatMap((group, index) => {
    const own = attribute(group, 'type') ?? 'line'
    const look = { ...settings(group, index),
      kind: own === 'line' || own === 'column' ? own : 'stacked', ...given('colour', readColour(child(group, 'x14:colorSeries'))), ...given('negative', flagAt(group, 'negative') === true ? readColour(child(group, 'x14:colorNegative')) : undefined), markers: flagAt(group, 'markers') ?? false, axis: flagAt(group, 'displayXAxis') ?? false,
      ...given('least', attribute(group, 'minAxisType') === 'custom' ? numberAt(group, 'manualMin') : undefined), ...given('most', attribute(group, 'maxAxisType') === 'custom' ? numberAt(group, 'manualMax') : undefined),
    }
    return childrenOf(child(group, 'x14:sparklines'), 'x14:sparkline').flatMap((s) => {
      const at = areaIn(textOf(child(s, 'xm:sqref'))), from = source.formulas.stored(textOf(child(s, 'xm:f')), source.sheet, at)
      return at === undefined || from === undefined ? [] : [Sparkline.parse({ ...look, at, source: from })]
    })
  })
}
const lookOf = ({ at: _at, source: _source, ...look }: Sparkline): string => JSON.stringify(Object.entries(look).sort(([a], [b]) => (a < b ? -1 : 1)))
const lookIn = (group: Element, index: number): string => {
  const own = attribute(group, 'type') ?? 'line', limit = (which: 'min' | 'max'): number | undefined => (attribute(group, `${which}AxisType`) === 'custom' ? numberAt(group, which === 'min' ? 'manualMin' : 'manualMax') : undefined)
  const look = { ...settings(group, index), kind: own === 'line' || own === 'column' ? own : 'stacked', colour: readColour(child(group, 'x14:colorSeries')), negative: flagAt(group, 'negative') === true ? readColour(child(group, 'x14:colorNegative')) : undefined, markers: flagAt(group, 'markers') ?? false, axis: flagAt(group, 'displayXAxis') ?? false, least: limit('min'), most: limit('max') }
  return JSON.stringify(Object.entries(look).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : 1)))
}
export const sparklinesMeaning = (view: View): unknown => view.sheet.parts.sparklines.map((s) => [lookOf(s), refOf(view.sheet, s.at), writtenFormula(s.source, view)])
export function writeSparklines(view: View, old: Element | undefined): Element | undefined {
  const kept = childrenOf(old, 'x14:sparklineGroup').map((group, index): readonly [string, Element] => [lookIn(group, index), group]), bases = new Map([...kept].reverse()), groups = new Map<string, Sparkline[]>()
  for (const s of view.sheet.parts.sparklines) { const key = lookOf(s), list = groups.get(key); if (list === undefined) groups.set(key, [s]); else list.push(s) }
  const written = [...groups].flatMap(([key, list]) => {
    const [first] = list, lines = list.flatMap((s) => { const at = refOf(view.sheet, s.at), from = writtenFormula(s.source, view); return at === undefined || from === undefined ? [] : [element('x14:sparkline', {}, [element('xm:f', {}, [from]), element('xm:sqref', {}, [at])])] })
    if (first === undefined || lines.length === 0) return []
    const base = bases.get(key), box = element('x14:sparklines', {}, lines)
    if (base !== undefined) return [{ ...without(base, 'x14:sparklines'), children: [...without(base, 'x14:sparklines').children, box] }]
    const group = withAttributes(element('x14:sparklineGroup', { displayEmptyCellsAs: first.empty ?? 'gap' }), {
      type: first.kind === 'line' ? undefined : first.kind, markers: first.markers ? true : undefined, negative: first.negative === undefined ? undefined : true, displayXAxis: first.axis ? true : undefined,
      manualMin: first.least, manualMax: first.most, minAxisType: first.group !== undefined ? 'group' : first.least === undefined ? undefined : 'custom', maxAxisType: first.group !== undefined ? 'group' : first.most === undefined ? undefined : 'custom',
    })
    return [{ ...group, children: [writeColour('x14:colorSeries', first.colour ?? Colour.parse({ theme: 4 })), ...(first.negative === undefined ? [] : [writeColour('x14:colorNegative', first.negative)]), box] }]
  })
  return written.length === 0 ? undefined : element('x14:sparklineGroups', { 'xmlns:xm': 'http://schemas.microsoft.com/office/excel/2006/main' }, written)
}
