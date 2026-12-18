import { element, type Element } from '@office/ooxml'
import { officeTableStyles } from './office-table-styles.data.ts'

const scheme = (val: string, inside: readonly Element[] = []): Element => element('a:schemeClr', { val }, inside)
const solid = (colour: Element): Element => element('a:solidFill', {}, [colour])
const text = (colour: string | undefined, bold: boolean): Element => element('a:tcTxStyle', bold ? { b: 'on' } : {}, colour === undefined ? [] : [element('a:fontRef', { idx: 'minor' }, [element('a:scrgbClr', { r: 0, g: 0, b: 0 })]), scheme(colour)])
const line = (colour: string, width: number, kind = 'sng'): Element => element('a:ln', { w: width, cmpd: kind }, [solid(scheme(colour))])
const clear = (): Element => element('a:ln', {}, [element('a:noFill')])
const themed = (colour: string): Element => element('a:lnRef', { idx: 1 }, [scheme(colour)])
const edges = (sides: Readonly<Record<string, Element>>): Element => element('a:tcBdr', {}, ['left', 'right', 'top', 'bottom', 'insideH', 'insideV'].flatMap((side) => { const e = sides[side]; return e === undefined ? [] : [element(`a:${side}`, {}, [e])] }))
const cell = (sides: Readonly<Record<string, Element>>, fill?: Element): Element => element('a:tcStyle', {}, [edges(sides), fill])
const filled = (e: Element): Element => element('a:fill', {}, [e])
const part = (name: string, ...inside: readonly Element[]): Element => element(`a:${name}`, {}, inside)
const noFill = (): Element => filled(element('a:noFill'))

function parts(family: (typeof officeTableStyles)[number][1], colour: string): readonly Element[] {
  if (family === 'none' || family === 'grid') {
    const edge = (): Element => (family === 'none' ? clear() : line('tx1', 12_700))
    return [part('wholeTbl', text('tx1', false), cell({ left: edge(), right: edge(), top: edge(), bottom: edge(), insideH: edge(), insideV: edge() }, noFill()))]
  }
  const bold = text(undefined, true)
  if (family === 'light1') {
    const band = filled(solid(scheme(colour, [element('a:alpha', { val: 20_000 })]))), thin = line(colour, 12_700)
    return [
      part('wholeTbl', text('tx1', false), cell({ left: clear(), right: clear(), top: thin, bottom: thin, insideH: clear(), insideV: clear() }, noFill())), part('band1H', cell({}, band)), part('band2H', cell({})), part('band1V', cell({}, band)),
      part('lastCol', bold, cell({})), part('firstCol', bold, cell({})), part('lastRow', bold, cell({ top: thin }, noFill())), part('firstRow', bold, cell({ bottom: thin }, noFill())),
    ]
  }
  if (family === 'light2') {
    const edge = themed(colour), sides = cell({ left: edge, right: edge }), head = element('a:tcStyle', {}, [edges({}), element('a:fillRef', { idx: 1 }, [scheme(colour)])])
    return [
      part('wholeTbl', text('tx1', false), cell({ left: edge, right: edge, top: edge, bottom: edge, insideH: clear(), insideV: clear() }, noFill())), part('band1H', cell({ top: edge, bottom: edge })), part('band1V', sides), part('band2V', sides),
      part('lastCol', bold, cell({})), part('firstCol', bold, cell({})), part('lastRow', bold, cell({ top: line(colour, 50_800, 'dbl') })), part('firstRow', text('bg1', true), head),
    ]
  }
  if (family === 'finance') {
    const strong = line(colour, 12_700), grey = (share: number): Element => scheme('bg1', [element('a:lumMod', { val: share })]), thin = element('a:ln', { w: 6_350, cmpd: 'sng' }, [solid(grey(85_000))])
    return [
      part('wholeTbl', text('tx1', false), cell({ left: clear(), right: clear(), top: strong, bottom: strong, insideH: thin, insideV: clear() }, noFill())), part('band2H', cell({}, filled(solid(grey(97_000))))), part('band2V', cell({}, filled(solid(grey(97_000))))),
      part('lastCol', bold, cell({})), part('firstCol', bold, cell({})), part('lastRow', bold, cell({ top: strong }, noFill())), part('firstRow', text('lt1', true), cell({ bottom: strong }, filled(solid(scheme(colour))))),
    ]
  }
  const white = line('lt1', 12_700), strong = filled(solid(scheme(colour))), band = filled(solid(scheme(colour, [element('a:tint', { val: 40_000 })]))), light = text('lt1', true)
  return [
    part('wholeTbl', text('dk1', false), cell({ left: white, right: white, top: white, bottom: white, insideH: white, insideV: white }, filled(solid(scheme(colour, [element('a:tint', { val: 20_000 })]))))),
    part('band1H', cell({}, band)), part('band2H', cell({})), part('band1V', cell({}, band)), part('band2V', cell({})), part('lastCol', light, cell({}, strong)), part('firstCol', light, cell({}, strong)),
    part('lastRow', light, cell({ top: line('lt1', 38_100) }, strong)), part('firstRow', light, cell({ bottom: line('lt1', 38_100) }, strong)),
  ]
}
export const financeStyle = '{7B2C6A0E-4D53-4F1B-9C8E-2A6D1E0F5B37}'
export const officeStyle = (wanted: string): Element | undefined => {
  const found = officeTableStyles.find(([name, , , id]) => id.toLowerCase() === wanted.toLowerCase() || name.toLowerCase() === wanted.toLowerCase())
  return found === undefined ? undefined : element('a:tblStyle', { styleId: found[3], styleName: found[0] }, parts(found[1], found[2] ?? 'tx1'))
}
