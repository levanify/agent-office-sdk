import { bytesOfText, element, writeXml, type Element } from '@office/ooxml'
import type { PartBeside } from './chart-files.ts'
import { isNewer } from './chart-graphic.ts'
import { colourSteps, styleLooks, styleNumbers, type StyleLook } from './style-parts.data.ts'

const names: Readonly<Record<string, string>> = {
  'xmlns:cs': 'http://schemas.microsoft.com/office/drawing/2012/chartStyle',
  'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
}
const dimmed = (mod: number, off: number): readonly Element[] => [
    ...(mod === 100_000 ? [] : [element('a:lumMod', { val: mod })]),
    ...(off === 0 ? [] : [element('a:lumOff', { val: off })]),
  ],
  themed = (val: string, mod = 100_000, off = 0): Element => element('a:schemeClr', { val }, dimmed(mod, off)),
  filled = (colour: Element): Element => element('a:solidFill', {}, [colour]),
  drawn = (colour: Element): Element => element('a:ln', { w: styleNumbers.lineWidth }, [filled(colour)])
function shapeOf(look: StyleLook): Element | undefined {
  switch (look) {
    case 'area':
      return filled(themed('bg1'))
    case 'faint line':
      return drawn(themed('tx1', 15_000, 85_000))
    case 'filled':
      return filled(themed('phClr'))
    case 'line':
      return drawn(themed('phClr'))
    case 'bare':
    case 'light words':
    case 'words':
      return undefined
  }
}
function entry(name: string, look: StyleLook): Element {
  const shape = shapeOf(look),
    isWords = look === 'words' || look === 'light words',
    letters = look === 'light words' ? themed('lt1') : look === 'words' ? themed('tx1', 65_000, 35_000) : themed('tx1')
  return element(`cs:${name}`, {}, [
    element('cs:lnRef', { idx: 0 }, look === 'line' ? [element('cs:styleClr', { val: 'auto' })] : []),
    element('cs:fillRef', { idx: 0 }, look === 'filled' ? [element('cs:styleClr', { val: 'auto' })] : []),
    element('cs:effectRef', { idx: 0 }),
    element('cs:fontRef', { idx: 'minor' }, [letters]),
    ...(shape === undefined ? [] : [element('cs:spPr', {}, [shape])]),
    ...(isWords ? [element('cs:defRPr', { sz: styleNumbers.wordSize })] : []),
  ])
}
const style = (): Element =>
    element(
      'cs:chartStyle',
      { ...names, id: styleNumbers.style },
      styleLooks.map(([name, look]) =>
        name === 'dataPointMarkerLayout' ? element(`cs:${name}`, { symbol: 'circle', size: 5 }) : entry(name, look),
      ),
    ),
  colours = (): Element =>
    element('cs:colorStyle', { ...names, meth: 'cycle', id: styleNumbers.colours }, [
      ...[1, 2, 3, 4, 5, 6].map((n) => themed(`accent${n}`)),
      ...colourSteps.map(([mod, off]) => element('cs:variation', {}, dimmed(mod, off))),
    ])
const relations = {
  style: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  colours: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
} as const
const ownParts = (): readonly PartBeside[] => [
  {
    relation: relations.style,
    content: 'application/vnd.ms-office.chartstyle+xml',
    bytes: bytesOfText(writeXml(style())),
  },
  {
    relation: relations.colours,
    content: 'application/vnd.ms-office.chartcolorstyle+xml',
    bytes: bytesOfText(writeXml(colours())),
  },
]
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((n, i) => n === b[i])

export const isStyleRelation = (type: string): boolean => type === relations.style || type === relations.colours
export interface StyleChange<P extends PartBeside> {
  readonly gone: readonly P[]
  readonly missing: readonly PartBeside[]
}
export function styleChange<P extends PartBeside>(chart: Element, held: readonly P[]): StyleChange<P> {
  const own = ownParts()
  return isNewer(chart)
    ? { gone: [], missing: own.filter((o) => !held.some((h) => h.relation === o.relation)) }
    : {
        gone: held.filter((h) => own.some((o) => o.relation === h.relation && sameBytes(o.bytes, h.bytes))),
        missing: [],
      }
}
export function besideChart(chart: Element, held: readonly PartBeside[]): readonly PartBeside[] {
  const { gone, missing } = styleChange(chart, held)
  return [...held.filter((h) => !gone.some((g) => g === h)), ...missing]
}
export const besideName = (relation: string): string => relation.slice(relation.lastIndexOf('/') + 1)
export const besideIds = (parts: readonly PartBeside[]): readonly string[] =>
  parts.map(({ relation }, i) => {
    const before = parts.slice(0, i).filter((p) => p.relation === relation).length
    return `rId${besideName(relation)}${before === 0 ? '' : before + 1}`
  })
