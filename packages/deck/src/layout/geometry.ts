import { shapeGeometry, shapePath, type Adjustments, type PathDefinition, type ShapeDefinition, type ShapeGeometry } from '@office/draw'
import { child, childrenOf, elementsOf, numberAt, type Element } from '@office/ooxml'
import { firstIn, lookOf, type Chain } from '../model/inherit.ts'

const perPoint = 12_700
const formulas = (list: Element | undefined): readonly (readonly [string, string])[] => childrenOf(list, 'a:gd').map((g) => [g.attributes['name'] ?? '', (g.attributes['fmla'] ?? 'val 0').trim().replace(/\s+/g, ' ')])
const listed = (list: Element | undefined): string => formulas(list).map(([name, formula]) => `${name} ${formula}`).join(';')
const point = (e: Element): string => `${e.attributes['x'] ?? '0'} ${e.attributes['y'] ?? '0'}`
const letters: Readonly<Record<string, string>> = { 'a:moveTo': 'M', 'a:lnTo': 'L', 'a:cubicBezTo': 'C', 'a:quadBezTo': 'Q' } as const
function stepOf(e: Element): string {
  if (e.name === 'a:close') return 'Z'
  if (e.name === 'a:arcTo') return `A ${['wR', 'hR', 'stAng', 'swAng'].map((n) => e.attributes[n] ?? '0').join(' ')}`
  return `${letters[e.name] ?? 'L'} ${childrenOf(e, 'a:pt').map(point).join(' ')}`
}
const shades = ['norm', 'none', 'lighten', 'lightenLess', 'darken', 'darkenLess'] as const
function pathOf(e: Element): PathDefinition {
  const width = numberAt(e, 'w') ?? 0, height = numberAt(e, 'h') ?? 0, fill = shades.find((s) => s === e.attributes['fill'])
  return { steps: elementsOf(e).map(stepOf).join(';'), ...(width === 0 ? {} : { width }), ...(height === 0 ? {} : { height }), ...(fill === undefined ? {} : { fill }), stroke: e.attributes['stroke'] !== '0' && e.attributes['stroke'] !== 'false' }
}
function customShape(e: Element): ShapeDefinition {
  const box = child(e, 'a:rect')
  return {
    adjust: listed(child(e, 'a:avLst')), guides: listed(child(e, 'a:gdLst')), paths: childrenOf(child(e, 'a:pathLst'), 'a:path').map(pathOf),
    ...(box === undefined ? {} : { frame: ['l', 't', 'r', 'b'].map((side) => box.attributes[side] ?? side).join(' ') }),
    connections: childrenOf(child(e, 'a:cxnLst'), 'a:cxn').map((c) => { const at = child(c, 'a:pos'); return `${c.attributes['ang'] ?? '0'} ${at === undefined ? '0 0' : point(at)}` }).join(';'),
  }
}
const smaller = (path: string): string => path.replace(/-?\d[\d.]*(?:e-?\d+)?/g, (n) => String(Math.round(Number(n) / perPoint * 1000) / 1000))
function custom(e: Element, width: number, height: number): ShapeGeometry {
  const made = shapeGeometry(customShape(e), width * perPoint, height * perPoint), { textFrame: t } = made
  return {
    paths: made.paths.map((p) => ({ ...p, path: smaller(p.path) })), textFrame: { x: t.x / perPoint, y: t.y / perPoint, width: t.width / perPoint, height: t.height / perPoint },
    connections: made.connections.map((c) => ({ ...c, x: c.x / perPoint, y: c.y / perPoint })), handles: [],
  }
}
export const adjustmentsOf = (preset: Element | undefined): Adjustments => Object.fromEntries(formulas(child(preset, 'a:avLst')).flatMap(([name, formula]) => { const value = Number(formula.replace(/^val /, '')); return Number.isFinite(value) ? [[name, value]] : [] }))
export interface FoundGeometry { readonly geometry: ShapeGeometry; readonly preset: string | undefined; readonly known: boolean }
export function geometryOf(chain: Chain, usual: 'rect' | 'line', width: number, height: number): FoundGeometry {
  const found = firstIn(chain, (shape) => { const look = lookOf(shape); return child(look, 'a:custGeom') ?? child(look, 'a:prstGeom') })
  if (found?.name === 'a:custGeom') return { geometry: custom(found, width, height), preset: undefined, known: true }
  const name = found?.attributes['prst'] ?? usual, made = shapePath(name, width, height, adjustmentsOf(found)), geometry = made ?? shapePath('rect', width, height)
  if (geometry === undefined) throw new Error('The rectangle is missing from the list of shapes')
  return { geometry, preset: name, known: made !== undefined }
}
