import { shapePath } from '@office/draw'
import { child, childrenOf, elementsOf, numberAt, type Element } from '@office/ooxml'
import type { Palette } from '../model/colour.ts'
import { firstIn, lookOf, type Chain, type Surroundings } from '../model/inherit.ts'
import { order } from '../model/order.data.ts'
import { fillIn, readFill } from '../model/read-fill.ts'
import { effectsOf, fillOf, lineOf, readLine, type Line } from '../model/read-look.ts'
import { ownBorder, type Border, type SideName } from '../model/table-look.ts'
import { valueAt } from './same-meaning.ts'
import { withoutNoise, type Aspect, type Precision } from './without-noise.ts'

export interface LookOn { readonly chain: Chain; readonly around: Surroundings; readonly palette: Palette }
export interface BothLooks { readonly gave: LookOn; readonly came: LookOn; readonly precision: Precision }
const fills = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'] as const
const withOwn = ({ chain }: LookOn, own: Element | undefined): Chain => {
  const [first, ...rest] = chain.shapes
  return first === undefined ? chain : { ...chain, shapes: [{ ...first, children: [...elementsOf(first).filter((c) => c !== lookOf(first)), ...(own === undefined ? [] : [own])] }, ...rest] }
}
function geometryOf(chain: Chain): unknown {
  const e = firstIn(chain, (shape) => elementsOf(lookOf(shape) ?? shape).find((c) => c.name === 'a:prstGeom' || c.name === 'a:custGeom'))
  if (e?.name === 'a:custGeom') return JSON.stringify(elementsOf(child(e, 'a:pathLst') ?? e))
  const shown = e?.attributes['prst'] ?? 'rect', name = shown === 'straightConnector1' ? 'line' : shown, adjusted = Object.fromEntries(childrenOf(child(e, 'a:avLst'), 'a:gd').flatMap((g) => { const value = Number((g.attributes['fmla'] ?? '').replace(/^val\s+/, '')), its = g.attributes['name']; return its === undefined || !Number.isFinite(value) ? [] : [[its, value]] }))
  return shapePath(name, 200, 100, adjusted) ?? name
}
const seen = (line: Line | undefined): unknown => (line === undefined ? 'none' : { ...line, notes: [], join: 'any', width: Math.max(line.width, 0.75) })

export function lookWithoutNoise(gave: Element | undefined, came: Element | undefined, both: BothLooks): Element | undefined {
  const side = (own: Element | undefined, which: 'gave' | 'came'): Chain => withOwn(both[which], own)
  const isLine = both.gave.chain.shapes[0]?.name === 'p:cxnSp'
  const aspects: readonly Aspect[] = [
    { elements: ['a:custGeom', 'a:prstGeom'], of: (e, s) => geometryOf(side(e, s)) }, { elements: fills, of: (e, s) => { const fill = fillOf(side(e, s), both[s].around, both[s].palette, undefined); return both.precision.keepsItAll || fill.kind !== 'gradient' ? fill : { ...fill, turns: undefined, scaled: undefined } } },
    { elements: ['a:ln'], of: (e, s) => { const line = child(e, 'a:ln'); return [seen(lineOf(side(e, s), both[s].around, both[s].palette)), both.precision.keepsItAll ? line?.attributes['cmpd'] : undefined] } },
    { elements: ['a:effectLst', 'a:effectDag'], of: (e, s) => { const { shadow, notes } = effectsOf(side(e, s), both[s].around, both[s].palette); return [!both.precision.keepsItAll && isLine ? undefined : shadow, both.precision.keepsItAll ? notes : undefined, both.precision.keepsItAll ? detailed(child(e, 'a:effectLst')) : undefined] } },
  ]
  return withoutNoise(gave, came, aspects, order.shapeLook, both.precision)
}
const detailed = (list: Element | undefined): unknown => { const left = list === undefined ? [] : elementsOf(list).filter((e) => e.name !== 'a:outerShdw'); return left.length === 0 ? undefined : left }

export interface CellOn { readonly palette: Palette; readonly fill: unknown; readonly borders: Readonly<Record<SideName, Border | undefined>> }
const seenBorder = (border: Border | undefined): unknown => (border === undefined || border === 'none' ? 'none' : seen(border))
const lines: readonly (readonly [string, SideName])[] = [['a:lnL', 'left'], ['a:lnR', 'right'], ['a:lnT', 'top'], ['a:lnB', 'bottom']]
export function cellWithoutNoise(gave: Element | undefined, came: Element | undefined, both: { readonly gave: CellOn; readonly came: CellOn }, precision: Precision): Element | undefined {
  const inset = (name: string, usual: number): Aspect => ({ attributes: [name], of: (e) => (numberAt(e, name) ?? (precision.keepsItAll || e !== came ? usual : numberAt(gave, name) ?? usual)) / 12_700 })
  const slanted = (name: string): Aspect => ({ elements: [name], of: (e, s) => { const line = child(e, name); return seen(line === undefined ? undefined : readLine(line, both[s].palette)) } })
  const aspects: readonly Aspect[] = [
    inset('marL', 91_440), inset('marR', 91_440), inset('marT', 45_720), inset('marB', 45_720), { attributes: ['anchor'], of: (e) => valueAt(e, 'anchor') ?? 't' }, { attributes: ['vert'], of: (e) => valueAt(e, 'vert') ?? 'horz' }, { attributes: ['anchorCtr'], of: (e) => valueAt(e, 'anchorCtr') ?? '0' },
    { elements: fills, of: (e, s) => { const own = fillIn(e); return own === undefined ? both[s].fill ?? { kind: 'none' } : readFill(own, both[s].palette) } },
    ...lines.map(([name, where]): Aspect => ({ elements: [name], of: (e, s) => seenBorder(ownBorder(e, where, both[s].palette) ?? both[s].borders[where]) })), slanted('a:lnTlToBr'), slanted('a:lnBlToTr'),
  ]
  return withoutNoise(gave, came, aspects, order.cellSettings, { ...precision, by: precision.keepsItAll ? 0 : 0.15 })
}
