import type { Head, HeadKind, HeadSize } from '@office/draw'
import { at, child, elementsOf, numberAt, type Element } from '@office/ooxml'
import { inkIn, mixed, type Ink, type Palette } from './colour.ts'
import { firstIn, lookOf, type Chain, type Surroundings } from './inherit.ts'
import { order } from './order.data.ts'
import { fillIn, readFill, type Fill } from './read-fill.ts'
import { merged } from './text-layers.ts'

export interface Line { readonly ink: Ink; readonly width: number; readonly dash: string; readonly ownDash: readonly number[] | undefined; readonly cap: 'butt' | 'round' | 'square'; readonly join: 'miter' | 'round' | 'bevel'; readonly start: Head | undefined; readonly end: Head | undefined; readonly notes: readonly string[] }
export interface OuterShadow { readonly ink: Ink; readonly blur: number; readonly distance: number; readonly angle: number; readonly turns: boolean; readonly scaled: boolean }
export interface Effects { readonly shadow: OuterShadow | undefined; readonly notes: readonly string[] }

const formats = (around: Surroundings, list: string): readonly Element[] => { const found = at(around.theme, 'a:themeElements', 'a:fmtScheme', list); return found === undefined ? [] : elementsOf(found) }
export const styleOf = (chain: Chain): Element | undefined => firstIn(chain, (shape) => child(shape, 'p:style'))
function uptoStyle(chain: Chain): Chain { const last = chain.shapes.findIndex((shape) => child(shape, 'p:style') !== undefined); return last < 0 ? chain : { ...chain, shapes: chain.shapes.slice(0, last + 1) } }
export function themedFill(reference: Element | undefined, around: Surroundings, palette: Palette): Fill | undefined {
  const index = numberAt(reference, 'idx') ?? 0, e = index >= 1001 ? formats(around, 'a:bgFillStyleLst')[index - 1001] : index >= 1 && index < 1000 ? formats(around, 'a:fillStyleLst')[index - 1] : undefined
  return e === undefined ? undefined : readFill(e, palette, inkIn(reference, palette))
}
export function fillOf(chain: Chain, around: Surroundings, palette: Palette, group: Fill | undefined): Fill {
  const themed = themedFill(child(styleOf(chain), 'a:fillRef'), around, palette), e = firstIn(themed === undefined ? chain : uptoStyle(chain), (shape) => fillIn(lookOf(shape)))
  if (e?.name === 'a:grpFill') return group ?? { kind: 'none' }
  return e === undefined || e.name === 'a:gradFill' && child(e, 'a:gsLst') === undefined ? themed ?? { kind: 'none' } : readFill(e, palette)
}
export function lineOf(chain: Chain, around: Surroundings, palette: Palette): Line | undefined {
  const reference = child(styleOf(chain), 'a:lnRef'), index = numberAt(reference, 'idx') ?? 0, themed = index > 0 ? formats(around, 'a:lnStyleLst')[index - 1] : undefined
  const whole = [...(themed === undefined ? chain : uptoStyle(chain)).shapes].reverse().reduce<Element | undefined>((now, shape) => merged(now, child(lookOf(shape), 'a:ln'), order.line), themed)
  return whole === undefined ? undefined : readLine(whole, palette, inkIn(reference, palette))
}
export function themedLine(reference: Element | undefined, around: Surroundings, palette: Palette): Line | undefined {
  const e = formats(around, 'a:lnStyleLst')[(numberAt(reference, 'idx') ?? 0) - 1]
  return e === undefined ? undefined : readLine(e, palette, inkIn(reference, palette))
}
const kinds: readonly HeadKind[] = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'], sizes: readonly HeadSize[] = ['sm', 'med', 'lg']
function headOf(e: Element | undefined): Head | undefined {
  const kind = kinds.find((k) => k === e?.attributes['type']), size = (name: string): HeadSize => sizes.find((s) => s === e?.attributes[name]) ?? 'med'
  return kind === undefined || kind === 'none' ? undefined : { kind, width: size('w'), length: size('len') }
}
const compounds: ReadonlyMap<string, string> = new Map([['dbl', 'A double line'], ['thickThin', 'A thick and thin line'], ['thinThick', 'A thin and thick line'], ['tri', 'A triple line']])
export function readLine(e: Element, palette: Palette, holder?: Ink): Line | undefined {
  const found = fillIn(e), fill = found === undefined ? undefined : readFill(found, palette, holder), notes: string[] = []
  const ink = fill?.kind === 'solid' ? fill.ink : fill?.kind === 'gradient' ? fill.stops.reduce((now, s, i) => (i === 0 ? s : { colour: mixed(s.colour, now.colour, 1 / (i + 1)), opacity: now.opacity }), fill.stops[0] ?? { colour: '#000000', opacity: 1 }) : fill?.kind === 'pattern' ? fill.fore : undefined
  if (ink === undefined) return undefined
  if (fill?.kind === 'gradient' || fill?.kind === 'pattern') notes.push('A line with a gradient or a pattern is drawn in one colour')
  const compound = compounds.get(e.attributes['cmpd'] ?? '')
  if (compound !== undefined) notes.push(`${compound} is drawn as one line`)
  const custom = child(e, 'a:custDash'), cap = e.attributes['cap']
  return {
    ink: { colour: ink.colour, opacity: ink.opacity }, width: (numberAt(e, 'w') ?? 9_525) / 12_700, dash: child(e, 'a:prstDash')?.attributes['val'] ?? 'solid', ownDash: custom === undefined ? undefined : elementsOf(custom).flatMap((d) => [(numberAt(d, 'd') ?? 0) / 100_000, (numberAt(d, 'sp') ?? 0) / 100_000]),
    cap: cap === 'rnd' ? 'round' : cap === 'sq' ? 'square' : 'butt', join: child(e, 'a:miter') !== undefined ? 'miter' : child(e, 'a:bevel') !== undefined ? 'bevel' : 'round', start: headOf(child(e, 'a:headEnd')), end: headOf(child(e, 'a:tailEnd')), notes,
  }
}
const effectNames: ReadonlyMap<string, string> = new Map([['a:glow', 'A glow'], ['a:innerShdw', 'An inner shadow'], ['a:reflection', 'A reflection'], ['a:softEdge', 'A soft edge'], ['a:blur', 'A blur'], ['a:prstShdw', 'A shadow of an old kind'], ['a:fillOverlay', 'A fill laid over another']])
export function readEffects(holder: Element | undefined, palette: Palette, colour?: Ink): Effects {
  const list = child(holder, 'a:effectLst'), shadow = child(list, 'a:outerShdw'), ink = inkIn(shadow, palette, colour)
  const notes = [...(list === undefined ? [] : elementsOf(list)).flatMap((e) => { const name = effectNames.get(e.name); return name === undefined ? [] : [`${name} is not drawn`] }), ...(child(holder, 'a:effectDag') === undefined ? [] : ['A chain of effects is not drawn'])]
  if (shadow === undefined || ink === undefined) return { shadow: undefined, notes }
  const scaled = ['sx', 'sy'].some((n) => (numberAt(shadow, n) ?? 100_000) !== 100_000) || ['kx', 'ky'].some((n) => (numberAt(shadow, n) ?? 0) !== 0)
  return { shadow: { ink, blur: (numberAt(shadow, 'blurRad') ?? 0) / 12_700, distance: (numberAt(shadow, 'dist') ?? 0) / 12_700, angle: (numberAt(shadow, 'dir') ?? 0) / 60_000, turns: shadow.attributes['rotWithShape'] !== '0', scaled }, notes: scaled ? [...notes, 'A shadow of another size or slant is drawn plainly'] : notes }
}
export function effectsOf(chain: Chain, around: Surroundings, palette: Palette): Effects {
  const own = firstIn(chain, (shape) => { const look = lookOf(shape); return child(look, 'a:effectLst') === undefined && child(look, 'a:effectDag') === undefined ? undefined : look })
  const reference = child(styleOf(chain), 'a:effectRef'), index = numberAt(reference, 'idx') ?? 0, themed = own === undefined && index > 0 ? formats(around, 'a:effectStyleLst')[index - 1] : undefined
  const effects = readEffects(own ?? themed, palette, inkIn(reference, palette)), depth = firstIn(chain, (shape) => child(lookOf(shape), 'a:sp3d') ?? child(lookOf(shape), 'a:scene3d')) ?? child(themed, 'a:sp3d')
  return isFlat(depth) && isFlat(child(themed, 'a:scene3d')) ? effects : { ...effects, notes: [...effects.notes, 'A shape with depth is drawn flat'] }
}
function isFlat(e: Element | undefined): boolean {
  if (e === undefined) return true
  if (e.name === 'a:scene3d') { const camera = child(e, 'a:camera'); return camera === undefined || camera.attributes['prst'] === 'orthographicFront' && child(camera, 'a:rot') === undefined }
  return elementsOf(e).length === 0 && (numberAt(e, 'extrusionH') ?? 0) === 0
}
