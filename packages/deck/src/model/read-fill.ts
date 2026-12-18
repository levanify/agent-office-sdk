import { at, child, childrenOf, elementsOf, numberAt, type Element } from '@office/ooxml'
import { inkIn, type Ink, type Palette } from './colour.ts'
import { cropOf, type Crop } from './picture.ts'
import { readReference } from './relations.ts'

export interface GradientStop extends Ink { readonly at: number }
export interface Tiles { readonly across: number; readonly down: number; readonly x: number; readonly y: number; readonly align: string; readonly flip: string }
export type Fill =
  | { readonly kind: 'none' }
  | { readonly kind: 'solid'; readonly ink: Ink }
  | { readonly kind: 'gradient'; readonly stops: readonly GradientStop[]; readonly shape: 'line' | 'circle' | 'rect' | 'shape'; readonly angle: number; readonly scaled: boolean; readonly centre: { readonly x: number; readonly y: number }; readonly turns: boolean }
  | { readonly kind: 'pattern'; readonly name: string; readonly fore: Ink; readonly back: Ink }
  | { readonly kind: 'picture'; readonly media: string | undefined; readonly crop: Crop; readonly inset: Crop; readonly opacity: number; readonly tiles: Tiles | undefined; readonly notes: readonly string[] }
const fills: readonly string[] = ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill', 'p:blipFill']
export const fillIn = (look: Element | undefined): Element | undefined => (look === undefined ? undefined : elementsOf(look).find((e) => fills.includes(e.name)))
const share = (e: Element | undefined, name: string, otherwise = 0): number => (numberAt(e, name) ?? otherwise) / 100_000
const black: Ink = { colour: '#000000', opacity: 1 } as const, white: Ink = { colour: '#FFFFFF', opacity: 1 } as const

export function readFill(e: Element, palette: Palette, holder?: Ink): Fill {
  switch (e.name) {
    case 'a:solidFill': { const ink = inkIn(e, palette, holder); return ink === undefined ? { kind: 'none' } : { kind: 'solid', ink } }
    case 'a:gradFill': return gradient(e, palette, holder)
    case 'a:pattFill': return { kind: 'pattern', name: e.attributes['prst'] ?? 'pct5', fore: inkIn(child(e, 'a:fgClr'), palette, holder) ?? black, back: inkIn(child(e, 'a:bgClr'), palette, holder) ?? white }
    case 'a:blipFill': case 'p:blipFill': return picture(e)
    default: return { kind: 'none' }
  }
}
function gradient(e: Element, palette: Palette, holder: Ink | undefined): Fill {
  const stops = childrenOf(child(e, 'a:gsLst'), 'a:gs').flatMap((gs) => { const ink = inkIn(gs, palette, holder); return ink === undefined ? [] : [{ ...ink, at: share(gs, 'pos') }] })
  const line = child(e, 'a:lin'), path = child(e, 'a:path'), inner = child(path, 'a:fillToRect'), [only] = stops
  if (only === undefined) return { kind: 'none' }
  if (stops.length === 1) return { kind: 'solid', ink: only }
  const kind = path?.attributes['path'], left = share(inner, 'l'), right = share(inner, 'r'), top = share(inner, 't'), bottom = share(inner, 'b')
  return {
    kind: 'gradient', stops: [...stops].sort((a, b) => a.at - b.at), shape: path === undefined ? 'line' : kind === 'circle' || kind === 'rect' ? kind : 'shape', angle: (numberAt(line, 'ang') ?? 0) / 60_000, scaled: line?.attributes['scaled'] === '1',
    centre: { x: (left + 1 - right) / 2, y: (top + 1 - bottom) / 2 }, turns: e.attributes['rotWithShape'] !== '0',
  }
}
const changes: ReadonlyMap<string, string> = new Map([['a:duotone', 'recoloured in two tones'], ['a:clrChange', 'with one colour replaced'], ['a:biLevel', 'in black and white'], ['a:grayscl', 'in grey'], ['a:lum', 'with another brightness'], ['a:clrRepl', 'recoloured'], ['a:hsl', 'recoloured'], ['a:tint', 'tinted'], ['a:blur', 'blurred']])
function picture(e: Element): Fill {
  const blip = child(e, 'a:blip'), reference = readReference(blip?.attributes['r:embed']), tile = child(e, 'a:tile'), inset = at(e, 'a:stretch', 'a:fillRect')
  const notes = [...(blip === undefined ? [] : elementsOf(blip)).flatMap((c) => { const how = changes.get(c.name); return how === undefined ? [] : [`A picture that the file shows ${how} is drawn as it is`] }), ...(elementsOf(child(blip, 'a:extLst') ?? { name: '', attributes: {}, children: [] }).some((x) => elementsOf(x).some((i) => i.name === 'a14:imgProps')) ? ['A picture with corrections or an artistic effect is drawn as it is'] : [])]
  return {
    kind: 'picture', media: reference === undefined || reference.external ? undefined : reference.target, crop: cropOf(e), inset: { left: share(inset, 'l'), top: share(inset, 't'), right: share(inset, 'r'), bottom: share(inset, 'b') },
    opacity: share(child(blip, 'a:alphaModFix'), 'amt', 100_000), notes: reference?.external === true ? ['A picture that is kept outside the file is not shown', ...notes] : notes,
    tiles: tile === undefined ? undefined : { across: share(tile, 'sx', 100_000), down: share(tile, 'sy', 100_000), x: (numberAt(tile, 'tx') ?? 0) / 12_700, y: (numberAt(tile, 'ty') ?? 0) / 12_700, align: tile.attributes['algn'] ?? 'tl', flip: tile.attributes['flip'] ?? 'none' },
  }
}
