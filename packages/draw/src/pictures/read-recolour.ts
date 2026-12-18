import { child, elementsOf, everyElement, numberAt, type Element } from '@office/ooxml'
import type { Recolouring } from '../model/drawing.ts'

export interface PictureLook { readonly recolour: readonly Recolouring[]; readonly opacity: number; readonly notes: readonly string[] }
type InkOf = (holder: Element) => { readonly colour: string; readonly opacity: number } | undefined
const share = (e: Element, name: string, otherwise: number): number => (numberAt(e, name) ?? otherwise) / 100_000
const holding = (colour: Element): Element => ({ name: 'a:ink', attributes: {}, children: [colour] })

export function pictureLook(blip: Element | undefined, inkOf: InkOf): PictureLook {
  const recolour: Recolouring[] = [], notes: string[] = []
  let opacity = 1
  for (const e of blip === undefined ? [] : elementsOf(blip)) {
    switch (e.name) {
      case 'a:duotone': {
        const [first, second] = elementsOf(e), dark = first === undefined ? undefined : inkOf(holding(first)), light = second === undefined ? undefined : inkOf(holding(second))
        if (dark !== undefined && light !== undefined) recolour.push({ kind: 'two_tones', dark: dark.colour, light: light.colour })
        break
      }
      case 'a:grayscl': recolour.push({ kind: 'grey' }); break
      case 'a:biLevel': recolour.push({ kind: 'black_and_white', from: share(e, 'thresh', 50_000) }); break
      case 'a:lum': { const bright = share(e, 'bright', 0), contrast = share(e, 'contrast', 0); if (bright !== 0 || contrast !== 0) recolour.push({ kind: 'light', bright, contrast }); break }
      case 'a:clrChange': {
        const from = child(e, 'a:clrFrom'), to = child(e, 'a:clrTo'), was = from === undefined ? undefined : inkOf(from), now = to === undefined ? undefined : inkOf(to)
        if (was !== undefined && now !== undefined) recolour.push({ kind: 'replaced', colour: was.colour, to: now.colour, opacity: e.attributes['useA'] === '0' ? 1 : now.opacity })
        break
      }
      case 'a:clrRepl': { const ink = inkOf(e); if (ink !== undefined) { recolour.push({ kind: 'one_colour', colour: ink.colour }); opacity *= ink.opacity } break }
      case 'a:tint': recolour.push({ kind: 'tinted', hue: (numberAt(e, 'hue') ?? 0) / 60_000, share: share(e, 'amt', 0) }); notes.push('A tinted picture is drawn close to it'); break
      case 'a:hsl': recolour.push({ kind: 'shifted', hue: (numberAt(e, 'hue') ?? 0) / 60_000, full: share(e, 'sat', 0), light: share(e, 'lum', 0) }); break
      case 'a:alphaModFix': opacity *= share(e, 'amt', 100_000); break
      case 'a:extLst': case 'a:alphaMod': case 'a:fillOverlay': if (e.name !== 'a:extLst') notes.push('A picture with another picture or colour laid over it is drawn without that'); break
      case 'a:blur': notes.push('A blurred picture is drawn sharp'); break
      default: notes.push('A picture whose transparency follows a rule is drawn without that rule')
    }
  }
  return { recolour, opacity: Math.min(1, Math.max(0, opacity)), notes }
}
const effects: ReadonlySet<string> = new Set(['a:outerShdw', 'a:innerShdw', 'a:prstShdw', 'a:glow', 'a:softEdge', 'a:reflection', 'a:scene3d', 'a:sp3d'])
export function effectNotes(look: Element | undefined): readonly string[] {
  if (look !== undefined) for (const e of everyElement(look)) if (effects.has(e.name)) return ['A picture with a shadow, a glow or another effect is drawn without it']
  return []
}
export interface Cut { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
export interface OldPictureLook { readonly recolour: readonly Recolouring[]; readonly crop: Cut | undefined }
export function oldPictureLook({ attributes }: Element): OldPictureLook {
  const part = (name: string, otherwise = 0): number => { const value = attributes[name] ?? '', n = Number.parseFloat(value); return !Number.isFinite(n) ? otherwise : value.endsWith('f') ? n / 65_536 : value.endsWith('%') ? n / 100 : n }, on = (name: string): boolean => /^(t|true|1)$/.test(attributes[name] ?? '')
  const crop = { left: part('cropleft'), top: part('croptop'), right: part('cropright'), bottom: part('cropbottom') }, times = part('gain', 1), bright = part('blacklevel') * 2, clear = /#[0-9a-f]{6}/i.exec(attributes['chromakey'] ?? '')?.[0]
  return {
    crop: Object.values(crop).some((n) => n !== 0) ? crop : undefined,
    recolour: [
      ...(clear === undefined ? [] : [{ kind: 'replaced', colour: clear, to: clear, opacity: 0 } as const]), ...(on('grayscale') ? [{ kind: 'grey' } as const] : []), ...(on('bilevel') ? [{ kind: 'black_and_white', from: 0.5 } as const] : []),
      ...(times === 1 && bright === 0 ? [] : [{ kind: 'light', bright, contrast: times >= 1 ? 1 - 1 / times : Math.max(0, times) - 1 } as const]),
    ],
  }
}
