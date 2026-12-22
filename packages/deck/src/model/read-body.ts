import { floorKey } from './font-floor.ts'
import type { TextScale } from '@office/draw'
import { child, element, numberAt, shareAt, withAttributes, withChild, without, type Element } from '@office/ooxml'
import type { ShapeId, SlideId } from './ids.ts'
import { toPoints } from './ids.ts'
import type { Chain } from './inherit.ts'
import { order } from './order.data.ts'
import type { ShapePosition } from './position.ts'
import { merged } from './text-layers.ts'

export interface Insets {
  readonly left: number
  readonly top: number
  readonly right: number
  readonly bottom: number
}
export interface BodySettings {
  readonly insets: Insets
  readonly anchor: 'top' | 'middle' | 'bottom'
  readonly centred: boolean
  readonly wrap: boolean
  readonly turn: 0 | 90 | 270
  readonly stacked: boolean
  readonly columns: { readonly count: number; readonly gap: number }
  readonly fit: 'none' | 'shrink' | 'grow'
  readonly minFont?: number | undefined
  readonly scale: TextScale
  readonly changed: boolean
  readonly rotation: number
  readonly warped: boolean
  readonly cut: boolean
  readonly cutSides?: boolean
}
export const changedText = 'office:refit'
export const anchorOf = (name: string | undefined): BodySettings['anchor'] =>
  name === 'ctr' ? 'middle' : name === 'b' ? 'bottom' : 'top'
export const bodySettingsIn = (chain: Chain): Element | undefined =>
  [...chain.shapes]
    .reverse()
    .reduce<Element | undefined>(
      (now, shape) => merged(now, child(child(shape, 'p:txBody'), 'a:bodyPr'), order.bodySettings),
      undefined,
    )
export function readBody(e: Element | undefined): BodySettings {
  const inset = (name: string, usual: number): number => toPoints(numberAt(e, name) ?? usual),
    vert = e?.attributes['vert'] ?? 'horz',
    shrink = child(e, 'a:normAutofit'),
    warp = child(e, 'a:prstTxWarp')?.attributes['prst'] ?? 'textNoShape'
  return {
    insets: {
      left: inset('lIns', 91_440),
      top: inset('tIns', 45_720),
      right: inset('rIns', 91_440),
      bottom: inset('bIns', 45_720),
    },
    anchor: anchorOf(e?.attributes['anchor']),
    centred: e?.attributes['anchorCtr'] === '1',
    wrap: e?.attributes['wrap'] !== 'none',
    turn: vert === 'vert270' ? 270 : vert === 'horz' ? 0 : 90,
    stacked: vert !== 'horz' && vert !== 'vert' && vert !== 'vert270',
    columns: { count: numberAt(e, 'numCol') ?? 1, gap: toPoints(numberAt(e, 'spcCol') ?? 0) },
    minFont: numberAt(shrink, floorKey),
    fit: shrink !== undefined ? 'shrink' : child(e, 'a:spAutoFit') !== undefined ? 'grow' : 'none',
    scale: { font: shareAt(shrink, 'fontScale') ?? 1, spacing: shareAt(shrink, 'lnSpcReduction') ?? 0 },
    changed: e?.attributes[changedText] === '1',
    rotation: (numberAt(e, 'rot') ?? 0) / 60_000,
    warped: warp !== 'textNoShape',
    cutSides: e?.attributes['horzOverflow'] === 'clip',
    cut: e?.attributes['vertOverflow'] === 'clip' || e?.attributes['vertOverflow'] === 'ellipsis',
  }
}
export const withChangedText = (body: Element): Element => {
  const settings = child(body, 'a:bodyPr')
  return settings === undefined
    ? body
    : withChild(body, withAttributes(settings, { [changedText]: '1' }), order.textBody)
}

export interface TextFit {
  readonly slide: SlideId
  readonly shape: ShapeId
  readonly scale: TextScale
  readonly position?: ShapePosition | undefined
}
export function withScale(settings: Element, scale: TextScale): Element {
  const part = (share: number): string => String(Math.round(share * 100_000))
  return withChild(
    without(settings, 'a:noAutofit', 'a:normAutofit', 'a:spAutoFit'),
    element('a:normAutofit', {
      ...(scale.font < 1 ? { fontScale: part(scale.font) } : {}),
      ...(scale.spacing > 0 ? { lnSpcReduction: part(scale.spacing) } : {}),
    }),
    order.bodySettings,
  )
}
