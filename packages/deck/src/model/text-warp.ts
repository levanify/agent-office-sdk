import { z } from 'zod'
import { child, element, elementsOf, withChild, type Element } from '@office/ooxml'
import { order } from './order.data.ts'

const presets = ['up', 'down', 'wave', 'doubleWave', 'slantUp', 'slantDown'] as const
const native = {
  up: 'textCurveUp',
  down: 'textCurveDown',
  wave: 'textWave1',
  doubleWave: 'textDoubleWave1',
  slantUp: 'textSlantUp',
  slantDown: 'textSlantDown',
} as const
export const WarpInput = z.union([
  z.literal('none'),
  z.strictObject({ preset: z.enum(presets), bend: z.number().min(1).max(12).optional().describe('Depth %') }),
])
type Preset = (typeof presets)[number]
export type Curve = { readonly preset: Preset; readonly bend: number }
export type TextWarp = Curve | 'none' | { readonly imported: string }
const guideName = (preset: Preset) => (preset === 'wave' || preset === 'doubleWave' ? 'adj1' : 'adj')
export function warpOf(body: Element | undefined): TextWarp {
  const node = child(body, 'a:prstTxWarp'),
    imported = node?.attributes['prst']
  if (imported === undefined || imported === 'textNoShape') return 'none'
  const preset = presets.find((key) => native[key] === imported)
  if (preset === undefined) return { imported }
  const guides = child(node, 'a:avLst')
  const formula = guides
    ? elementsOf(guides).find((g) => g.attributes['name'] === guideName(preset))?.attributes['fmla']
    : undefined
  const bend = formula === undefined ? 10 : Number(/^val (\d+)$/.exec(formula)?.[1]) / 1000
  return Number.isFinite(bend) && bend <= 100 ? { preset, bend } : { imported }
}
export function withWarp(settings: Element, warp: z.infer<typeof WarpInput> | undefined) {
  if (warp === undefined) return settings
  const prst = warp === 'none' ? 'textNoShape' : native[warp.preset]
  const guides =
    warp === 'none'
      ? []
      : [element('a:gd', { name: guideName(warp.preset), fmla: 'val ' + Math.round((warp.bend ?? 10) * 1000) })]
  return withChild(settings, element('a:prstTxWarp', { prst }, [element('a:avLst', {}, guides)]), order.bodySettings)
}
