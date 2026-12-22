import { WarpInput, withWarp } from './text-warp.ts'
import { floorKey } from './font-floor.ts'
import { nativeMode, writingModes } from './writing-mode.ts'
import { z } from 'zod'
import { child, element, withAttributes, withChild, without, withChildren, type Element } from '@office/ooxml'
import { ShapeFill, withShapeFill } from './shape-gradient.ts'
import { toUnits } from './ids.ts'
import { order } from './order.data.ts'
import { readPiece } from './pieces.ts'
import { ColourInput, colourElement, LineInput, withLine } from './style-input.ts'
import { emptyBody } from './text-body.ts'

export const ShadowInput = z.union([
  z.literal('none'),
  z.strictObject({
    colour: ColourInput.default({ fixed: '#000000', opacity: 0.35 }),
    blur: z.number().min(0).max(500).default(4),
    distance: z.number().min(0).max(500).default(3),
    angle: z.number().min(0).max(360).default(45),
  }),
])
export const TextFitInput = z
  .strictObject({
    warp: WarpInput.optional(),
    minFont: z.number().min(1).max(4000).optional().describe('Minimum points with shrink'),
    writingMode: z.enum(writingModes).optional(),
    fit: z.enum(['none', 'shrink', 'grow']).optional().describe('shrink scales text, grow expands the box'),
    wrap: z.boolean().optional(),
    anchor: z.enum(['top', 'middle', 'bottom']).optional(),
    inset: z
      .strictObject({
        left: z.number().min(0).max(1000).optional(),
        top: z.number().min(0).max(1000).optional(),
        right: z.number().min(0).max(1000).optional(),
        bottom: z.number().min(0).max(1000).optional(),
      })
      .optional(),
    columns: z.int().min(1).max(16).optional(),
  })
  .refine((value) => value.minFont === undefined || value.fit === 'shrink', 'Use minFont with shrink')
export const LookInput = z.strictObject({
  fill: ShapeFill.optional(),
  line: LineInput.optional(),
  shadow: ShadowInput.nullable().optional(),
  textBox: TextFitInput.optional(),
  description: z.string().max(10_000).optional().describe('What it shows, for people who cannot see it'),
})
export type LookInput = z.infer<typeof LookInput>

const anchors = { top: 't', middle: 'ctr', bottom: 'b' } as const,
  effects = [
    'a:blur',
    'a:fillOverlay',
    'a:glow',
    'a:innerShdw',
    'a:outerShdw',
    'a:prstShdw',
    'a:reflection',
    'a:softEdge',
  ] as const
export function withTextFit(body: Element, input: z.infer<typeof TextFitInput>): Element {
  const before = child(body, 'a:bodyPr') ?? element('a:bodyPr'),
    inset = (value: number | undefined, now: string | undefined): string | undefined =>
      value === undefined ? now : String(toUnits(value))
  const { attributes } = before
  const changed = withAttributes(before, {
    ...(input.writingMode === undefined ? {} : { vert: nativeMode[input.writingMode] }),
    ...(input.wrap === undefined ? {} : { wrap: input.wrap ? 'square' : 'none' }),
    ...(input.anchor === undefined ? {} : { anchor: anchors[input.anchor] }),
    ...(input.columns === undefined ? {} : { numCol: input.columns }),
    lIns: inset(input.inset?.left, attributes['lIns']),
    tIns: inset(input.inset?.top, attributes['tIns']),
    rIns: inset(input.inset?.right, attributes['rIns']),
    bIns: inset(input.inset?.bottom, attributes['bIns']),
  })
  const next =
    input.fit === undefined
      ? changed
      : withChild(
          without(changed, 'a:noAutofit', 'a:normAutofit', 'a:spAutoFit'),
          element(input.fit === 'none' ? 'a:noAutofit' : input.fit === 'shrink' ? 'a:normAutofit' : 'a:spAutoFit', {
            [floorKey]: input.minFont,
          }),
          order.bodySettings,
        )
  return withChild(body, withWarp(next, input.warp), order.textBody)
}
export function withLook(look: Element, input: LookInput): Element {
  const name = look.name
  let next = look
  if (input.fill !== undefined) next = withShapeFill(next, input.fill)
  if (input.line !== undefined) next = withChild(next, withLine(child(next, 'a:ln'), input.line), order.shapeLook)
  if (input.shadow === undefined) return next
  next = without(next, 'a:effectDag')
  if (input.shadow === null) return without(next, 'a:effectLst')
  const list = child(next, 'a:effectLst') ?? element('a:effectLst')
  if (input.shadow === 'none')
    return withChild(next, without(list, 'a:outerShdw', 'a:prstShdw', 'a:innerShdw'), order.shapeLook)
  const shadow = element(
    'a:outerShdw',
    {
      blurRad: toUnits(input.shadow.blur),
      dist: toUnits(input.shadow.distance),
      dir: Math.round(input.shadow.angle * 60_000),
      algn: 'ctr',
      rotWithShape: '0',
    },
    [colourElement(input.shadow.colour)],
  )
  return withChild(
    next,
    withChild(without(list, 'a:prstShdw'), shadow, effects),
    name === 'p:grpSpPr' ? order.groupLook : order.shapeLook,
  )
}
export const lookPiece = (shape: Element, input: LookInput): readonly Element[] => {
  const piece = readPiece(shape, 'look')
  return piece.children.flatMap((c) => (typeof c === 'string' ? [] : [c.name === 'p:style' ? c : withLook(c, input)]))
}
export const describedPiece = (shape: Element, description: string): readonly Element[] =>
  readPiece(shape, 'about').children.flatMap((c) =>
    typeof c === 'string'
      ? []
      : [
          withChildren(
            c,
            c.children.map((d) =>
              typeof d !== 'string' && d.name === 'p:cNvPr' ? withAttributes(d, { descr: description }) : d,
            ),
          ),
        ],
  )
export const bodyOrEmpty = (shape: Element): Element => child(shape, 'p:txBody') ?? emptyBody('p:txBody')
export function withWholeLook(shape: Element, input: LookInput): Element {
  return withChildren(
    shape,
    shape.children.map((c) =>
      typeof c === 'string'
        ? c
        : c.name === 'p:spPr'
          ? withLook(c, input)
          : c.name === 'p:txBody' && input.textBox !== undefined
            ? withTextFit(c, input.textBox)
            : c,
    ),
  )
}
