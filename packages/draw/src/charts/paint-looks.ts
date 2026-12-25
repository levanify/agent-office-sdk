import { attribute, child, childrenOf, numberAt, type Element } from '@office/ooxml'
import type { Frame, Instruction, Paint, Stroke } from '../model/drawing.ts'
import { dashLengths, linearPaint, patternFill, radialPaint, type Stop } from '../layout/fills.ts'
import { blend, childFill, linePart, shadeOf, themeShade, type ChartTheme, type Shade } from './theme-colours.ts'

export interface PaintedLook {
  readonly fill: Shade | Element | undefined
  readonly stroke: Stroke | undefined
}
const strokeFrom = (shade: Shade, width: number, dash: readonly number[] | undefined, round: boolean): Stroke => ({
  colour: shade.colour,
  width,
  ...(shade.opacity < 1 ? { opacity: shade.opacity } : {}),
  ...(dash === undefined ? {} : { dash }),
  ...(round ? ({ cap: 'round', join: 'round' } as const) : {}),
})
export interface UsualLook {
  readonly fill?: Shade | undefined
  readonly line?: Shade | undefined
  readonly width?: number | undefined
}
export function strokeOf(look: Element | undefined, theme: ChartTheme, usual: UsualLook): Stroke | undefined {
  const line = linePart(look),
    width = (numberAt(line, 'w') ?? (usual.width ?? 0.75) * 12_700) / 12_700,
    fill = childFill(line),
    preset = attribute(child(line, 'a:prstDash'), 'val'),
    dash = preset === undefined ? undefined : dashLengths(preset, width),
    round = child(line, 'a:round') !== undefined || attribute(line, 'cap') === 'rnd'
  if (fill === undefined) return usual.line === undefined ? undefined : strokeFrom(usual.line, width, dash, round)
  const shade =
    fill.name === 'a:gradFill'
      ? shadeOf(childrenOf(child(fill, 'a:gsLst'), 'a:gs')[0], theme)
      : fill.name === 'a:pattFill'
        ? shadeOf(child(fill, 'a:fgClr'), theme)
        : shadeOf(fill, theme)
  return fill.name === 'a:noFill' || shade === undefined
    ? undefined
    : strokeFrom(shade, Math.max(0.25, width), dash, round)
}
export const flatFill = (look: Element | undefined, theme: ChartTheme, usual: Shade | undefined): Shade | undefined => {
  const fill = childFill(look)
  if (fill === undefined) return usual
  return fill.name === 'a:noFill' || fill.name === 'a:grpFill'
    ? undefined
    : fill.name === 'a:gradFill'
      ? shadeOf(childrenOf(child(fill, 'a:gsLst'), 'a:gs')[0], theme)
      : fill.name === 'a:pattFill'
        ? shadeOf(child(fill, 'a:fgClr'), theme)
        : fill.name === 'a:blipFill'
          ? { colour: '#BFBFBF', opacity: 1 }
          : shadeOf(fill, theme)
}
export function gradientPaint(fill: Element, frame: Frame, theme: ChartTheme): Paint | undefined {
  const stops = childrenOf(child(fill, 'a:gsLst'), 'a:gs').map((gs): Stop => {
      const shade = shadeOf(gs, theme) ?? themeShade('tx1', theme)
      return { at: (numberAt(gs, 'pos') ?? 0) / 100_000, colour: shade.colour, opacity: shade.opacity }
    }),
    line = child(fill, 'a:lin')
  if (stops.length === 0) return undefined
  return child(fill, 'a:path') === undefined
    ? linearPaint(frame, (numberAt(line, 'ang') ?? 0) / 60_000, stops, attribute(line, 'scaled') === '1')
    : radialPaint(frame, { x: 0.5, y: 0.5 }, stops)
}
export const solidPaint = (shade: Shade): Paint => ({
  kind: 'solid',
  colour: shade.colour,
  ...(shade.opacity < 1 ? { opacity: shade.opacity } : {}),
})
export class LookPainter {
  readonly theme: ChartTheme
  readonly #notes = new Set<string>()
  constructor(theme: ChartTheme) {
    this.theme = theme
  }
  get notes(): readonly string[] {
    return [...this.#notes]
  }
  note(text: string): void {
    this.#notes.add(text)
  }
  shape(path: string, frame: Frame, look: Element | undefined, usual: UsualLook): readonly Instruction[] {
    const fill = childFill(look),
      stroke = strokeOf(look, this.theme, usual),
      outline: readonly Instruction[] = stroke === undefined ? [] : [{ kind: 'path', path, stroke }]
    if (fill?.name === 'a:blipFill') this.note('A picture that fills a part of a chart is shown as grey')
    if (
      child(look, 'a:effectLst')?.children.length !== undefined &&
      (child(look, 'a:effectLst')?.children.length ?? 0) > 0
    )
      this.note('Shadows and glows in a chart are left out')
    if (fill?.name === 'a:pattFill')
      return [
        ...patternFill(attribute(fill, 'prst') ?? 'pct50', path, frame, {
          fore: shadeOf(child(fill, 'a:fgClr'), this.theme)?.colour ?? '#000000',
          back: shadeOf(child(fill, 'a:bgClr'), this.theme)?.colour,
        }),
        ...outline,
      ]
    const paint = fill?.name === 'a:gradFill' ? gradientPaint(fill, frame, this.theme) : undefined,
      flat = paint === undefined ? flatFill(look, this.theme, usual.fill) : undefined,
      filled = paint ?? (flat === undefined ? undefined : solidPaint(flat))
    return filled === undefined
      ? outline
      : [{ kind: 'path', path, fill: filled, ...(stroke === undefined ? {} : { stroke }) }]
  }
}
export const washed = (shade: Shade, share: number): Shade => ({
  colour: blend(shade.colour, '#FFFFFF', share),
  opacity: shade.opacity,
})
