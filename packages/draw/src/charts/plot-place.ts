import type { Element } from '@office/ooxml'
import type { Frame } from '../model/drawing.ts'
import type { LabelBand } from './axis-labels.ts'
import type { Axis } from './chart-spec.ts'
import type { Categories } from './chart-scales.ts'
import type { Written } from './chart-words.ts'
import type { Scale } from './scale.ts'

export interface DrawnAxis {
  readonly axis: Axis
  readonly horizontal: boolean
  readonly stands: number
  readonly ticks: readonly number[]
  readonly minor: readonly number[]
  readonly band: LabelBand
  readonly end: 'low' | 'high'
  readonly labelsAt: number
  readonly clear: number
  readonly title: { readonly written: Written; readonly turn: number; readonly layout: Element | undefined } | undefined
  readonly unit: Written | undefined
  readonly between: boolean
}
export interface Side {
  readonly categories: Categories | undefined
  readonly across: Scale | undefined
  readonly scale: Scale
  readonly x: DrawnAxis
  readonly y: DrawnAxis
}
export interface PlotSpace {
  readonly frame: Frame
  readonly flat: boolean
  readonly first: Side
  readonly second: Side | undefined
}
export const at = (
  { frame, flat }: PlotSpace,
  along: number,
  up: number,
): { readonly x: number; readonly y: number } =>
  flat
    ? { x: frame.x + up * frame.width, y: frame.y + frame.height - along * frame.height }
    : { x: frame.x + along * frame.width, y: frame.y + frame.height - up * frame.height }
