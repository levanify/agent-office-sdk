import { attribute, type Element } from '@office/ooxml'
import type { Line } from '../../model/lines.ts'
import { colourIn, type Theme } from '../../model/theme.ts'
import { borderNames, palette, shadeNames } from '../codes.data.ts'
import { two, type Codes } from './bytes.ts'

const pairs = (hex: string): Codes => [1, 3, 5].map((at) => Number.parseInt(hex.slice(at, at + 2), 16))
export const colourCodes = (hex: string | undefined): Codes => (hex === undefined ? [0, 0, 0, 255] : [...pairs(hex), 0])
export function nearestColour(hex: string | undefined): number {
  if (hex === undefined) return 0
  const wanted = pairs(hex)
  let best = 1,
    least = Infinity
  palette.forEach(([own], index) => {
    if (index === 0) return
    const far = pairs(`#${own}`).reduce(
      (sum, part, i) => sum + (part - (wanted[i] ?? 0)) * (part - (wanted[i] ?? 0)),
      0,
    )
    if (far < least) [best, least] = [index, far]
  })
  return best
}
const kindOf = (name: string): number =>
  Math.max(
    1,
    borderNames.findIndex((one, i) => i > 0 && one === name),
  )
const widthOf = ({ width }: Line): number => Math.max(2, Math.min(255, Math.round(width * 8)))
export const oldLine = (line: Line | undefined): Codes =>
  line === undefined || line.kind === 'nil' || line.kind === 'none'
    ? [0, 0, 0, 0]
    : [widthOf(line), kindOf(line.kind), nearestColour(line.colour), Math.min(31, line.space)]
export const newLine = (line: Line | undefined): Codes =>
  line === undefined || line.kind === 'nil' || line.kind === 'none'
    ? [0, 0, 0, 255, 0, 0, 0, 0]
    : [...colourCodes(line.colour), widthOf(line), kindOf(line.kind), Math.min(31, line.space), 0]
export interface Shade {
  readonly old: Codes
  readonly now: Codes
}
export function shadeCodes(fill: string | undefined, pattern = 0, colour?: string): Shade {
  return {
    old: two(nearestColour(colour) | (nearestColour(fill) << 5) | (pattern << 10)),
    now: [...colourCodes(colour), ...colourCodes(fill), ...two(pattern)],
  }
}
export function shadeOf(theme: Theme, shade: Element | undefined): Shade | undefined {
  if (shade === undefined) return undefined
  const kind = attribute(shade, 'w:val') ?? 'clear'
  return kind === 'nil'
    ? undefined
    : shadeCodes(
        colourIn(theme, shade, 'fill'),
        Math.max(
          0,
          shadeNames.findIndex((name) => name === kind),
        ),
        colourIn(theme, shade, 'border'),
      )
}
