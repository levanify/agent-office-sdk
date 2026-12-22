import { dashLengths, type Instruction, type Stroke } from '@office/draw'
import type { Line } from '../model/lines.ts'

const part = (colour: string, at: number): number => Number.parseInt(colour.slice(at, at + 2), 16) / 255
export const isDark = (colour: string | undefined): boolean =>
  colour !== undefined &&
  /^#[0-9A-F]{6}$/i.test(colour) &&
  part(colour, 1) * 0.3 + part(colour, 3) * 0.59 + part(colour, 5) * 0.11 < 0.4

const dashes: ReadonlyMap<string, string> = new Map([
  ['dotted', 'sysDot'],
  ['dashed', 'dash'],
  ['dashSmallGap', 'sysDash'],
  ['dotDash', 'dashDot'],
  ['dotDotDash', 'lgDashDotDot'],
  ['dashDotStroked', 'dashDot'],
])
export function ruled(line: Line | undefined, path: string, across: readonly [number, number]): readonly Instruction[] {
  if (line === undefined || line.kind === 'nil' || line.kind === 'none') return []
  const stroke = (width: number): Stroke => {
    const dash = dashLengths(dashes.get(line.kind) ?? 'solid', width)
    return { colour: line.colour, width, ...(dash === undefined ? {} : { dash }) }
  }
  if (!/^(double|triple)$/.test(line.kind)) return [{ kind: 'path', path, stroke: stroke(line.width) }]
  const [x, y] = across,
    gap = line.width
  return (line.kind === 'triple' ? [-2, 0, 2] : [-1, 1]).map((side): Instruction => ({
    kind: 'group',
    matrix: [1, 0, 0, 1, x * gap * side, y * gap * side],
    inside: [{ kind: 'path', path, stroke: stroke(line.width) }],
  }))
}
export const filledBox = (path: string, colour: string | undefined): readonly Instruction[] =>
  colour === undefined ? [] : [{ kind: 'path', path, fill: { kind: 'solid', colour } }]
