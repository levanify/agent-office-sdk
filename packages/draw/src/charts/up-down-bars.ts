import { child, type Element } from '@office/ooxml'
import type { Instruction } from '../model/drawing.ts'
import { rectangle } from '../text/draw-line.ts'
import { valueOf } from './assembled.ts'
import type { LookPainter } from './paint-looks.ts'
import { themeShade } from './theme-colours.ts'

export interface Move {
  readonly x: number
  readonly from: number
  readonly to: number
  readonly falls: boolean
}
const usualGap = 150
export function upDownBars(
  bars: Element,
  moves: readonly Move[],
  slot: number,
  looks: LookPainter,
): readonly Instruction[] {
  const width = slot / (1 + Number(valueOf(bars, 'c:gapWidth') ?? usualGap) / 100),
    ink = themeShade('tx1', looks.theme),
    paper = themeShade('bg1', looks.theme)
  return moves.flatMap(({ x, from, to, falls }) => {
    const look = child(child(bars, falls ? 'c:downBars' : 'c:upBars'), 'c:spPr'),
      left = x - width / 2,
      frame = { x: left, y: Math.min(from, to), width, height: Math.abs(from - to) }
    return looks.shape(
      frame.height === 0 ? `M${left} ${from}H${left + width}` : rectangle(frame.x, frame.y, frame.width, frame.height),
      frame,
      look,
      { fill: falls ? ink : paper, line: ink },
    )
  })
}
