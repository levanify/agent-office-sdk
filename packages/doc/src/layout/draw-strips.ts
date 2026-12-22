import { caretAt, drawLine, rectangle, type Instruction, type TextLayout } from '@office/draw'
import { filledBox, ruled } from './ink.ts'
import type { CellPart, PlacedStrip, RowStrip, Strip, TextStrip } from './strips.ts'

export function textLayout(strip: TextStrip, x: number, y: number): TextLayout {
  const line = strip.laid.lines[strip.line]
  return {
    lines:
      line === undefined
        ? []
        : [{ paragraph: 0, line, laid: strip.laid, left: x + strip.left, top: y + strip.lead, column: 0 }],
    width: 0,
    height: strip.height,
    overflow: 0,
    matrix: undefined,
    notExact: [],
  }
}
function drawDress(
  { dress, line, opens, closes, height, before, room }: TextStrip,
  x: number,
  y: number,
): readonly Instruction[] {
  if (dress === undefined) return []
  const { borders, fill } = dress,
    left = x + dress.from - (borders.left?.space ?? 0),
    right = x + dress.to + (borders.right?.space ?? 0),
    top = opens ? y + room : room > 0 ? y + room : y - before,
    bottom = y + height
  return [
    ...filledBox(rectangle(left, top, right - left, bottom - top), fill),
    ...(opens
      ? ruled(borders.top, `M${left} ${top}H${right}`, [0, 1])
      : line === 0
        ? ruled(borders.between, `M${left} ${y}H${right}`, [0, 1])
        : []),
    ...(closes ? ruled(borders.bottom, `M${left} ${bottom}H${right}`, [0, 1]) : []),
    ...ruled(borders.left, `M${left} ${top}V${bottom}`, [1, 0]),
    ...ruled(borders.right, `M${right} ${top}V${bottom}`, [1, 0]),
  ]
}
function drawTextStrip(strip: TextStrip, x: number, y: number): readonly Instruction[] {
  const { laid, text } = strip,
    line = laid.lines[strip.line]
  if (line === undefined) return []
  const objects = text.objects.filter((o) => o.at >= line.from && o.at < line.to),
    layout = objects.length === 0 ? undefined : textLayout(strip, x, y),
    baseline = y + strip.lead + line.baseline
  const bars = text.format.tabs.flatMap((stop): readonly Instruction[] =>
    stop.kind === 'bar' && strip.height > strip.room
      ? [
          {
            kind: 'path',
            path: `M${x + stop.at} ${y + strip.room}V${y + strip.height}`,
            stroke: { colour: '#000000', width: 0.5 },
          },
        ]
      : [],
  )
  return [
    ...drawDress(strip, x, y),
    ...bars,
    ...(strip.counter?.draw(x, baseline) ?? []),
    ...drawLine(laid, line, x + strip.left, y + strip.lead),
    ...objects.flatMap(({ at, object }) => {
      const seat = layout === undefined ? undefined : caretAt(layout, { paragraph: 0, at })
      return seat === undefined ? [] : object.draw(seat.x, baseline - object.height)
    }),
  ]
}
function cellLines(
  { lines, width }: CellPart,
  x: number,
  y: number,
  height: number,
  ends: { readonly below: boolean; readonly right: boolean },
): readonly Instruction[] {
  return [
    ...ruled(lines.top, `M${x} ${y}H${x + width}`, [0, 1]),
    ...ruled(lines.left, `M${x} ${y}V${y + height}`, [1, 0]),
    ...(ends.below ? ruled(lines.bottom, `M${x} ${y + height}H${x + width}`, [0, 1]) : []),
    ...(ends.right ? ruled(lines.right, `M${x + width} ${y}V${y + height}`, [1, 0]) : []),
  ]
}
interface Filling {
  readonly x: number
  readonly width: number
  readonly fill: string | undefined
}
const fillsOf = ({ cells }: RowStrip): readonly Filling[] =>
  cells.reduce<readonly Filling[]>((out, { x, width, fill }) => {
    const last = out.at(-1)
    return last !== undefined && last.fill === fill && Math.abs(last.x + last.width - x) < 0.01
      ? [...out.slice(0, -1), { ...last, width: last.width + width }]
      : [...out, { x, width, fill }]
  }, [])
function drawRow(strip: RowStrip, x: number, y: number, next: Strip | undefined): readonly Instruction[] {
  const below = next?.kind !== 'row' || next.table !== strip.table
  return [
    ...fillsOf(strip).flatMap((c) => filledBox(rectangle(x + c.x, y, c.width, strip.height), c.fill)),
    ...strip.cells.flatMap((c) => drawStrips(c.inside, x + c.x + c.left, y)),
    ...strip.cells.flatMap((c, i) =>
      cellLines(c, x + c.x, y, strip.height, { below, right: i === strip.cells.length - 1 }),
    ),
  ]
}
export function drawStrips(placed: readonly PlacedStrip[], left: number, top: number): readonly Instruction[] {
  return placed.flatMap(({ strip, x, y }, i) =>
    strip.kind === 'text'
      ? drawTextStrip(strip, left + x, top + y)
      : drawRow(strip, left + x, top + y, placed[i + 1]?.strip),
  )
}
export interface SeatedText {
  readonly strip: TextStrip
  readonly x: number
  readonly y: number
  readonly cell: CellSeat | undefined
}
export interface CellSeat {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly outer: CellSeat | undefined
}
export function* textsIn(placed: readonly PlacedStrip[], left = 0, top = 0, cell?: CellSeat): Generator<SeatedText> {
  for (const { strip, x, y } of placed) {
    if (strip.kind === 'text') {
      yield { strip, x: left + x, y: top + y, cell }
      continue
    }
    for (const c of strip.cells) {
      const at = left + x + c.x
      yield* textsIn(c.inside, at + c.left, top + y, {
        x: at,
        y: top + y,
        width: c.width,
        height: strip.height,
        outer: cell,
      })
    }
  }
}
