import { caretAt, type Frame, type Wording } from '@office/draw'
import { child } from '@office/ooxml'
import type { BlockId } from '../model/ids.ts'
import { textLayout, textsIn, type SeatedText } from './draw-strips.ts'
import { seatAlong, type FloatRoom } from './float-place.ts'
import type { PageParts } from './layout-work.ts'
import type { LaidPage } from './paginate.ts'
import type { DrawingName, Floating, PlacedStrip } from './strips.ts'

export interface PageDrawn { readonly address: string; readonly block: BlockId; readonly number: string; readonly frame: Frame; readonly floating: boolean; readonly chart: boolean }
export interface PageCell { readonly table: BlockId; readonly cell: BlockId; readonly row: number; readonly column: number; readonly columns: number; readonly frame: Frame; readonly repeated: boolean }
export interface PageText { readonly block: BlockId; readonly frame: Frame; readonly wording: Wording }
const allOn = ({ header, footer, body, notes }: PageParts): readonly PlacedStrip[] => [...header, ...footer, ...body, ...notes]

export function frameOfFloat({ shape }: LaidPage, { strip, x, y, cell }: SeatedText, { anchor, width, height }: Floating): Frame {
  const across = { page: [0, shape.width], margin: [shape.left, shape.width - shape.right] } as const, down = { page: [0, shape.height], margin: [Math.abs(shape.top), shape.height - Math.abs(shape.bottom)] } as const
  const column = cell !== undefined ? [cell.x, cell.x + cell.width] as const : shape.columns.length > 1 ? [x, x + (shape.columns[0]?.width ?? 0)] as const : across.margin, rowsRoom: FloatRoom = { ...down, own: [y, y + strip.height] }
  return { x: seatAlong(child(anchor, 'wp:positionH'), width, { ...across, own: column }), y: seatAlong(child(anchor, 'wp:positionV'), height, rowsRoom), width, height }
}
export function drawingsIn(page: LaidPage, parts: PageParts): readonly PageDrawn[] {
  return [...textsIn(allOn(parts))].flatMap((seated): readonly PageDrawn[] => {
    const { strip, x, y } = seated, { block } = strip, line = strip.laid.lines[strip.line]
    if (block === undefined || line === undefined) return []
    const say = ({ name }: { readonly name?: DrawingName | undefined }, frame: Frame, floating: boolean): readonly PageDrawn[] => (name === undefined ? [] : [{ address: `${block}/d${name.number}`, block, number: name.number, frame, floating, chart: name.chart }])
    const inline = strip.text.objects.filter((o) => o.at >= line.from && o.at < line.to).flatMap(({ at, object }) => {
      const seat = caretAt(textLayout(strip, x, y), { paragraph: 0, at })
      const { left, top, right, bottom } = object.spill ?? { left: 0, top: 0, right: 0, bottom: 0 }
      return seat === undefined ? [] : say(object, { x: seat.x + left, y: y + strip.lead + line.baseline - object.height + top, width: object.width - left - right, height: object.height - top - bottom }, false)
    })
    return [...inline, ...strip.floats.flatMap((f) => say(f, frameOfFloat(page, seated, f), true))]
  })
}
export function cellsIn(placed: readonly PlacedStrip[], left = 0, top = 0): readonly PageCell[] {
  return placed.flatMap(({ strip, x, y, repeated = false }) => {
    if (strip.kind === 'text') return []
    const { block: table } = strip.table
    return strip.cells.flatMap((c) => {
      const frame = { x: left + x + c.x, y: top + y, width: c.width, height: strip.height }, own: readonly PageCell[] = table === undefined || c.block === undefined ? [] : [{ table, cell: c.block, row: strip.index, column: c.column, columns: c.columns, frame, repeated }]
      return [...own, ...cellsIn(c.inside, frame.x + c.left, frame.y)]
    })
  })
}
export const cellsOfPage = (parts: PageParts): readonly PageCell[] => cellsIn(allOn(parts))
const aligned: Readonly<Record<string, Wording['align']>> = { center: 'centre', right: 'right', justify: 'justify', distributed: 'justify' }
function wordingOf({ text: { paragraph: { runs: [run], empty, align } } }: SeatedText['strip']): Wording {
  return { size: run?.size ?? empty.size, bold: (run?.font ?? empty.font).bold, align: aligned[align] ?? 'left' }
}
export function textsOfPage({ shape }: LaidPage, parts: PageParts): readonly PageText[] {
  const column = shape.columns.length > 1 ? shape.columns[0]?.width ?? 0 : shape.width - shape.left - shape.right, found = new Map<BlockId, PageText>()
  for (const { strip, x, y, cell } of textsIn([...parts.body, ...parts.notes].filter((p) => p.repeated !== true))) {
    if (strip.block === undefined || strip.height <= 0) continue
    const right = cell === undefined ? x + column : 2 * cell.x + cell.width - x, left = x + strip.left, top = y + strip.room, before = found.get(strip.block), from = before?.frame.y ?? top
    found.set(strip.block, { block: strip.block, wording: before?.wording ?? wordingOf(strip), frame: { x: before?.frame.x ?? left, y: from, width: before?.frame.width ?? Math.max(1, right - left), height: y + strip.height - from } })
  }
  return [...found.values()]
}
