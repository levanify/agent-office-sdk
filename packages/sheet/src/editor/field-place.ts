import type { CellStyle } from '../model/style.ts'
import { bottomGap, leftGap, rightGap } from '../layout/cell-text.ts'
import { wholeMerges } from './ground.ts'
import { frameInPane, type Panes } from './panes.ts'
import type { SheetView } from './sheet-view.ts'
import { fieldOf } from './states/sheet-editor.ts'

export interface FieldPlace {
  readonly key: string
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
  readonly room: number
  readonly seen: boolean
  readonly style: Readonly<Record<string, string | number>>
}
function lookOf(view: SheetView, { font, alignment, fill }: CellStyle, panes: Panes): Readonly<Record<string, string | number>> {
  const face = view.fonts.face({ family: font.name, bold: font.bold, italic: font.italic }), size = font.size * panes.scale, { looks } = panes.metrics, { ascent, descent, gap } = face.metrics, above = Math.round(ascent * size), below = Math.round(descent * size), under = bottomGap * panes.scale + (descent + gap) * size - below
  return {
    fontFamily: `"${view.pageFonts.familyOf(`${face.key.family} ${face.key.bold ? 'b' : ''}${face.key.italic ? 'i' : ''}`, face.bytes, face.metrics)}"`, fontSize: `${size}px`, lineHeight: `${above + below}px`,
    textDecoration: font.underline === 'none' ? (font.strike ? 'line-through' : 'none') : font.strike ? 'underline line-through' : 'underline',
    color: looks.colour(font.colour) ?? '#000000', background: (fill.pattern === 'solid' ? looks.colour(fill.colour) : undefined) ?? '#ffffff',
    padding: `0 ${rightGap * panes.scale}px ${Math.max(0, under)}px ${leftGap * panes.scale}px`, alignContent: alignment.down === 'top' ? 'start' : alignment.down === 'center' ? 'center' : 'end', textAlign: alignment.across === 'right' || alignment.across === 'center' ? alignment.across : 'left',
  }
}
export function placeOfField(view: SheetView, panes: Panes, old: FieldPlace | undefined): FieldPlace | undefined {
  const { state } = view, field = fieldOf(state)
  if (field !== undefined && view.sheetOf(field.sheet).id !== view.sheet.id) return undefined
  const at = field?.at ?? state.choice.active, { still } = panes, pane = panes.list.find((p) => p.stillRows === (at.row <= still.rows) && p.stillColumns === (at.column <= still.columns)) ?? panes.list[0]
  if (pane === undefined) return undefined
  const box = wholeMerges(view.ground, { fromRow: at.row, toRow: at.row, fromColumn: at.column, toColumn: at.column }), f = frameInPane(panes, pane, box), style = view.look.style, seen = f.x >= pane.frame.x - 1 && f.y >= pane.frame.y - 1 && f.x < panes.width && f.y < panes.height
  const key = [f.x, f.y, f.width, f.height, panes.width, panes.scale, seen, view.book.styles.indexOf(style), field?.at.row, field?.at.column].join(' ')
  if (old?.key === key) return old
  return { key, x: f.x, y: f.y, width: f.width, height: f.height, room: Math.max(f.width, panes.width - f.x - 2), seen, style: lookOf(view, style, panes) }
}
