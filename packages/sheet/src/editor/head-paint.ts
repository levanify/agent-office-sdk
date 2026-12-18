import { columnLetters } from '../model/address.ts'
import { gridColours as colours } from './grid-colours.data.ts'
import { columnEdge, rowEdge, type Panes } from './panes.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, type Choice } from './states/choosing.ts'
import { sizedTo } from './states/dragging.ts'

type Context = CanvasRenderingContext2D
type Chosen = 'no' | 'touched' | 'whole'
const chosen = (choice: Choice, line: number, of: 'rows' | 'columns'): Chosen => {
  let found: Chosen = 'no'
  for (const pick of choice.picks) {
    const box = boxOfPick(pick), inside = of === 'rows' ? line >= box.fromRow && line <= box.toRow : line >= box.fromColumn && line <= box.toColumn
    if (inside) { if (pick.whole === of || pick.whole === 'sheet') return 'whole'; found = 'touched' }
  }
  return found
}
export function paintHeads(context: Context, view: SheetView, panes: Panes): void {
  const { heads, width, height } = panes
  if (heads.x === 0 && heads.y === 0) return
  context.globalAlpha = 1
  context.fillStyle = colours.head
  context.fillRect(0, 0, width, heads.y)
  context.fillRect(0, 0, heads.x, height)
  context.font = '11.5px ui-sans-serif, -apple-system, "Segoe UI", system-ui, sans-serif'
  context.textAlign = 'center'
  context.textBaseline = 'middle'
  side(context, view, panes, 'columns')
  side(context, view, panes, 'rows')
  context.fillStyle = colours.head
  context.fillRect(0, 0, heads.x - 1, heads.y - 1)
  if (heads.x > heads.groupsX && heads.y > heads.groupsY) {
    context.fillStyle = '#c3c8d3'
    context.beginPath()
    context.moveTo(heads.x - 6, heads.y - 14)
    context.lineTo(heads.x - 6, heads.y - 6)
    context.lineTo(heads.x - 14, heads.y - 6)
    context.fill()
  }
  context.fillStyle = colours.headLine
  context.fillRect(0, heads.y - 1, width, 1)
  context.fillRect(heads.x - 1, 0, 1, height)
}
function side(context: Context, view: SheetView, panes: Panes, of: 'rows' | 'columns'): void {
  const { heads, metrics, still, width, height } = panes, isRows = of === 'rows', lines = isRows ? metrics.rows : metrics.columns, start = isRows ? heads.y : heads.x, thick = isRows ? heads.x - heads.groupsX : heads.y - heads.groupsY, from = isRows ? heads.groupsX : heads.groupsY
  if (thick <= 0) return
  const edge = isRows ? rowEdge : columnEdge, { state } = view, stillEnd = start + (isRows ? still.y : still.x), end = isRows ? height : width, drag = state.doing.kind === 'dragging' && state.doing.drag.kind === 'size' && state.doing.drag.of === of ? state.doing.drag : undefined
  const part = (lineFrom: number, lineTo: number, clipFrom: number, clipTo: number): void => {
    context.save()
    context.beginPath()
    if (isRows) context.rect(0, clipFrom, heads.x, clipTo - clipFrom); else context.rect(clipFrom, 0, clipTo - clipFrom, heads.y)
    context.clip()
    for (let line = lineFrom; line <= lineTo; line++) {
      if (lines.hidden(line)) continue
      const a = edge(panes, line), b = edge(panes, line, true), look = chosen(state.choice, line, of)
      context.fillStyle = look === 'whole' ? colours.headWhole : look === 'touched' ? colours.headOn : colours.head
      if (isRows) context.fillRect(from, a, thick, b - a); else context.fillRect(a, from, b - a, thick)
      context.fillStyle = look === 'whole' ? 'rgb(255 255 255 / 35%)' : colours.headLine
      if (isRows) context.fillRect(from, b - 1, thick, 1); else context.fillRect(b - 1, from, 1, thick)
      if (look !== 'no') { context.fillStyle = colours.accent; if (isRows) context.fillRect(heads.x - 2, a, 2, b - a); else context.fillRect(a, heads.y - 2, b - a, 2) }
      if (line > 1 && lines.hidden(line - 1)) { context.fillStyle = colours.hidden; if (isRows) { context.fillRect(from, a, thick, 1); context.fillRect(from, a + 2, thick, 1) } else { context.fillRect(a, from, 1, thick); context.fillRect(a + 2, from, 1, thick) } }
      if (b - a < (isRows ? 9 : 8)) continue
      context.fillStyle = look === 'whole' ? colours.headWholeInk : look === 'touched' ? colours.headOnInk : colours.headInk
      if (isRows) context.fillText(String(line), from + (thick - 1) / 2, (a + b) / 2 + 0.5); else context.fillText(columnLetters(line), (a + b) / 2, from + thick / 2 + 0.5)
    }
    paintGroups(context, view, panes, of, lineFrom, lineTo)
    if (drag !== undefined) { const at = edge(panes, drag.line) + sizedTo(drag); context.fillStyle = colours.accent; if (isRows) context.fillRect(0, at - 1, heads.x, 2); else context.fillRect(at - 1, 0, 2, heads.y) }
    context.restore()
  }
  const scrolled = isRows ? panes.y : panes.x, first = lines.at((scrolled + (isRows ? still.y : still.x)) / panes.scale), last = lines.at((scrolled + end - start) / panes.scale), stillLines = isRows ? still.rows : still.columns
  part(Math.max(stillLines + 1, first), last, stillEnd, end)
  if (stillLines > 0) part(1, stillLines, start, stillEnd)
}
export interface Group { readonly from: number; readonly to: number; readonly level: number; readonly folded: boolean }
export function groupsIn(view: SheetView, of: 'rows' | 'columns', from: number, to: number): readonly Group[] {
  const { sheet } = view, level = (line: number): number => {
    if (of === 'rows') { const key = sheet.rows.keyAt(line); return key === undefined ? 0 : sheet.rowSizes.get(key)?.level ?? 0 }
    const key = sheet.columns.keyAt(line)
    return key === undefined ? 0 : sheet.columnSizes.get(key)?.level ?? 0
  }, lines = of === 'rows' ? view.measured().metrics.rows : view.measured().metrics.columns, found: Group[] = [], most = of === 'rows' ? view.ground.levels.rows : view.ground.levels.columns
  for (let deep = 1; deep <= most; deep++) for (let line = from; line <= to; line++) {
    if (level(line) < deep) continue
    let first = line, last = line
    while (first > 1 && level(first - 1) >= deep) first--
    while (last < lines.length && level(last + 1) >= deep) last++
    let folded = true
    for (let i = first; i <= last && folded; i++) folded = lines.hidden(i)
    found.push({ from: first, to: last, level: deep, folded })
    line = last
  }
  return found
}
function paintGroups(context: Context, view: SheetView, panes: Panes, of: 'rows' | 'columns', from: number, to: number): void {
  const { heads } = panes, isRows = of === 'rows'
  if ((isRows ? heads.groupsX : heads.groupsY) === 0) return
  const edge = isRows ? rowEdge : columnEdge
  context.strokeStyle = colours.hidden
  context.lineWidth = 1
  for (const { from: first, to: last, level, folded } of groupsIn(view, of, Math.max(1, from - 1), to)) {
    const across = level * 14 - 6.5, a = edge(panes, first) + 3, after = edge(panes, last + 1), middle = after + Math.min(8, (edge(panes, last + 1, true) - after) / 2)
    context.beginPath()
    if (!folded) { if (isRows) { context.moveTo(across + 4, a); context.lineTo(across, a); context.lineTo(across, middle - 5) } else { context.moveTo(a, across + 4); context.lineTo(a, across); context.lineTo(middle - 5, across) } }
    const x = isRows ? across : middle, y = isRows ? middle : across
    context.rect(Math.round(x - 4.5) + 0.5, Math.round(y - 4.5) + 0.5, 9, 9)
    context.moveTo(Math.round(x) - 2.5, Math.round(y) + 0.5)
    context.lineTo(Math.round(x) + 3.5, Math.round(y) + 0.5)
    if (folded) { context.moveTo(Math.round(x) + 0.5, Math.round(y) - 2.5); context.lineTo(Math.round(x) + 0.5, Math.round(y) + 3.5) }
    context.stroke()
  }
}
