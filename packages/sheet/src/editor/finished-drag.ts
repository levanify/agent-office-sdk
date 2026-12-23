import type { Box } from '../model/address.ts'
import { addressOfBox } from './command-edits.ts'
import { oneBox } from './grips.ts'
import type { Group } from './head-paint.ts'
import type { Panes } from './panes.ts'
import { copyCells, fillCells, moveCells, setGroup, setSize } from './raw-edits.ts'
import { isInsideEdge, reshaped } from './reshaping.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick, sameSpot, type Choice } from './states/choosing.ts'
import { fillBox, movedBox, sizedTo, type Dragging } from './states/dragging.ts'

function filledWith(view: SheetView, box: Box): Choice {
  return {
    active: view.state.choice.active,
    picks: [
      {
        from: { row: box.fromRow, column: box.fromColumn },
        to: { row: box.toRow, column: box.toColumn },
        whole: 'cells',
      },
    ],
    current: 0,
  }
}
function goesOn(view: SheetView, box: Box): boolean {
  const { ground } = view,
    cell = ground.cellAt(box.fromRow, box.fromColumn)
  return (
    cell?.formula === undefined &&
    (box.fromRow !== box.toRow ||
      box.fromColumn !== box.toColumn ||
      (typeof cell?.typed === 'string' &&
        /\d|^(mon|tue|wed|thu|fri|sat|sun|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(cell.typed)) ||
      (typeof cell?.typed === 'number' &&
        /[dy]/i.test(view.book.style(cell.style).numberFormat.replace(/"[^"]*"/g, ''))))
  )
}
function placeObject(
  view: SheetView,
  drag: Extract<Dragging, { readonly kind: 'object' }>,
  panes: Panes,
  { since }: { readonly since: number },
): void {
  const placed = view.measured().marks.drawings.find((d) => d.drawing.id === drag.id),
    x = (drag.now.column - drag.began.column) / panes.scale,
    y = (drag.now.row - drag.began.row) / panes.scale
  if (placed !== undefined && Math.abs(x) + Math.abs(y) >= 1.5)
    view.drawings.place(
      drag.id,
      reshaped(placed.frame, { edge: drag.edge, keep: drag.keep, x, y }),
      isInsideEdge(drag.edge) ? 'Move a drawing' : 'Resize a drawing',
      since,
    )
}
export function finishDrag(view: SheetView, drag: Dragging, begun: { readonly since: number }): void {
  const { panes, ground } = view
  if (drag.kind === 'select') {
    if (!sameSpot(drag.to, currentPick(view.state.choice).to))
      view.send({ kind: 'choose', with: { kind: 'reach', to: drag.to } })
    return
  }
  if (panes === undefined) return
  if (drag.kind === 'size') {
    if (Math.abs(drag.now - drag.began) < 1) return
    const picked = boxOfPick(currentPick(view.state.choice)),
      many =
        currentPick(view.state.choice).whole === drag.of &&
        (drag.of === 'rows'
          ? drag.line >= picked.fromRow && drag.line <= picked.toRow
          : drag.line >= picked.fromColumn && drag.line <= picked.toColumn)
    view.edit(
      [
        setSize(
          drag.of,
          addressOfBox(view, many ? picked : oneBox({ row: drag.line, column: drag.line }), drag.of),
          Math.round(sizedTo(drag) / panes.zoom) * 0.75,
        ),
      ],
      drag.of === 'rows' ? 'Set the row height' : 'Set the column width',
      begun,
    )
  } else if (drag.kind === 'fill') {
    const filled = fillBox(drag)
    if (filled === undefined) return
    const whole = {
        fromRow: Math.min(drag.of.fromRow, filled.box.fromRow),
        toRow: Math.max(drag.of.toRow, filled.box.toRow),
        fromColumn: Math.min(drag.of.fromColumn, filled.box.fromColumn),
        toColumn: Math.max(drag.of.toColumn, filled.box.toColumn),
      },
      down = filled.way === 'down' || filled.way === 'up'
    const from = down ? drag.of.toRow - drag.of.fromRow + 1 : drag.of.toColumn - drag.of.fromColumn + 1
    view.edit(
      [fillCells(addressOfBox(view, whole), filled.way, goesOn(view, drag.of) ? 'series' : 'copy', from)],
      'Fill cells',
      { ...begun, lands: filledWith(view, whole) },
    )
  } else if (drag.kind === 'move') {
    const to = movedBox(drag)
    if (
      (to.fromRow === drag.of.fromRow && to.fromColumn === drag.of.fromColumn) ||
      to.toRow > ground.rows ||
      to.toColumn > ground.columns
    )
      return
    const { whole } = currentPick(view.state.choice),
      lines = whole === 'sheet' ? 'rows' : whole,
      from = addressOfBox(view, drag.of, lines),
      at =
        lines === 'cells'
          ? addressOfBox(view, oneBox({ row: to.fromRow, column: to.fromColumn }))
          : addressOfBox(view, { ...to, toRow: to.fromRow, toColumn: to.fromColumn }, lines)
    const first = { row: to.fromRow, column: to.fromColumn }
    view.edit([drag.copy ? copyCells(from, at) : moveCells(from, at)], drag.copy ? 'Copy cells' : 'Move cells', {
      ...begun,
      lands: {
        active: first,
        picks: [{ from: first, to: { row: to.toRow, column: to.toColumn }, whole }],
        current: 0,
      },
    })
  } else placeObject(view, drag, panes, begun)
}
export function fillToEnd(view: SheetView): void {
  const { ground } = view,
    box = boxOfPick(currentPick(view.state.choice)),
    beside =
      box.fromColumn > 1 && ground.filled(box.toRow + 1, box.fromColumn - 1)
        ? box.fromColumn - 1
        : ground.filled(box.toRow + 1, box.toColumn + 1)
          ? box.toColumn + 1
          : undefined
  if (beside === undefined) return
  let last = box.toRow + 1
  while (last < ground.used.rows && ground.filled(last + 1, beside)) last++
  view.edit(
    [
      fillCells(
        addressOfBox(view, { ...box, toRow: last }),
        'down',
        goesOn(view, box) ? 'series' : 'copy',
        box.toRow - box.fromRow + 1,
      ),
    ],
    'Fill down',
    { lands: filledWith(view, { ...box, toRow: last }) },
  )
}
export function foldGroup(view: SheetView, of: 'rows' | 'columns', group: Group): void {
  view.edit(
    [
      setGroup(
        of,
        addressOfBox(
          view,
          of === 'rows'
            ? { fromRow: group.from, toRow: group.to, fromColumn: 1, toColumn: 1 }
            : { fromRow: 1, toRow: 1, fromColumn: group.from, toColumn: group.to },
          of,
        ),
        { closed: !group.folded },
      ),
    ],
    group.folded ? 'Open a group' : 'Close a group',
  )
}
