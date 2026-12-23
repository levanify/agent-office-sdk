import { gripAt, type Point } from './grips.ts'
import { hitAt } from './panes.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, isInside } from './states/choosing.ts'
import { fieldOf, questionShown } from './states/sheet-editor.ts'

export function openMenuAt(view: SheetView, at: Point, where: Point): void {
  const { panes } = view
  if (panes === undefined || fieldOf(view.state) !== undefined || questionShown(view.state) !== undefined) return
  const hit = hitAt(panes, at.x, at.y),
    grip = gripAt(view, at, hit),
    { choice } = view.state,
    { rows, columns } = view.ground
  if (grip.kind === 'object') {
    view.chooseDrawing(grip.id)
    view.openMenu({ of: 'drawing', id: grip.id, ...where })
    return
  }
  if (hit.kind === 'cell') {
    if (!choice.picks.some((pick) => isInside(boxOfPick(pick), hit.spot)))
      view.send({ kind: 'choose', with: { kind: 'pick', at: hit.spot } })
    view.openMenu({ of: 'cells', id: '', ...where })
  }
  if (hit.kind === 'row' || hit.kind === 'column') {
    const isRow = hit.kind === 'row',
      of = isRow ? 'rows' : 'columns',
      inside = choice.picks.some((pick) => {
        const box = boxOfPick(pick)
        return (
          pick.whole === of &&
          (isRow
            ? hit.line >= box.fromRow && hit.line <= box.toRow
            : hit.line >= box.fromColumn && hit.line <= box.toColumn)
        )
      })
    if (!inside)
      view.send({
        kind: 'choose',
        with: {
          kind: 'pick',
          at: isRow ? { row: hit.line, column: 1 } : { row: 1, column: hit.line },
          to: isRow ? { row: hit.line, column: columns } : { row: rows, column: hit.line },
          whole: of,
        },
      })
    view.openMenu({ of, id: '', ...where })
  }
}
