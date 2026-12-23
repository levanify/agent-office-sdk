import { useState, type ReactNode } from 'react'
import { Press, usePart } from '@office/draw/editor'
import { addressOfBox } from './command-edits.ts'
import { GridPointer } from './grid-pointer.ts'
import { letHold } from './old-numbers.ts'
import { ReaderCopy } from './reader-copy.tsx'
import { setHidden } from './raw-edits.ts'
import type { SheetView } from './sheet-view.ts'
import { CellText } from './typing-field.tsx'

interface Open {
  readonly view: SheetView
}
function StillHolds({
  view,
  old,
  since,
}: Open & { readonly old: string | undefined; readonly since: number }): ReactNode {
  return old === undefined ? null : (
    <Press
      says={`The number in ${old.slice(old.lastIndexOf('!') + 1)} still holds`}
      look="main"
      onPress={() => {
        view.explain(undefined)
        letHold(view, [old], since)
        view.takeKeys()
      }}
    />
  )
}
function Explained({ view }: Open): ReactNode {
  const hover = usePart(view.followers, 'state', () => view.hover)
  return hover === undefined ? null : (
    <div
      className="ao-explained"
      role={hover.old === undefined ? 'tooltip' : 'group'}
      aria-label={hover.old === undefined ? undefined : 'About this cell'}
      data-asks={hover.old === undefined ? undefined : true}
      style={{ left: hover.x, top: hover.y }}
      onPointerLeave={() => {
        view.explain(undefined)
      }}
    >
      {hover.says.map((says) => (
        <p key={says}>{says}</p>
      ))}
      <StillHolds view={view} old={hover.old} since={hover.since} />
    </div>
  )
}
function AllHidden({ view }: Open): ReactNode {
  const of = usePart(view.followers, 'frame', () =>
    view.measured().metrics.rows.total === 0
      ? 'rows'
      : view.measured().metrics.columns.total === 0
        ? 'columns'
        : undefined,
  )
  const canEdit = usePart(view.followers, 'state', () => view.canEdit)
  if (of === undefined) return null
  const show = (): void => {
    const { rows, columns } = view.ground
    view.edit(
      [setHidden(of, addressOfBox(view, { fromRow: 1, toRow: rows, fromColumn: 1, toColumn: columns }, of), false)],
      `Show all ${of}`,
    )
  }
  return (
    <div className="ao-all-hidden">
      <p>All {of} of this sheet are hidden</p>
      {canEdit ? <Press says={`Show all ${of}`} look="main" onPress={show} /> : null}
    </div>
  )
}
export function GridArea({ view, id }: Open & { readonly id: string }): ReactNode {
  const [pointer] = useState(() => new GridPointer(view)),
    { canvas, scroller, spacer } = view
  const tab = usePart(view.followers, 'state', () =>
    view.sheet.parts.chartTab === true
      ? (view.measured().marks.drawings[0]?.drawing.name ?? view.sheet.name)
      : undefined,
  )
  if (tab !== undefined)
    return (
      <div data-round="page" className="ao-grid">
        <canvas ref={canvas} className="ao-grid-picture" role="img" aria-label={tab} />
        <div ref={scroller} className="ao-grid-scroll" style={{ overflow: 'hidden', cursor: 'default' }}>
          <div ref={spacer} />
        </div>
      </div>
    )
  return (
    <div data-round="page" className="ao-grid">
      <canvas ref={canvas} className="ao-grid-picture" aria-hidden="true" />
      <div
        ref={scroller}
        className="ao-grid-scroll"
        onScroll={view.ask}
        onPointerDown={pointer.down}
        onPointerMove={pointer.move}
        onPointerUp={pointer.up}
        onClick={pointer.clicked}
        onPointerCancel={pointer.lost}
        onLostPointerCapture={pointer.lost}
        onPointerLeave={pointer.left}
        onDoubleClick={pointer.twice}
        onContextMenu={pointer.menu}
      >
        <div ref={spacer} />
      </div>
      <CellText view={view} />
      <ReaderCopy view={view} id={id} />
      <Explained view={view} />
      <AllHidden view={view} />
    </div>
  )
}
