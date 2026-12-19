import type { KeyboardEvent, ReactNode } from 'react'
import { bringInSight, spotUnder } from '../host/keys-taken.ts'
import type { ChatSession } from '../session/chat-session.ts'
import { standing } from '../session/edits-typed.ts'
import type { Cell, Grid, Look, Viewing } from '../states/viewing.ts'
import { Field } from './field.tsx'
import { beside, boxOf, firstOf, type Box, type Way } from './grid-steps.ts'

const px = 4 / 3, head = 22, side = 40, ways: Readonly<Record<string, Way>> = { ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right' }
const placed = ({ x, y, width, height }: Box): { readonly left: number; readonly top: number; readonly width: number; readonly height: number } => ({ left: x * px + side, top: y * px + head, width: width * px, height: height * px })

function Row({ grid, row, cells, chosen }: { readonly grid: Grid; readonly row: string; readonly cells: readonly Cell[]; readonly chosen: string | undefined }): ReactNode {
  return (
    <div role="row" aria-label={`Row ${row}`}>
      {cells.map((cell) => { const box = boxOf(grid, cell.at); return box === undefined ? null : <div key={cell.at} id={`at-${cell.at}`} role="gridcell" data-at={cell.at} className="chat-cell" aria-selected={cell.at === chosen} aria-label={`${cell.at} ${cell.shown === '' ? 'empty' : cell.shown}`} style={placed(box)} /> })}
    </div>
  )
}
function cellsOf({ rows, columns, cells }: Grid): readonly { readonly row: string; readonly cells: readonly Cell[] }[] {
  const known = new Map(cells.map((c) => [c.at, c])), covered = new Set(cells.flatMap((c) => coveredBy(c, { rows, columns })))
  return rows.map(({ name: row }) => ({ row, cells: columns.map(({ name }) => name + row).filter((at) => !covered.has(at)).map((at) => known.get(at) ?? { at, shown: '' }) }))
}
function coveredBy({ at, across = 1, down = 1 }: Cell, { rows, columns }: Pick<Grid, 'rows' | 'columns'>): readonly string[] {
  if (across * down === 1) return []
  const c = columns.findIndex((l) => at.startsWith(l.name) && /^\d+$/.test(at.slice(l.name.length))), r = rows.findIndex((l) => at === (columns[c]?.name ?? '') + l.name)
  return rows.slice(r, r + down).flatMap((row) => columns.slice(c, c + across).map((column) => column.name + row.name)).filter((one) => one !== at)
}

interface SheetProps { readonly session: ChatSession; readonly viewing: Viewing; readonly look: Look; readonly grid: Grid }
export function SheetShown({ session, viewing, look, grid }: SheetProps): ReactNode {
  const { part, mayEdit, title } = look, { chosen, field, waiting } = viewing, box = chosen === undefined ? undefined : boxOf(grid, chosen), here = chosen === undefined ? undefined : standing(part, chosen)
  const begins = (spot: string, text?: string): void => { const its = standing(part, spot); if (mayEdit && its !== undefined && its.why === undefined) session.does({ kind: 'begin', spot, text: text ?? its.text, before: its.text }) }
  const moves = (way: Way): void => { session.does({ kind: 'choose', spot: chosen === undefined ? firstOf(grid) : beside(grid, chosen, way) }) }
  const keys = (event: KeyboardEvent): void => {
    const way = ways[event.key], isPlain = !event.metaKey && !event.ctrlKey && !event.altKey
    if (way !== undefined && isPlain) { event.preventDefault(); moves(way); return }
    if (chosen === undefined || !mayEdit || !isPlain) return
    if (event.key === 'Enter' || event.key === 'F2') { event.preventDefault(); begins(chosen) } else if (event.key === 'Delete' || event.key === 'Backspace') { event.preventDefault(); begins(chosen, ''); session.send() } else if (event.key.length === 1) { event.preventDefault(); begins(chosen, event.key) }
  }
  return (
    <div className="chat-scroll" data-scrolls="yes" data-head={head} data-side={side}>
      <div className="chat-sheet" role="grid" tabIndex={0} aria-label={`${title}, ${grid.sheet}`} aria-readonly={!mayEdit} aria-activedescendant={chosen === undefined ? undefined : `at-${chosen}`} style={{ width: part.width * px + side, height: part.height * px + head }}
        onKeyDown={keys} onClick={(event) => { const at = spotUnder(event.target); if (at !== undefined) { if (at === chosen) begins(at); else session.does({ kind: 'choose', spot: at }) } }}>
        <div className="chat-letters" aria-hidden="true" style={{ height: head }}><i className="chat-corner" style={{ width: side }} />{grid.columns.map((c) => <span key={c.name} data-column={c.name} data-here={box !== undefined && c.at >= box.x && c.at < box.x + box.width ? 'yes' : undefined} style={{ left: c.at * px + side, width: c.size * px }}>{c.name}</span>)}</div>
        <div className="chat-numbers" aria-hidden="true" style={{ width: side }}>{grid.rows.map((r) => <span key={r.name} data-here={box !== undefined && r.at >= box.y && r.at < box.y + box.height ? 'yes' : undefined} style={{ top: r.at * px, height: r.size * px }}>{r.name}</span>)}</div>
        <img className="chat-drawing" alt="" src={part.picture} style={{ left: side, top: head, width: part.width * px, height: part.height * px }} />
        {cellsOf(grid).map(({ row, cells }) => <Row key={row} grid={grid} row={row} cells={cells} chosen={chosen} />)}
        {waiting.map((typed) => { const at = boxOf(grid, typed.spot); return at === undefined ? null : <span key={typed.number} className="chat-typed" data-asks={typed.asks === undefined ? undefined : 'yes'} style={placed(at)}>{typed.text}</span> })}
        {box === undefined || field !== undefined ? null : <span key={chosen} ref={bringInSight} className="chat-chosen" data-may={mayEdit && here?.why === undefined ? 'yes' : undefined} style={placed(box)} />}
        {box === undefined || field === undefined ? null : <Field session={session} text={field.text} says={`New value for ${field.spot}`} lines={false} style={{ ...placed(box), width: undefined, minWidth: box.width * px, inlineSize: `${field.text.length + 3}ch` }} sent={() => { moves('down') }} />}
      </div>
    </div>
  )
}
