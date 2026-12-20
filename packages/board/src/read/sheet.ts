import { atLeast, cell, isRefusal, refuse, Revision, roles, type CellReply, type Refusal, type Role, type SessionEvent } from '@office/core'
import { z } from 'zod'
import { ancestry, type BoardReader, type Frame } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'
import type { WorldPoint } from '../model/viewport.ts'

const literal = z.union([z.boolean(), z.number(), z.string().max(32767).refine(text => text.isWellFormed()), z.null()])
const grid = z.array(z.array(cell).min(1).max(10000)).min(1).max(10000)
type WriteValue = boolean | number | null | { readonly kind: 'text'; readonly text: string }
interface Session { readonly revision: number; readonly reader: BoardReader | undefined }
export interface SheetRange {
  readonly revision: number
  readonly read: () => { readonly cells: readonly (readonly CellReply[])[]; readonly next?: string } | Refusal
  readonly write?: (revision: number, row: number, column: number, value: WriteValue) => true | SessionEvent | Refusal
}
const rectangle = z.array(z.unknown()).min(1).max(10000).refine(rows => {
  const first = rows[0]
  if (!Array.isArray(first) || first.length === 0 || first.length * rows.length > 10000) return false
  return rows.every(row => Array.isArray(row) && row.length === first.length)
})
const denied = () => refuse('not_allowed', 'Choose a visible frame and a currently authorized workbook range')
const invalid = () => refuse('invalid', 'Use a complete range of up to 10,000 cells and a valid cell target')

function offset(chain: readonly Frame[], point: WorldPoint | null | undefined, rows: number, columns: number) {
  if (point?.space !== 'world' || !Number.isFinite(point.x) || !Number.isFinite(point.y)) return invalid()
  let x = 0, y = 0
  for (const item of chain) {
    x += item.x
    y += item.y
    if ((item.clip || item === chain.at(-1)) && (point.x < x || point.x >= x + item.width || point.y < y || point.y >= y + item.height)) return null
  }
  const frame = chain.at(-1)
  if (frame === undefined) return invalid()
  const row = Math.floor((point.y - y) / frame.height * rows), column = Math.floor((point.x - x) / frame.width * columns)
  return row >= rows || column >= columns ? null : { row, column }
}

export function sheet(session: Session, id: string, role: () => Role | undefined, lookup: (source: string, range: string) => SheetRange | undefined) {
  function resolve(edit: boolean) {
    const current = role(), frame = objectId.safeParse(id)
    if (!frame.success || session.reader === undefined || current === undefined || !roles.includes(current) || (edit && !atLeast(current, 'editor'))) return denied()
    const chain = ancestry(session.reader, frame.data)
    if (isRefusal(chain) || chain.some(item => item.hidden)) return denied()
    if (edit && chain.some(item => item.locked)) return refuse('locked', 'Unlock the sheet frame and its ancestors')
    const link = chain.at(-1)?.sheet
    if (link === undefined) return denied()
    const child = lookup(link.source, link.range)
    if (child === undefined || (edit && child.write === undefined)) return denied()
    const revision = child.revision, page = child.read()
    if (isRefusal(page)) return page
    if (!Revision.safeParse(revision).success || page.next !== undefined) return invalid()
    if (!rectangle.safeParse(page.cells).success) return invalid()
    const parsed = grid.safeParse(page.cells)
    if (!parsed.success) return invalid()
    const cells = parsed.data, width = cells[0]?.length ?? 0
    return { child, revision, cells, hit: (point: WorldPoint) => offset(chain, point, cells.length, width) }
  }
  return Object.freeze({
    read: () => {
      const view = resolve(false)
      return isRefusal(view) ? view : { revision: view.revision, cells: view.cells }
    },
    hit: (point: WorldPoint) => {
      const view = resolve(false)
      return isRefusal(view) ? view : view.hit(point)
    },
    set: (base: number, revision: number, point: WorldPoint, value: z.input<typeof literal>) => {
      const view = resolve(true)
      if (isRefusal(view)) return view
      if (session.revision !== base || revision !== view.revision || revision !== view.child.revision) return refuse('changed_since', 'Refresh the board and its workbook range')
      const target = view.hit(point), parsed = literal.safeParse(value)
      if (target === null || isRefusal(target) || !parsed.success) return invalid()
      return view.child.write?.(revision, target.row, target.column, typeof parsed.data === 'string' ? { kind: 'text', text: parsed.data } : parsed.data) ?? denied()
    },
  })
}
